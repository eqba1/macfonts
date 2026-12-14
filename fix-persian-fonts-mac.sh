#!/bin/bash
# ------------------------------------------------------------------
# fix-persian-fonts-mac.sh
#
# Fixes Persian/Arabic fonts made for Windows (B Lotus, B Titr, B Nazanin,
# B Zar, Mj_*, ...) so that Microsoft Word (and Office) on macOS shows them
# the same way as on Windows.
#
# Three problems in these fonts, all fixed:
#  1) The old Microsoft GSUB feature "mset", which Word for Mac applies wrongly:
#     a final "ن" after "ا" (باغبانیان، عنوان، تابستان) shows up like "ذ".
#     -> renamed to the standard "calt" (same rules, diacritics stay correct).
#  2) Line height: the Mac value (hhea) is much smaller than the Windows value
#     (usWin). Word for Mac uses hhea, so lines are cramped and the page count
#     differs from Windows. -> hhea is set equal to the Windows value
#     (Windows doesn't use hhea, so nothing changes there).
#  3) Families whose only file is flagged "Bold" (B Titr, many Mj fonts, ...):
#     Word for Mac adds a fake bold on top of the real Bold, so the text is thicker
#     than on Windows. -> A copy flagged "Regular" is added to the family.
#
# Font names don't change, so documents need no edits.
#
# Usage:
#   bash fix-persian-fonts-mac.sh --install   # install the fonts you put in fonts/, then fix
#   bash fix-persian-fonts-mac.sh             # only fix fonts you already have (~/Library/Fonts)
#   bash fix-persian-fonts-mac.sh --dry-run   # report only, change nothing
#   sudo bash fix-persian-fonts-mac.sh --all  # also fix /Library/Fonts (all users)
#   bash fix-persian-fonts-mac.sh --restore   # undo the last run
# ------------------------------------------------------------------
set -euo pipefail

DRY=0; ALL=0; RESTORE=0; INSTALL=0
for a in "$@"; do
  case "$a" in
    --dry-run) DRY=1 ;;
    --all) ALL=1 ;;
    --restore) RESTORE=1 ;;
    --install) INSTALL=1 ;;
    -h|--help) sed -n '2,30p' "$0"; exit 0 ;;
    *) echo "Unknown option: $a (see --help)"; exit 1 ;;
  esac
done

[[ "$(uname)" == "Darwin" ]] || { echo "This script is for macOS."; exit 1; }

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
FONT_SRC="$SCRIPT_DIR/fonts"

# When run with sudo, work on the real user's home folder
REAL_USER="${SUDO_USER:-$USER}"
REAL_HOME=$(eval echo "~$REAL_USER")
BACKUP_ROOT="$REAL_HOME/PersianFontFix-Backup"
USER_FONTS="$REAL_HOME/Library/Fonts"

DIRS=("$USER_FONTS")
if [[ $ALL == 1 ]]; then
  [[ $EUID -eq 0 ]] || { echo "--all needs sudo: sudo bash $0 --all"; exit 1; }
  DIRS+=("/Library/Fonts")
fi

# ---------- restore ----------
if [[ $RESTORE == 1 ]]; then
  LAST=$(ls -1d "$BACKUP_ROOT"/*/ 2>/dev/null | sort | tail -1 || true)
  [[ -n "$LAST" ]] || { echo "No backup found in $BACKUP_ROOT"; exit 1; }
  echo "Restoring from: $LAST"
  if [[ -f "$LAST/added-files.txt" ]]; then
    while read -r f; do [[ -n "$f" ]] && rm -f "$f" && echo "  removed: $f"; done < "$LAST/added-files.txt"
  fi
  (cd "$LAST" && find . -type f ! -name '*.txt' | while read -r f; do
     dest="/${f#./}"
     cp -p "$f" "$dest" && echo "  restored: $dest"
   done)
  echo "Done. Quit Word completely (Cmd+Q) and open it again."
  exit 0
fi

if [[ $INSTALL == 1 ]] && [[ -z "$(find "$FONT_SRC" -type f \( -iname '*.ttf' -o -iname '*.otf' -o -iname '*.ttc' \) 2>/dev/null | head -1)" ]]; then
  echo "No fonts found in: $FONT_SRC"
  echo "Put your own font files (.ttf/.otf/.ttc) there, or run without --install to fix fonts you already have."; exit 1
fi

# ---------- Python + fontTools ----------
if ! command -v python3 >/dev/null 2>&1; then
  echo "python3 not found. Install the Command Line Tools first: xcode-select --install"; exit 1
fi
PY=$(command -v python3)
VENV="$REAL_HOME/.cache/persian-font-fix/venv"
if [[ ! -x "$VENV/bin/python" ]]; then
  echo "Installing fontTools (one time only, needs internet)..."
  "$PY" -m venv "$VENV"
  "$VENV/bin/pip" install -q --upgrade pip >/dev/null 2>&1 || true
  "$VENV/bin/pip" install -q fonttools
  [[ $EUID -eq 0 ]] && chown -R "$REAL_USER" "$REAL_HOME/.cache/persian-font-fix" || true
fi

# Word must be closed: it doesn't pick up font changes until it restarts
if [[ $DRY == 0 ]] && { pgrep -xq "Microsoft Word" || pgrep -xq "Microsoft PowerPoint" || pgrep -xq "Microsoft Excel"; }; then
  echo "⚠️  Word/Office is open. Save your work and quit it (Cmd+Q), then press Enter (Ctrl+C to cancel)."
  read -r _
fi

STAMP=$(date +%Y%m%d-%H%M%S)
BACKUP="$BACKUP_ROOT/$STAMP"
mkdir -p "$USER_FONTS"

"$VENV/bin/python" - "$DRY" "$BACKUP" "$INSTALL" "$FONT_SRC" "$USER_FONTS" "${DIRS[@]}" <<'PYEOF'
import sys, os, shutil, tempfile, filecmp, collections
from fontTools.ttLib import TTFont, TTCollection

dry = sys.argv[1] == "1"; backup = sys.argv[2]; install = sys.argv[3] == "1"
font_src = sys.argv[4]; user_fonts = sys.argv[5]; dirs = sys.argv[6:]
FONT_EXT = (".ttf", ".otf", ".ttc")
PREFS = ["calt", "ccmp", "rclt"]   # standard feature names that Word for Mac applies correctly
counts = collections.Counter()

def log_list(name, line):
    if dry: return
    os.makedirs(backup, exist_ok=True)
    with open(os.path.join(backup, name), "a") as m: m.write(line + "\n")

def backup_file(path):
    if dry: return
    b = os.path.join(backup, path.lstrip("/"))
    if os.path.exists(b): return
    os.makedirs(os.path.dirname(b), exist_ok=True)
    shutil.copy2(path, b)

def ident(path):
    """(family, subfamily, version) of a font file, or None."""
    try:
        f = TTFont(path, lazy=True, fontNumber=0)
        n = f["name"]
        return (n.getDebugName(1), n.getDebugName(2), n.getDebugName(5))
    except Exception:
        return None

def walk(d):
    for root, _, files in os.walk(d):
        for fn in sorted(files):
            if fn.lower().endswith(FONT_EXT) and not fn.startswith("."):
                yield os.path.join(root, fn)

# ---------- step 0: install the fonts from fonts/ ----------
if install:
    installed = {}
    for p in walk(user_fonts):
        i = ident(p)
        if i: installed.setdefault((i[0], i[1]), []).append(p)
    for src in walk(font_src):
        dst = os.path.join(user_fonts, os.path.basename(src))
        i = ident(src)
        if os.path.exists(dst):
            j = ident(dst)
            # Same file, or the same font (family + version) that this script already fixed
            if filecmp.cmp(src, dst, shallow=False) or (i and j and (i[0], i[2]) == (j[0], j[2])):
                counts["install_same"] += 1; continue
        # Same family and style installed under another file name with a DIFFERENT version
        # (e.g. the old IranNastaliq 1.001): move the old one into the backup so the two don't fight
        for old in installed.get((i[0], i[1]) if i else None, []):
            if os.path.abspath(old) == os.path.abspath(dst) or not os.path.exists(old): continue
            if old.endswith(("-MacRegular.ttf", "-MacRegular.TTF", "-MacRegular.otf")): continue
            j = ident(old)
            if j and j[2] == i[2]: continue
            print(f"  ↺ replacing {os.path.basename(old)} ({(j or ['','',''])[2].strip()}) with {os.path.basename(src)} ({i[2].strip()})")
            if not dry:
                backup_file(old); os.remove(old)
        if os.path.exists(dst):
            backup_file(dst)
        if not dry:
            shutil.copy2(src, dst)
            if not os.path.exists(os.path.join(backup, dst.lstrip("/"))):
                log_list("added-files.txt", dst)
        counts["installed"] += 1
    print(f"Installed {counts['installed']} fonts ({counts['install_same']} were already installed).")

# In a dry run with --install, also preview the fonts that would be installed
scan_dirs = dirs + ([font_src] if (dry and install) else [])

# ---------- step 1: rename mset + fix line height ----------
def fix_mset(f):
    if "GSUB" not in f: return None
    g = f["GSUB"].table
    if not g.FeatureList: return None
    recs = g.FeatureList.FeatureRecord
    if not any(r.FeatureTag == "mset" for r in recs): return None
    used = {r.FeatureTag for r in recs}
    new = next((t for t in PREFS if t not in used), None)
    if new:
        for r in recs:
            if r.FeatureTag == "mset": r.FeatureTag = new
    else:
        calt = [r for r in recs if r.FeatureTag == "calt"][0]
        for r in recs:
            if r.FeatureTag == "mset":
                calt.Feature.LookupListIndex = sorted(set(calt.Feature.LookupListIndex) | set(r.Feature.LookupListIndex))
                calt.Feature.LookupCount = len(calt.Feature.LookupListIndex)
                r.FeatureTag = "zzzz"; r.Feature.LookupListIndex = []; r.Feature.LookupCount = 0
        new = "calt"
    # FeatureList must stay sorted by tag: re-sort and remap the indexes
    order = sorted(range(len(recs)), key=lambda i: recs[i].FeatureTag)
    remap = {o: n for n, o in enumerate(order)}
    g.FeatureList.FeatureRecord = [recs[i] for i in order]
    for s in g.ScriptList.ScriptRecord:
        for ls in [s.Script.DefaultLangSys] + [x.LangSys for x in s.Script.LangSysRecord]:
            if ls is None: continue
            ls.FeatureIndex = sorted(remap[i] for i in ls.FeatureIndex)
            if ls.ReqFeatureIndex != 0xFFFF: ls.ReqFeatureIndex = remap[ls.ReqFeatureIndex]
    return "mset→" + new

def is_arabic(f):
    try: return 0x0627 in (f.getBestCmap() or {})
    except Exception: return False

def fix_metrics(f):
    if not is_arabic(f) or "hhea" not in f or "OS/2" not in f: return None
    h, o = f["hhea"], f["OS/2"]
    if o.usWinAscent + o.usWinDescent <= (h.ascent - h.descent + h.lineGap) * 1.05: return None
    h.ascent, h.descent, h.lineGap = o.usWinAscent, -o.usWinDescent, 0
    return "line height"

for d in scan_dirs:
    if not os.path.isdir(d): continue
    for path in walk(d):
        try:
            is_ttc = path.lower().endswith(".ttc")
            coll = TTCollection(path) if is_ttc else None
            fonts = coll.fonts if is_ttc else [TTFont(path)]
            changes = set()
            for f in fonts:
                for c in (fix_mset(f), fix_metrics(f)):
                    if c: changes.add(c)
            if not changes: counts["ok"] += 1; continue
            label = fonts[0]["name"].getDebugName(4) or os.path.basename(path)
            if dry:
                print(f"  [would fix] {label}: {', '.join(sorted(changes))}"); counts["fixed"] += 1; continue
            backup_file(path)
            fd, tmp = tempfile.mkstemp(dir=os.path.dirname(path), suffix=".tmp"); os.close(fd)
            (coll if is_ttc else fonts[0]).save(tmp)
            st = os.stat(path); os.chmod(tmp, st.st_mode)
            try: os.chown(tmp, st.st_uid, st.st_gid)
            except PermissionError: pass
            os.replace(tmp, path)
            print(f"  ✅ {label}: {', '.join(sorted(changes))}"); counts["fixed"] += 1
        except Exception as e:
            counts["errors"] += 1; print(f"  ⚠️  error on {os.path.basename(path)}: {e}")

# ---------- step 2: Bold-only families -> add a Regular copy ----------
fams = collections.defaultdict(list)
for d in scan_dirs:
    if not os.path.isdir(d): continue
    for path in walk(d):
        if path.lower().endswith(".ttc"): continue
        try:
            f = TTFont(path, lazy=True)
            if not is_arabic(f): continue
            bold = bool(f["OS/2"].fsSelection & 0x20) or bool(f["head"].macStyle & 1)
            ital = bool(f["OS/2"].fsSelection & 0x01) or bool(f["head"].macStyle & 2)
            fams[f["name"].getDebugName(1)].append((path, bold, ital))
        except Exception:
            pass
for fam, faces in sorted(fams.items()):
    if any(not b and not i for _, b, i in faces): continue      # already has a Regular face
    upright = sorted(p for p, b, i in faces if b and not i)
    if not upright: continue
    src = upright[0]
    stem, ext = os.path.splitext(src)
    dst = stem + "-MacRegular" + ext
    if os.path.exists(dst): continue
    if dry:
        print(f"  [would add Regular copy] {fam}"); counts["regular"] += 1; continue
    try:
        f = TTFont(src)
        o, n = f["OS/2"], f["name"]
        o.fsSelection = (o.fsSelection & ~0x21) | 0x40      # clear Bold/Italic, set Regular
        f["head"].macStyle = 0
        o.usWeightClass = 400
        ps = (n.getDebugName(6) or fam.replace(" ", "")) + "-MacRegular"
        for r in list(n.names):
            if r.nameID == 2: n.setName("Regular", 2, r.platformID, r.platEncID, r.langID)
            elif r.nameID == 4: n.setName(fam, 4, r.platformID, r.platEncID, r.langID)
            elif r.nameID in (3, 6): n.setName(ps, r.nameID, r.platformID, r.platEncID, r.langID)
        n.removeNames(nameID=16); n.removeNames(nameID=17)
        f.save(dst)
        os.chmod(dst, os.stat(src).st_mode)
        log_list("added-files.txt", dst)
        print(f"  ✅ {fam}: Regular copy added"); counts["regular"] += 1
    except Exception as e:
        counts["errors"] += 1; print(f"  ⚠️  error on Regular copy for {fam}: {e}")

# ---------- step 3: warn about font versions that can't be patched ----------
for d in scan_dirs:
    if not os.path.isdir(d): continue
    for path in walk(d):
        i = ident(path)
        if i and i[0] == "IranNastaliq" and "Version 1." in (i[2] or ""):
            print(f"  ⚠️  {os.path.basename(path)}: IranNastaliq {i[2].strip()} is the old 2007 version.")
            print("      Its letters are smaller than the Windows version (2.001) and its digits are Latin.")
            print("      Put IranNastaliq 2.001 in the fonts/ folder and run with --install.")

print()
if dry:
    print(f"Would fix {counts['fixed']} fonts and add {counts['regular']} Regular copies. Nothing was changed.")
else:
    print(f"Fixed {counts['fixed']} fonts, added {counts['regular']} Regular copies, "
          f"{counts['ok']} fonts needed nothing, {counts['errors']} errors.")
    if os.path.isdir(backup): print(f"Backup: {backup}   (undo with --restore)")
PYEOF

if [[ $DRY == 0 ]]; then
  [[ $EUID -eq 0 && -d "$BACKUP" ]] && chown -R "$REAL_USER" "$BACKUP_ROOT" || true
  # Deliberately no "atsutil databases -remove": it deletes the user font registry,
  # and until a restart, Word (a sandboxed app) can't see any font in ~/Library/Fonts.
  # macOS detects changes in the fonts folder by itself.
  echo "Done. Quit Word completely (Cmd+Q) and open it again."
fi
