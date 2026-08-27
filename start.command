#!/bin/bash
# Double-click this to run the grants app on any Mac that has the iCloud folder.
# It finds a usable Python, installs the one dependency if it is missing, builds this
# machine's own copy of the database, then opens the app in your browser.

cd "$(dirname "$0")" || exit 1
echo "Lab grants management"
echo "  folder: $(pwd)"
echo

# --- the spreadsheet snapshots have to be present ------------------------------------
for f in data/raw/grants_snapshot.xlsx data/raw/orders_snapshot.xlsx; do
  if [ ! -s "$f" ]; then
    echo "Missing $f — the import needs it."
    echo "If you just cloned this repo, run:  git pull"
    read -r -p "Press return to close."
    exit 1
  fi
done

# --- warn if this clone is behind the remote -----------------------------------------
if [ -d .git ] && git remote get-url origin >/dev/null 2>&1; then
  git fetch -q origin 2>/dev/null || true
  BEHIND=$(git rev-list --count HEAD..@{u} 2>/dev/null || echo 0)
  AHEAD=$(git rev-list --count @{u}..HEAD 2>/dev/null || echo 0)
  [ "$BEHIND" -gt 0 ] 2>/dev/null && echo "  ⚠  $BEHIND change(s) waiting on GitHub — run: git pull"
  [ "$AHEAD" -gt 0 ] 2>/dev/null && echo "  ⓘ  $AHEAD local change(s) not pushed yet — run: git push"
  echo
fi

# --- find a Python that can read .xlsx ------------------------------------------------
PY=""
for c in "$HOME/miniconda3/bin/python3" /opt/homebrew/bin/python3 /usr/local/bin/python3 \
         "$(command -v python3)" /usr/bin/python3; do
  [ -x "$c" ] || continue
  if "$c" -c "import openpyxl" 2>/dev/null; then PY="$c"; break; fi
  [ -z "$PY_ANY" ] && PY_ANY="$c"
done
if [ -z "$PY" ]; then
  if [ -n "$PY_ANY" ]; then
    echo "Installing openpyxl for $PY_ANY (one time)…"
    "$PY_ANY" -m pip install --user openpyxl || {
      echo; echo "That failed. Run this yourself, then re-open:"
      echo "   $PY_ANY -m pip install --user openpyxl"
      read -r -p "Press return to close."; exit 1; }
    PY="$PY_ANY"
  else
    echo "No python3 found. Install Apple's command line tools with:  xcode-select --install"
    read -r -p "Press return to close."; exit 1
  fi
fi
echo "  python: $PY"

# --- build this machine's database if it has none, then serve -------------------------
STATE="${GM_STATE:-$HOME/Library/Application Support/GrantsManagement}"
mkdir -p "$STATE"
if [ ! -s "$STATE/grants.db" ]; then
  echo "  building this machine's database (first run only)…"
  "$PY" etl/extract.py || { echo "The import failed."; read -r -p "Press return to close."; exit 1; }
fi
echo
"$PY" serve.py
