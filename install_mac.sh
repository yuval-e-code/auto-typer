#!/bin/bash
# ------------------------------------------------------------------
#  Auto Typer — macOS installer
#  https://github.com/yuval-e-code/auto-typer
#
#  One line in Terminal installs everything into ~/AutoTyper:
#    curl -fsSL https://raw.githubusercontent.com/yuval-e-code/auto-typer/main/install_mac.sh | bash
#
#  What it does: finds a Python with a working Tk, downloads the app,
#  creates an isolated virtual environment with the dependencies, and
#  makes a double-clickable launcher "Auto Typer.command".
# ------------------------------------------------------------------
set -euo pipefail

RAW="https://raw.githubusercontent.com/yuval-e-code/auto-typer/main"
APP_DIR="$HOME/AutoTyper"

say()  { printf '\n\033[1;34m==>\033[0m %s\n' "$*"; }
fail() { printf '\n\033[1;31mERROR:\033[0m %s\n' "$*" >&2; exit 1; }

# ---------- 1. Find a Python 3.8+ that has a working Tk 8.6+ ----------
say "Looking for a Python with Tkinter (needed for the GUI)..."

CANDIDATES=()
CANDIDATES+=("$(command -v python3 2>/dev/null || true)")
CANDIDATES+=(/opt/homebrew/bin/python3 /usr/local/bin/python3)
for p in /Library/Frameworks/Python.framework/Versions/3.*/bin/python3 \
         /opt/homebrew/bin/python3.* /usr/local/bin/python3.* \
         "$HOME"/miniforge3/bin/python3 "$HOME"/miniconda3/bin/python3 \
         "$HOME"/anaconda3/bin/python3 "$HOME"/mambaforge/bin/python3 \
         /opt/miniconda3/bin/python3 /opt/anaconda3/bin/python3 \
         "$HOME"/.pyenv/versions/*/bin/python3 \
         /usr/bin/python3; do
  CANDIDATES+=("$p")
done

PY=""
for p in "${CANDIDATES[@]}"; do
  [ -n "$p" ] && [ -x "$p" ] || continue
  if "$p" - <<'PYCHECK' >/dev/null 2>&1
import sys, tkinter
assert sys.version_info >= (3, 8)
assert float(tkinter.TkVersion) >= 8.6
PYCHECK
  then PY="$p"; break; fi
done

if [ -z "$PY" ]; then
  cat <<'MSG'

No Python with a usable Tkinter (Tk 8.6+) was found on this Mac.
Install Python from  https://www.python.org/downloads/macos/  (the official
installer includes Tk), then run this installer again.
(Homebrew users: brew install python-tk)

MSG
  exit 1
fi
say "Using: $PY  ($("$PY" -c 'import sys,tkinter;print(f"Python {sys.version.split()[0]}, Tk {tkinter.TkVersion}")'))"

# ---------- 2. Download the app ----------
say "Downloading Auto Typer into $APP_DIR ..."
mkdir -p "$APP_DIR"
cd "$APP_DIR"
for f in auto_typer.py auto_typer_mac.py requirements.txt README.md; do
  curl -fsSL "$RAW/$f" -o "$f" || fail "Could not download $f (check your internet connection)."
done

# ---------- 3. Virtual environment + dependencies ----------
say "Creating virtual environment and installing dependencies (this can take a minute)..."
[ -d .venv ] || "$PY" -m venv .venv
.venv/bin/python -m pip install --quiet --upgrade pip
.venv/bin/python -m pip install --quiet -r requirements.txt
.venv/bin/python -c "import customtkinter, pynput" \
  || fail "Dependencies installed but failed to import — see errors above."

# ---------- 4. Double-clickable launcher ----------
cat > "Auto Typer.command" <<'EOF'
#!/bin/bash
cd "$(dirname "$0")"
exec .venv/bin/python auto_typer_mac.py
EOF
chmod +x "Auto Typer.command"

# ---------- 5. Done ----------
cat <<MSG

$(printf '\033[1;32m')Installed successfully.$(printf '\033[0m')

  Folder:    $APP_DIR
  Launch:    double-click  "Auto Typer.command"  in that folder (Finder > your home folder > AutoTyper)

Before first use — macOS permissions (one time), see README.md:
  System Settings > Privacy & Security > Accessibility      -> add Terminal and switch it on
  System Settings > Privacy & Security > Input Monitoring   -> add Terminal and switch it on
  (macOS usually asks for these on first launch — click Allow, then quit and relaunch the app.)

Hotkeys: F8 = type/paste at cursor, F9 = pause/resume, Esc = stop.
On a MacBook keyboard press Fn+F8 / Fn+F9.

MSG
