#!/usr/bin/env bash
# One-time setup on macOS/Linux: a private virtual environment in .venv (never the system
# Python), the package in editable mode, and tool detection saved to the user config.
#   ./bootstrap.sh            # create .venv, install, run `setup` and `doctor`
#   ./bootstrap.sh --link     # also put `create-presentation` on PATH (~/.local/bin)
# Choose the interpreter with PYTHON=/path/to/python3.12 ./bootstrap.sh (3.11+ required).
set -euo pipefail
cd "$(dirname "$0")"
here=$(pwd)

py=${PYTHON:-}
if [ -z "$py" ]; then
  for c in python3.13 python3.12 python3.11 python3; do
    if command -v "$c" >/dev/null && "$c" -c 'import sys; sys.exit(sys.version_info < (3, 11))'; then
      py=$(command -v "$c"); break
    fi
  done
fi
[ -n "$py" ] || { echo "Python 3.11+ not found; install it or set PYTHON=/path/to/python3" >&2; exit 1; }
echo "base interpreter: $py"

[ -x .venv/bin/python ] || "$py" -m venv .venv
.venv/bin/python -m pip install --quiet --upgrade pip
.venv/bin/python -m pip install --quiet -e ".[math]"
.venv/bin/create-presentation setup
if [ "${1:-}" = "--link" ]; then
  mkdir -p "$HOME/.local/bin"
  ln -sf "$here/.venv/bin/create-presentation" "$HOME/.local/bin/create-presentation"
  echo "linked $HOME/.local/bin/create-presentation (make sure ~/.local/bin is on PATH)"
fi
.venv/bin/create-presentation doctor || true
echo
echo "Done. Build a deck with:  $here/.venv/bin/create-presentation build path/to/deck.py"
