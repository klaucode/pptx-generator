#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="$SCRIPT_DIR/venv"
CONVERT_SCRIPT="$SCRIPT_DIR/convert.py"

if [[ ! -f "$CONVERT_SCRIPT" ]]; then
  echo "[ERROR] convert.py was not found in: $SCRIPT_DIR"
  exit 1
fi

detect_os() {
  local uname_out
  uname_out="$(uname -s 2>/dev/null || true)"
  case "$uname_out" in
    Darwin*) echo "macos" ;;
    MINGW*|MSYS*|CYGWIN*) echo "windows" ;;
    Linux*)
      if [[ "${OS:-}" == "Windows_NT" ]]; then
        echo "windows"
      else
        echo "linux"
      fi
      ;;
    *) echo "unknown" ;;
  esac
}

OS_NAME="$(detect_os)"
echo "[INFO] Detected OS: $OS_NAME"

select_python() {
  local os_name="$1"
  if [[ "$os_name" == "windows" ]]; then
    if command -v py >/dev/null 2>&1; then
      echo "py -3"
      return
    fi
  fi

  if command -v python3 >/dev/null 2>&1; then
    echo "python3"
    return
  fi
  if command -v python >/dev/null 2>&1; then
    echo "python"
    return
  fi

  echo ""
}

PYTHON_CMD="$(select_python "$OS_NAME")"
if [[ -z "$PYTHON_CMD" ]]; then
  echo "[ERROR] Python 3 was not found. Please install Python 3.10+ and re-run."
  exit 1
fi
echo "[INFO] Python command: $PYTHON_CMD"

if [[ ! -d "$VENV_DIR" ]]; then
  echo "[INFO] Creating virtual environment in: $VENV_DIR"
  eval "$PYTHON_CMD -m venv \"$VENV_DIR\""
fi

if [[ "$OS_NAME" == "windows" ]]; then
  # shellcheck disable=SC1091
  source "$VENV_DIR/Scripts/activate"
else
  # shellcheck disable=SC1091
  source "$VENV_DIR/bin/activate"
fi

python -m pip install --upgrade pip >/dev/null

ensure_python_module() {
  local module_name="$1"
  local package_name="$2"
  if python -c "import ${module_name}" >/dev/null 2>&1; then
    echo "[OK] Python module '${module_name}' is installed."
  else
    echo "[INFO] Installing missing package: ${package_name}"
    python -m pip install "$package_name"
  fi
}

ensure_python_module "pptx" "python-pptx"
ensure_python_module "PIL" "Pillow"

if [[ "$OS_NAME" == "windows" ]]; then
  ensure_python_module "win32com.client" "pywin32"
fi

if [[ "$OS_NAME" == "macos" ]] && ! command -v osascript >/dev/null 2>&1; then
  echo "[ERROR] 'osascript' was not found. It is required for macOS PowerPoint automation."
  exit 1
fi

echo "[INFO] Starting converter..."
python "$CONVERT_SCRIPT" "$@"
