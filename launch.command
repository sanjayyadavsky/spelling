#!/bin/zsh
set -e

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
STREAMLIT="$PROJECT_DIR/.venv-tts/bin/streamlit"

if [[ ! -x "$STREAMLIT" ]]; then
  echo "Piper environment not found at: $STREAMLIT"
  echo "Create .venv-tts and install requirements.txt before launching."
  exit 1
fi

cd "$PROJECT_DIR"
exec "$STREAMLIT" run "$PROJECT_DIR/app.py" --server.address localhost "$@"
