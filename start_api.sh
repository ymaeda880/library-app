#!/bin/bash
# api_app/start_api.sh
set -euo pipefail

cd "$(dirname "$0")"

# 仮想環境
if [ -d ".venv" ]; then
  source .venv/bin/activate
fi

# .env を読みたい場合に備えて（dotenvはserver.pyが読む）
# export $(grep -v '^#' .env | xargs 2>/dev/null) || true

# 起動
uvicorn server:app --reload --port 8787
