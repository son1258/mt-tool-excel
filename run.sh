#!/usr/bin/env bash
# Chạy toàn bộ app ở local bằng 1 lệnh:  ./run.sh
set -euo pipefail

cd "$(dirname "$0")"

VENV=".venv"
PORT="${PORT:-8502}"

# 1. Tìm Python 3
PYTHON="$(command -v python3 || command -v python || true)"
if [ -z "$PYTHON" ]; then
  echo "❌ Không tìm thấy Python 3. Cài từ https://www.python.org/downloads/ rồi chạy lại."
  exit 1
fi

# 2. Tạo môi trường ảo nếu chưa có
if [ ! -x "$VENV/bin/python" ]; then
  echo "▶ Tạo môi trường Python ($VENV)..."
  "$PYTHON" -m venv "$VENV"
fi

# 3. Cài thư viện (chỉ khi requirements.txt thay đổi)
REQ_HASH="$(shasum requirements.txt | cut -d' ' -f1)"
if [ "$(cat "$VENV/.req_hash" 2>/dev/null || true)" != "$REQ_HASH" ]; then
  echo "▶ Cài thư viện..."
  "$VENV/bin/python" -m pip install -q --upgrade pip
  "$VENV/bin/python" -m pip install -q -r requirements.txt
  echo "$REQ_HASH" > "$VENV/.req_hash"
fi

# 4. Chạy app
echo "▶ Mở app tại http://localhost:$PORT  (Ctrl+C để dừng)"
# Chỉ mở trên localhost nên không cần mật khẩu
export APP_LOCAL=1
exec "$VENV/bin/python" -m streamlit run app.py \
  --server.port "$PORT" \
  --server.address localhost \
  --client.toolbarMode minimal \
  --browser.gatherUsageStats false
