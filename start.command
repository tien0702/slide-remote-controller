#!/bin/bash
# Nhấp đúp để chạy Trình Chiếu Từ Xa trên laptop (macOS).
cd "$(dirname "$0")"
exec python3 serve.py "$@"
