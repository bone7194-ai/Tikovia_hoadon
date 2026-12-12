#!/bin/bash
set -euo pipefail

DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" >/dev/null 2>&1 && pwd)"
cd "$DIR"

# Đọc APP_PORT từ .env (mặc định 6000)
APP_PORT=6000
if [ -f .env ]; then
  PORT_LINE=$(grep -E '^APP_PORT=' .env | tail -n 1 | cut -d '=' -f2 | tr -d '[:space:]' || true)
  if [ -n "$PORT_LINE" ]; then
    APP_PORT="$PORT_LINE"
  fi
fi

echo "=== 0. SAO LƯU DATABASE TRƯỚC KHI CẬP NHẬT ==="
if [ -f "$DIR/data/reconcile.db" ]; then
  sudo mkdir -p "$DIR/data/backups"
  TS=$(date +"%Y%m%d_%H%M%S")
  sudo cp -p "$DIR/data/reconcile.db" "$DIR/data/backups/reconcile_${TS}_pre_deploy.db"
  echo "Đã sao lưu: data/backups/reconcile_${TS}_pre_deploy.db"
fi

echo "=== 1. CẬP NHẬT SOURCE CODE TỪ GITHUB ==="
sudo git config --global --add safe.directory "$DIR" || true
sudo git fetch origin main
sudo git reset --hard origin/main

echo "=== 2. BUILD & KHỞI CHẠY DOCKER CONTAINER (tiko-hoadon) ==="
sudo docker compose up -d --build --remove-orphans

echo "=== 3. KIỂM TRA SỨC KHỎE DỊCH VỤ (CỔNG ${APP_PORT}) ==="
for i in $(seq 1 20); do
  if curl -fsS "http://127.0.0.1:${APP_PORT}/api/health" > /dev/null; then
    echo "✅ tiko-hoadon đang hoạt động tốt tại http://127.0.0.1:${APP_PORT}"
    break
  fi
  if [ "$i" -eq 20 ]; then
    echo "❌ CẢNH BÁO: Dịch vụ chưa phản hồi sau 40 giây. Kiểm tra log: sudo docker logs --tail 80 tiko-hoadon" >&2
    exit 1
  fi
  sleep 2
done

echo "=== 4. DỌN DẸP DOCKER IMAGE CŨ ==="
sudo docker image prune -f

echo "=== HOÀN TẤT DEPLOY THÀNH CÔNG ==="
