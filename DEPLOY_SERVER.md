# Hướng Dẫn Triển Khai Lên Server Linux (Docker + Cloudflare Tunnel)

## B1. Kiểm tra cổng trống trên server
```bash
sudo docker ps --format "table {{.Names}}\t{{.Status}}\t{{.Ports}}"
sudo ss -tulpn | grep LISTEN
```
- Nếu cổng `6000` chưa ai dùng thì giữ nguyên mặc định. Nếu bận thì đổi `APP_PORT=...` trong file `.env`.

## B2. Kéo code về server
```bash
cd /mnt/ssd500/tiko
sudo git clone https://github.com/<ten-tai-khoan>/<ten-repo>.git hoadon-noibo
cd /mnt/ssd500/tiko/hoadon-noibo
```

Tạo file `.env` (tùy chọn — khuyên đặt mật khẩu `APP_PASS` nếu mở tên miền public):
```bash
sudo cp .env.example .env
sudo nano .env
```

*(Tùy chọn — nếu muốn bê nguyên dữ liệu đã đối chiếu từ máy Windows lên server)*:
Copy file `data/reconcile.db` từ máy Windows vào `/mnt/ssd500/tiko/hoadon-noibo/data/reconcile.db` trên server trước khi chạy B4.

## B3 & B4. Build và chạy ngầm bằng Docker Compose
```bash
cd /mnt/ssd500/tiko/hoadon-noibo
sudo docker compose up -d --build
sudo docker compose ps
sudo docker compose logs -f --tail 50
```
Test thử ngay trên server:
```bash
curl -I http://localhost:6000/api/health
```
*(Thấy `HTTP/1.0 200 OK` là thành công — phần mềm chỉ dùng **1 cổng duy nhất `6000`**, không cần cổng `6001`).*

## B5. Gắn tên miền trên Cloudflare Tunnel
- Vào Cloudflare Zero Trust (tài khoản `giaogk3`) → Tunnel đang chạy → **Public Hostname** → **Add a public hostname**:
  - Subdomain / Domain: ví dụ `hoadon.<ten-mien>`
  - Service Type: `HTTP`
  - URL: `localhost:6000`
- **Khuyên dùng**: Bật thêm **Cloudflare Access** (chỉ cho phép email nội bộ công ty đăng nhập) hoặc điền `APP_PASS` trong `.env`.

## B6. Lệnh cập nhật code sau này (chỉ cần 1 dòng — dữ liệu trong `./data` được giữ nguyên 100%)
```bash
cd /mnt/ssd500/tiko/hoadon-noibo && sudo git fetch origin main && sudo git reset --hard origin/main && sudo docker compose up -d --build
```
