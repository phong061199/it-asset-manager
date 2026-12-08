# Quản lý tài sản IT - EMASI

App quản lý tài sản (laptop, iPad, Access Point, máy chiếu, TV) và lịch sử sửa chữa.
Seed sẵn 486 tài sản + 18 phiếu sửa chữa thật, lấy từ file `ENL_ASSET_26-27.xlsx`.

## Kiến trúc

```
asset-manager/
  backend/     # Express API + lưu dữ liệu vào file JSON (backend/data/db.json)
  src/         # React app (Vite) - frontend
```

Nhiều người dùng cùng lúc từ nhiều máy đều thấy chung 1 danh sách, vì dữ liệu
lưu tập trung ở server (backend), không phải trên trình duyệt từng người.

## Yêu cầu

- Node.js >= 18

## Chạy ở chế độ phát triển (dev)

Mở 2 terminal, chạy song song:

```bash
# Terminal 1 - backend (port 4000)
cd backend
npm install
npm run dev

# Terminal 2 - frontend (port 5173)
npm install
npm run dev
```

Mở `http://localhost:5173`. Frontend gọi API tại `http://localhost:4000/api` (mặc định).

## Deploy thật (production)

### 1. Backend

```bash
cd backend
npm install
npm run start
```

Backend chạy ở port 4000 (đổi bằng biến môi trường `PORT`). Nên chạy nền bền bỉ
bằng PM2 hoặc NSSM (trên Windows) để tự khởi động lại khi máy reboot / crash.

### 2. Frontend

Trước khi build, tạo file `.env` ở thư mục gốc frontend, trỏ đúng địa chỉ backend:

```
VITE_API_URL=http://<ip-may-chay-backend>:4000/api
```

Rồi build:

```bash
npm install
npm run build
```

Kết quả nằm trong `dist/` — copy lên bất kỳ static hosting nào (IIS, nginx,
`npx serve -s dist`, v.v).

### Ví dụ deploy nhanh trong LAN trường (không cần cài IIS)

```bash
# Máy chủ (VD: máy IT Room)
cd backend && npm run start &
cd .. && npm run build && npx serve -s dist -p 8080

# Các máy khác trong trường mở:
http://<ip-may-chu>:8080
```

Nhớ mở firewall Windows cho 2 port (4000 và 8080) nếu chạy trên Windows.

## Lưu dữ liệu

Dữ liệu lưu ở `backend/data/db.json` (file JSON, không phải SQLite — tránh
phải cài native build tools trên Windows). Lần chạy đầu tiên, backend tự tạo
file này từ dữ liệu seed trong `backend/data/seed_assets.json` /
`seed_repairs.json`. **Backup định kỳ file `db.json` này** — mất file là mất
toàn bộ dữ liệu đã sửa.

Nếu sau này cần scale lớn (nhiều nghìn bản ghi, nhiều người ghi đồng thời
liên tục), có thể thay bằng SQLite hoặc Postgres mà không cần đổi API phía
frontend (chỉ sửa `backend/server.js`).

## API endpoints

| Method | Path | Việc |
|---|---|---|
| GET | `/api/assets` | Lấy toàn bộ tài sản |
| POST | `/api/assets` | Tạo 1 tài sản |
| POST | `/api/assets/bulk` | Tạo nhiều tài sản (dùng cho nhập Excel) |
| PUT | `/api/assets/:id` | Sửa 1 tài sản |
| DELETE | `/api/assets/:id` | Xóa 1 tài sản |
| GET/POST/PUT/DELETE | `/api/repairs...` | Tương tự, cho phiếu sửa chữa |
| GET | `/api/health` | Kiểm tra server còn sống + đếm số bản ghi |

## Cấu trúc

```
backend/
  server.js          # Express server + datastore JSON
  data/
    seed_assets.json    # dữ liệu seed ban đầu (486 tài sản)
    seed_repairs.json   # dữ liệu seed ban đầu (18 phiếu sửa chữa)
    db.json              # (tự tạo khi chạy lần đầu) - dữ liệu thật đang dùng
src/
  AssetManager.jsx   # UI + logic chính
  api.js             # client gọi REST API
  main.jsx           # entry point
  index.css          # Tailwind
index.html
vite.config.js
tailwind.config.js
```
