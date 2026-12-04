# Tool báo giá CCTV - bản web

Đây là bản web của tool báo giá camera quan sát (CCTV).

- `index.html` - giao diện tool
- `catalog-default.js` - danh mục nạp sẵn (tự cập nhật)
- `DanhMuc_CCTV.xlsx` - danh mục gốc (tự cập nhật)
- `TheoDoiGia.txt` - danh sách mã cần cập nhật giá
- `CapNhatGia.py` - script lấy giá từ vuhoangtelecom.vn
- `.github/workflows/capnhat.yml` - tự chạy 08:00 mỗi ngày

## Bật GitHub Pages

Settings -> Pages -> Source: **Deploy from a branch**
Branch: **main** / folder: **/(root)** -> Save.

Link: `https://<tên-tài-khoản>.github.io/<tên-repo>/`

## Cập nhật giá

- Sửa `TheoDoiGia.txt`, mỗi dòng 1 mã.
- GitHub Actions tự chạy lúc 08:00 (giờ Việt Nam).
- Chạy tay: tab **Actions** -> **Cap nhat gia CCTV** -> **Run workflow**.

## Lưu ý

Trang công khai: ai có link đều mở được và xem được giá trong danh mục.
