# Tool báo giá CCTV - bản web

**Link dùng:** https://sangtran2606.github.io/bao-gia-cctv/

Bản web của tool báo giá camera quan sát (CCTV), chạy được trên máy tính và điện thoại.

**Đơn vị báo giá:** CÔNG TY TNHH VIỄN THÔNG VNS  
**Địa chỉ:** B26/19T Đường Cây Cám, Ấp 2, Xã Tân Vĩnh Lộc, TP Hồ Chí Minh, Việt Nam

## Thành phần

- `index.html` - giao diện tool
- `catalog-default.js` - danh mục nạp sẵn (tự cập nhật giá)
- `DanhMuc_CCTV.xlsx` - danh mục gốc (tự cập nhật giá)
- `TheoDoiGia.txt` - danh sách mã cần cập nhật giá
- `CapNhatGia.py` - script lấy giá từ vuhoangtelecom.vn
- `BaoCao_CapNhat.txt` - báo cáo lần cập nhật gần nhất
- `.github/workflows/capnhat.yml` - tự chạy 08:00 mỗi ngày

## Cập nhật giá

- Sửa `TheoDoiGia.txt`, mỗi dòng 1 mã (trùng cột **Model** trong Excel).
- GitHub Actions tự chạy lúc **08:00 giờ Việt Nam**.
- Chạy tay: tab **Actions** → **Cap nhat gia CCTV** → **Run workflow**.
- **Nhóm "Ổ cứng" giữ giá nhập tay**, không tự cập nhật giá online.

## Thêm / sửa sản phẩm

Sửa `DanhMuc_CCTV.xlsx` trên máy (đóng file trước khi chạy script), sau đó upload đè file lên repo.
Hoặc upload trực tiếp file mới qua nút **Add file → Upload files**.

## Lưu ý

- Trang công khai: ai có link đều mở được và xem được giá trong danh mục.
- Không để giá vốn / thông tin khách hàng trong file danh mục.
