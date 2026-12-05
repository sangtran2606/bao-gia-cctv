# -*- coding: utf-8 -*-
"""
CẬP NHẬT GIÁ TỪ VUHOANGTELECOM.VN VÀO DANH MỤC CCTV

Cách dùng:
    python CapNhatGia.py            -> cập nhật thật
    python CapNhatGia.py --dry-run  -> chỉ xem sẽ thay đổi gì, không ghi file
    python CapNhatGia.py --no-mobile -> không tạo lại file mobile

Danh sách mã cần theo dõi nằm trong file: TheoDoiGia.txt
"""

import argparse
import json
import os
import re
import shutil
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path

# ---------------------------------------------------------------------------
# Đường dẫn
# ---------------------------------------------------------------------------
BASE = Path(__file__).resolve().parent
CATALOG_XLSX = BASE / "DanhMuc_CCTV.xlsx"
CATALOG_JS = BASE / "catalog-default.js"
DESKTOP_HTML = BASE / "BaoGia_CCTV.html"
MOBILE_HTML = BASE / "BaoGia_CCTV_Mobile.html"
WATCHLIST = BASE / "TheoDoiGia.txt"
REPORT = BASE / "BaoCao_CapNhat.txt"
CONFIG = BASE / "CauHinh_Gia.json"
BACKUP_DIR = BASE / "SaoLuu"

API_URL = "https://vuhoangtelecom.vn/wp-json/wc/store/products"
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0 Safari/537.36"
)

BASE_HEADERS = [
    "Mã hàng", "Nhóm", "Tên thiết bị", "Model",
    "Đơn giá (VNĐ)", "Bảo hành (tháng)", "Tình trạng", "Ghi chú",
]
EXTRA_HEADERS = ["Giá web (VNĐ)", "Tồn kho", "Link web", "Cập nhật lúc"]

# Các nhóm giữ giá nhập tay, không lấy giá online.
MANUAL_GROUPS = {"ổ cứng", "o cung", "hdd", "hard drive", "ổ cứng di động"}

MOBILE_CSS = """
  @media(max-width:700px){
    .main{padding:12px 12px 180px}
    .panel{padding:14px}
    header h1{font-size:17px;line-height:1.3}
    .catalog{grid-template-columns:1fr;gap:10px}
    .bottom{padding:10px 12px;gap:8px;align-items:stretch}
    .stats{display:grid;grid-template-columns:repeat(4,1fr);gap:6px;width:100%;font-size:10px}
    .stats .total{grid-column:1/-1;display:flex;justify-content:space-between;align-items:center;background:#fbf3f2;border-radius:6px;padding:4px 8px}
    .stats .total b{font-size:17px}
    .exportbar{width:100%}
    .exportbar .btn{flex:1;padding:9px 6px;font-size:12px}
    .modal{padding:0}
    .modal-card{margin:0;max-width:none;min-height:100vh;border-radius:0;padding:16px}
    .modal-bar{margin:0;border-radius:0}
    .a4{padding:22px 16px;min-height:0;font-size:12px}
    .a4 table{font-size:9.5px}
    .a4 th,.a4 td{padding:4px 3px}
    .a4 .sign{margin-top:26px}
    .a4 h1{font-size:17px}
  }
"""


# ---------------------------------------------------------------------------
# Tiện ích
# ---------------------------------------------------------------------------
def setup_console():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def money(n):
    try:
        return "{:,}".format(int(n)).replace(",", ".")
    except Exception:
        return str(n)


def now_text():
    return datetime.now().strftime("%d/%m/%Y %H:%M")


def price_factor():
    """Hệ số giá bán, chỉ đọc từ biến môi trường hoặc file cấu hình cục bộ."""
    raw = os.environ.get("HE_SO_GIA", "").strip()
    if not raw and CONFIG.exists():
        try:
            cfg = json.loads(CONFIG.read_text(encoding="utf-8-sig"))
            raw = str(cfg.get("he_so", "")).strip()
        except Exception as exc:  # noqa: BLE001
            raise SystemExit("LỖI: không đọc được " + CONFIG.name + ": " + str(exc))
    if not raw:
        raise SystemExit(
            "LỖI: thiếu hệ số giá. Tạo file " + CONFIG.name
            + ' hoặc đặt biến môi trường HE_SO_GIA.'
        )
    try:
        value = float(raw.replace(",", "."))
    except ValueError:
        raise SystemExit("LỖI: hệ số giá không hợp lệ.")
    if value <= 0:
        raise SystemExit("LỖI: hệ số giá phải lớn hơn 0.")
    return value


def round_sell(value):
    """Làm tròn giá bán đến 1.000 đồng (không để lẻ hàng trăm)."""
    try:
        return int((float(value) + 500) // 1000 * 1000)
    except (TypeError, ValueError):
        return 0


def log(msg=""):
    print(msg)


# ---------------------------------------------------------------------------
# Đọc danh sách mã theo dõi
# ---------------------------------------------------------------------------
def read_watchlist():
    if not WATCHLIST.exists():
        return []
    out, seen = [], set()
    text = WATCHLIST.read_text(encoding="utf-8-sig")
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        # Cho phép ghi chú sau mã bằng dấu # hoặc ;
        for sep in ("#", ";"):
            if sep in s:
                s = s.split(sep, 1)[0].strip()
        if not s:
            continue
        key = s.lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(s)
    return out


# ---------------------------------------------------------------------------
# Gọi API
# ---------------------------------------------------------------------------
def api_get(sku, retries=3):
    query = urllib.parse.urlencode({"sku": sku, "per_page": 5})
    url = API_URL + "?" + query
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            req = urllib.request.Request(
                url,
                headers={
                    "User-Agent": USER_AGENT,
                    "Accept": "application/json",
                    "Accept-Language": "vi-VN,vi;q=0.9,en;q=0.8",
                },
            )
            with urllib.request.urlopen(req, timeout=25) as resp:
                raw = resp.read().decode("utf-8", errors="replace")
            return json.loads(raw)
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            if attempt < retries:
                time.sleep(1.2 * attempt)
    raise last_err


def pick_exact(items, sku):
    if not isinstance(items, list):
        return None
    wanted = sku.strip().lower()
    for item in items:
        if str(item.get("sku", "")).strip().lower() == wanted:
            return item
    return None


def price_of(product, key="price"):
    prices = product.get("prices") or {}
    raw = prices.get(key)
    if raw in (None, ""):
        return 0
    try:
        value = int(raw)
    except (TypeError, ValueError):
        try:
            value = int(float(raw))
        except (TypeError, ValueError):
            return 0
    minor = int(prices.get("currency_minor_unit") or 0)
    return value // (10 ** minor)


def fetch_price(sku):
    """Trả về dict mô tả kết quả tra cứu 1 mã."""
    data = api_get(sku)
    product = pick_exact(data, sku)
    if product is None:
        return {"sku": sku, "status": "not_found", "raw_count": len(data) if isinstance(data, list) else 0}

    price = price_of(product, "price")
    regular = price_of(product, "regular_price")
    sale = price_of(product, "sale_price")
    images = product.get("images") or []
    return {
        "sku": product.get("sku", sku),
        "status": "ok",
        "name": unicodedata.normalize("NFC", product.get("name", "")),
        "price": price,
        "regular": regular,
        "sale": sale,
        "in_stock": bool(product.get("is_in_stock")),
        "permalink": product.get("permalink", ""),
        "image": images[0].get("src", "") if images else "",
    }


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
def ensure_not_open():
    locks = list(BASE.glob("~$*.xlsx"))
    if locks:
        log("!")
        log("! File Excel đang được mở (hoặc còn file khóa):")
        for lock in locks:
            log("!   " + lock.name)
        log("! Hãy ĐÓNG Excel rồi chạy lại. Không có gì bị thay đổi.")
        log("!")
        sys.exit(1)


def load_catalog():
    from openpyxl import load_workbook

    wb = load_workbook(CATALOG_XLSX)
    ws = wb.active
    header = [str(c.value or "").strip() for c in ws[1]]
    cols = {}
    for name, fallback in zip(BASE_HEADERS, range(8)):
        found = None
        for idx, h in enumerate(header, start=1):
            if h.lower() == name.lower():
                found = idx
                break
        cols[name] = found or (fallback + 1)
    return wb, ws, cols


def catalog_model_map(ws, cols):
    mapping = {}
    model_col = cols["Model"]
    for row in range(2, ws.max_row + 1):
        model = str(ws.cell(row, model_col).value or "").strip().lower()
        if model and model not in mapping:
            mapping[model] = row
    return mapping


def ensure_extra_columns(ws):
    """Thêm 4 cột phụ vào cuối bảng nếu chưa có. Trả về dict tên -> số cột."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="FFB7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    result = {}
    next_col = ws.max_column + 1
    for name in EXTRA_HEADERS:
        existing = None
        for idx in range(1, ws.max_column + 1):
            if str(ws.cell(1, idx).value or "").strip().lower() == name.lower():
                existing = idx
                break
        if existing is None:
            cell = ws.cell(1, next_col)
            cell.value = name
            cell.fill = PatternFill("solid", fgColor="FF1F4E79")
            cell.font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
            existing = next_col
            next_col += 1
        result[name] = existing
    return result


def remove_extra_columns(ws):
    """Xoá các cột nội bộ (giá gốc, link nguồn) trước khi công khai file."""
    names = {n.strip().lower() for n in EXTRA_HEADERS}
    idxs = [
        i
        for i in range(1, ws.max_column + 1)
        if str(ws.cell(1, i).value or "").strip().lower() in names
    ]
    for i in sorted(idxs, reverse=True):
        ws.delete_cols(i)
    return len(idxs)


def write_extra_cells(ws, row, extra_cols, info, stamp):
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="FFB7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    values = {
        "Giá web (VNĐ)": info["price"] if info["status"] == "ok" else "",
        "Tồn kho": ("Còn hàng" if info.get("in_stock") else "Hết / Liên hệ") if info["status"] == "ok" else "",
        "Link web": info.get("permalink", ""),
        "Cập nhật lúc": stamp,
    }
    for name, col in extra_cols.items():
        cell = ws.cell(row, col)
        cell.value = values.get(name, "")
        cell.font = Font(name="Times New Roman", size=10)
        cell.border = border
        cell.alignment = Alignment(vertical="center", wrap_text=(name == "Link web"))
    # Định dạng số cho cột giá web
    ws.cell(row, extra_cols["Giá web (VNĐ)"]).number_format = "#,##0"


def backup_catalog(keep=30):
    BACKUP_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = BACKUP_DIR / ("DanhMuc_CCTV_" + stamp + ".xlsx")
    shutil.copy2(CATALOG_XLSX, dest)
    # Chỉ giữ 30 bản sao gần nhất cho gọn
    backups = sorted(
        BACKUP_DIR.glob("DanhMuc_CCTV_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for old in backups[keep:]:
        try:
            old.unlink()
        except OSError:
            pass
    return dest


def catalog_rows_for_js(ws, cols):
    out = []
    for row in range(2, ws.max_row + 1):
        ten = str(ws.cell(row, cols["Tên thiết bị"]).value or "").strip()
        if not ten:
            continue
        low = ten.lower()
        if "tên thiết bị" in low:
            continue
        try:
            gia = int(float(ws.cell(row, cols["Đơn giá (VNĐ)"]).value or 0))
        except (TypeError, ValueError):
            gia = 0
        try:
            bh = int(float(ws.cell(row, cols["Bảo hành (tháng)"]).value or 0))
        except (TypeError, ValueError):
            bh = 0
        out.append([
            str(ws.cell(row, cols["Mã hàng"]).value or "").strip(),
            str(ws.cell(row, cols["Nhóm"]).value or "").strip(),
            ten,
            str(ws.cell(row, cols["Model"]).value or "").strip(),
            gia,
            bh,
            str(ws.cell(row, cols["Tình trạng"]).value or "Mới").strip(),
            str(ws.cell(row, cols["Ghi chú"]).value or "").strip(),
        ])
    return out


def write_catalog_js(rows):
    text = "window.DEFAULT_CATALOG = " + json.dumps(rows, ensure_ascii=False, indent=2) + ";\n"
    CATALOG_JS.write_text(text, encoding="utf-8")


def build_mobile():
    if not DESKTOP_HTML.exists():
        return 0
    html = DESKTOP_HTML.read_text(encoding="utf-8")
    if "@media(max-width:700px)" not in html:
        html = html.replace("</style>", MOBILE_CSS + "</style>", 1)

    def inline(match):
        rel = match.group(1)
        path = BASE / rel.replace("/", os.sep)
        code = path.read_text(encoding="utf-8")
        return "<script>\n" + code.replace("</script>", "<\\/script>") + "\n</script>"

    html2, count = re.subn(r'<script\s+src="([^"]+)"\s*></script>', inline, html)
    MOBILE_HTML.write_text(html2, encoding="utf-8")
    return count


# ---------------------------------------------------------------------------
# Báo cáo
# ---------------------------------------------------------------------------
def write_report(results, stamp, dry_run, changed, not_found, hidden, errors, extra):
    lines = []
    lines.append("CẬP NHẬT GIÁ CCTV - " + stamp)
    lines.append("Chế độ: " + ("CHẠY THỬ (không ghi file)" if dry_run else "CẬP NHẬT THẬT"))
    lines.append("")
    lines.append("TÓM TẮT")
    manual = sum(1 for r in results if r.get("status") == "manual")
    lines.append("  - Cập nhật giá : %d" % changed)
    lines.append("  - Giá ẩn/Liên hệ: %d" % hidden)
    lines.append("  - Giữ giá nhập tay (Ổ cứng): %d" % manual)
    lines.append("  - Chưa có trong danh mục: %d" % extra)
    lines.append("  - Không tìm thấy : %d" % not_found)
    lines.append("  - Lỗi mạng      : %d" % errors)
    lines.append("")
    lines.append("CHI TIẾT")
    lines.append("-" * 78)
    for r in results:
        lines.append("[%s] %s" % (r["sku"], r.get("name") or ""))
        if r["status"] == "ok":
            old = r.get("old_price")
            sell = r.get("sell", r["price"])
            if old is None:
                lines.append("    Giá bán : %s đ" % money(sell))
            else:
                diff = sell - old
                sign = "+" if diff > 0 else ""
                lines.append("    Giá cũ  : %s đ" % money(old))
                lines.append("    Giá bán : %s đ  (%s%s đ)" % (money(sell), sign, money(diff)))
            if sell <= 0:
                lines.append("    LƯU Ý: web đang để giá 0 / Liên hệ -> giữ nguyên giá cũ.")
            lines.append("    Tồn kho : %s" % ("Còn hàng" if r.get("in_stock") else "Hết hàng / Liên hệ"))
            if r.get("note"):
                lines.append("    Ghi chú : " + r["note"])
        elif r["status"] == "manual":
            lines.append("    GIỮ GIÁ NHẬP TAY: " + r.get("note", ""))
        elif r["status"] == "not_found":
            lines.append("    KHÔNG TÌM THẤY mã này trên web.")
        else:
            lines.append("    LỖI: " + str(r.get("error", "")))
        lines.append("")
    lines.append("-" * 78)
    lines.append("File danh mục: " + str(CATALOG_XLSX))
    lines.append("File báo cáo: " + str(REPORT))
    REPORT.write_text("\n".join(lines), encoding="utf-8-sig")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    setup_console()
    parser = argparse.ArgumentParser(description="Cập nhật giá CCTV từ vuhoangtelecom.vn")
    parser.add_argument("--dry-run", action="store_true", help="Chỉ xem, không ghi file")
    parser.add_argument("--no-mobile", action="store_true", help="Không tạo lại file mobile")
    parser.add_argument("--no-backup", action="store_true", help="Không sao lưu danh mục (dùng khi chạy trên web)")
    parser.add_argument("--public", action="store_true", help="Bản công khai: ẩn cột nội bộ, không ghi giá gốc")
    args = parser.parse_args()

    factor = price_factor()

    log("=" * 70)
    log("CẬP NHẬT GIÁ CCTV TỪ VUHOANGTELECOM.VN")
    log("=" * 70)
    log("Thư mục: " + str(BASE))

    if not CATALOG_XLSX.exists():
        log("LỖI: Không thấy file " + CATALOG_XLSX.name)
        log("Hãy để file này cùng thư mục với tool.")
        sys.exit(1)

    skus = read_watchlist()
    if not skus:
        log("LỖI: File TheoDoiGia.txt chưa có mã nào.")
        log("Mở file TheoDoiGia.txt, mỗi dòng ghi 1 mã sản phẩm (SKU) rồi chạy lại.")
        sys.exit(1)

    log("Số mã cần kiểm tra: %d" % len(skus))
    log("")

    if not args.dry_run:
        ensure_not_open()
        wb, ws, cols = load_catalog()
        model_map = catalog_model_map(ws, cols)
        if not args.no_backup:
            backup = backup_catalog()
            log("Đã sao lưu danh mục: " + backup.name)
    else:
        from openpyxl import load_workbook
        wb = load_workbook(CATALOG_XLSX)
        ws = wb.active
        header = [str(c.value or "").strip() for c in ws[1]]
        cols = {}
        for name, fallback in zip(BASE_HEADERS, range(8)):
            found = None
            for idx, h in enumerate(header, start=1):
                if h.lower() == name.lower():
                    found = idx
                    break
            cols[name] = found or (fallback + 1)
        model_map = catalog_model_map(ws, cols)

    extra_cols = {} if args.public else ensure_extra_columns(ws)
    stamp = now_text()

    results = []
    changed = not_found = hidden = errors = extra = 0

    for i, sku in enumerate(skus, start=1):
        row = model_map.get(sku.strip().lower())
        if row is not None:
            group = str(ws.cell(row, cols["Nhóm"]).value or "").strip().lower()
            if group in MANUAL_GROUPS:
                log("[%d/%d] Bỏ qua: %s (nhóm Ổ cứng - giữ giá nhập tay)" % (i, len(skus), sku))
                results.append({
                    "sku": sku,
                    "status": "manual",
                    "note": "Nhóm Ổ cứng: giữ nguyên giá nhập tay, không lấy giá online.",
                    "row": row,
                })
                continue

        log("[%d/%d] Đang tra: %s" % (i, len(skus), sku))
        try:
            info = fetch_price(sku)
        except Exception as exc:  # noqa: BLE001
            info = {"sku": sku, "status": "error", "error": str(exc)}
            errors += 1
            log("        LỖI: " + str(exc))
            results.append(info)
            time.sleep(0.3)
            continue

        info["row"] = row

        if info["status"] == "not_found":
            not_found += 1
            log("        -> Không tìm thấy trên web")
            results.append(info)
            time.sleep(0.3)
            continue

        sell = round_sell(info["price"] * factor)
        info["sell"] = sell
        log("        -> %s đ | %s" % (money(sell), "còn hàng" if info["in_stock"] else "hết/Liên hệ"))

        if row is None:
            info["note"] = "Mã này CHƯA CÓ trong DanhMuc_CCTV.xlsx (chỉ báo giá web)."
            extra += 1
            log("        -> Chưa có trong danh mục, chỉ ghi vào báo cáo")
        else:
            old = ws.cell(row, cols["Đơn giá (VNĐ)"]).value
            try:
                old = int(float(old or 0))
            except (TypeError, ValueError):
                old = 0
            info["old_price"] = old
            if sell > 0:
                if not args.dry_run:
                    ws.cell(row, cols["Đơn giá (VNĐ)"]).value = sell
                changed += 1
                log("        -> Cập nhật: %s đ -> %s đ" % (money(old), money(sell)))
            else:
                hidden += 1
                log("        -> Giá 0/Liên hệ, giữ nguyên %s đ" % money(old))
            if not args.dry_run and not args.public:
                write_extra_cells(ws, row, extra_cols, info, stamp)

        results.append(info)
        time.sleep(0.35)

    # Ghi báo cáo
    write_report(results, stamp, args.dry_run, changed, not_found, hidden, errors, extra)

    if not args.dry_run:
        if args.public:
            removed = remove_extra_columns(ws)
            log("Đã ẩn %d cột nội bộ khỏi file công khai." % removed)
        wb.save(CATALOG_XLSX)
        rows = catalog_rows_for_js(ws, cols)
        write_catalog_js(rows)
        log("")
        log("Đã cập nhật: " + CATALOG_XLSX.name)
        log("Đã cập nhật: " + CATALOG_JS.name + " (%d thiết bị)" % len(rows))
        if not args.no_mobile:
            try:
                n = build_mobile()
                log("Đã tạo lại: %s (%d script nhúng)" % (MOBILE_HTML.name, n))
            except Exception as exc:  # noqa: BLE001
                log("CẢNH BÁO: không tạo lại được file mobile: " + str(exc))

    log("")
    log("-" * 70)
    log("TÓM TẮT: cập nhật %d | giá ẩn %d | chưa có trong danh mục %d | không thấy %d | lỗi %d" % (changed, hidden, extra, not_found, errors))
    log("Báo cáo chi tiết: " + str(REPORT))
    if args.dry_run:
        log("Đây là chạy thử, chưa ghi file nào. Bỏ --dry-run để cập nhật thật.")
    log("-" * 70)


if __name__ == "__main__":
    main()
