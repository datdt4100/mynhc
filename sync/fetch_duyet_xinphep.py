"""Tải danh sách đơn xin nghỉ ĐÃ DUYỆT từ Vietschool (nhapdiem.truonghocviet.vn), qua màn
"Duyệt xin phép trực tuyến" (menu Tất cả > Duyệt xin phép). Đây là nguồn dữ liệu DUY NHẤT của
Vietschool cho biết chính xác buổi nghỉ (sáng/chiều) của từng đơn — khác với báo cáo "Danh
sách nghỉ phép" (sync/fetch_nghiphep.py, không dùng nữa) chỉ gộp theo ngày và làm mất thông
tin buổi.

Đã xác minh: dữ liệu ở đây và ở báo cáo "Danh sách nghỉ phép" khớp nhau cho cùng học sinh/ngày
(cùng một hệ thống phê duyệt, chỉ khác cách hiển thị) — nguồn này không thiếu dữ liệu, chỉ
đầy đủ hơn.

Cần hai biến môi trường (đọc từ .env khi chạy local, hoặc đặt trong Render):
    VIETSCHOOL_USER
    VIETSCHOOL_PASS

Chạy thử:
    python3 sync/fetch_duyet_xinphep.py --from 01/11/2026 --to 17/12/2026
"""
import argparse
import os
import re
import sys
import time
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

LOGIN_URL = "https://nhapdiem.truonghocviet.vn/"
LOGIN_PATH_MARK = "/Account/Login"
CLASS_NAME_RE = re.compile(r"\d{2}[A-Za-z]\d{2}")  # bắt đúng mã lớp kiểu "10C05" dù nằm giữa chuỗi


class FetchError(RuntimeError):
    pass


def _extract_class_name(ten_lop):
    """Vietschool đôi khi gắn thêm tên môn/tổ hợp quanh mã lớp, ví dụ 'GDKTPL 3_10C10' hay
    '10C05_HÓA' — tìm đúng mã lớp (2 số + 1 chữ + 2 số) ở bất kỳ đâu trong chuỗi."""
    m = CLASS_NAME_RE.search(ten_lop or "")
    return m.group(0) if m else None


def fetch_duyet_xinphep(from_date, to_date, headless=True, debug_dir=None, timeout_ms=45000):
    """Đăng nhập Vietschool, mở Duyệt xin phép > Tất cả > Đã duyệt, lọc theo [from_date, to_date]
    (dd/mm/yyyy strings) rồi đọc toàn bộ danh sách ngay trên lưới (không cần tải file).

    Trả về list[{"class_name", "full_name", "date": date, "session_type": "morning"|"afternoon",
    "reason": str}] — "reason" là lý do xin nghỉ phụ huynh/học sinh ghi trên Vietschool (cột
    LyDo), để chép nguyên văn vào ghi chú điểm danh bên mynhc.
    — chỉ gồm các dòng TrangThai == 'P' (đã duyệt có phép; 'T' = từ chối, bị loại).
    Ném FetchError nếu có bước nào thất bại, kèm ảnh chụp màn hình vào debug_dir (nếu có).
    """
    from playwright.sync_api import sync_playwright, TimeoutError as PwTimeout

    user = os.environ.get("VIETSCHOOL_USER")
    pw = os.environ.get("VIETSCHOOL_PASS")
    if not user or not pw:
        raise FetchError("Thiếu VIETSCHOOL_USER / VIETSCHOOL_PASS trong biến môi trường")

    def shot(pg, name):
        if debug_dir:
            try:
                os.makedirs(debug_dir, exist_ok=True)
                pg.screenshot(path=os.path.join(debug_dir, name))
            except Exception:
                pass

    with sync_playwright() as p:
        # Lưới "Duyệt xin phép" có thể trả về hàng nghìn dòng (mỗi đơn 1 dòng, nhiều hơn hẳn
        # báo cáo cũ gộp theo học sinh) — container Cron Job trên Render chỉ có 512MB, nên cần
        # bớt tối đa chi phí bộ nhớ của Chromium: giới hạn heap V8, tắt /dev/shm (hay làm
        # Chromium crash OOM trong container), và không tải ảnh (không cần hiển thị, chỉ cần
        # đọc dữ liệu qua JS).
        browser = p.chromium.launch(headless=headless, args=[
            "--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu",
            "--js-flags=--max-old-space-size=350",
        ])
        try:
            ctx = browser.new_context(viewport={"width": 1024, "height": 720})
            ctx.route(re.compile(r"\.(png|jpe?g|gif|svg|woff2?|ttf|eot)(\?|$)", re.I),
                       lambda route: route.abort())
            pg = ctx.new_page()
            pg.set_default_timeout(timeout_ms)

            try:
                pg.goto(LOGIN_URL, timeout=timeout_ms)
                pg.wait_for_url(re.compile(r".*" + re.escape(LOGIN_PATH_MARK) + r".*"), timeout=timeout_ms)
                pg.fill("#username", user)
                pg.fill("#password", pw)
                pg.click("#bt_login")
                # Container Render có thể chậm hơn máy local — chờ-và-kiểm tra lặp lại việc
                # rời khỏi trang đăng nhập thay vì chờ cố định 1 lần (cùng lý do với việc chờ
                # bảng Wijmo bên dưới).
                for _ in range(10):
                    pg.wait_for_timeout(1000)
                    if LOGIN_PATH_MARK not in pg.url:
                        break
                if LOGIN_PATH_MARK in pg.url:
                    shot(pg, "login_failed.png")
                    raise FetchError("Đăng nhập Vietschool thất bại — kiểm tra lại VIETSCHOOL_USER/PASS")
                try:
                    pg.wait_for_load_state("networkidle", timeout=timeout_ms)
                except PwTimeout:
                    pass
                pg.wait_for_timeout(1000)
            except PwTimeout as e:
                shot(pg, "login_timeout.png")
                raise FetchError(f"Hết thời gian chờ khi đăng nhập: {e}")

            def hide_overlays():
                # Nhiều loại popup khác nhau có thể hiện ra bất kỳ lúc nào (ngẫu nhiên, không
                # chỉ lúc mới đăng nhập) — gỡ hết mọi thứ giống modal/dialog, kèm các nút đóng
                # hay gặp, để không có popup nào làm hỏng cả chuỗi thao tác. KHÔNG dùng phím Esc
                # ở đây — nó cũng đóng luôn menu/dropdown đang mở (ví dụ menu 'Tất cả'), phá
                # ngay bước click kế tiếp trong cùng một thao tác mở menu nhiều cấp.
                pg.evaluate(
                    "document.querySelectorAll(\"[role=dialog],[aria-modal='true'],.modal,"
                    ".modal-backdrop,[id^=vsWn],[class*=release i]\").forEach(e=>{"
                    "e.style.display='none'; e.remove && e.remove();})"
                )
                for sel in ("#vsWnBtnClose", "#vsWnBtnUnderstood"):
                    try:
                        pg.click(sel, timeout=800)
                    except Exception:
                        pass
                try:
                    pg.get_by_text("Đã hiểu", exact=True).click(timeout=800, force=True)
                except Exception:
                    pass

            for _ in range(5):
                hide_overlays()
                if pg.evaluate("!document.querySelector('[id^=vsWn]')"):
                    break
                pg.wait_for_timeout(500)
            pg.wait_for_timeout(300)

            def click_retry(locator_fn, label, attempts=8):
                """Bấm `locator_fn()`, dọn popup rồi thử lại nếu thất bại — giao diện Vietschool
                có popup xuất hiện ngẫu nhiên và đôi khi render chậm (không chỉ lúc mới đăng
                nhập), nên cần thử lại nhiều lần với khoảng chờ giữa các lần."""
                last_err = None
                for i in range(attempts):
                    try:
                        hide_overlays()
                        loc = locator_fn()
                        if loc.count() > 0 and loc.first.is_visible():
                            loc.first.click(timeout=timeout_ms, force=True)
                            return
                    except Exception as e:
                        last_err = e
                    pg.wait_for_timeout(800)
                shot(pg, f"click_retry_failed_{label}.png")
                raise FetchError(f"Không bấm được '{label}' sau {attempts} lần thử: {last_err}")

            try:
                click_retry(lambda: pg.locator("nav.navbar").get_by_text("Tất cả", exact=True), "Tất cả (menu)")
                pg.wait_for_timeout(800)
                click_retry(lambda: pg.get_by_text("Duyệt xin phép", exact=True), "Duyệt xin phép")
                pg.wait_for_timeout(2000)
            except PwTimeout as e:
                shot(pg, "menu_timeout.png")
                raise FetchError(f"Không mở được menu Duyệt xin phép: {e}")

            frame = None
            for _ in range(20):
                frs = [f for f in pg.frames if "DuyetPhepNghiHoc" in f.url]
                if frs:
                    frame = frs[0]
                    break
                pg.wait_for_timeout(500)
            if frame is None:
                shot(pg, "no_duyet_frame.png")
                raise FetchError("Không tìm thấy khung Duyệt xin phép sau khi mở menu")

            # Menu "Tất cả" là một mega-menu liệt kê MỌI module của toàn hệ thống (hàng trăm
            # mục) — DOM của nó vẫn còn trong trang dù đã đóng, chiếm bộ nhớ không cần thiết
            # cho phần còn lại của tác vụ. Gỡ hẳn nó đi ngay sau khi đã dùng xong.
            pg.evaluate(
                "document.querySelectorAll('.mega-menu-vs, .dropdown-menu').forEach(e => e.remove())"
            )

            try:
                tree_clicked = False
                for _ in range(20):
                    hide_overlays()
                    tree_clicked = frame.evaluate(
                        "() => { const els=[...document.querySelectorAll('.wj-node-text')]"
                        ".filter(e=>e.textContent.trim()==='Tất cả'); if (els.length)"
                        " { els[0].click(); return true; } return false; }"
                    )
                    if tree_clicked:
                        break
                    pg.wait_for_timeout(500)
                if not tree_clicked:
                    shot(pg, "no_tree.png")
                    raise FetchError("Không tìm thấy cây chọn lớp (nút 'Tất cả') trên màn Duyệt xin phép")
                pg.wait_for_timeout(500)
                hide_overlays()
                frame.select_option("#cboLoai", "DaDuyet", timeout=timeout_ms)
            except PwTimeout as e:
                shot(pg, "filter_timeout.png")
                raise FetchError(f"Không lọc được trên màn Duyệt xin phép: {e}")

            # Lưới có thể trả về hàng nghìn dòng cho cả khoảng [from_date, to_date] — trên
            # container 512MB của Cron Job, giữ hết số đó trong bộ nhớ trình duyệt CÙNG LÚC
            # từng làm Chromium hết bộ nhớ. Chia nhỏ khoảng ngày thành từng đoạn NGẮN, tìm kiếm
            # và đọc xong đoạn nào thì dọn lưới đoạn đó trước khi sang đoạn kế — chỉ đăng nhập
            # một lần, không phải mở lại trình duyệt/đăng nhập lại cho mỗi đoạn.
            d0 = datetime.strptime(from_date, "%d/%m/%Y").date()
            d1 = datetime.strptime(to_date, "%d/%m/%Y").date()
            out = []
            chunk_days = 3
            cur = d0
            while cur <= d1:
                chunk_end = min(cur + timedelta(days=chunk_days - 1), d1)
                try:
                    hide_overlays()
                    frame.fill("#txtTuNgay", cur.strftime("%d/%m/%Y"), timeout=timeout_ms)
                    frame.fill("#txtDenNgay", chunk_end.strftime("%d/%m/%Y"), timeout=timeout_ms)
                    click_retry(lambda: frame.get_by_role("button", name="Tìm kiếm"), "Tìm kiếm")
                except PwTimeout as e:
                    shot(pg, f"filter_timeout_{cur.isoformat()}.png")
                    raise FetchError(f"Không tìm kiếm được đoạn {cur.isoformat()}–{chunk_end.isoformat()}: {e}")

                rows = None
                deadline = time.time() + max(timeout_ms, 30000) / 1000.0 * 2
                while time.time() < deadline:
                    rows = frame.evaluate(
                        """() => {
                          const el = [...document.querySelectorAll('.wj-flexgrid')][0]; if (!el) return null;
                          const g = wijmo.Control.getControl(el); if (!g) return null;
                          const items = g.collectionView ? g.collectionView.sourceCollection : g.itemsSource;
                          return items || null;
                        }"""
                    )
                    if rows is not None:
                        break
                    pg.wait_for_timeout(1000)
                if rows is None:
                    shot(pg, f"empty_grid_{cur.isoformat()}.png")
                    raise FetchError(f"Bảng đơn xin phép rỗng hoặc chưa tải xong (đoạn {cur.isoformat()})")

                for r in rows:
                    if r.get("TrangThai") != "P":
                        continue  # 'T' = từ chối, loại bỏ
                    cname = _extract_class_name(r.get("TenLop"))
                    if not cname:
                        continue
                    try:
                        d = datetime.strptime(r["NgayXinPhep"], "%d/%m/%Y").date()
                    except (KeyError, ValueError, TypeError):
                        continue
                    loai = (r.get("LoaiXinPhep") or "").lower()
                    if "sáng" in loai:
                        ses = "morning"
                    elif "chiều" in loai:
                        ses = "afternoon"
                    else:
                        continue  # dạng không nhận diện được buổi — bỏ qua, không đoán đại
                    out.append({
                        "class_name": cname,
                        "full_name": (r.get("HoTen") or "").strip(),
                        "date": d,
                        "session_type": ses,
                        "reason": (r.get("LyDo") or "").strip(),
                    })

                # Giải phóng dữ liệu lưới của đoạn vừa đọc trước khi sang đoạn kế.
                frame.evaluate(
                    "() => { const el=[...document.querySelectorAll('.wj-flexgrid')][0];"
                    " const g=el&&wijmo.Control.getControl(el); if (g) g.itemsSource=[]; }"
                )
                cur = chunk_end + timedelta(days=1)

            return out
        finally:
            browser.close()


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--from", dest="from_date", default=None, help="dd/mm/yyyy (mặc định: 35 ngày trước)")
    ap.add_argument("--to", dest="to_date", default=None, help="dd/mm/yyyy (mặc định: hôm nay)")
    ap.add_argument("--debug-dir", default=None, help="Thư mục lưu ảnh chụp màn hình khi lỗi")
    ap.add_argument("--headed", action="store_true", help="Chạy có giao diện (chỉ dùng khi debug cục bộ)")
    ap.add_argument("--env-file", default=os.path.join(os.path.dirname(__file__), "..", ".env"))
    args = ap.parse_args()

    load_env(args.env_file)

    today = datetime.now().date()
    from_date = args.from_date or (today - timedelta(days=35)).strftime("%d/%m/%Y")
    to_date = args.to_date or today.strftime("%d/%m/%Y")

    t0 = time.time()
    try:
        rows = fetch_duyet_xinphep(from_date, to_date, headless=not args.headed, debug_dir=args.debug_dir)
    except Exception as e:
        print(f"LỖI: {e}", file=sys.stderr)
        sys.exit(1)

    print(f"OK: {len(rows)} đơn có phép ({from_date} - {to_date}), {time.time() - t0:.1f}s")
    for r in rows[:10]:
        print(f"    {r['full_name']} ({r['class_name']}) — {r['date'].isoformat()} buổi {r['session_type']}")


if __name__ == "__main__":
    main()
