"""KHÔNG CÒN DÙNG CHO SYNC CHÍNH — xem sync/fetch_duyet_xinphep.py.

Lý do: báo cáo "Danh sách nghỉ phép" chỉ gộp phép theo NGÀY, không phân biệt được buổi
sáng/chiều, nên không an toàn để tự động áp dụng theo buổi. sync/fetch_duyet_xinphep.py
đọc từ màn "Duyệt xin phép" — cùng một nguồn phê duyệt, nhưng giữ nguyên buổi của từng đơn.
File này được giữ lại chỉ để tham khảo/đối chiếu thủ công khi cần.

Tải báo cáo "Danh sách nghỉ phép" từ Vietschool (nhapdiem.truonghocviet.vn)
về một file Excel cục bộ, bằng cách điều khiển trình duyệt ẩn (Playwright) y như
một người dùng thật: đăng nhập, vào Báo cáo & Thống kê > Khen thưởng - Vi phạm >
Danh sách nghỉ phép, bấm "Tải về máy".

Cần hai biến môi trường (đọc từ .env khi chạy local, hoặc đặt trong Render):
    VIETSCHOOL_USER
    VIETSCHOOL_PASS

Chạy thử:
    python3 sync/fetch_nghiphep.py --out /tmp/nghiphep.xlsx
"""
import argparse
import os
import re
import sys
import tempfile
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

LOGIN_URL = "https://nhapdiem.truonghocviet.vn/"
LOGIN_PATH_MARK = "/Account/Login"


class FetchError(RuntimeError):
    pass


def fetch_nghiphep_xlsx(out_path=None, headless=True, debug_dir=None, timeout_ms=45000):
    """Đăng nhập Vietschool bằng trình duyệt ẩn, tải file "Danh sách nghỉ phép"
    (toàn trường, toàn bộ dữ liệu hiện có) và lưu vào out_path.

    Trả về đường dẫn file đã lưu. Ném FetchError nếu có bước nào thất bại,
    kèm ảnh chụp màn hình vào debug_dir (nếu có) để dễ tra lỗi.
    """
    from playwright.sync_api import sync_playwright, TimeoutError as PwTimeout

    user = os.environ.get("VIETSCHOOL_USER")
    pw = os.environ.get("VIETSCHOOL_PASS")
    if not user or not pw:
        raise FetchError("Thiếu VIETSCHOOL_USER / VIETSCHOOL_PASS trong biến môi trường")

    if out_path is None:
        fd, out_path = tempfile.mkstemp(suffix=".xlsx", prefix="nghiphep_")
        os.close(fd)

    def shot(pg, name):
        if debug_dir:
            try:
                os.makedirs(debug_dir, exist_ok=True)
                pg.screenshot(path=os.path.join(debug_dir, name))
            except Exception:
                pass

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless, args=["--no-sandbox"])
        try:
            ctx = browser.new_context(accept_downloads=True)
            pg = ctx.new_page()
            pg.set_default_timeout(timeout_ms)

            try:
                pg.goto(LOGIN_URL, timeout=timeout_ms)
                pg.wait_for_url(re.compile(r".*" + re.escape(LOGIN_PATH_MARK) + r".*"), timeout=timeout_ms)
                pg.fill("#username", user)
                pg.fill("#password", pw)
                pg.click("#bt_login")
                pg.wait_for_timeout(3000)
                if LOGIN_PATH_MARK in pg.url:
                    shot(pg, "login_failed.png")
                    raise FetchError("Đăng nhập Vietschool thất bại — kiểm tra lại VIETSCHOOL_USER/PASS")
            except PwTimeout as e:
                shot(pg, "login_timeout.png")
                raise FetchError(f"Hết thời gian chờ khi đăng nhập: {e}")

            # đóng popup "Có gì mới" nếu Vietschool hiện ra (chỉ xuất hiện ở phiên mới).
            # Thử bấm nút đóng vài lần (đôi khi render trễ hoặc có nhiều lớp chồng), rồi
            # LUÔN ẩn cứng mọi overlay còn sót — không để một popup làm hỏng cả chuỗi thao tác.
            for _ in range(5):
                closed_any = False
                for sel in ("#vsWnBtnClose", "#vsWnBtnUnderstood"):
                    try:
                        pg.click(sel, timeout=1500)
                        closed_any = True
                    except Exception:
                        pass
                pg.evaluate(
                    "document.querySelectorAll('.modal,.modal-backdrop,[id^=vsWn]')"
                    ".forEach(e=>e.style.display='none')"
                )
                if pg.evaluate("!document.querySelector('[id^=vsWn]')"):
                    break
                if not closed_any:
                    pg.wait_for_timeout(500)
            pg.wait_for_timeout(300)

            def hide_overlays():
                pg.evaluate(
                    "document.querySelectorAll('.modal,.modal-backdrop,[id^=vsWn]')"
                    ".forEach(e=>e.style.display='none')"
                )

            try:
                hide_overlays()
                pg.click("text=Báo cáo & Thống kê", timeout=timeout_ms)
                pg.wait_for_timeout(400)
                hide_overlays()
                pg.click("text=Báo cáo, thống kê", timeout=timeout_ms)
            except PwTimeout as e:
                shot(pg, "menu_timeout.png")
                raise FetchError(f"Không mở được menu Báo cáo & Thống kê: {e}")

            frame = None
            for _ in range(20):
                frs = [f for f in pg.frames if "ReportMaster" in f.url]
                if frs:
                    frame = frs[0]
                    break
                pg.wait_for_timeout(500)
            if frame is None:
                shot(pg, "no_report_frame.png")
                raise FetchError("Không tìm thấy khung báo cáo (ReportMaster) sau khi mở menu")

            try:
                hide_overlays()
                frame.get_by_text("Khen thưởng - Vi phạm", exact=True).first.click(timeout=timeout_ms)
                pg.wait_for_timeout(500)
                hide_overlays()
                frame.get_by_text("Danh sách nghỉ phép", exact=True).first.click(timeout=timeout_ms)
                pg.wait_for_timeout(2000)
            except PwTimeout as e:
                shot(pg, "report_nav_timeout.png")
                raise FetchError(f"Không mở được mục 'Danh sách nghỉ phép': {e}")

            frame = [f for f in pg.frames if "ReportMaster" in f.url][0]
            try:
                frame.click("#btView", timeout=timeout_ms)
            except PwTimeout as e:
                shot(pg, "btview_timeout.png")
                raise FetchError(f"Không bấm được 'Xem dữ liệu': {e}")

            # Môi trường production (container ít CPU/RAM hơn máy local) có thể
            # render bảng Wijmo chậm hơn hẳn — chờ cố định 1 lần rồi đọc ngay dễ
            # bắt trúng lúc bảng chưa kịp dựng xong. Thay bằng vòng lặp kiểm tra
            # lặp lại trong một khoảng thời gian đủ dài (tối đa ~ timeout_ms*1.5).
            row_count = -1
            deadline = time.time() + max(timeout_ms, 30000) / 1000.0 * 1.5
            while time.time() < deadline:
                row_count = frame.evaluate(
                    """()=>{
                      const el=[...document.querySelectorAll('.wj-flexgrid')][0]; if(!el) return -1;
                      const g=wijmo.Control.getControl(el);
                      if(!g) return -1;
                      const items=g.collectionView?g.collectionView.sourceCollection:g.itemsSource;
                      return items ? items.length : -1;
                    }"""
                )
                if row_count > 0:
                    break
                pg.wait_for_timeout(1000)

            if row_count <= 0:
                shot(pg, "empty_grid.png")
                raise FetchError(f"Bảng dữ liệu rỗng hoặc chưa tải xong (row_count={row_count})")

            frame.evaluate("document.querySelectorAll('.daterangepicker').forEach(e=>e.style.display='none')")

            try:
                with pg.expect_download(timeout=timeout_ms) as dl_info:
                    frame.click("#btDownload", force=True)
                dl = dl_info.value
                dl.save_as(out_path)
            except PwTimeout as e:
                shot(pg, "download_timeout.png")
                raise FetchError(f"Không tải được file: {e}")

            return out_path, row_count
        finally:
            browser.close()


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out", default=None, help="Đường dẫn file .xlsx sẽ lưu (mặc định: file tạm)")
    ap.add_argument("--debug-dir", default=None, help="Thư mục lưu ảnh chụp màn hình khi lỗi")
    ap.add_argument("--headed", action="store_true", help="Chạy có giao diện (chỉ dùng khi debug cục bộ)")
    ap.add_argument("--env-file", default=os.path.join(os.path.dirname(__file__), "..", ".env"))
    args = ap.parse_args()

    load_env(args.env_file)

    t0 = time.time()
    try:
        path, n = fetch_nghiphep_xlsx(
            out_path=args.out, headless=not args.headed, debug_dir=args.debug_dir
        )
    except Exception as e:
        print(f"LỖI: {e}", file=sys.stderr)
        sys.exit(1)

    print(f"OK: đã lưu {path} ({n} dòng, {time.time() - t0:.1f}s)")


if __name__ == "__main__":
    main()
