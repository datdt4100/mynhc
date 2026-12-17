"""Chạy trọn gói: tải danh sách đơn xin nghỉ ĐÃ DUYỆT từ Vietschool (màn "Duyệt xin phép" —
có buổi sáng/chiều chính xác) rồi ghi vào điểm danh của mynhc. Đây là lệnh mà Cron Job trên
Render chạy mỗi ngày (xem render.yaml — service mynhc-sync-nghiphep).
"""
import os
import sys
from datetime import timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

load_env(os.path.join(os.path.dirname(__file__), "..", ".env"))

from sync.fetch_duyet_xinphep import fetch_duyet_xinphep, FetchError  # noqa: E402
from sync.apply_nghiphep import match_students, apply_leave, WINDOW_DAYS  # noqa: E402
import app as appmod  # noqa: E402
from sqlalchemy import insert  # noqa: E402


def _record_run(ok, error=None, rows_read=None, matched=None, unmatched=None,
                 inserted=None, upgraded=None, skipped_existing=None):
    """Luôn ghi lại một dòng vào vietschool_sync_runs — kể cả khi lỗi — để trang quản trị
    luôn biết chính xác lần đồng bộ gần nhất là khi nào và có thành công hay không."""
    try:
        with appmod.engine.begin() as conn:
            conn.execute(insert(appmod.vietschool_sync_runs).values(
                ts=appmod.now_vn(), ok=1 if ok else 0, error=error,
                rows_read=rows_read, matched=matched, unmatched=unmatched,
                inserted=inserted, upgraded=upgraded, skipped_existing=skipped_existing))
    except Exception as e:
        print(f"CẢNH BÁO: không ghi được log lần chạy: {e}", file=sys.stderr)


def main():
    today = appmod._today_vn()
    # Quét đúng 30 ngày gần nhất (= WINDOW_DAYS, khớp với cửa sổ apply_leave() xét lại) — không
    # lấy dư ngày nào vì apply_leave() sẽ bỏ qua phần ngoài cửa sổ, chỉ tốn thêm dữ liệu/bộ nhớ
    # vô ích. fetch_duyet_xinphep() tự chia nhỏ khoảng này thành từng tuần khi tải.
    from_date = (today - timedelta(days=WINDOW_DAYS)).strftime("%d/%m/%Y")
    to_date = today.strftime("%d/%m/%Y")

    try:
        rows = fetch_duyet_xinphep(from_date, to_date, headless=True, debug_dir="/tmp/sync-debug")
    except FetchError as e:
        print(f"LỖI khi tải dữ liệu: {e}", file=sys.stderr)
        _record_run(ok=False, error=str(e))
        sys.exit(1)
    print(f"Đã tải {len(rows)} đơn có phép đã duyệt từ Vietschool ({from_date} - {to_date})")

    try:
        with appmod.engine.begin() as conn:
            matched, unmatched = match_students(conn, rows)
            changed, skipped_existing, skipped_future, skipped_old, skipped_no_class = apply_leave(
                conn, matched, today, dry_run=False)
    except Exception as e:
        print(f"LỖI khi xử lý/ghi dữ liệu: {e}", file=sys.stderr)
        _record_run(ok=False, error=str(e), rows_read=len(rows))
        sys.exit(1)

    n_insert = sum(1 for r in changed if r["kind"] == "insert")
    n_upgrade = sum(1 for r in changed if r["kind"] == "upgrade")
    print(f"Khớp {len(matched)}/{len(matched) + len(unmatched)} đơn có phép")
    print(f"Ghi mới {n_insert} buổi, nâng cấp {n_upgrade} buổi (không phép → có phép) "
          f"(bỏ qua {skipped_existing} đã có trạng thái khác, {skipped_future} ngày tương lai, "
          f"{skipped_old} ngoài cửa sổ {WINDOW_DAYS} ngày, {skipped_no_class} học sinh không học buổi đó trên mynhc)")
    if unmatched:
        print(f"CẢNH BÁO: {len(unmatched)} đơn không khớp được — xem log admin để kiểm tra:")
        for u in unmatched[:20]:
            print(f"    - {u['full_name']} ({u['class_name']}) — {u['reason']}")

    _record_run(ok=True, rows_read=len(rows), matched=len(matched), unmatched=len(unmatched),
                inserted=n_insert, upgraded=n_upgrade, skipped_existing=skipped_existing)


if __name__ == "__main__":
    main()
