"""Chạy trọn gói: tải báo cáo "Danh sách nghỉ phép" từ Vietschool rồi ghi các ngày
nghỉ có phép vào điểm danh của mynhc. Đây là lệnh mà Cron Job trên Render chạy
mỗi ngày (xem render.yaml — service mynhc-sync-nghiphep).

File Excel chỉ nằm tạm trong lúc chạy (ổ đĩa của Cron Job trên Render không giữ
được gì giữa các lần chạy) — xử lý xong là xoá, không cần giữ lại.
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

load_env(os.path.join(os.path.dirname(__file__), "..", ".env"))

from sync.fetch_nghiphep import fetch_nghiphep_xlsx, FetchError  # noqa: E402
from sync.apply_nghiphep import parse_xlsx, match_students, apply_leave  # noqa: E402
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
    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", prefix="nghiphep_")
    os.close(fd)
    try:
        try:
            path, row_count = fetch_nghiphep_xlsx(out_path=tmp_path, headless=True, debug_dir="/tmp/sync-debug")
        except FetchError as e:
            print(f"LỖI khi tải file: {e}", file=sys.stderr)
            _record_run(ok=False, error=str(e))
            sys.exit(1)
        print(f"Đã tải {row_count} dòng từ Vietschool")

        try:
            rows = parse_xlsx(path)
            today = appmod._today_vn()
            with appmod.engine.begin() as conn:
                matched, unmatched = match_students(conn, rows)
                changed, skipped_existing, skipped_future, skipped_old = apply_leave(
                    conn, matched, today, dry_run=False)
        except Exception as e:
            print(f"LỖI khi xử lý/ghi dữ liệu: {e}", file=sys.stderr)
            _record_run(ok=False, error=str(e), rows_read=row_count)
            sys.exit(1)

        n_insert = sum(1 for r in changed if r["kind"] == "insert")
        n_upgrade = sum(1 for r in changed if r["kind"] == "upgrade")
        print(f"Khớp {len(matched)}/{len(matched) + len(unmatched)} học sinh có ngày nghỉ có phép")
        print(f"Ghi mới {n_insert} buổi, nâng cấp {n_upgrade} buổi (không phép → có phép) "
              f"(bỏ qua {skipped_existing} đã có trạng thái khác, {skipped_future} ngày tương lai, "
              f"{skipped_old} ngoài cửa sổ 30 ngày)")
        if unmatched:
            print(f"CẢNH BÁO: {len(unmatched)} học sinh không khớp được — xem log admin để kiểm tra:")
            for u in unmatched[:20]:
                print(f"    - {u['full_name']} ({u['class_name']}, sinh {u['dob']}) — {u['reason']}")

        _record_run(ok=True, rows_read=row_count, matched=len(matched), unmatched=len(unmatched),
                    inserted=n_insert, upgraded=n_upgrade, skipped_existing=skipped_existing)
    finally:
        try:
            os.remove(tmp_path)
        except OSError:
            pass


if __name__ == "__main__":
    main()
