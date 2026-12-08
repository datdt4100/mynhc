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


def main():
    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", prefix="nghiphep_")
    os.close(fd)
    try:
        try:
            path, row_count = fetch_nghiphep_xlsx(out_path=tmp_path, headless=True, debug_dir="/tmp/sync-debug")
        except FetchError as e:
            print(f"LỖI khi tải file: {e}", file=sys.stderr)
            sys.exit(1)
        print(f"Đã tải {row_count} dòng từ Vietschool")

        rows = parse_xlsx(path)
        today = appmod._today_vn()
        with appmod.engine.begin() as conn:
            matched, unmatched = match_students(conn, rows)
            inserted, skipped_existing, skipped_future = apply_leave(conn, matched, today, dry_run=False)

        print(f"Khớp {len(matched)}/{len(matched) + len(unmatched)} học sinh có ngày nghỉ có phép")
        print(f"Đã ghi {len(inserted)} dòng điểm danh mới (bỏ qua {skipped_existing} đã có sẵn, "
              f"{skipped_future} ngày tương lai)")
        if unmatched:
            print(f"CẢNH BÁO: {len(unmatched)} học sinh không khớp được — xem log admin để kiểm tra:")
            for u in unmatched[:20]:
                print(f"    - {u['full_name']} ({u['class_name']}, sinh {u['dob']}) — {u['reason']}")
    finally:
        try:
            os.remove(tmp_path)
        except OSError:
            pass


if __name__ == "__main__":
    main()
