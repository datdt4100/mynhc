"""Chạy MỘT LẦN: điền lại lý do xin nghỉ thật (từ Vietschool) vào ghi chú của các dòng điểm
danh đã được sync/apply_nghiphep.py tự động ghi TRƯỚC KHI có tính năng chép lý do — những dòng
đó hiện vẫn mang ghi chú chung "Nghỉ phép (đồng bộ từ Vietschool)" thay vì lý do thật.

Chỉ sửa đúng các dòng do sync tạo ra (actor = 'sync:vietschool') và hiện đang mang ghi chú
chung đó — không đụng tới bất kỳ dòng điểm danh nào khác (do giám thị/giáo viên tự ghi).

Chạy (ghi thật):
    python3 sync/backfill_reason.py

Xem trước, không ghi:
    python3 sync/backfill_reason.py --dry-run
"""
import argparse
import os
import sys
from collections import defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

load_env(os.path.join(os.path.dirname(__file__), "..", ".env"))

import app as appmod  # noqa: E402
from sqlalchemy import select, update, insert, and_  # noqa: E402
from sync.apply_nghiphep import SYNC_ACTOR, SYNC_NOTE, _fold  # noqa: E402
from sync.fetch_duyet_xinphep import fetch_duyet_xinphep  # noqa: E402


def _fetch_in_batches(d_from_iso, d_to_iso, batch_days=14):
    """Gọi fetch_duyet_xinphep() nhiều lần cho từng đoạn ngắn thay vì một lần cho cả
    khoảng dài — mỗi lần khởi động một trình duyệt MỚI rồi đóng hẳn, đảm bảo bộ nhớ được
    giải phóng hoàn toàn giữa các đoạn (khác với việc chia nhỏ NGAY TRONG một phiên trình
    duyệt, vẫn có thể bị rò rỉ bộ nhớ dần dần qua rất nhiều lượt tìm kiếm liên tiếp)."""
    d0 = datetime.strptime(d_from_iso, "%Y-%m-%d").date()
    d1 = datetime.strptime(d_to_iso, "%Y-%m-%d").date()
    rows = []
    cur = d0
    while cur <= d1:
        batch_end = min(cur + timedelta(days=batch_days - 1), d1)
        f = cur.strftime("%d/%m/%Y")
        t = batch_end.strftime("%d/%m/%Y")
        print(f"  Đang tải đoạn {f} - {t}...")
        last_err = None
        batch_rows = None
        for attempt in range(3):
            try:
                batch_rows = fetch_duyet_xinphep(f, t, headless=True)
                break
            except Exception as e:
                last_err = e
                print(f"  Lỗi lần {attempt + 1}: {e} — thử lại...")
                import time as _time
                _time.sleep(5)
        if batch_rows is None:
            raise RuntimeError(f"Không tải được đoạn {f} - {t} sau 3 lần thử: {last_err}")
        print(f"  -> {len(batch_rows)} đơn.")
        rows.extend(batch_rows)
        cur = batch_end + timedelta(days=1)
    return rows


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()

    A, S, C = appmod.attendance, appmod.students, appmod.classes

    with appmod.engine.connect() as conn:
        affected = conn.execute(
            select(A.c.id, A.c.class_id, A.c.student_id, A.c.session_date,
                   S.c.full_name, S.c.class_name, C.c.session_type)
            .select_from(A.join(S, S.c.id == A.c.student_id).join(C, C.c.id == A.c.class_id))
            .where(and_(A.c.updated_by == SYNC_ACTOR, A.c.note == SYNC_NOTE))
        ).fetchall()

    if not affected:
        print("Không có dòng nào cần cập nhật lại lý do.")
        return

    dates = sorted({r.session_date for r in affected})
    d_from, d_to = dates[0], dates[-1]
    print(f"Có {len(affected)} dòng điểm danh cần dò lại lý do, từ {d_from} đến {d_to}.")
    print("Đang tải dữ liệu đơn xin phép từ Vietschool (có thể mất 1-2 phút tuỳ khoảng ngày)...")

    rows = _fetch_in_batches(d_from, d_to)
    print(f"Đã tải tổng cộng {len(rows)} đơn có phép đã duyệt từ Vietschool ({d_from} - {d_to}).")

    reason_by_key = defaultdict(list)
    for r in rows:
        if not r.get("reason"):
            continue
        key = (_fold(r["class_name"]), _fold(r["full_name"]), r["date"].isoformat(), r["session_type"])
        reason_by_key[key].append(r["reason"])

    updated = skipped_no_reason = skipped_ambiguous = 0
    ts = appmod.now_vn()
    with appmod.engine.begin() as conn:
        for r in affected:
            key = (_fold(r.class_name), _fold(r.full_name), r.session_date, r.session_type)
            reasons = set(reason_by_key.get(key, []))
            if not reasons:
                skipped_no_reason += 1
                continue
            if len(reasons) > 1:
                skipped_ambiguous += 1
                continue
            reason = reasons.pop()
            updated += 1
            if not args.dry_run:
                conn.execute(update(A).where(A.c.id == r.id).values(note=reason))
                conn.execute(insert(appmod.attendance_log).values(
                    class_id=r.class_id, student_id=r.student_id, session_date=r.session_date,
                    old_status="E", new_status="E", old_note=SYNC_NOTE, new_note=reason,
                    actor=SYNC_ACTOR, ts=ts))

    verb = "Sẽ cập nhật" if args.dry_run else "Đã cập nhật"
    print(f"{verb} lại lý do cho {updated} dòng.")
    print(f"Bỏ qua (không tìm thấy lý do khớp — có thể đơn không ghi lý do): {skipped_no_reason}")
    print(f"Bỏ qua (khớp nhiều lý do khác nhau cho cùng buổi — không đoán đại): {skipped_ambiguous}")


if __name__ == "__main__":
    main()
