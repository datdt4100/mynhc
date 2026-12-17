"""Ghi các buổi nghỉ CÓ PHÉP (lấy từ màn "Duyệt xin phép" của Vietschool —
sync/fetch_duyet_xinphep.py) vào điểm danh của mynhc.

QUY TẮC (đọc kỹ trước khi đổi):
  - Chỉ xử lý đơn TrangThai == 'P' (đã duyệt, có phép) — coi mọi đơn đã duyệt là hợp lệ,
    không cần quan tâm thêm trạng thái xử lý nào khác (fetch_duyet_xinphep.py đã lọc sẵn).
    Đơn bị từ chối (TrangThai == 'T') không được tự động ghi.
  - Nguồn dữ liệu này cho biết CHÍNH XÁC buổi nghỉ (sáng/chiều) của từng đơn — khác với báo
    cáo "Danh sách nghỉ phép" cũ (không dùng nữa) chỉ gộp theo ngày. Nhờ vậy, việc áp dụng
    phép ở đây làm đúng THEO TỪNG BUỔI HỌC: chỉ nâng cấp buổi cùng (ngày, buổi sáng/chiều)
    với đơn xin phép, không đụng tới buổi còn lại trong cùng ngày.
  - CHỈ BỔ SUNG PHÉP, không bao giờ hạ cấp hay xoá trạng thái đã có:
      · Buổi chưa có dòng điểm danh nào → ghi mới "E" (vắng có phép).
      · Buổi đã bị đánh dấu "A" (vắng không phép) → nâng lên "E".
      · Buổi đã có trạng thái khác (P, L, hoặc đã là E) → giữ nguyên, không đụng tới.
    Mỗi lần cập nhật chỉ xét lại các buổi trong CỬA SỔ 30 NGÀY gần nhất (không rà toàn bộ
    lịch sử) — đủ thời gian cho phụ huynh nộp đơn trễ nhưng không bất ngờ "lật" lại điểm
    danh đã quá cũ/đã chốt.
  - Không tự tạo "buổi đã điểm danh" (attendance_sessions) — chỉ thêm/nâng cấp đúng dòng
    của (các) học sinh có phép, các học sinh khác trong lớp vẫn ở trạng thái "chưa điểm
    danh" (mặc định C khi giám thị mở buổi đó ra xem), đúng như hành vi hiện có của mynhc
    khi một dòng điểm danh chưa tồn tại.
  - Không ghi cho ngày trong tương lai (buổi học chưa diễn ra).
  - Khớp học sinh theo (lớp chủ nhiệm, họ tên) — màn "Duyệt xin phép" không có ngày sinh
    nên không dùng được như trước; khớp sai/trùng tên trong cùng lớp thì bỏ qua và liệt kê
    ra để admin tự kiểm tra, không đoán đại.
  - Chỉ cập nhật khi học sinh THẬT SỰ có lớp trên mynhc đúng ngày + đúng buổi đó. Ví dụ
    Vietschool ghi có phép buổi sáng nhưng học sinh không học lớp nào buổi sáng hôm đó trên
    mynhc → bỏ qua, không có gì để cập nhật.
  - Ghi chú điểm danh lấy NGUYÊN VĂN lý do xin nghỉ (cột LyDo bên Vietschool) — không thêm
    nhãn "đồng bộ từ Vietschool" vào ghi chú (chỉ dùng nhãn đó khi đơn không có lý do, hoặc
    trong updated_by/actor để tra vết ai/cái gì tạo ra dòng này).

Chạy thử (không ghi gì, chỉ xem trước):
    python3 sync/apply_nghiphep.py --from 01/11/2026 --to 17/12/2026 --dry-run

Ghi thật:
    python3 sync/apply_nghiphep.py --from 01/11/2026 --to 17/12/2026
"""
import argparse
import os
import sys
from collections import defaultdict
from datetime import timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

load_env(os.path.join(os.path.dirname(__file__), "..", ".env"))

import app as appmod  # noqa: E402  (import sau khi nạp .env để DATABASE_URL có sẵn nếu cần)
from sqlalchemy import select, insert, update, and_  # noqa: E402

SYNC_ACTOR = "sync:vietschool"
SYNC_NOTE = "Nghỉ phép (đồng bộ từ Vietschool)"
WINDOW_DAYS = 30   # chỉ xét lại các buổi trong N ngày gần nhất (đủ cho phép nộp trễ, không "lật" lịch sử cũ)


def _fold(s):
    return appmod._fold(s or "")


def match_students(conn, rows):
    """Khớp (class_name, họ tên gấp nếp) -> student_id. Trả về (matched, unmatched).

    Không có ngày sinh ở nguồn dữ liệu này (màn Duyệt xin phép), nên chỉ khớp theo lớp +
    tên — rủi ro trùng tên trong cùng lớp rất hiếm nhưng vẫn được phát hiện và liệt kê
    riêng, không đoán đại. Cũng giữ lại cách phát hiện 'không phải lớp chủ nhiệm' (mã lớp/
    nhóm môn tự chọn bên Vietschool tình cờ đúng định dạng lớp của mynhc) như trước."""
    S = appmod.students
    db_rows = conn.execute(select(S.c.id, S.c.full_name, S.c.class_name)).fetchall()
    by_key = defaultdict(list)
    by_name = defaultdict(list)   # full_name gấp nếp -> [(student_id, class_name)] — bỏ qua lớp
    for r in db_rows:
        by_key[(r.class_name, _fold(r.full_name))].append(r.id)
        by_name[_fold(r.full_name)].append((r.id, r.class_name))

    matched, unmatched = [], []
    for row in rows:
        key = (row["class_name"], _fold(row["full_name"]))
        ids = by_key.get(key, [])
        if len(ids) == 1:
            matched.append({**row, "student_id": ids[0]})
            continue
        if ids:
            reason = "trùng nhiều học sinh cùng tên trong cùng lớp — cần admin kiểm tra tay"
        else:
            same_person = by_name.get(_fold(row["full_name"]), [])
            real_classes = {cn for _sid, cn in same_person if cn != row["class_name"]}
            if real_classes:
                reason = (f"không phải lớp chủ nhiệm trong mynhc (lớp chủ nhiệm thật: "
                          f"{', '.join(sorted(real_classes))}) — có thể là mã lớp/nhóm môn tự chọn bên "
                          f"Vietschool; nghỉ phép thật của học sinh này thường đã được ghi qua lớp chủ nhiệm, "
                          f"không cần xử lý thêm")
            else:
                reason = "không tìm thấy học sinh này trong mynhc (kiểm tra lại tên/lớp giữa hai hệ thống)"
        unmatched.append({**row, "reason": reason})
    return matched, unmatched


def apply_leave(conn, matched, today, dry_run=False, window_days=WINDOW_DAYS):
    """Với mỗi đơn đã khớp (student_id, date, session_type), tìm đúng lớp (đang đăng ký)
    học vào NGÀY đó VÀ đúng BUỔI đó, trong cửa sổ `window_days` ngày gần nhất:
      - chưa có dòng điểm danh nào → ghi mới 'E'
      - đang là 'A' (không phép) → nâng lên 'E'
      - trạng thái khác (P/L/đã là E) → bỏ qua, không đụng tới
    Chỉ xét các buổi học sinh THẬT SỰ có lớp trên mynhc đúng ngày + đúng buổi đó (vd. Vietschool
    ghi có phép buổi sáng nhưng trên mynhc học sinh không học lớp nào buổi sáng hôm đó thì bỏ
    qua hẳn — không có gì để cập nhật).
    Trả về (changed, skipped_existing, skipped_future, skipped_old, skipped_no_class) —
    `changed` gồm cả hai loại ghi mới và nâng cấp, phân biệt qua changed[i]['kind']
    ('insert' | 'upgrade')."""
    C, E, A = appmod.classes, appmod.enrollments, appmod.attendance
    changed = []
    skipped_existing = skipped_future = skipped_old = skipped_no_class = 0
    ts = appmod.now_vn()
    window_start = today - timedelta(days=window_days)

    # Gom theo student_id để chỉ truy vấn lớp đang đăng ký một lần mỗi học sinh.
    by_student = defaultdict(list)
    for row in matched:
        by_student[row["student_id"]].append(row)

    for sid, srows in by_student.items():
        enrolled_classes = conn.execute(
            select(C.c.id, C.c.day_of_week, C.c.session_type, C.c.subject, C.c.chuyen_de)
            .select_from(E.join(C, C.c.id == E.c.class_id))
            .where(and_(E.c.student_id == sid, appmod._registered_clause()))
        ).fetchall()
        by_dow_ses = defaultdict(list)
        for c in enrolled_classes:
            by_dow_ses[(c.day_of_week, c.session_type)].append(c)

        for row in srows:
            d = row["date"]
            if d > today:
                skipped_future += 1
                continue
            if d < window_start:
                skipped_old += 1
                continue
            dow = d.weekday() + 2  # Thứ 2 (Mon) = 2 ... khớp quy ước day_of_week của mynhc
            classes_this_slot = by_dow_ses.get((dow, row["session_type"]), [])
            if not classes_this_slot:
                skipped_no_class += 1
                continue
            for c in classes_this_slot:
                ds = d.isoformat()
                existing = conn.execute(select(A.c.id, A.c.status).where(and_(
                    A.c.class_id == c.id, A.c.student_id == sid, A.c.session_date == ds))).fetchone()
                if existing and existing.status != "A":
                    skipped_existing += 1
                    continue
                kind = "upgrade" if existing else "insert"
                note_text = row["reason"] if row.get("reason") else SYNC_NOTE
                changed.append({
                    "class_id": c.id, "student_id": sid, "date": ds, "kind": kind,
                    "full_name": row["full_name"], "class_name": row["class_name"],
                    "subject": c.subject or "", "reason": row.get("reason") or "",
                })
                if not dry_run:
                    if existing:
                        conn.execute(update(A).where(A.c.id == existing.id).values(
                            status="E", note=note_text, updated_by=SYNC_ACTOR, updated_at=ts))
                    else:
                        conn.execute(insert(A).values(
                            class_id=c.id, student_id=sid, session_date=ds, status="E",
                            note=note_text, updated_by=SYNC_ACTOR, updated_at=ts))
                    conn.execute(insert(appmod.attendance_log).values(
                        class_id=c.id, student_id=sid, session_date=ds,
                        old_status=("A" if existing else None), new_status="E",
                        old_note=None, new_note=note_text, actor=SYNC_ACTOR, ts=ts))
    return changed, skipped_existing, skipped_future, skipped_old, skipped_no_class


def main():
    from sync.fetch_duyet_xinphep import fetch_duyet_xinphep

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--from", dest="from_date", required=True, help="dd/mm/yyyy")
    ap.add_argument("--to", dest="to_date", required=True, help="dd/mm/yyyy")
    ap.add_argument("--dry-run", action="store_true", help="Chỉ xem trước, không ghi vào database")
    args = ap.parse_args()

    rows = fetch_duyet_xinphep(args.from_date, args.to_date)
    print(f"Đọc được: {len(rows)} đơn có phép đã duyệt ({args.from_date} - {args.to_date})")

    today = appmod._today_vn()
    with appmod.engine.begin() as conn:
        matched, unmatched = match_students(conn, rows)
        print(f"Khớp được: {len(matched)} đơn — không khớp: {len(unmatched)}")
        if unmatched:
            print("  Không khớp (kiểm tra lại tên/lớp giữa hai hệ thống):")
            for u in unmatched[:30]:
                print(f"    - {u['full_name']} ({u['class_name']}) — {u['reason']}")
            if len(unmatched) > 30:
                print(f"    … còn {len(unmatched) - 30} đơn nữa")

        changed, skipped_existing, skipped_future, skipped_old, skipped_no_class = apply_leave(
            conn, matched, today, dry_run=args.dry_run)
        if args.dry_run:
            conn.rollback()

    n_insert = sum(1 for r in changed if r["kind"] == "insert")
    n_upgrade = sum(1 for r in changed if r["kind"] == "upgrade")
    verb = "Sẽ" if args.dry_run else "Đã"
    print(f"{verb} ghi mới: {n_insert} buổi vắng có phép (trước đó trống)")
    print(f"{verb} nâng cấp: {n_upgrade} buổi (từ 'không phép' lên 'có phép')")
    print(f"Bỏ qua (đã có trạng thái điểm danh khác): {skipped_existing}")
    print(f"Bỏ qua (ngày trong tương lai): {skipped_future}")
    print(f"Bỏ qua (ngoài cửa sổ {WINDOW_DAYS} ngày gần nhất): {skipped_old}")
    print(f"Bỏ qua (học sinh không học buổi đó trên mynhc): {skipped_no_class}")
    if changed:
        by_class = defaultdict(int)
        for r in changed:
            by_class[(r["class_name"], r["subject"])] += 1
        for (cname, subj), n in sorted(by_class.items()):
            print(f"    {cname} — {subj}: {n} dòng")


if __name__ == "__main__":
    main()
