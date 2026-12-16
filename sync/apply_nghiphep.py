"""Đọc file Excel "Danh sách nghỉ phép" tải từ Vietschool (sync/fetch_nghiphep.py)
và ghi các ngày nghỉ CÓ PHÉP vào điểm danh của mynhc.

QUY TẮC (đọc kỹ trước khi đổi):
  - Chỉ xử lý loại "P" (có phép) trong cột NghiPhep — coi MỌI mục "P" là hợp lệ,
    không quan tâm Vietschool đang ở trạng thái "đã duyệt" hay "đang xử lý" (Vietschool
    chỉ xuất ra "P" khi đơn đã được xác nhận là có phép). Loại "K" (không phép) của
    Vietschool KHÔNG được tự động ghi — một đơn phụ huynh không xin phép không
    có nghĩa là mynhc nên tự ghi "vắng không phép"; việc đó vẫn do giáo viên/
    giám thị quyết định khi điểm danh trực tiếp.
  - CHỈ NÂNG CẤP, không bao giờ tự tạo điểm danh mới và không bao giờ hạ cấp hay
    xoá trạng thái đã có:
      · Buổi CHƯA có dòng điểm danh nào → KHÔNG đụng tới. Việc điểm danh buổi đó vẫn
        do giám thị/giáo viên làm trực tiếp như bình thường; sync không tự tạo thay.
      · Buổi đã bị đánh dấu "A" (vắng không phép) → nâng lên "E" (vắng có phép) nếu
        Vietschool xác nhận có phép (trường hợp phụ huynh xin phép trễ vài ngày sau
        khi giám thị đã điểm danh "không phép"). Mỗi lần cập nhật chỉ xét lại các
        buổi trong CỬA SỔ 30 NGÀY gần nhất (không rà toàn bộ lịch sử) — đủ thời gian
        cho phụ huynh nộp đơn trễ nhưng không bất ngờ "lật" lại điểm danh đã cũ/đã chốt.
      · Buổi đã có trạng thái khác (P, L, hoặc đã là E) → giữ nguyên, không đụng tới.
    Việc nâng cấp là THEO TỪNG BUỔI HỌC (mỗi lớp-ngày là một buổi riêng, học sinh học
    nhiều lớp trong ngày thì xét từng lớp độc lập).
    LƯU Ý QUAN TRỌNG: báo cáo "Danh sách nghỉ phép" của Vietschool chỉ cho biết NGÀY
    có phép, không phân biệt buổi sáng/chiều hay tiết học cụ thể. Vì vậy script này
    CHỦ ĐỘNG CHỈ nâng cấp từ "A" (một người — giám thị — đã trực tiếp xác nhận vắng
    không phép ở ĐÚNG buổi đó) thay vì tự ý ghi phép vào buổi chưa ai điểm danh — nếu
    tự ghi vào buổi trống sẽ có rủi ro gắn nhầm phép cho một buổi (vd. buổi chiều) mà
    học sinh thật ra không nghỉ, chỉ vì Vietschool có phép cho một buổi khác (vd. sáng)
    cùng ngày đó.
  - Không ghi cho ngày trong tương lai (buổi học chưa diễn ra).
  - Khớp học sinh theo (lớp chủ nhiệm, họ tên, ngày sinh) — ba trường này
    cùng khớp mới nhận; khớp sai một học sinh thì bỏ qua và liệt kê ra để
    admin tự kiểm tra, không đoán đại.

Chạy thử (không ghi gì, chỉ xem trước):
    python3 sync/apply_nghiphep.py --file /tmp/nghiphep.xlsx --dry-run

Ghi thật:
    python3 sync/apply_nghiphep.py --file /tmp/nghiphep.xlsx
"""
import argparse
import os
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sync._env import load_env  # noqa: E402

load_env(os.path.join(os.path.dirname(__file__), "..", ".env"))

import app as appmod  # noqa: E402  (import sau khi nạp .env để DATABASE_URL có sẵn nếu cần)
from sqlalchemy import select, insert, update, and_  # noqa: E402

LEAVE_RE = re.compile(r"\((\d{2})/(\d{2})/(\d{4})\)([A-Za-z]*)")
CLASS_NAME_RE = re.compile(r"^\d{2}[A-Za-z]\d{2}$")  # ví dụ 10C01, 12A14 — khớp định dạng class_name của mynhc
SYNC_ACTOR = "sync:vietschool"
SYNC_NOTE = "Nghỉ phép (đồng bộ từ Vietschool)"


def _fold(s):
    return appmod._fold(s or "")


def _vn_class_name(tenlop):
    """Vietschool có một số TenLop dạng '10C05_HÓA' (lớp tổ hợp môn tự chọn) không khớp
    lớp chủ nhiệm của mynhc. Lấy phần trước dấu '_' nếu có, chỉ nhận khi đúng định dạng
    (2 chữ số + 1 chữ + 2 chữ số)."""
    base = (tenlop or "").split("_")[0].strip()
    return base if CLASS_NAME_RE.match(base) else None


def parse_xlsx(path):
    """Trả về list[{full_name, class_name, dob, entries:[(date, status)]}] — chỉ các dòng có
    class_name hợp lệ và có ít nhất một mục nghỉ phép."""
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    idx = {name: i for i, name in enumerate(header)}
    need = ("TenLop", "Ho", "Ten", "NgaySinh", "NghiPhep")
    missing = [n for n in need if n not in idx]
    if missing:
        raise ValueError(f"File thiếu cột: {', '.join(missing)} — có thể Vietschool đổi định dạng báo cáo")

    out = []
    for r in rows:
        nghi = r[idx["NghiPhep"]]
        if not nghi:
            continue
        entries = [(datetime(int(y), int(m), int(d)).date(), st.upper())
                   for d, m, y, st in LEAVE_RE.findall(nghi)]
        entries = [(d, st) for d, st in entries if st == "P"]  # chỉ xử lý "có phép"
        if not entries:
            continue
        cname = _vn_class_name(r[idx["TenLop"]])
        if not cname:
            continue
        ho, ten = (r[idx["Ho"]] or "").strip(), (r[idx["Ten"]] or "").strip()
        dob = (r[idx["NgaySinh"]] or "").strip()
        out.append({
            "full_name": f"{ho} {ten}".strip(),
            "class_name": cname,
            "dob": dob,
            "entries": entries,
        })
    return out


def match_students(conn, rows):
    """Khớp (class_name, họ tên gấp nếp, dob) -> student_id. Trả về (matched, unmatched).

    Vietschool xuất hiện cùng một học sinh nhiều lần dưới các "TenLop" khác nhau khi học
    sinh đó thuộc một nhóm môn tự chọn/tổ hợp ngoài lớp chủ nhiệm (ví dụ '12T11') — mã này
    tình cờ đúng định dạng lớp của mynhc nên vẫn được thử khớp, nhưng không phải lớp chủ
    nhiệm nên sẽ không khớp. Trường hợp đó KHÔNG phải học sinh bị thiếu trong mynhc (dữ liệu
    nghỉ phép thật của em đó thường đã vào đúng qua dòng lớp chủ nhiệm), nên ghi chú riêng
    để admin khỏi phải tra tay mỗi lần."""
    S = appmod.students
    db_rows = conn.execute(select(S.c.id, S.c.full_name, S.c.class_name, S.c.dob)).fetchall()
    by_key = defaultdict(list)
    by_name_dob = defaultdict(list)   # (full_name gấp nếp, dob) -> [(student_id, class_name)] — bỏ qua lớp
    for r in db_rows:
        by_key[(r.class_name, _fold(r.full_name), (r.dob or "").strip())].append(r.id)
        by_name_dob[(_fold(r.full_name), (r.dob or "").strip())].append((r.id, r.class_name))

    matched, unmatched = [], []
    for row in rows:
        key = (row["class_name"], _fold(row["full_name"]), row["dob"])
        ids = by_key.get(key, [])
        if len(ids) == 1:
            matched.append({**row, "student_id": ids[0]})
            continue
        if ids:
            reason = "trùng nhiều học sinh (cùng tên, cùng ngày sinh, cùng lớp trong mynhc) — cần admin kiểm tra tay"
        else:
            same_person = by_name_dob.get((_fold(row["full_name"]), row["dob"]), [])
            real_classes = {cn for _sid, cn in same_person if cn != row["class_name"]}
            if real_classes:
                reason = (f"không phải lớp chủ nhiệm trong mynhc (lớp chủ nhiệm thật: "
                          f"{', '.join(sorted(real_classes))}) — có thể là mã lớp/nhóm môn tự chọn bên "
                          f"Vietschool; nghỉ phép thật của học sinh này thường đã được ghi qua lớp chủ nhiệm, "
                          f"không cần xử lý thêm")
            else:
                reason = "không tìm thấy học sinh này trong mynhc (kiểm tra lại tên/ngày sinh/lớp giữa hai hệ thống)"
        unmatched.append({**row, "reason": reason})
    return matched, unmatched


WINDOW_DAYS = 30   # chỉ xét lại các buổi trong N ngày gần nhất (đủ cho phép nộp trễ, không "lật" lịch sử cũ)


def apply_leave(conn, matched, today, dry_run=False, window_days=WINDOW_DAYS):
    """Với mỗi học sinh đã khớp, tìm các lớp (đang đăng ký) học đúng thứ của ngày nghỉ, trong
    cửa sổ `window_days` ngày gần nhất, rồi với từng buổi (lớp × ngày):
      - đang là 'A' (không phép) → nâng lên 'E' (vắng có phép)
      - CHƯA có dòng điểm danh nào, hoặc đã có trạng thái khác (P/L/đã là E) → bỏ qua,
        không đụng tới (xem lý do ở docstring module — Vietschool không phân biệt buổi).
    Trả về (changed, skipped_existing, skipped_future, skipped_old) — mỗi phần tử của
    `changed` có kind='upgrade' (giữ khoá này để phần hiển thị/log không phải đổi)."""
    C, E, A = appmod.classes, appmod.enrollments, appmod.attendance
    changed = []
    skipped_existing = skipped_future = skipped_old = 0
    ts = appmod.now_vn()
    window_start = today - timedelta(days=window_days)

    for row in matched:
        sid = row["student_id"]
        enrolled_classes = conn.execute(
            select(C.c.id, C.c.day_of_week, C.c.subject, C.c.chuyen_de)
            .select_from(E.join(C, C.c.id == E.c.class_id))
            .where(and_(E.c.student_id == sid, appmod._registered_clause()))
        ).fetchall()
        if not enrolled_classes:
            continue
        by_dow = defaultdict(list)
        for c in enrolled_classes:
            by_dow[c.day_of_week].append(c)

        for d, _status in row["entries"]:
            if d > today:
                skipped_future += 1
                continue
            if d < window_start:
                skipped_old += 1
                continue
            dow = d.weekday() + 2  # Thứ 2 (Mon) = 2 ... khớp quy ước day_of_week của mynhc
            for c in by_dow.get(dow, []):
                ds = d.isoformat()
                existing = conn.execute(select(A.c.id, A.c.status).where(and_(
                    A.c.class_id == c.id, A.c.student_id == sid, A.c.session_date == ds))).fetchone()
                if not existing or existing.status != "A":
                    skipped_existing += 1
                    continue
                changed.append({
                    "class_id": c.id, "student_id": sid, "date": ds, "kind": "upgrade",
                    "full_name": row["full_name"], "class_name": row["class_name"],
                    "subject": c.subject or "",
                })
                if not dry_run:
                    conn.execute(update(A).where(A.c.id == existing.id).values(
                        status="E", note=SYNC_NOTE, updated_by=SYNC_ACTOR, updated_at=ts))
                    conn.execute(insert(appmod.attendance_log).values(
                        class_id=c.id, student_id=sid, session_date=ds,
                        old_status="A", new_status="E",
                        old_note=None, new_note=SYNC_NOTE, actor=SYNC_ACTOR, ts=ts))
    return changed, skipped_existing, skipped_future, skipped_old


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--file", required=True, help="File .xlsx tải từ sync/fetch_nghiphep.py")
    ap.add_argument("--dry-run", action="store_true", help="Chỉ xem trước, không ghi vào database")
    args = ap.parse_args()

    rows = parse_xlsx(args.file)
    print(f"Đọc file: {len(rows)} học sinh có ít nhất một ngày nghỉ có phép (lớp hợp lệ)")

    today = appmod._today_vn()
    with appmod.engine.begin() as conn:
        matched, unmatched = match_students(conn, rows)
        print(f"Khớp được: {len(matched)} học sinh — không khớp: {len(unmatched)}")
        if unmatched:
            print("  Không khớp (kiểm tra lại tên/ngày sinh/lớp giữa hai hệ thống):")
            for u in unmatched[:30]:
                print(f"    - {u['full_name']} ({u['class_name']}, sinh {u['dob']}) — {u['reason']}")
            if len(unmatched) > 30:
                print(f"    … còn {len(unmatched) - 30} học sinh nữa")

        changed, skipped_existing, skipped_future, skipped_old = apply_leave(conn, matched, today, dry_run=args.dry_run)
        if args.dry_run:
            conn.rollback()

    verb = "Sẽ" if args.dry_run else "Đã"
    print(f"{verb} nâng cấp: {len(changed)} buổi (từ 'không phép' lên 'có phép')")
    print(f"Bỏ qua (chưa điểm danh hoặc đã có trạng thái khác): {skipped_existing}")
    print(f"Bỏ qua (ngày trong tương lai): {skipped_future}")
    print(f"Bỏ qua (ngoài cửa sổ {WINDOW_DAYS} ngày gần nhất): {skipped_old}")
    if changed:
        by_class = defaultdict(int)
        for r in changed:
            by_class[(r["class_name"], r["subject"])] += 1
        for (cname, subj), n in sorted(by_class.items()):
            print(f"    {cname} — {subj}: {n} dòng")


if __name__ == "__main__":
    main()
