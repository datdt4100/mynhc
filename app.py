import os
import re
import json
import io
import time
import secrets
import string
import threading
import unicodedata
from functools import wraps
from datetime import datetime, timezone, timedelta

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, jsonify, send_file, flash, Response
)
from werkzeug.security import generate_password_hash, check_password_hash
from sqlalchemy import (
    create_engine, MetaData, Table, Column, Integer, Text,
    insert, select, update, delete, and_, or_, func, text, UniqueConstraint
)
from sqlalchemy.exc import IntegrityError
import openpyxl
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Tổ hợp môn học — cấu hình của trường
# ---------------------------------------------------------------------------

# Môn bắt buộc (tất cả học sinh đều phải học, không nằm trong tổ hợp)

# ---------------------------------------------------------------------------
# App setup
# ---------------------------------------------------------------------------

from flask_compress import Compress

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-change-me")
# The session cookie is never sent on cross-site POSTs (blocks CSRF on every JSON/form endpoint); HTTPS-only outside local SQLite dev.
app.config.update(SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_HTTPONLY=True,
                  SESSION_COOKIE_SECURE=not os.environ.get("DATABASE_URL", "sqlite").startswith("sqlite"))
Compress(app)  # gzip HTML/JSON/CSS/JS responses automatically

# ── Concurrency & real-time ──
_class_locks: dict = {}           # per-class lock: class_id → Lock
_class_locks_meta = threading.Lock()

def _get_class_lock(class_id: int) -> threading.Lock:
    """Return (creating if needed) a lock for a specific class_id."""
    with _class_locks_meta:
        if class_id not in _class_locks:
            _class_locks[class_id] = threading.Lock()
        return _class_locks[class_id]

_change_ts   = [0.0]              # bumped on any schedule/class change
_change_lock = threading.Lock()

# Cache for /api/class-counts: {cache_key: (expires_at, data)}
_counts_cache: dict = {}
_counts_cache_lock = threading.Lock()
_COUNTS_TTL = 8  # seconds

def _counts_cache_get(key: str):
    with _counts_cache_lock:
        entry = _counts_cache.get(key)
        if entry and time.time() < entry[0]:
            return entry[1]
    return None

def _counts_cache_set(key: str, data: dict):
    with _counts_cache_lock:
        _counts_cache[key] = (time.time() + _COUNTS_TTL, data)

def _counts_cache_invalidate():
    with _counts_cache_lock:
        _counts_cache.clear()

def _bump(event_type="class", grade=None):
    """Increment change timestamp and payload for SSE clients."""
    with _change_lock:
        _change_ts[0] = time.time()
        _change_ts.append({"type": event_type, "grade": grade, "ts": _change_ts[0]})
        if len(_change_ts) > 2:          # keep only latest payload
            _change_ts[1:] = [_change_ts[-1]]
    _counts_cache_invalidate()  # flush stale cache on any change

DATABASE_URL = os.environ.get("DATABASE_URL", "sqlite:///classreg.db")
# Normalize any postgres/postgresql variant to use psycopg2 (psycopg2-binary installed)
import re as _re
DATABASE_URL = _re.sub(r'^postgres(?:ql)?(?:\+\w+)?://', 'postgresql+psycopg2://', DATABASE_URL)

_engine_kwargs = {"future": True, "pool_pre_ping": True}
if not DATABASE_URL.startswith("sqlite"):
    _engine_kwargs.update({
        "pool_size": 5,        # 5 per worker × 2 workers = 10 steady-state connections
        "max_overflow": 5,     # burst: up to 10 per worker = 20 total, well under PG limit
        "pool_recycle": 300,
        "pool_timeout": 10,    # fail fast instead of long queue
        "connect_args": {"sslmode": "require"},
    })
engine = create_engine(DATABASE_URL, **_engine_kwargs)
metadata = MetaData()

_UNASSIGNED_CCCD = "__unassigned__"   # sentinel for school-assigned classes

DEFAULT_INITIAL_PASSWORD = "Nhc@2627"   # mật khẩu ban đầu cho tài khoản chưa kích hoạt (GV/HS)
_DEFAULT_PW_HASH = generate_password_hash(DEFAULT_INITIAL_PASSWORD)

# ---------------------------------------------------------------------------
# Table definitions
# ---------------------------------------------------------------------------

teachers = Table(
    "teachers", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("full_name", Text, nullable=False),
    Column("cccd", Text, unique=True, nullable=False),
    Column("gender", Text, nullable=False),           # Nam / Nữ
    Column("subject_group", Text, nullable=False),    # Tổ bộ môn
    Column("email", Text, nullable=True),
    Column("password_hash", Text, nullable=True),
    Column("is_first_login", Integer, default=1),
    Column("must_change_password", Integer, default=0),
    Column("activated_at", Text, nullable=True),
    Column("old_login_code", Text, nullable=True),    # mã đăng nhập cũ, giữ lại trước khi chuyển cccd sang CCCD thật
)

students = Table(
    "students", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("full_name", Text, nullable=False),
    Column("cccd", Text, unique=True, nullable=False),
    Column("class_name", Text, nullable=False),
    Column("grade", Integer, nullable=False),         # 10 / 11 / 12
    Column("gender", Text, nullable=True),            # Nam / Nữ
    Column("dob", Text, nullable=True),               # DD/MM/YYYY
    Column("email", Text, nullable=True),
    Column("password_hash", Text, nullable=True),
    Column("is_first_login", Integer, default=1),
    Column("must_change_password", Integer, default=0),
    Column("activated_at", Text, nullable=True),
    Column("last_seen_at", Text, nullable=True),
    Column("reg_locked", Integer, default=0),
)

classes = Table(
    "classes", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("teacher_id", Integer, nullable=False),
    Column("grade", Integer, nullable=False),
    Column("duration", Integer, nullable=False),      # 1-5 tiết
    Column("day_of_week", Integer, nullable=False),   # 2-7
    Column("session_type", Text, nullable=False),     # morning / afternoon
    Column("start_session", Integer, nullable=False), # 1-5
    Column("subject", Text, nullable=True),
    Column("chuyen_de", Text, nullable=True),              # Chuyên đề (optional)
    Column("location", Text, nullable=True),
    Column("max_capacity", Integer, nullable=True),
    Column("extra_data", Text, nullable=True),        # JSON blob
    Column("notes", Text, nullable=True),             # Admin note shown to students
    Column("is_published", Integer, default=0),
    Column("phase3_published", Integer, nullable=False, server_default="1"),  # visible to students in GĐ3
    Column("gvcn_propose", Integer, nullable=False, server_default="0"),      # GVCN may propose students into this class (GĐ3)
    Column("gvcn_propose_p2", Integer, nullable=False, server_default="0"),   # same, for GĐ2
    Column("is_active", Integer, default=0),
    Column("created_at", Text, default="CURRENT_TIMESTAMP"),
)

enrollments = Table(
    "enrollments", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("student_id", Integer, nullable=False),
    Column("class_id", Integer, nullable=False),
    Column("enrolled_at", Text, default="CURRENT_TIMESTAMP"),
    Column("phase3_added", Integer, nullable=False, server_default="0"),  # 1 = added in GĐ3 (cancellable); 0 = locked in GĐ3
    Column("confirm_status", Text, nullable=True),   # admin-added in GĐ3: 'pending' | 'accepted' (NULL = no confirmation needed)
    Column("confirm_at", Text, nullable=True),
    Column("proposed_by_teacher_id", Integer, nullable=True),   # set when a homeroom teacher (GVCN) proposed the class
    Column("attend_periods", Text, nullable=True),   # NULL = attends every period; "2" / "2,3" = split attendance (clash resolved)
)

rooms = Table(
    "rooms", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("name", Text, unique=True, nullable=False),
    Column("conflict_check", Integer, nullable=False, server_default="1"),
)

room_external_busy = Table(
    "room_external_busy", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("room_name", Text, nullable=False),
    Column("day_of_week", Integer, nullable=False),   # 2-7
    Column("session_type", Text, nullable=False),     # morning / afternoon
    Column("tiet", Integer, nullable=False),          # 1-5
)

room_grade_slots = Table(
    "room_grade_slots", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("room_name", Text, nullable=False),
    Column("day_of_week", Integer, nullable=False),
    Column("session_type", Text, nullable=False),
    Column("tiet", Integer, nullable=False),
    Column("available_grades", Text, nullable=False),  # "10", "11", "10,11"
)

subject_group_settings = Table(
    "subject_group_settings", metadata,
    Column("name", Text, primary_key=True),
    Column("can_register", Integer, nullable=False, server_default="1"),
    Column("schedule_type", Text, nullable=False, server_default="room"),
    Column("slot_mode", Text, nullable=False, server_default="free"),
    Column("fixed_slots", Integer, nullable=False, server_default="1"),
)

subject_group_slots = Table(
    "subject_group_slots", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("subject_group", Text, nullable=False),
    Column("day_of_week", Integer, nullable=False),
    Column("session_type", Text, nullable=False),
    Column("tiet", Integer, nullable=False),
    Column("free_grades", Text, nullable=False, server_default=""),
)

settings_table = Table(
    "settings", metadata,
    Column("key", Text, primary_key=True),
    Column("value", Text, nullable=True),
)

class_subject_slots = Table(
    "class_subject_slots", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("subject", Text, nullable=False),
    Column("grade", Integer, nullable=False),
    Column("class_name", Text, nullable=False),      # e.g. "10C01"
    Column("day_of_week", Integer, nullable=False),  # 2-7
    Column("session_type", Text, nullable=False),    # 'morning' or 'afternoon'
    Column("start_session", Integer, nullable=False),# 1-5
)

homeroom_classes = Table(
    "homeroom_classes", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("class_name", Text, unique=True, nullable=False),   # e.g. "10A1"
    Column("gvcn_name", Text, nullable=True),                  # Họ tên GVCN
    Column("subject_group", Text, nullable=True),              # Tổ bộ môn GVCN
    Column("show_student_tab", Integer, default=0),            # 1 = GVCN thấy tab Quản lý HS
    Column("phase2_enabled", Integer, nullable=False, server_default="1"),  # 1 = lớp được đăng ký GĐ2
    Column("phase3_enabled", Integer, nullable=False, server_default="1"),  # 1 = lớp được hiệu chỉnh môn học GĐ3
)

subject_schedule_settings = Table(
    "subject_schedule_settings", metadata,
    Column("subject", Text, primary_key=True),
    Column("schedule_enforced", Integer, nullable=False, server_default="0"),
)

operators = Table(
    "operators", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("full_name", Text, nullable=False),
    Column("login_code", Text, unique=True, nullable=False),  # Mã đăng nhập (như CCCD)
    Column("password_hash", Text, nullable=False),
    Column("perm_room_assign",      Integer, nullable=False, server_default="0"),
    Column("perm_room_swap",        Integer, nullable=False, server_default="0"),
    Column("perm_room_schedule",    Integer, nullable=False, server_default="0"),   # edit room busy / free only
    Column("perm_attendance_view",  Integer, nullable=False, server_default="0"),   # legacy, merged into perm_attendance_mark
    Column("perm_attendance_mark",  Integer, nullable=False, server_default="0"),   # take / edit attendance per class (within 7 days)
    Column("perm_student_view",     Integer, nullable=False, server_default="0"),
    Column("perm_student_export",   Integer, nullable=False, server_default="0"),
    Column("perm_delete_students",  Integer, nullable=False, server_default="0"),
    Column("perm_manage_teachers",  Integer, nullable=False, server_default="0"),
    Column("perm_manage_students",  Integer, nullable=False, server_default="0"),
)

# Compact activity logs — action codes: A=assign/enroll, U=reassign, D=delete/cancel, C=create
teacher_class_log = Table(
    "teacher_class_log", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("teacher_id", Integer, nullable=False),
    Column("class_id", Integer, nullable=True),   # NULL if class was later deleted
    Column("action", Text, nullable=False),        # A | U | D | C
    Column("slot", Text, nullable=True),           # compact backup "T3S1x2" (day,session,start,dur)
    Column("ts", Text, nullable=False),
)

student_enroll_log = Table(
    "student_enroll_log", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("student_id", Integer, nullable=False),
    Column("class_id", Integer, nullable=True),
    Column("action", Text, nullable=False),        # A | D | Y (accepted) | N (declined)
    Column("ts", Text, nullable=False),
    Column("note", Text, nullable=True),           # N rows: 'admin' or 'gvcn:<teacher_id>' = who proposed the declined class
)

# Attendance (điểm danh): one row per student per class session (= a calendar date on the class's weekday)
attendance_sessions = Table(
    "attendance_sessions", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("class_id", Integer, nullable=False),
    Column("session_date", Text, nullable=False),          # YYYY-MM-DD
    Column("marked_by", Text, nullable=True),              # 'teacher:<id>' | 'admin' | 'op:<id>'
    Column("marked_at", Text, nullable=True),
    Column("updated_at", Text, nullable=True),
    UniqueConstraint("class_id", "session_date", name="uq_att_session"),
)
attendance = Table(
    "attendance", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("class_id", Integer, nullable=False),
    Column("student_id", Integer, nullable=False),
    Column("session_date", Text, nullable=False),
    Column("status", Text, nullable=False),                # P present | L late | E excused absence | A unexcused absence
    Column("note", Text, nullable=True),
    Column("updated_by", Text, nullable=True),
    Column("updated_at", Text, nullable=True),
    UniqueConstraint("class_id", "student_id", "session_date", name="uq_att_row"),
)
attendance_log = Table(
    "attendance_log", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("class_id", Integer, nullable=False),
    Column("student_id", Integer, nullable=False),
    Column("session_date", Text, nullable=False),
    Column("old_status", Text, nullable=True),
    Column("new_status", Text, nullable=False),
    Column("old_note", Text, nullable=True),
    Column("new_note", Text, nullable=True),
    Column("actor", Text, nullable=False),
    Column("ts", Text, nullable=False),
)

vietschool_sync_runs = Table(
    "vietschool_sync_runs", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("ts", Text, nullable=False),
    Column("ok", Integer, nullable=False),              # 1 = chạy xong, 0 = lỗi
    Column("error", Text, nullable=True),
    Column("rows_read", Integer, nullable=True),        # số dòng đọc được từ Vietschool
    Column("matched", Integer, nullable=True),
    Column("unmatched", Integer, nullable=True),
    Column("inserted", Integer, nullable=True),         # buổi trống -> ghi phép mới
    Column("upgraded", Integer, nullable=True),         # buổi "không phép" -> nâng lên "có phép"
    Column("skipped_existing", Integer, nullable=True), # buổi đã có trạng thái khác, không đụng tới
)

password_reset_tokens = Table("password_reset_tokens", metadata,
    Column("id", Integer, primary_key=True),
    Column("token", Text, unique=True, nullable=False),
    Column("user_type", Text, nullable=False),  # "teacher" or "student"
    Column("user_id", Integer, nullable=False),
    Column("expires_at", Text, nullable=False),  # ISO string UTC
    Column("used", Integer, default=0),
)

admin_action_log = Table(
    "admin_action_log", metadata,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("actor", Text, nullable=False),      # "Admin" hoặc tên quản trị phòng
    Column("action", Text, nullable=False),     # create_class | delete_class | merge_class | split_class | reassign_teacher | assign_room | unassign_room | import_rooms | import_excel | clear_all
    Column("class_id", Integer, nullable=True), # ID lớp bị ảnh hưởng (null với bulk ops)
    Column("detail", Text, nullable=True),      # mô tả ngắn
    Column("ts", Text, nullable=False),
)

# ---------------------------------------------------------------------------
# DB init
# ---------------------------------------------------------------------------

from sqlalchemy import Index as _Index
_Index("ix_enrollments_student_id", enrollments.c.student_id)
_Index("ix_enrollments_class_id",   enrollments.c.class_id)
_Index("ix_students_class_name",    students.c.class_name)
_Index("ix_students_grade",         students.c.grade)
_Index("ix_classes_teacher_id",     classes.c.teacher_id)
_Index("ix_classes_is_published",   classes.c.is_published)
_Index("ix_classes_grade",          classes.c.grade)
_Index("ix_student_enroll_log_student_id", student_enroll_log.c.student_id)
_Index("ix_prt_token", password_reset_tokens.c.token)
_Index("ix_admin_action_log_ts", admin_action_log.c.ts)

def init_db():
    metadata.create_all(engine)
    with engine.connect() as conn:
        # Migrate: add columns if not exists (for existing DBs)
        for stmt in [
            "ALTER TABLE teachers ADD COLUMN must_change_password INTEGER DEFAULT 0",
            "ALTER TABLE students ADD COLUMN must_change_password INTEGER DEFAULT 0",
            "ALTER TABLE students ADD COLUMN email TEXT",
            "ALTER TABLE students ADD COLUMN gender TEXT",
            "ALTER TABLE students ADD COLUMN dob TEXT",
            "ALTER TABLE teachers ADD COLUMN activated_at TEXT",
            "ALTER TABLE students ADD COLUMN activated_at TEXT",
            "ALTER TABLE students ADD COLUMN last_seen_at TEXT",
        ]:
            try:
                conn.execute(text(stmt))
                conn.commit()
            except Exception:
                conn.rollback()

        # Migrate: add operator permission columns
        for col_def in [
            "ALTER TABLE operators ADD COLUMN perm_room_assign      INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_room_swap        INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_room_schedule    INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_attendance_view  INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_attendance_mark  INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_student_view     INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_student_export   INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_manage_teachers  INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_manage_students  INTEGER DEFAULT 0",
            "ALTER TABLE operators ADD COLUMN perm_delete_students  INTEGER DEFAULT 0",
        ]:
            try:
                conn.execute(text(col_def))
                conn.commit()
            except Exception:
                conn.rollback()

        # Migrate: "xem điểm danh" was merged into "điểm danh lớp học" (one permission)
        try:
            conn.execute(text("UPDATE operators SET perm_attendance_mark = 1 WHERE perm_attendance_view = 1 AND COALESCE(perm_attendance_mark, 0) = 0"))
            conn.commit()
        except Exception:
            conn.rollback()

        # Migrate: export/delete are sub-permissions of view. Operators that had export
        # without view could already open the list, so grant view to keep their access.
        try:
            conn.execute(text("UPDATE operators SET perm_student_view = 1 WHERE perm_student_export = 1 AND perm_student_view = 0"))
            conn.execute(text("UPDATE operators SET perm_student_export = 0, perm_delete_students = 0 WHERE perm_student_view = 0"))
            conn.commit()
        except Exception:
            conn.rollback()

        # Migrate: update old default admin password
        try:
            conn.execute(text(
                "UPDATE settings SET value = 'Admin@123' WHERE key = 'admin_password' AND value = 'admin123'"
            ))
            conn.commit()
        except Exception:
            conn.rollback()

        # Migrate: create rooms table if not exists (for existing DBs)
        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS rooms (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL)"
            ))
            conn.commit()
        except Exception:
            conn.rollback()

        # Migrate: create homeroom_classes table if not exists
        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS homeroom_classes "
                "(id INTEGER PRIMARY KEY AUTOINCREMENT, class_name TEXT UNIQUE NOT NULL, "
                "gvcn_name TEXT, subject_group TEXT, show_student_tab INTEGER DEFAULT 0)"
            ))
            conn.commit()
        except Exception:
            conn.rollback()
        # Migrate: add show_student_tab column if missing (existing DBs)
        try:
            conn.execute(text("ALTER TABLE homeroom_classes ADD COLUMN show_student_tab INTEGER DEFAULT 0"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE classes ADD COLUMN notes TEXT"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE homeroom_classes ADD COLUMN phase2_enabled INTEGER DEFAULT 1"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE rooms ADD COLUMN conflict_check INTEGER NOT NULL DEFAULT 1"))
            conn.execute(text("UPDATE rooms SET conflict_check = 1 WHERE conflict_check IS NULL"))
            conn.commit()
        except Exception:
            conn.rollback()
        # Room schedule is now just busy / free per room, session and tiết: drop the legacy per-grade restrictions and
        # make every room check conflicts (idempotent).
        try:
            conn.execute(text("DELETE FROM room_grade_slots"))
            conn.execute(text("UPDATE rooms SET conflict_check = 1"))
            conn.commit()
        except Exception:
            conn.rollback()

        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS subject_group_settings "
                "(name TEXT PRIMARY KEY, can_register INTEGER NOT NULL DEFAULT 1, "
                "schedule_type TEXT NOT NULL DEFAULT 'room', "
                "slot_mode TEXT NOT NULL DEFAULT 'free', fixed_slots INTEGER NOT NULL DEFAULT 1)"
            ))
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS subject_group_slots "
                "(id INTEGER PRIMARY KEY AUTOINCREMENT, subject_group TEXT NOT NULL, "
                "day_of_week INTEGER NOT NULL, session_type TEXT NOT NULL, tiet INTEGER NOT NULL, "
                "free_grades TEXT NOT NULL DEFAULT '', "
                "UNIQUE(subject_group, day_of_week, session_type, tiet))"
            ))
            conn.commit()
        except Exception:
            conn.rollback()

        # Migrate: create password_reset_tokens table if not exists
        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS password_reset_tokens "
                "(id INTEGER PRIMARY KEY, token TEXT UNIQUE NOT NULL, user_type TEXT NOT NULL, "
                "user_id INTEGER NOT NULL, expires_at TEXT NOT NULL, used INTEGER DEFAULT 0)"
            ))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE classes ADD COLUMN chuyen_de TEXT"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE classes ADD COLUMN is_active INTEGER NOT NULL DEFAULT 0"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE students ADD COLUMN reg_locked INTEGER NOT NULL DEFAULT 0"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE classes ADD COLUMN phase3_published INTEGER NOT NULL DEFAULT 1"))
            conn.execute(text("UPDATE classes SET phase3_published = COALESCE(is_published, 0)"))
            conn.commit()
        except Exception:
            conn.rollback()
        for _col in ("gvcn_propose", "gvcn_propose_p2"):
            try:
                conn.execute(text(f"ALTER TABLE classes ADD COLUMN {_col} INTEGER NOT NULL DEFAULT 0"))
                conn.commit()
            except Exception:
                conn.rollback()
        try:
            conn.execute(text("ALTER TABLE homeroom_classes ADD COLUMN phase3_enabled INTEGER NOT NULL DEFAULT 1"))
            conn.commit()
        except Exception:
            conn.rollback()
        try:
            conn.execute(text("ALTER TABLE enrollments ADD COLUMN phase3_added INTEGER NOT NULL DEFAULT 0"))
            conn.commit()
        except Exception:
            conn.rollback()
        for _tbl, _col in (("enrollments", "attend_periods TEXT"), ("enrollments", "confirm_status TEXT"), ("enrollments", "confirm_at TEXT"),
                           ("enrollments", "proposed_by_teacher_id INTEGER"), ("student_enroll_log", "note TEXT"),
                           ("teachers", "old_login_code TEXT")):
            try:
                conn.execute(text(f"ALTER TABLE {_tbl} ADD COLUMN {_col}"))
                conn.commit()
            except Exception:
                conn.rollback()
        # Set the default initial password for any not-yet-activated account that still has
        # no password_hash (existing rows from before the single-step login + default password
        # scheme). New inserts already set this directly; this is just a backfill for old rows.
        try:
            conn.execute(text(
                "UPDATE teachers SET password_hash = :h WHERE is_first_login = 1 AND (password_hash IS NULL OR password_hash = '') AND cccd != :sentinel"
            ), {"h": _DEFAULT_PW_HASH, "sentinel": _UNASSIGNED_CCCD})
            conn.execute(text(
                "UPDATE students SET password_hash = :h WHERE is_first_login = 1 AND (password_hash IS NULL OR password_hash = '')"
            ), {"h": _DEFAULT_PW_HASH})
            conn.commit()
        except Exception:
            conn.rollback()
        # One enrollment per (student, class): remove accidental duplicates (keep the earliest), then enforce it
        try:
            removed = conn.execute(text(
                "DELETE FROM enrollments WHERE id NOT IN "
                "(SELECT MIN(id) FROM enrollments GROUP BY student_id, class_id)"
            )).rowcount
            conn.execute(text(
                "CREATE UNIQUE INDEX IF NOT EXISTS ux_enrollments_student_class ON enrollments (student_id, class_id)"
            ))
            conn.commit()
            if removed:
                print(f"[migration] removed {removed} duplicate enrollment row(s)", flush=True)
        except Exception as _e:
            conn.rollback()
            print(f"[migration] enrollments unique index not applied: {_e}", flush=True)
        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS class_subject_slots "
                "(id INTEGER PRIMARY KEY AUTOINCREMENT, subject TEXT NOT NULL, "
                "grade INTEGER NOT NULL, class_name TEXT NOT NULL, "
                "day_of_week INTEGER NOT NULL, session_type TEXT NOT NULL, "
                "start_session INTEGER NOT NULL)"
            ))
            conn.commit()
        except Exception:
            conn.rollback()

        try:
            conn.execute(text(
                "CREATE TABLE IF NOT EXISTS subject_schedule_settings "
                "(subject TEXT PRIMARY KEY, schedule_enforced INTEGER NOT NULL DEFAULT 0)"
            ))
            conn.commit()
        except Exception:
            conn.rollback()

        # Seed placeholder "school-assigned" teacher
        try:
            conn.execute(
                insert(teachers).values(
                    full_name="Do trường phân công", cccd=_UNASSIGNED_CCCD,
                    gender="", subject_group="", password_hash="",
                )
            )
            conn.commit()
        except Exception:
            conn.rollback()
        # Always update the name in case DB has old value
        try:
            conn.execute(
                update(teachers).where(teachers.c.cccd == _UNASSIGNED_CCCD)
                .values(full_name="Do trường phân công")
            )
            conn.commit()
        except Exception:
            conn.rollback()

        # Seed default settings (only the missing ones, so existing keys don't raise unique-violation log noise)
        _existing_keys = {r[0] for r in conn.execute(select(settings_table.c.key)).fetchall()}
        for key, value in [("admin_password", "Admin@123"),
                           ("teacher_reg_open", "0"),
                           ("student_reg_open", "0"),
                           ("supplement_reg_open", "0"),
                           ("propose_only", "0"),
                           ("maintenance_mode", "0"),
                           ("schedule_constraint", "1"),
                           ("allow_multi_class", "1"),
                           ("require_5_subjects", "1"),
                           ("require_email_check", "0"),
                           ("teacher_view_enrollments", "0"),
                           ("teacher_room_select", "0")]:
            if key in _existing_keys:
                continue
            try:
                conn.execute(
                    insert(settings_table).values(key=key, value=value)
                )
                conn.commit()
            except Exception:      # another worker seeded it at the same moment
                conn.rollback()

        # GĐ3 has its own constraints; start from the current GĐ2 values, then evolve independently
        for _p3_key, _p2_key, _dflt in (("p3_allow_multi_class", "allow_multi_class", "1"),
                                        ("p3_teacher_view_enrollments", "teacher_view_enrollments", "0")):
            try:
                if not conn.execute(select(settings_table.c.value).where(settings_table.c.key == _p3_key)).fetchone():
                    _src = conn.execute(select(settings_table.c.value).where(settings_table.c.key == _p2_key)).fetchone()
                    conn.execute(insert(settings_table).values(key=_p3_key, value=_src[0] if _src else _dflt))
                    conn.commit()
            except Exception:
                conn.rollback()

        # Seed sample data on fresh databases
        try:
            _seed_sample_data(conn)
        except Exception:
            conn.rollback()


def _seed_sample_data(conn):
    count = conn.execute(text("SELECT COUNT(*) FROM teachers")).scalar()
    if count and count > 0:
        return

    HASH_A = ("scrypt:32768:8:1$zuZMrDLImUA1908J$0e2304952a47da5e9cd0e6dbd6bff34ad931c32268b701eea265f9217710fda94349e12b374b950c0ecdce9b0e218644005748243eb97127dda1414bbbd0cb17")
    HASH_B = ("scrypt:32768:8:1$giVkCeMZteCUbYcn$dc3df2b2d7583f65eaa348b7ede6f82511ff52f262fb759024ccfa5f98ec33898926a65db03039df42faf73d034463b97b30f00e13bdbf0898f62d6abc4e530c")
    HASH_C = ("scrypt:32768:8:1$PIxoXbtxyA8eFs4W$e29a01ff956f6ba958858c770e1297b00315561b413a670eec8fe5ac33b72b251065ca9e3b6a4c632ca1f6dd00a45b1b3173c358bdfd4235634f20088073d44d")

    teacher_rows = [
        # id, full_name, cccd, gender, subject_group, email, pw_hash, is_first_login, must_change_pw
        (1,  "Nguyễn Thị Kim Oanh",      "079301000001", "Nữ",  "Hóa học",    "ntko1486@gmail.com",              HASH_A, 0, 0),
        (2,  "Nguyễn Phi Công",           "079301000002", "Nam", "Tiếng Anh",  "mrphicongnguyen@gmail.com",       HASH_A, 0, 0),
        (3,  "Lê Thị Hà",                 "079301000003", "Nữ",  "Hóa học",    "hahoanhc03@gmail.com",            HASH_A, 0, 0),
        (4,  "Cao Thị Hà",                "079301000004", "Nữ",  "Tiếng Anh",  "caothiha779@gmail.com",           HASH_A, 0, 0),
        (5,  "Hoàng Thị Thu Hằng",        "079301000005", "Nữ",  "Tiếng Anh",  "hoanghangnhc@gmail.com",          HASH_A, 0, 0),
        (6,  "Lê Thanh Nhã",              "079301000006", "Nữ",  "Toán",       "thanhnha4872@gmail.com",          HASH_A, 0, 0),
        (7,  "Nguyễn Minh Hiếu",          "079301000007", "Nam", "Ngữ Văn",    "nguyenhieu2312@gmail.com",        HASH_A, 0, 0),
        (8,  "Nguyễn Thị Hoài Dung",      "079301000008", "Nữ",  "Tiếng Anh",  "nguyendungnhc@gmail.com",         HASH_A, 0, 0),
        (9,  "Lâm Thị Hồng Loan",         "079301000009", "Nữ",  "Tiếng Anh",  "lamthihongloan2903@gmail.com",    HASH_A, 0, 0),
        (10, "Tạ Thanh Thúy",             "079301000010", "Nữ",  "Tiếng Anh",  "thuythuya04@gmail.com",           HASH_A, 0, 0),
        (11, "Lê Đông Hải",               "079301000011", "Nam", "Vật lý",     "ledonghai22091984@gmail.com",     HASH_A, 0, 0),
        (12, "Nguyễn Thị Kim Tuyền",      "079301000012", "Nữ",  "Toán",       "ntktuyen2008@gmail.com",          HASH_A, 0, 0),
        (13, "Vũ Thị Lý",                 "079301000013", "Nữ",  "Toán",       "vuthily1978@gmail.com",           HASH_A, 0, 0),
        (14, "Chu Thị Phương",            "079301000014", "Nữ",  "Ngữ Văn",    "phuongchu17@gmail.com",           HASH_A, 0, 0),
        (15, "Trần Quang Minh",           "079301000015", "Nam", "Hóa học",    "quangminhnhc@gmail.com",          HASH_A, 0, 0),
        (16, "Nguyễn Thị Mỹ Hạnh",       "079301000016", "Nữ",  "Vật lý",     "bhanhtk20@gmail.com",             HASH_A, 0, 0),
        (17, "Nguyễn Thanh Tú",           "079301000017", "Nam", "Vật lý",     "nguyenthanhtu66666666@gmail.com", HASH_A, 0, 0),
        (18, "Lê Thị Trúc Lâm",          "079301000018", "Nữ",  "Vật lý",     "lethitruclam38086@gmail.com",     HASH_A, 0, 0),
        (19, "Quách Huỳnh Hạnh",          "079301000019", "Nữ",  "Toán",       "huynhhanhquach@gmail.com",        HASH_A, 0, 0),
        (20, "Hứa Thị Hạ Phương",         "079301000020", "Nữ",  "Toán",       "phuonghua1587@gmail.com",         HASH_A, 0, 0),
        (21, "Nguyễn Đoàn Thùy Ngân",    "079301000021", "Nữ",  "Ngữ Văn",    "ngannhc2710@gmail.com",           HASH_A, 0, 0),
    ]
    for r in teacher_rows:
        conn.execute(text(
            "INSERT INTO teachers (id,full_name,cccd,gender,subject_group,email,password_hash,is_first_login,must_change_password) "
            "VALUES (:id,:fn,:cccd,:g,:sg,:em,:ph,:ifl,:mcp)"
        ), {"id": r[0], "fn": r[1], "cccd": r[2], "g": r[3], "sg": r[4], "em": r[5], "ph": r[6], "ifl": r[7], "mcp": r[8]})

    student_rows = [
        (1,  "Tran Van Binh",          "079200000002", "10C01", 10, None,                           None,   1, 0),
        (2,  "Nguyễn Văn An",          "079302000001", "10C01", 10, "an.nguyenvan@nhc.edu.vn",      HASH_A, 0, 0),
        (3,  "Trần Thị Bích",          "079302000002", "10C01", 10, "bich.tranthi@nhc.edu.vn",      HASH_A, 0, 0),
        (4,  "Lê Hoàng Cường",         "079302000003", "10C02", 10, None,                           None,   1, 0),
        (5,  "Phạm Ngọc Diệu",         "079302000004", "10C02", 10, "dieu.phamngoc@nhc.edu.vn",     HASH_A, 0, 0),
        (6,  "Võ Minh Đức",            "079302000005", "10C03", 10, None,                           None,   1, 0),
        (7,  "Nguyễn Hữu Tài",         "079311000001", "11A01", 11, "tai.nguyenhuu@nhc.edu.vn",     HASH_C, 0, 0),
        (8,  "Trần Thị Minh Châu",     "079311000002", "11A01", 11, "chau.tranthiminh@nhc.edu.vn",  HASH_C, 0, 0),
        (9,  "Lê Văn Khoa",            "079311000003", "11A02", 11, None,                           None,   1, 0),
        (10, "Đặng Thị Thu Hà",        "079311000004", "11A02", 11, None,                           None,   1, 0),
        (11, "Phan Thị Ngọc Lan",      "079312000001", "12A01", 12, "lan.phanthingoc@nhc.edu.vn",   HASH_C, 0, 0),
        (12, "Bùi Văn Thắng",          "079312000002", "12A01", 12, "thang.buivan@nhc.edu.vn",      HASH_C, 0, 0),
        (13, "Vũ Thị Tuyết Nhi",       "079312000003", "12A02", 12, None,                           None,   1, 0),
        (14, "Hoàng Minh Long",         "079312000004", "12A02", 12, None,                           None,   1, 0),
    ]
    for r in student_rows:
        conn.execute(text(
            "INSERT INTO students (id,full_name,cccd,class_name,grade,email,password_hash,is_first_login,must_change_password) "
            "VALUES (:id,:fn,:cccd,:cn,:gr,:em,:ph,:ifl,:mcp)"
        ), {"id": r[0], "fn": r[1], "cccd": r[2], "cn": r[3], "gr": r[4], "em": r[5], "ph": r[6], "ifl": r[7], "mcp": r[8]})

    class_rows = [
        # id, teacher_id, grade, duration, day_of_week, session_type, start_session, subject, location, max_cap
        # ── Khối 10 (19 lớp — dữ liệu production) ────────────────────────────
        (1,  1,  10, 2, 2, "afternoon", 1, "Hóa học",   "Phòng 1 - Khu A- Tầng 1",   50),  # T2 C t1-2
        (2,  2,  10, 2, 2, "morning",   3, "Tiếng Anh", "Phòng 13 - Khu A- Tầng 3",  50),  # T2 S t3-4
        (3,  3,  10, 2, 3, "afternoon", 1, "Hóa học",   "Phòng 32 - Khu D - Tầng 1", 50),  # T3 C t1-2
        (4,  4,  10, 2, 3, "afternoon", 1, "Tiếng Anh", "Phòng 1 - Khu A- Tầng 1",   50),  # T3 C t1-2
        (5,  5,  10, 1, 3, "afternoon", 3, "Tiếng Anh", "Phòng 33 - Khu D - Tầng 1", 50),  # T3 C t3
        (6,  6,  10, 2, 3, "afternoon", 3, "Toán",      "Phòng 32 - Khu D - Tầng 1", 50),  # T3 C t3-4
        (7,  7,  10, 1, 3, "afternoon", 4, "Ngữ Văn",   "Phòng 36 - Khu D - Tầng 2", 50),  # T3 C t4
        (8,  5,  10, 1, 3, "afternoon", 4, "Tiếng Anh", "Phòng 33 - Khu D - Tầng 1", 50),  # T3 C t4
        (9,  8,  10, 2, 4, "afternoon", 1, "Tiếng Anh", "Phòng 16 - Khu B - Tầng 1", 50),  # T4 C t1-2
        (10, 9,  10, 2, 4, "afternoon", 1, "Tiếng Anh", "Phòng 17 - Khu B - Tầng 1", 50),  # T4 C t1-2
        (11, 10, 10, 2, 5, "afternoon", 1, "Tiếng Anh", "Phòng 34 - Khu D - Tầng 1", 50),  # T5 C t1-2
        (12, 11, 10, 2, 5, "afternoon", 1, "Vật lý",    "Phòng 36 - Khu D - Tầng 2", 50),  # T5 C t1-2
        (13, 12, 10, 2, 5, "afternoon", 1, "Toán",      "Phòng 33 - Khu D - Tầng 1", 50),  # T5 C t1-2
        (14, 13, 10, 2, 5, "afternoon", 1, "Toán",      "Phòng 38 - Khu D - Tầng 2", 50),  # T5 C t1-2
        (15, 14, 10, 1, 5, "afternoon", 1, "Ngữ Văn",   "Phòng 32 - Khu D - Tầng 1", 50),  # T5 C t1
        (16, 4,  10, 4, 5, "afternoon", 1, "Tiếng Anh", "Phòng 2 - Khu A- Tầng 1",   50),  # T5 C t1-4
        (17, 16, 10, 2, 5, "afternoon", 1, "Vật lý",    "Phòng 37 - Khu D - Tầng 2", 50),  # T5 C t1-2
        (18, 14, 10, 1, 5, "afternoon", 2, "Ngữ Văn",   "Phòng 32 - Khu D - Tầng 1", 50),  # T5 C t2
        (19, 15, 10, 2, 5, "afternoon", 3, "Hóa học",   "Phòng 3 - Khu A- Tầng 1",   50),  # T5 C t3-4

        # ── Khối 11 (12 lớp — dữ liệu production) ────────────────────────────
        (20, 17, 11, 2, 3, "afternoon", 1, "Vật lý",    "Phòng 17 - Khu B - Tầng 1", 50),  # T3 C t1-2
        (21, 18, 11, 1, 3, "afternoon", 1, "Vật lý",    "Phòng 18 - Khu B - Tầng 1", 50),  # T3 C t1
        (22, 7,  11, 2, 3, "afternoon", 1, "Ngữ Văn",   "Phòng 11 - Khu A- Tầng 3",  50),  # T3 C t1-2
        (23, 18, 11, 1, 3, "afternoon", 2, "Vật lý",    "Phòng 18 - Khu B - Tầng 1", 50),  # T3 C t2
        (24, 7,  11, 1, 3, "afternoon", 3, "Ngữ Văn",   "Phòng 20 - Khu B - Tầng 2", 50),  # T3 C t3
        (25, 19, 11, 2, 4, "afternoon", 1, "Toán",      "Phòng 1 - Khu A- Tầng 1",   50),  # T4 C t1-2
        (26, 20, 11, 1, 4, "afternoon", 1, "Toán",      "Phòng 21 - Khu B - Tầng 2", 50),  # T4 C t1
        (27, 20, 11, 1, 4, "afternoon", 2, "Toán",      "Phòng 21 - Khu B - Tầng 2", 50),  # T4 C t2
        (28, 21, 11, 1, 4, "afternoon", 2, "Ngữ Văn",   "Phòng 18 - Khu B - Tầng 1", 50),  # T4 C t2
        (29, 10, 11, 2, 4, "afternoon", 3, "Tiếng Anh", "Phòng 17 - Khu B - Tầng 1", 50),  # T4 C t3-4
        (30, 21, 11, 1, 4, "afternoon", 3, "Ngữ Văn",   "Phòng 18 - Khu B - Tầng 1", 50),  # T4 C t3
        (31, 21, 11, 1, 4, "afternoon", 4, "Ngữ Văn",   "Phòng 18 - Khu B - Tầng 1", 50),  # T4 C t4

        # ── Khối 12 (2 lớp — dữ liệu production) ─────────────────────────────
        (32, 7,  12, 2, 5, "afternoon", 3, "Ngữ Văn",   "Phòng 27 - Khu C - Tầng 1", 50),  # T5 C t3-4
        (33, 7,  12, 1, 6, "afternoon", 1, "Ngữ Văn",   "Phòng 4 - Khu A- Tầng 1",   50),  # T6 C t1
    ]
    for r in class_rows:
        conn.execute(text(
            "INSERT INTO classes (id,teacher_id,grade,duration,day_of_week,session_type,start_session,subject,location,max_capacity,is_published) "
            "VALUES (:id,:tid,:gr,:dur,:dow,:st,:ss,:subj,:loc,:cap,1)"
        ), {"id": r[0], "tid": r[1], "gr": r[2], "dur": r[3], "dow": r[4], "st": r[5], "ss": r[6], "subj": r[7], "loc": r[8], "cap": r[9]})

    enrollment_rows = []  # no pre-seeded enrollments — students choose from production classes
    for r in enrollment_rows:
        conn.execute(text(
            "INSERT INTO enrollments (id,student_id,class_id) VALUES (:id,:sid,:cid)"
        ), {"id": r[0], "sid": r[1], "cid": r[2]})

    # Seed rooms
    room_names = [
        "Phòng 1 - Khu A- Tầng 1",   "Phòng 2 - Khu A- Tầng 1",
        "Phòng 3 - Khu A- Tầng 1",   "Phòng 4 - Khu A- Tầng 1",
        "Phòng 5 - Khu A- Tầng 1",   "Phòng 6 - Khu A- Tầng 2",
        "Phòng 7 - Khu A- Tầng 2",   "Phòng 8 - Khu A- Tầng 2",
        "Phòng 9 - Khu A- Tầng 2",   "Phòng 10 - Khu A- Tầng 2",
        "Phòng 11 - Khu A- Tầng 3",  "Phòng 12 - Khu A- Tầng 3",
        "Phòng 13 - Khu A- Tầng 3",  "Phòng 14 - Khu A- Tầng 3",
        "Phòng 15 - Khu A- Tầng 3",  "Phòng 44 - Khu A - Tầng Trệt",
        "Hội Trường 1 - Khu A - Tầng Trệt",
        "Phòng 16 - Khu B - Tầng 1", "Phòng 17 - Khu B - Tầng 1",
        "Phòng 18 - Khu B - Tầng 1", "Phòng 19 - Khu B - Tầng 2",
        "Phòng 20 - Khu B - Tầng 2", "Phòng 21 - Khu B - Tầng 2",
        "Phòng 22 - Khu B - Tầng 3", "Phòng 23 - Khu B - Tầng 3",
        "Phòng 24 - Khu B - Tầng 3",
        "Phòng 25 - Khu C - Tầng 1", "Phòng 26 - Khu C - Tầng 1",
        "Phòng 27 - Khu C - Tầng 1", "Phòng 28 - Khu C - Tầng 3",
        "Phòng 29 - Khu C - Tầng 3", "Phòng 30 - Khu C - Tầng 3",
        "Phòng 31 - Khu C - Tầng 3",
        "Phòng 32 - Khu D - Tầng 1", "Phòng 33 - Khu D - Tầng 1",
        "Phòng 34 - Khu D - Tầng 1", "Phòng 35 - Khu D - Tầng 1",
        "Phòng 36 - Khu D - Tầng 2", "Phòng 37 - Khu D - Tầng 2",
        "Phòng 38 - Khu D - Tầng 2", "Phòng 39 - Khu D - Tầng 2",
        "Phòng 40 - Khu D - Tầng 3", "Phòng 41 - Khu D - Tầng 3",
        "Phòng 42 - Khu D - Tầng 3", "Phòng 43 - Khu D - Tầng 3",
        "Hội Trường 2 - Khu E - Tầng 2",
    ]
    for name in room_names:
        try:
            conn.execute(text("INSERT INTO rooms (name) VALUES (:n)"), {"n": name})
            conn.commit()
        except Exception:
            conn.rollback()

    # Reset PostgreSQL sequences after explicit-ID inserts
    if not DATABASE_URL.startswith("sqlite"):
        for tbl in ("teachers", "students", "classes", "enrollments"):
            conn.execute(text(
                f"SELECT setval(pg_get_serial_sequence('{tbl}', 'id'), MAX(id)) FROM {tbl}"
            ))

    conn.commit()


with app.app_context():
    init_db()

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _room_sort_key(name: str):
    if re.search(r'[Hh]ội\s*[Tt]rường', name):
        num = re.search(r'(\d+)', name)
        return ('0', int(num.group(1)) if num else 0)
    khu = re.search(r'[Kk]hu\s+([A-Za-z])', name)
    num = re.search(r'(\d+)', name)
    return (khu.group(1).upper() if khu else 'Z', int(num.group(1)) if num else 9999)

_VN_TZ = timezone(timedelta(hours=7))

def now_vn() -> str:
    return datetime.now(_VN_TZ).strftime("%Y-%m-%d %H:%M:%S")

def _cls_slot(row) -> str:
    """Extended slot for log records: T{day}{S|C}{start}x{dur}|G{grade}|{subject}"""
    s = 'S' if getattr(row, 'session_type', '') == 'morning' else 'C'
    base = f"T{row.day_of_week}{s}{row.start_session}x{row.duration}"
    grade = getattr(row, 'grade', None)
    subj  = getattr(row, 'subject', '') or ''
    if grade:
        return f"{base}|G{grade}|{subj}"
    return base

# Vietnamese tone marks only (grave, acute, tilde, hook, dot-below).
# Structural marks (circumflex U+0302, breve U+0306, horn U+031B) are kept
# so that ơ/ư/ă/â/ê/ô remain distinct from their unaccented base letters.
_VIET_TONES = frozenset('̣̀́̃̉')

def _norm_name(s: str) -> str:
    """Normalize for comparison: strip tone marks, keep structural marks, lowercase.

    Handles common Vietnamese data-entry inconsistency where tone marks are
    placed on different vowels in a cluster (e.g. 'hòa' vs 'hoà').
    Also handles NFD-stored names from Excel imports.
    """
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if c not in _VIET_TONES)
    s = unicodedata.normalize("NFC", s)
    return " ".join(s.strip().split()).lower()

@app.template_filter("name_fmt")
def _name_fmt(s):
    """Title-case a Vietnamese name for display (lowercase first, then title)."""
    if not s:
        return ""
    return " ".join(s.strip().split()).lower().title()


def _log_admin_action(conn, action: str, detail: str, class_id=None):
    """Insert an admin_action_log row. Call inside an open transaction (conn)."""
    if session.get("is_admin"):
        actor = "Admin"
    elif session.get("user_type") == "operator":
        op_id = session.get("operator_id")
        op = conn.execute(select(operators).where(operators.c.id == op_id)).fetchone() if op_id else None
        actor = op.full_name if op else "Operator"
    else:
        actor = "System"
    conn.execute(insert(admin_action_log).values(
        actor=actor, action=action, detail=detail, class_id=class_id, ts=now_vn()
    ))


# Allowed special chars (excludes ' " ` ; \ which are DB-dangerous)
_PW_ALLOWED_SPECIALS = r"!@#$%^&*()\-_+=\[\]{}|<>,.?/~"
_PW_PATTERN = re.compile(r'^[A-Za-z0-9' + _PW_ALLOWED_SPECIALS + r']+$')


def validate_password(pw: str):
    """Normalize and validate password. Returns (ok, error_msg)."""
    pw = unicodedata.normalize('NFKC', pw).strip()
    if len(pw) < 8:
        return False, "Mật khẩu phải có ít nhất 8 ký tự."
    if not _PW_PATTERN.match(pw):
        return False, (
            "Mật khẩu chỉ được chứa chữ hoa, chữ thường, chữ số "
            "và ký tự đặc biệt hợp lệ (!@#$%^&*()-_+=[]{}|<>,.?/~). "
            "Không dùng dấu nháy (', \"), dấu chấm phẩy (;) hoặc dấu gạch chéo (\\)."
        )
    return True, None


def normalize_password(pw: str) -> str:
    return unicodedata.normalize('NFKC', pw).strip()


def generate_temp_password(length: int = 12) -> str:
    alphabet = string.ascii_letters + string.digits
    return ''.join(secrets.choice(alphabet) for _ in range(length))


def get_setting(key, default=None):
    with engine.connect() as conn:
        row = conn.execute(
            select(settings_table.c.value).where(settings_table.c.key == key)
        ).fetchone()
    return row[0] if row else default


def set_setting(key, value):
    with engine.connect() as conn:
        existing = conn.execute(
            select(settings_table.c.key).where(settings_table.c.key == key)
        ).fetchone()
        if existing:
            conn.execute(
                update(settings_table).where(settings_table.c.key == key).values(value=value)
            )
        else:
            conn.execute(insert(settings_table).values(key=key, value=value))
        conn.commit()


def _is_admin():
    return session.get("is_admin") is True


def day_name(n):
    mapping = {2: "Thứ 2", 3: "Thứ 3", 4: "Thứ 4",
               5: "Thứ 5", 6: "Thứ 6", 7: "Thứ 7"}
    return mapping.get(int(n), str(n))


def session_label(session_type, start, duration):
    label = "Sáng" if session_type == "morning" else "Chiều"
    end = int(start) + int(duration) - 1
    if int(duration) == 1:
        return f"{label}, tiết {start}"
    return f"{label}, tiết {start}-{end}"


def _fill_attendance_sheet(ws, cls, teacher_row, enrolled):
    """Write attendance data + GVBM signature row into an existing worksheet."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    hdr_fill = PatternFill("solid", fgColor="1E40AF")
    att_fill = PatternFill("solid", fgColor="EFF6FF")
    hdr_font = Font(bold=True, color="FFFFFF")
    att_font = Font(bold=True, color="1E40AF")
    bold14   = Font(bold=True, size=13)
    bold_lbl = Font(bold=True)
    center   = Alignment(horizontal="center", vertical="center")
    left     = Alignment(horizontal="left",   vertical="center")
    thin     = Side(style="thin", color="CBD5E1")
    border   = Border(left=thin, right=thin, top=thin, bottom=thin)
    TOTAL_COLS = 10

    # ── Title (row 1)
    title = f"DANH SÁCH HỌC SINH ĐĂNG KÝ — {cls.subject or ''} Khối {cls.grade}"
    ws.append([title])
    ws.merge_cells(f"A1:{get_column_letter(TOTAL_COLS)}1")
    ws["A1"].font = bold14
    ws["A1"].alignment = center
    ws["A1"].fill = PatternFill("solid", fgColor="DBEAFE")
    ws.row_dimensions[1].height = 22

    # ── Info block (rows 2–6)
    ses_lbl  = "Sáng" if cls.session_type == "morning" else "Chiều"
    tiet_end = cls.start_session + cls.duration - 1
    tiet_str = f"Tiết {cls.start_session}" if cls.duration == 1 else f"Tiết {cls.start_session}–{tiet_end}"
    time_str = f"{day_name(cls.day_of_week)}, {ses_lbl}, {tiet_str}"
    info_rows = [
        ("Giáo viên", _name_fmt(teacher_row.full_name) if teacher_row else ""),
        ("Tổ bộ môn", teacher_row.subject_group if teacher_row and teacher_row.subject_group else cls.subject or ""),
        *([("Chuyên đề", cls.chuyen_de)] if getattr(cls, "chuyen_de", None) else []),
        ("Thời gian",  time_str),
        ("Địa điểm",  cls.location or "(chưa xếp)"),
        ("Sĩ số",     f"{len(enrolled)} / {cls.max_capacity or '?'}"),
    ]
    info_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for label, val in info_rows:
        ws.append([label, val])
        r = ws.max_row
        ws.cell(r, 1).font = bold_lbl
        ws.cell(r, 1).border = info_border
        ws.merge_cells(f"B{r}:{get_column_letter(TOTAL_COLS)}{r}")
        ws.cell(r, 2).border = info_border

    ws.append([])  # blank row 7

    # ── Column headers (row 8)
    ATT_HDR = "..…/…."
    headers = ["STT", "Họ tên", "Lớp", "Khối", "Thời gian đăng ký", "Ghi chú",
               ATT_HDR, ATT_HDR, ATT_HDR, ATT_HDR]
    ws.append(headers)
    hdr_row = ws.max_row
    for col, _ in enumerate(headers, 1):
        cell = ws.cell(hdr_row, col)
        cell.alignment = center
        cell.border = border
        is_att = col > 6
        cell.font = att_font if is_att else hdr_font
        cell.fill = att_fill if is_att else hdr_fill

    # ── Data rows
    for i, s in enumerate(enrolled, 1):
        ts = ""
        if s.enrolled_at:
            try:
                dt = datetime.fromisoformat(str(s.enrolled_at))
                ts = dt.strftime("%d/%m/%Y %H:%M")
            except Exception:
                ts = str(s.enrolled_at)
        row_data = [i, _name_fmt(s.full_name), s.class_name or "",
                    s.grade if hasattr(s, "grade") else cls.grade, ts,
                    _attend_note(cls, getattr(s, "attend_periods", None)),
                    "", "", "", ""]
        ws.append(row_data)
        r = ws.max_row
        alt = PatternFill("solid", fgColor="F8FAFC") if i % 2 == 0 else None
        for col in range(1, TOTAL_COLS + 1):
            cell = ws.cell(r, col)
            cell.border = border
            cell.alignment = center if col in (1, 3, 4, 7, 8, 9, 10) else left
            if col > 6:
                cell.fill = att_fill
            elif alt:
                cell.fill = alt

    # ── Signature row (immediately after last student, matching sample format)
    ws.append(["Giáo viên bộ môn ký xác nhận"])
    sig_row = ws.max_row
    ws.merge_cells(f"A{sig_row}:F{sig_row}")
    ws.cell(sig_row, 1).font = Font(size=11)
    ws.cell(sig_row, 1).alignment = center
    ws.cell(sig_row, 1).fill = PatternFill("solid", fgColor="DBEAFE")

    # ── Column widths (A wider to fit info labels like "Thời gian")
    for col_letter, w in zip("ABCDEFGHIJ", [14, 28, 10, 8, 20, 30, 11, 11, 11, 11]):
        ws.column_dimensions[col_letter].width = w


def _build_attendance_excel(cls, teacher_row, enrolled, filename):
    """Build an attendance-sheet Excel for a class and return it as a Flask send_file response."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Điểm danh"
    _fill_attendance_sheet(ws, cls, teacher_row, enrolled)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _periods(start, dur, attend=None):
    """Periods a student actually attends in a class: all of them, or the subset in `attend` ("2" / "2,3")."""
    base = set(range(int(start), int(start) + int(dur)))
    if attend:
        sel = {int(x) for x in str(attend).split(",") if x.strip().isdigit()} & base
        if sel:
            return sel
    return base


def _contiguous(ps):
    return bool(ps) and max(ps) - min(ps) + 1 == len(ps)


def _fmt_periods(ps):
    ps = sorted(ps)
    return f"{ps[0]}" if len(ps) == 1 else f"{ps[0]}–{ps[-1]}"


def _attend_note(cls, attend):
    """Roster note for a student who attends only part of a class ("" when they attend all of it)."""
    if not attend:
        return ""
    ps = _periods(cls.start_session, cls.duration, attend)
    full = set(range(cls.start_session, cls.start_session + cls.duration))
    if ps == full:
        return ""
    return f"Chỉ học tiết {_fmt_periods(ps)} (học tách tiết, lớp học tiết {_fmt_periods(full)})"


def _split_options(x, y):
    """Ways two overlapping classes of one student can share the clashing periods: every clashing period goes to exactly
    one class, each class keeps at least one period and stays contiguous (no gaps). x / y: rows with start_session,
    duration and (optional) attend_periods. Returns [{"x": [...], "y": [...]}]."""
    X = _periods(x.start_session, x.duration, getattr(x, "attend_periods", None))
    Y = _periods(y.start_session, y.duration, getattr(y, "attend_periods", None))
    both = sorted(X & Y)
    out = []
    for mask in range(1 << len(both)):
        xs, ys = set(X), set(Y)
        for i, p in enumerate(both):
            if mask >> i & 1:
                ys.discard(p)        # period goes to x
            else:
                xs.discard(p)        # period goes to y
        if _contiguous(xs) and _contiguous(ys):
            out.append({"x": sorted(xs), "y": sorted(ys)})
    return out


def _time_conflict(student_id, new_class):
    """Return the conflicting class row if any, else None. A class the student only attends partly (split) clashes
    only on the periods they really attend."""
    with engine.connect() as conn:
        enrolled = conn.execute(
            select(classes, enrollments.c.attend_periods.label("attend_periods")).join(
                enrollments, classes.c.id == enrollments.c.class_id
            ).where(enrollments.c.student_id == student_id)
        ).fetchall()

    new_day = int(new_class["day_of_week"])
    new_session = new_class["session_type"]
    new_start = int(new_class["start_session"])
    new_set = set(range(new_start, new_start + int(new_class["duration"])))

    new_id = new_class["id"] if "id" in new_class.keys() else None
    for c in enrolled:
        if new_id is not None and c.id == new_id:
            continue          # the same class is never a clash with itself (e.g. double submit)
        if int(c.day_of_week) != new_day:
            continue
        if c.session_type != new_session:
            continue
        if _periods(c.start_session, c.duration, c.attend_periods) & new_set:
            return c
    return None


def _norm_subj(s):
    return s.strip() if s else s


MAX_TIET = 5     # periods per session (morning / afternoon)


def _slot_error(dur, start):
    """Validation message for a class slot, or None. Any duration 1..MAX_TIET starting at any period as long as it
    ends by period MAX_TIET."""
    if dur not in range(1, MAX_TIET + 1):
        return f"Số tiết phải từ 1 đến {MAX_TIET}."
    if not (1 <= start <= MAX_TIET):
        return f"Tiết bắt đầu phải từ 1 đến {MAX_TIET}."
    if start + dur - 1 > MAX_TIET:
        return f"Tiết kết thúc vượt quá tiết {MAX_TIET}."
    return None


def _is_pe_subject(subject) -> bool:
    """Thể dục: classes may share one teacher and one venue in the same time slot."""
    return "the duc" in _fold(subject or "")


def _slot_overlap(day, session, start, end):
    return and_(classes.c.day_of_week == day, classes.c.session_type == session,
                classes.c.start_session <= end,
                (classes.c.start_session + classes.c.duration - 1) >= start)


def _teacher_slot_busy(conn, teacher_id, day, session, start, end, subject, exclude_class_id=None) -> bool:
    """Teacher already has an overlapping class. Two Thể dục classes may overlap each other."""
    cond = and_(classes.c.teacher_id == teacher_id, _slot_overlap(day, session, start, end))
    if exclude_class_id:
        cond = and_(cond, classes.c.id != exclude_class_id)
    rows = conn.execute(select(classes.c.subject).where(cond)).fetchall()
    if _is_pe_subject(subject):
        rows = [r for r in rows if not _is_pe_subject(r.subject)]
    return bool(rows)


def _room_slot_booked(conn, location, day, session, start, end, subject, exclude_class_id=None) -> bool:
    """Venue already used by an overlapping class, or marked busy on the external room schedule
    (lịch phòng). Thể dục classes may share a venue with each other. Must stay in sync with
    _available_rooms() — the picker that lists rooms must reject the same things this write-side
    check rejects, otherwise a room can show as available but fail (or worse, the other way around)."""
    cond = and_(classes.c.location == location, _slot_overlap(day, session, start, end))
    if exclude_class_id:
        cond = and_(cond, classes.c.id != exclude_class_id)
    rows = conn.execute(select(classes.c.subject).where(cond)).fetchall()
    if _is_pe_subject(subject):
        rows = [r for r in rows if not _is_pe_subject(r.subject)]
    if rows:
        return True
    ext_busy = conn.execute(select(room_external_busy.c.id).where(and_(
        room_external_busy.c.room_name == location,
        room_external_busy.c.day_of_week == day, room_external_busy.c.session_type == session,
        room_external_busy.c.tiet >= start, room_external_busy.c.tiet <= end))).fetchone()
    return ext_busy is not None


def _available_rooms(conn, dow, st, ss, dur, grade, subject, exclude_class_id=None):
    """Rooms usable for a slot. Returns (all_rooms_sorted, {room: reason} for unavailable rooms).
    Single source of truth for the room picker and for validating a room change."""
    end = ss + dur - 1
    room_rows_all = conn.execute(select(rooms)).fetchall()
    all_rooms = sorted([r.name for r in room_rows_all], key=_room_sort_key)
    conflict_rooms = set(all_rooms)       # every room holds one class per slot (Thể dục may share, see below)
    booked_filter = and_(classes.c.day_of_week == dow, classes.c.session_type == st,
                         classes.c.location.isnot(None),
                         classes.c.start_session <= end,
                         (classes.c.start_session + classes.c.duration - 1) >= ss)
    if exclude_class_id:
        booked_filter = and_(booked_filter, classes.c.id != exclude_class_id)
    pe_new = _is_pe_subject(subject)
    booked_set = {r.location for r in conn.execute(
        select(classes.c.location, classes.c.subject).where(booked_filter)).fetchall()
        if r.location and not (pe_new and _is_pe_subject(r.subject))}
    ext_busy_set = {r.room_name for r in conn.execute(
        select(room_external_busy.c.room_name).where(and_(
            room_external_busy.c.day_of_week == dow, room_external_busy.c.session_type == st,
            room_external_busy.c.tiet >= ss, room_external_busy.c.tiet <= end))).fetchall()}
    unavailable = {}
    for r in all_rooms:
        if r in booked_set and r in conflict_rooms:
            unavailable[r] = "đã có lớp khác"
        elif r in ext_busy_set:
            unavailable[r] = "bận (lịch phòng)"
    return all_rooms, unavailable


def _remove_enrollments(conn, cond, note=None):
    """Delete every enrollment matching `cond` and write one 'D' row per removal to the
    student log. Single code path so every removal leaves the same trace. Returns the removed rows."""
    rows = conn.execute(select(enrollments.c.id, enrollments.c.student_id, enrollments.c.class_id).where(cond)).fetchall()
    if not rows:
        return []
    ts = now_vn()
    conn.execute(insert(student_enroll_log), [
        {"student_id": r.student_id, "class_id": r.class_id, "action": "D", "ts": ts, "note": note} for r in rows])
    conn.execute(delete(enrollments).where(enrollments.c.id.in_([r.id for r in rows])))
    return rows


def _get_subj_grp_setting(conn, name):
    row = conn.execute(
        select(subject_group_settings).where(subject_group_settings.c.name == name)
    ).fetchone()
    if row:
        return {"can_register": bool(row.can_register),
                "schedule_type": row.schedule_type or "room",
                "slot_mode": row.slot_mode or "free",
                "fixed_slots": row.fixed_slots or 1}
    return {"can_register": True, "schedule_type": "room", "slot_mode": "free", "fixed_slots": 1}

def _upsert_subj_grp(conn, name, **kwargs):
    existing = conn.execute(
        select(subject_group_settings.c.name).where(subject_group_settings.c.name == name)
    ).fetchone()
    if existing:
        conn.execute(
            subject_group_settings.update().where(subject_group_settings.c.name == name).values(**kwargs)
        )
    else:
        defaults = {"can_register": 1, "schedule_type": "room", "slot_mode": "free", "fixed_slots": 1}
        defaults.update(kwargs)
        conn.execute(insert(subject_group_settings).values(name=name, **defaults))


def _slots_overlap_dict(a, b):
    if int(a["day_of_week"]) != int(b["day_of_week"]):
        return False
    if a["session_type"] != b["session_type"]:
        return False
    a_end = int(a["start_session"]) + int(a["duration"]) - 1
    b_end = int(b["start_session"]) + int(b["duration"]) - 1
    return int(a["start_session"]) <= b_end and int(b["start_session"]) <= a_end


def _build_by_subj(grade, extra_class=None):
    with engine.connect() as conn:
        rows = conn.execute(
            select(classes.c.day_of_week, classes.c.session_type,
                   classes.c.start_session, classes.c.duration, classes.c.subject)
            .where(classes.c.grade == grade)
        ).fetchall()
    by_subj = {}
    for r in rows:
        d = {"day_of_week": r.day_of_week, "session_type": r.session_type,
             "start_session": r.start_session, "duration": r.duration}
        by_subj.setdefault(_norm_subj(r.subject), []).append(d)
    if extra_class:
        d = {k: extra_class[k] for k in ("day_of_week", "session_type", "start_session", "duration")}
        by_subj.setdefault(_norm_subj(extra_class.get("subject", "")), []).append(d)
    return by_subj


def _backtrack(by_subj, subjects, idx, selected, count, cap):
    if count[0] >= cap:
        return
    if idx == len(subjects):
        count[0] += 1
        return
    for cls in by_subj[subjects[idx]]:
        if not any(_slots_overlap_dict(cls, s) for s in selected):
            selected.append(cls)
            _backtrack(by_subj, subjects, idx + 1, selected, count, cap)
            selected.pop()


def count_valid_combos(grade, extra_class=None, cap=100):
    """Total valid combinations for grade after adding extra_class."""
    by_subj = _build_by_subj(grade, extra_class)
    subjects = sorted(by_subj.keys())
    if not subjects:
        return 0
    count = [0]
    _backtrack(by_subj, subjects, 0, [], count, cap)
    return count[0]


def count_combos_including(grade, new_class, cap=100):
    """
    Đếm số cách HS có thể chọn mỗi môn 1 lớp (tất cả môn hiện có) mà không trùng giờ,
    trong đó bắt buộc chọn new_class. Trả về 0 nếu không có cách nào hợp lệ.
    """
    by_subj = _build_by_subj(grade, new_class)
    new_slot = {k: new_class[k] for k in ("day_of_week", "session_type",
                                           "start_session", "duration")}
    subj = _norm_subj(new_class.get("subject", ""))
    others = sorted(s for s in by_subj if s != subj)
    if not others:
        return 1
    count = [0]
    _backtrack(by_subj, others, 0, [new_slot], count, cap)
    return count[0]


def _class_impact(grade, cls_dict, cap=100):
    """Số cách hợp lệ khi lớp đã có trong DB (dùng cho badge admin)."""
    by_subj = _build_by_subj(grade)
    fix_slot = {k: cls_dict[k] for k in ("day_of_week", "session_type",
                                          "start_session", "duration")}
    subj = _norm_subj(cls_dict.get("subject", ""))
    others = sorted(s for s in by_subj if s != subj)
    if not others:
        return cap
    count = [0]
    _backtrack(by_subj, others, 0, [fix_slot], count, cap)
    return count[0]


def count_combos_max(grade, subject, cap=100):
    """Số combo tối đa có thể có giữa các môn khác (không tính môn subject).
    Đây là mức trần — slot nào cho actual == max thì không làm mất combo nào."""
    by_subj = _build_by_subj(grade)
    subj = _norm_subj(subject or "")
    others = sorted(s for s in by_subj if s != subj)
    if not others:
        return 1  # Không có môn khác → tối đa 1 tổ hợp (chính lớp mới)
    count = [0]
    _backtrack(by_subj, others, 0, [], count, cap)
    return count[0] or 1  # Đảm bảo không chia cho 0


def teacher_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get("user_type") != "teacher":
            return redirect(url_for("login_page"))
        if get_setting("maintenance_mode", "0") == "1":
            return redirect(url_for("login_page"))
        return f(*args, **kwargs)
    return decorated


def student_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get("user_type") != "student":
            return redirect(url_for("login_page"))
        if get_setting("maintenance_mode", "0") == "1":
            return redirect(url_for("login_page"))
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not _is_admin():
            return redirect(url_for("admin_login_page"))
        return f(*args, **kwargs)
    return decorated


def operator_required(f):
    """Allow only operator accounts (not admin)."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get("user_type") == "operator":
            return f(*args, **kwargs)
        return redirect(url_for("login_page"))
    return decorated


def _op_has_perm(perm: str) -> bool:
    """Check if the current operator session has a specific permission."""
    return bool(session.get("op_perm_" + perm))


def send_email(to_addr: str, subject: str, body_html: str) -> bool:
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    username = os.environ.get("MAIL_USERNAME", "")
    password = os.environ.get("MAIL_PASSWORD", "")
    from_name = os.environ.get("MAIL_FROM_NAME", "THPT Nguyễn Hữu Cầu")
    if not username or not password:
        return False
    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = f"{from_name} <{username}>"
    msg["To"] = to_addr
    msg.attach(MIMEText(body_html, "html", "utf-8"))
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10) as srv:
            srv.login(username, password)
            srv.sendmail(username, to_addr, msg.as_string())
        return True
    except Exception:
        return False


def _validate_password(pw: str) -> str:
    """Return error message or empty string if valid."""
    if len(pw) < 8:
        return "Mật khẩu phải có ít nhất 8 ký tự."
    if not re.search(r"[A-Z]", pw):
        return "Mật khẩu phải có ít nhất 1 chữ hoa."
    if not re.search(r"[a-z]", pw):
        return "Mật khẩu phải có ít nhất 1 chữ thường."
    if not re.search(r"[0-9]", pw):
        return "Mật khẩu phải có ít nhất 1 chữ số."
    if not re.search(r"[!@#$%^&*_+\-=]", pw):
        return "Mật khẩu phải có ít nhất 1 ký tự đặc biệt (!@#$%^&*_+-=)."
    return ""


# ---------------------------------------------------------------------------
# Auth routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    return redirect(url_for("login_page"))


@app.route("/stream/changes")
def stream_changes():
    """SSE: push a JSON event whenever the schedule or class list changes."""
    def gen():
        last = _change_ts[0]
        deadline = time.time() + 5  # release thread after 5s; EventSource auto-reconnects
        while time.time() < deadline:
            ts = _change_ts[0]
            if ts != last:
                last = ts
                payload = _change_ts[1] if len(_change_ts) > 1 else {"type": "ping", "ts": ts}
                yield f"data: {json.dumps(payload)}\n\n"
            else:
                yield ": ping\n\n"
            time.sleep(2)
    return Response(
        gen(),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.route("/api/change-ts")
def api_change_ts():
    """Lightweight timestamp endpoint for polling-based change detection."""
    return jsonify(ts=_change_ts[0])


@app.route("/login")
def login_page():
    maintenance = get_setting("maintenance_mode", "0") == "1"
    return render_template("login.html", maintenance=maintenance)


def _login_op_session(op):
    session.clear()
    session["user_type"]             = "operator"
    session["operator_id"]           = op.id
    session["full_name"]             = op.full_name
    session["op_perm_room_assign"]      = bool(op.perm_room_assign)
    session["op_perm_room_swap"]        = bool(op.perm_room_swap)
    session["op_perm_room_schedule"]    = bool(op.perm_room_schedule)
    session["op_perm_attendance_mark"]  = bool(op.perm_attendance_mark)
    session["op_perm_student_view"]     = bool(op.perm_student_view)
    session["op_perm_student_export"]   = bool(op.perm_student_export)
    session["op_perm_manage_teachers"]  = bool(op.perm_manage_teachers)
    session["op_perm_manage_students"]  = bool(op.perm_manage_students)
    session["op_perm_delete_students"]  = bool(op.perm_delete_students)


def _login_teacher_session(teacher):
    session.clear()
    session["user_type"] = "teacher"
    session["user_id"] = teacher.id
    session["full_name"] = _name_fmt(teacher.full_name)
    session["gender"] = teacher.gender
    session["subject_group"] = teacher.subject_group


def _login_student_session(student):
    session.clear()
    session["user_type"] = "student"
    session["user_id"] = student.id
    session["full_name"] = _name_fmt(student.full_name)
    session["grade"] = student.grade


@app.route("/login/step1", methods=["POST"])
def login_step1():
    """Xác thực Mã đăng nhập + Mật khẩu. Tài khoản chưa kích hoạt: mật khẩu phải khớp
    mật khẩu mặc định ban đầu, sau đó chuyển sang bước kích hoạt (login/step2).
    Tài khoản đã kích hoạt: đăng nhập thẳng."""
    if get_setting("maintenance_mode", "0") == "1":
        return jsonify(ok=False, error="Hệ thống đang bảo trì. Vui lòng quay lại sau.")
    data = request.get_json(force=True)
    cccd = (data.get("cccd") or "").strip()
    password = normalize_password(data.get("password") or "")

    if not cccd or not password:
        return jsonify(ok=False, error="Vui lòng nhập đầy đủ thông tin.")

    with engine.connect() as conn:
        teacher = conn.execute(select(teachers).where(teachers.c.cccd == cccd)).fetchone()
        student = None if teacher else conn.execute(select(students).where(students.c.cccd == cccd)).fetchone()
        operator = None if (teacher or student) else conn.execute(
            select(operators).where(operators.c.login_code == cccd)
        ).fetchone()

    if operator:
        if not check_password_hash(operator.password_hash, password):
            return jsonify(ok=False, error="Sai mật khẩu.")
        _login_op_session(operator)
        return jsonify(ok=True, redirect=url_for("op_room_detail"))

    user = teacher or student
    if not user:
        return jsonify(ok=False, error="Không tìm thấy tài khoản phù hợp.")
    user_type = "teacher" if teacher else "student"

    if not user.password_hash or not check_password_hash(user.password_hash, password):
        return jsonify(ok=False, error="Sai mật khẩu.")

    if user.is_first_login:
        title = ("Cô" if user.gender == "Nữ" else "Thầy") if user_type == "teacher" else "Học sinh"
        return jsonify(
            ok=True, needs_activation=True, user_type=user_type, cccd=cccd,
            full_name=_name_fmt(user.full_name), gender=getattr(user, "gender", None), title=title,
        )

    if user_type == "teacher":
        _login_teacher_session(user)
        must_change = getattr(user, 'must_change_password', 0) or 0
        if must_change:
            return jsonify(ok=True, must_change=True, redirect=url_for("change_password_page"))
        return jsonify(ok=True, redirect=url_for("teacher_dashboard"))
    else:
        with engine.begin() as conn:
            conn.execute(update(students).where(students.c.id == user.id).values(last_seen_at=now_vn()))
        _login_student_session(user)
        must_change = getattr(user, 'must_change_password', 0) or 0
        if must_change:
            return jsonify(ok=True, must_change=True, redirect=url_for("change_password_page"))
        return jsonify(ok=True, redirect=url_for("student_dashboard"))


@app.route("/login/step2", methods=["POST"])
def login_step2():
    """Hoàn tất kích hoạt lần đầu (chỉ gọi sau khi login/step1 trả về needs_activation=true,
    tức đã xác thực đúng mật khẩu mặc định ban đầu): đặt email + mật khẩu riêng."""
    if get_setting("maintenance_mode", "0") == "1":
        return jsonify(ok=False, error="Hệ thống đang bảo trì. Vui lòng quay lại sau.")
    data = request.get_json(force=True)
    cccd = (data.get("cccd") or "").strip()
    user_type = data.get("user_type")
    password = normalize_password(data.get("password") or "")
    email = (data.get("email") or "").strip()

    if user_type == "teacher":
        with engine.connect() as conn:
            teacher = conn.execute(select(teachers).where(teachers.c.cccd == cccd)).fetchone()
        if not teacher:
            return jsonify(ok=False, error="Không tìm thấy giáo viên.")
        if not teacher.is_first_login:
            return jsonify(ok=False, error="Tài khoản đã được kích hoạt. Vui lòng đăng nhập lại.")
        if not email:
            return jsonify(ok=False, error="Vui lòng nhập email.")
        ok, err = validate_password(password)
        if not ok:
            return jsonify(ok=False, error=err)
        pw_hash = generate_password_hash(password)
        with engine.begin() as conn:
            conn.execute(
                update(teachers).where(teachers.c.id == teacher.id).values(
                    email=email, password_hash=pw_hash, is_first_login=0,
                    must_change_password=0, activated_at=now_vn(),
                )
            )
        _login_teacher_session(teacher)
        return jsonify(ok=True, redirect=url_for("teacher_dashboard"))

    elif user_type == "student":
        with engine.connect() as conn:
            student = conn.execute(select(students).where(students.c.cccd == cccd)).fetchone()
        if not student:
            return jsonify(ok=False, error="Không tìm thấy học sinh.")
        if not student.is_first_login:
            return jsonify(ok=False, error="Tài khoản đã được kích hoạt. Vui lòng đăng nhập lại.")
        if not email:
            return jsonify(ok=False, error="Vui lòng nhập email.")
        if "@" not in email:
            return jsonify(ok=False, error="Email không hợp lệ.")
        ok, err = validate_password(password)
        if not ok:
            return jsonify(ok=False, error=err)
        pw_hash = generate_password_hash(password)
        with engine.begin() as conn:
            conn.execute(
                update(students).where(students.c.id == student.id).values(
                    email=email, password_hash=pw_hash, is_first_login=0,
                    must_change_password=0, activated_at=now_vn(), last_seen_at=now_vn(),
                )
            )
        _login_student_session(student)
        return jsonify(ok=True, redirect=url_for("student_dashboard"))

    return jsonify(ok=False, error="Loại tài khoản không hợp lệ.")


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login_page"))


@app.route("/change-password", methods=["GET"])
def change_password_page():
    user_type = session.get("user_type")
    if user_type not in ("teacher", "student"):
        return redirect(url_for("login_page"))
    return render_template("change_password.html")


@app.route("/change-password", methods=["POST"])
def change_password_submit():
    user_type = session.get("user_type")
    user_id   = session.get("user_id")
    if user_type not in ("teacher", "student") or not user_id:
        return jsonify(ok=False, error="Phiên đăng nhập hết hạn.")

    data = request.get_json(force=True)
    new_pw  = normalize_password(data.get("new_password") or "")
    confirm = normalize_password(data.get("confirm_password") or "")

    ok, err = validate_password(new_pw)
    if not ok:
        return jsonify(ok=False, error=err)
    if new_pw != confirm:
        return jsonify(ok=False, error="Mật khẩu xác nhận không khớp.")

    pw_hash = generate_password_hash(new_pw)
    table = teachers if user_type == "teacher" else students
    with engine.begin() as conn:
        conn.execute(
            update(table).where(table.c.id == user_id).values(
                password_hash=pw_hash,
                must_change_password=0,
            )
        )

    redirect_url = url_for("teacher_dashboard") if user_type == "teacher" else url_for("student_dashboard")
    return jsonify(ok=True, redirect=redirect_url)


@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():
    # Tạm thời tắt — sẽ bật lại sau khi cấu hình email
    flash("Tính năng quên mật khẩu chưa được kích hoạt. Vui lòng liên hệ quản trị viên.", "warning")
    return redirect(url_for("login_page"))
    if request.method == "GET":
        return render_template("forgot_password.html")
    email = (request.form.get("email") or "").strip().lower()
    if not email:
        flash("Vui lòng nhập email.", "warning")
        return render_template("forgot_password.html")
    with engine.begin() as conn:
        user = conn.execute(select(teachers).where(func.lower(teachers.c.email) == email)).fetchone()
        user_type = "teacher"
        if not user:
            user = conn.execute(select(students).where(func.lower(students.c.email) == email)).fetchone()
            user_type = "student"
        if not user:
            flash("Nếu email này tồn tại trong hệ thống, bạn sẽ nhận được link đặt lại mật khẩu.", "info")
            return render_template("forgot_password.html")
        # Invalidate old tokens for this user
        conn.execute(
            update(password_reset_tokens)
            .where(and_(
                password_reset_tokens.c.user_type == user_type,
                password_reset_tokens.c.user_id == user.id,
                password_reset_tokens.c.used == 0,
            ))
            .values(used=1)
        )
        token = secrets.token_urlsafe(32)
        expires = (datetime.now(timezone.utc) + timedelta(minutes=30)).strftime("%Y-%m-%dT%H:%M:%S")
        conn.execute(insert(password_reset_tokens).values(
            token=token, user_type=user_type, user_id=user.id,
            expires_at=expires, used=0,
        ))
    domain = os.environ.get("APP_DOMAIN", "https://mynhc-m7e0.onrender.com")
    reset_url = f"{domain}/reset-password/{token}"
    html = f"""
    <p>Xin chào <b>{user.full_name}</b>,</p>
    <p>Bạn đã yêu cầu đặt lại mật khẩu. Click vào link bên dưới để tiếp tục:</p>
    <p><a href="{reset_url}" style="background:#0d6efd;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;">Đặt lại mật khẩu</a></p>
    <p>Link có hiệu lực trong <b>30 phút</b>. Nếu bạn không yêu cầu, hãy bỏ qua email này.</p>
    <hr><small>THPT Nguyễn Hữu Cầu — Hệ thống đăng ký môn học</small>
    """
    send_email(email, "Đặt lại mật khẩu — THPT Nguyễn Hữu Cầu", html)
    flash("Nếu email này tồn tại trong hệ thống, bạn sẽ nhận được link đặt lại mật khẩu.", "info")
    return render_template("forgot_password.html")


@app.route("/reset-password/<token>", methods=["GET", "POST"])
def reset_password(token):
    # Tạm thời tắt — sẽ bật lại sau khi cấu hình email
    flash("Tính năng đặt lại mật khẩu chưa được kích hoạt.", "warning")
    return redirect(url_for("login_page"))
    with engine.connect() as conn:
        row = conn.execute(
            select(password_reset_tokens).where(
                and_(password_reset_tokens.c.token == token,
                     password_reset_tokens.c.used == 0)
            )
        ).fetchone()
    if not row:
        flash("Link đặt lại mật khẩu không hợp lệ hoặc đã được sử dụng.", "danger")
        return redirect(url_for("login_page"))
    expires = datetime.fromisoformat(row.expires_at).replace(tzinfo=timezone.utc)
    if datetime.now(timezone.utc) > expires:
        flash("Link đặt lại mật khẩu đã hết hạn. Vui lòng thử lại.", "warning")
        return redirect(url_for("forgot_password"))
    if request.method == "GET":
        return render_template("reset_password.html", token=token)
    pw = request.form.get("password", "")
    pw2 = request.form.get("password2", "")
    err = _validate_password(pw)
    if err:
        flash(err, "danger")
        return render_template("reset_password.html", token=token)
    if pw != pw2:
        flash("Mật khẩu xác nhận không khớp.", "danger")
        return render_template("reset_password.html", token=token)
    table = teachers if row.user_type == "teacher" else students
    with engine.begin() as conn:
        conn.execute(update(table).where(table.c.id == row.user_id).values(
            password_hash=generate_password_hash(pw),
            is_first_login=0,
            must_change_password=0,
        ))
        conn.execute(update(password_reset_tokens).where(
            password_reset_tokens.c.id == row.id
        ).values(used=1))
    flash("Mật khẩu đã được đặt lại thành công. Vui lòng đăng nhập.", "success")
    return redirect(url_for("login_page"))


@app.route("/api/change-password", methods=["POST"])
def api_change_password():
    user_type = session.get("user_type")
    uid = session.get("user_id")
    if not user_type or not uid:
        return jsonify(ok=False, error="Chưa đăng nhập."), 401
    data = request.get_json(silent=True) or {}
    old_pw  = data.get("old_password", "")
    new_pw  = data.get("new_password", "")
    new_pw2 = data.get("new_password2", "")
    table = teachers if user_type == "teacher" else students
    with engine.connect() as conn:
        user = conn.execute(select(table).where(table.c.id == uid)).fetchone()
    if not user or not check_password_hash(user.password_hash or "", old_pw):
        return jsonify(ok=False, error="Mật khẩu hiện tại không đúng.")
    err = _validate_password(new_pw)
    if err:
        return jsonify(ok=False, error=err)
    if new_pw != new_pw2:
        return jsonify(ok=False, error="Mật khẩu xác nhận không khớp.")
    if old_pw == new_pw:
        return jsonify(ok=False, error="Mật khẩu mới phải khác mật khẩu hiện tại.")
    with engine.begin() as conn:
        conn.execute(update(table).where(table.c.id == uid).values(
            password_hash=generate_password_hash(new_pw),
            must_change_password=0,
        ))
    return jsonify(ok=True)


# ---------------------------------------------------------------------------
# Teacher routes
# ---------------------------------------------------------------------------

@app.route("/teacher")
@teacher_required
def teacher_dashboard():
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        teacher_row = conn.execute(
            select(teachers).where(teachers.c.id == teacher_id)
        ).fetchone()

        teacher_classes = conn.execute(
            select(classes).where(classes.c.teacher_id == teacher_id)
            .order_by(classes.c.grade, classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

        enrollment_counts = {}
        for c in teacher_classes:
            cnt = conn.execute(
                select(func.count()).where(enrollments.c.class_id == c.id)
            ).scalar()
            enrollment_counts[c.id] = cnt

        # GVCN: find homeroom class for this teacher (only if show_student_tab=1)
        homeroom_class = None
        homeroom_students = []
        enrolled_counts_by_student = {}
        att_counts_by_student = {}
        if teacher_row:
            hroom = conn.execute(
                select(homeroom_classes).where(and_(
                    homeroom_classes.c.gvcn_name == teacher_row.full_name,
                    homeroom_classes.c.show_student_tab == 1,
                ))
            ).fetchone()
            if hroom:
                homeroom_class = hroom
                hs = conn.execute(
                    select(students)
                    .where(students.c.class_name == hroom.class_name)
                    .order_by(students.c.full_name)
                ).fetchall()
                homeroom_students = hs
                if hs:
                    _stu_ids = [s.id for s in hs]
                    _cnt_rows = conn.execute(
                        select(enrollments.c.student_id, func.count().label("cnt"))
                        .where(and_(enrollments.c.student_id.in_(_stu_ids), _registered_clause()))
                        .group_by(enrollments.c.student_id)
                    ).fetchall()
                    enrolled_counts_by_student = {r.student_id: r.cnt for r in _cnt_rows}
                    att_counts_by_student = _att_absence_counts(conn, _stu_ids)

    # Build schedule grid for Outlook-style calendar
    schedule = {}
    for c in teacher_classes:
        k = f"{c.day_of_week}_{c.session_type}_{c.start_session}"
        schedule[k] = {"status": "start", "cls": c, "rowspan": c.duration}
        for t in range(c.start_session + 1, c.start_session + c.duration):
            schedule[f"{c.day_of_week}_{c.session_type}_{t}"] = {"status": "blocked"}

    teacher_reg_open = get_setting("teacher_reg_open", "0") == "1"
    maintenance = get_setting("maintenance_mode", "0") == "1"
    schedule_constraint = get_setting("schedule_constraint", "1") == "1"
    teacher_view_enrollments = _teacher_view_enrollments_on()
    teacher_room_select = get_setting("teacher_room_select", "0") == "1"
    subj_grp_settings = {}
    if teacher_row and teacher_row.subject_group:
        with engine.connect() as _c:
            subj_grp_settings = _get_subj_grp_setting(_c, teacher_row.subject_group)
    return render_template(
        "teacher/dashboard.html",
        teacher=teacher_row,
        classes=teacher_classes,
        enrollment_counts=enrollment_counts,
        schedule=schedule,
        teacher_reg_open=teacher_reg_open,
        maintenance=maintenance,
        schedule_constraint=schedule_constraint,
        teacher_view_enrollments=teacher_view_enrollments,
        teacher_room_select=teacher_room_select,
        homeroom_class=homeroom_class,
        homeroom_students=homeroom_students,
        enrolled_counts_by_student=enrolled_counts_by_student,
        att_counts_by_student=att_counts_by_student,
        gvcn_col_settings=get_gvcn_col_settings(),
        day_name=day_name,
        session_label=session_label,
        subj_grp_settings=subj_grp_settings,
    )


@app.route("/teacher/classes", methods=["POST"])
@teacher_required
def teacher_register_class():
    if get_setting("teacher_reg_open", "0") != "1":
        return jsonify(ok=False, error="Chưa mở đăng ký lớp.")

    # Check subject group permission
    _subj_grp_name = session.get("subject_group") or ""
    if _subj_grp_name:
        with engine.connect() as _c:
            _sg = _get_subj_grp_setting(_c, _subj_grp_name)
        if not _sg["can_register"]:
            return jsonify(ok=False, error="Tổ bộ môn của bạn chưa được phép đăng ký mở lớp.")
    else:
        _sg = {"can_register": True, "schedule_type": "room", "slot_mode": "free", "fixed_slots": 1}

    data = request.get_json(force=True)
    teacher_id = session["user_id"]

    try:
        grade = int(data["grade"])
        duration = int(data["duration"])
        day_of_week = int(data["day_of_week"])
        session_type = data["session_type"]
        start_session = int(data["start_session"])
    except (KeyError, ValueError, TypeError):
        return jsonify(ok=False, error="Dữ liệu không hợp lệ.")

    if grade not in (10, 11, 12):
        return jsonify(ok=False, error="Khối phải là 10, 11 hoặc 12.")
    if not (2 <= day_of_week <= 7):
        return jsonify(ok=False, error="Thứ phải từ 2 đến 7.")
    if session_type not in ("morning", "afternoon"):
        return jsonify(ok=False, error="Buổi không hợp lệ.")
    _err = _slot_error(duration, start_session)
    if _err:
        return jsonify(ok=False, error=_err)

    subject   = session.get("subject_group") or (data.get("subject") or "").strip() or None
    chuyen_de = (data.get("chuyen_de") or "").strip() or None
    end_session = start_session + duration - 1

    # Validate slot against subject group custom schedule
    if _subj_grp_name and _sg.get("schedule_type") == "custom":
        with engine.connect() as _c:
            _sg_rows = _c.execute(
                select(subject_group_slots).where(subject_group_slots.c.subject_group == _subj_grp_name)
            ).fetchall()
        _free_map = {(r.day_of_week, r.session_type, r.tiet): r.free_grades for r in _sg_rows}
        for _t in range(start_session, start_session + duration):
            _fg = _free_map.get((day_of_week, session_type, _t), "")
            if not _fg or str(grade) not in [x.strip() for x in _fg.split(",")]:
                return jsonify(ok=False, error="Khung giờ này không nằm trong lịch trống của tổ bộ môn bạn.")

    # Heavy combo check — only when admin has not disabled the constraint
    if subject and get_setting("schedule_constraint", "1") == "1":
        new_cls = {"subject": subject, "day_of_week": day_of_week,
                   "session_type": session_type, "start_session": start_session,
                   "duration": duration}
        combos_inc = count_combos_including(grade, new_cls)
        if combos_inc == 0:
            return jsonify(ok=False,
                error=f"Học sinh khối {grade} chọn lớp này sẽ không thể ghép đủ các môn khác "
                      f"(0 tổ hợp hợp lệ). Vui lòng chọn thứ/tiết khác.")

    # Serialise teacher class creation writes (low concurrency, global lock is fine)
    with _class_locks_meta:
        with engine.begin() as conn:
            # Check teacher schedule conflict (same teacher, overlapping slot)
            teacher_conflict = _teacher_slot_busy(conn, teacher_id, day_of_week, session_type,
                                                  start_session, end_session, subject)
            if teacher_conflict:
                return jsonify(ok=False,
                    error="Bạn đã có lớp trong khung giờ này. Vui lòng chọn khung giờ khác.")

            # Verify at least 1 room is free for this grade + slot
            all_rooms_rows = conn.execute(select(rooms)).fetchall()
            if all_rooms_rows and not _is_pe_subject(subject):   # Thể dục can share venues
                booked_locs = {r.location for r in conn.execute(
                    select(classes.c.location).where(and_(
                        classes.c.day_of_week == day_of_week,
                        classes.c.session_type == session_type,
                        classes.c.location.isnot(None),
                        classes.c.start_session <= end_session,
                        (classes.c.start_session + classes.c.duration - 1) >= start_session,
                    ))
                ).fetchall() if r.location}
                ext_busy_locs = {r.room_name for r in conn.execute(
                    select(room_external_busy.c.room_name).where(and_(
                        room_external_busy.c.day_of_week == day_of_week,
                        room_external_busy.c.session_type == session_type,
                        room_external_busy.c.tiet >= start_session,
                        room_external_busy.c.tiet <= end_session,
                    ))
                ).fetchall()}
                free_rooms = [r.name for r in all_rooms_rows
                              if r.name not in booked_locs
                              and r.name not in ext_busy_locs]
                if not free_rooms:
                    return jsonify(ok=False, error="Không còn phòng trống cho khung giờ này.")

            result = conn.execute(
                insert(classes).values(
                    teacher_id=teacher_id,
                    grade=grade,
                    duration=duration,
                    day_of_week=day_of_week,
                    session_type=session_type,
                    start_session=start_session,
                    subject=subject,
                    chuyen_de=chuyen_de,
                    location=None,
                    max_capacity=50,
                    extra_data=None,
                    is_published=1,
                    created_at=now_vn(),
                )
            )
            class_id = result.inserted_primary_key[0]
            s_code = 'S' if session_type == 'morning' else 'C'
            _subj = subject or ""
            conn.execute(insert(teacher_class_log).values(
                teacher_id=teacher_id, class_id=class_id, action='C',
                slot=f"T{day_of_week}{s_code}{start_session}x{duration}|G{grade}|{_subj}",
                ts=now_vn()
            ))

    _bump(event_type="class", grade=grade)
    return jsonify(ok=True, class_id=class_id)


@app.route("/teacher/classes/<int:class_id>", methods=["DELETE"])
@teacher_required
def teacher_delete_class(class_id):
    if get_setting("teacher_reg_open", "0") != "1":
        return jsonify(ok=False, error="Đăng ký lớp đã đóng, không thể thực hiện thay đổi.")
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        cls = conn.execute(
            select(classes).where(
                and_(classes.c.id == class_id, classes.c.teacher_id == teacher_id)
            )
        ).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")

        enroll_count = conn.execute(
            select(func.count()).where(enrollments.c.class_id == class_id)
        ).scalar()
        if enroll_count > 0:
            return jsonify(ok=False, error="Lớp đã có học sinh đăng ký, không thể xóa.")

        conn.execute(delete(classes).where(classes.c.id == class_id))
        s_code = 'S' if cls.session_type == 'morning' else 'C'
        subj = cls.subject or session.get("subject_group") or ""
        conn.execute(insert(teacher_class_log).values(
            teacher_id=teacher_id, class_id=None, action='D',
            slot=f"T{cls.day_of_week}{s_code}{cls.start_session}x{cls.duration}|G{cls.grade}|{subj}",
            ts=now_vn()
        ))
        conn.commit()

    _bump(event_type="class", grade=cls.grade)
    return jsonify(ok=True)


@app.route("/teacher/classes/<int:class_id>/students")
@teacher_required
def teacher_class_students(class_id):
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        cls = conn.execute(
            select(classes).where(
                and_(classes.c.id == class_id, classes.c.teacher_id == teacher_id)
            )
        ).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")

        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.full_name)
        ).fetchall()

    return jsonify(ok=True, students=[
        {
            "id": s.id,
            "full_name": s.full_name,
            "class_name": s.class_name,
            "grade": s.grade,
            "gender": s.gender or "",
            "enrolled_at": s.enrolled_at,
            "attend_note": _attend_note(cls, s.attend_periods),
        }
        for s in enrolled
    ])


@app.route("/teacher/classes/<int:class_id>/students/export")
@teacher_required
def teacher_class_students_export(class_id):
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        cls = conn.execute(
            select(classes).where(
                and_(classes.c.id == class_id, classes.c.teacher_id == teacher_id)
            )
        ).fetchone()
        if not cls:
            return "Không tìm thấy lớp.", 404
        teacher_row = conn.execute(
            select(teachers).where(teachers.c.id == teacher_id)
        ).fetchone()
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()

    slot = session_label(cls.session_type, cls.start_session, cls.duration)
    slug = f"Khoi{cls.grade}"
    if cls.subject:
        slug += f"_{cls.subject.replace(' ', '_')}"
    slug += f"_{day_name(cls.day_of_week).replace(' ', '')}_{slot[:4].replace(',','').replace(' ','')}"
    filename = f"DiemDanh_{slug}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return _build_attendance_excel(cls, teacher_row, enrolled, filename)


@app.route("/admin/classes/<int:class_id>/students")
@admin_required
def admin_class_students(class_id):
    """Return enrolled students for any class (admin, no teacher-ownership check)."""
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        teacher = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()
    return jsonify(ok=True,
        class_info={
            "id": class_id,
            "grade": cls.grade,
            "subject": cls.subject or "",
            "chuyen_de": cls.chuyen_de or "",
            "teacher": _name_fmt(teacher.full_name) if teacher else "",
            "location": cls.location or "",
            "day_of_week": cls.day_of_week,
            "session_type": cls.session_type,
            "start_session": cls.start_session,
            "duration": cls.duration,
        },
        students=[{
            "id": s.id,
            "full_name": s.full_name,
            "class_name": s.class_name or "",
            "gender": s.gender or "",
            "enrolled_at": s.enrolled_at,
            "attend_note": _attend_note(cls, s.attend_periods),
        } for s in enrolled])


@app.route("/admin/classes/<int:class_id>/students/export")
@admin_required
def admin_class_students_export(class_id):
    """Excel export of enrolled students for any class (admin version, attendance format)."""
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return "Không tìm thấy lớp.", 404
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()
    slot = session_label(cls.session_type, cls.start_session, cls.duration)
    slug = f"Khoi{cls.grade}"
    if cls.subject:
        slug += f"_{cls.subject.replace(' ', '_')}"
    slug += f"_{day_name(cls.day_of_week).replace(' ', '')}_{slot[:4].replace(',','').replace(' ','')}"
    filename = f"DiemDanh_{slug}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return _build_attendance_excel(cls, teacher_row, enrolled, filename)


# op wrappers for room-grid student popup
@app.route("/op/classes/<int:class_id>/students")
@operator_required
def op_class_students(class_id):
    if not _op_has_perm("student_view"):
        return jsonify(ok=False, error="Không có quyền xem danh sách học sinh."), 403
    return admin_class_students.__wrapped__(class_id)


@app.route("/op/classes/<int:class_id>/students/export")
@operator_required
def op_class_students_export(class_id):
    if not (_op_has_perm("student_view") and _op_has_perm("student_export")):
        return "Không có quyền tải danh sách học sinh.", 403
    return admin_class_students_export.__wrapped__(class_id)


@app.route("/op/class-students/<int:class_id>")
@operator_required
def op_class_students_page(class_id):
    """Full page (instead of a popup) listing the students enrolled in one class."""
    if not _op_has_perm("student_view"):
        return "Không có quyền xem danh sách học sinh.", 403
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return "Không tìm thấy lớp.", 404
        teacher = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()
    return render_template("admin/op_class_students.html", cls=cls, class_id=class_id,
                           teacher_name=_name_fmt(teacher.full_name) if teacher else "",
                           student_list=enrolled,
                           attend_notes={s.id: _attend_note(cls, s.attend_periods) for s in enrolled},
                           can_export=_op_has_perm("student_export"),   # view is already required above
                           can_delete=_op_has_perm("delete_students"))


@app.route("/op/class-students/<int:class_id>/<int:student_id>", methods=["DELETE"])
@operator_required
def op_class_student_remove(class_id, student_id):
    """Remove one student from a class (needs the delete_students permission)."""
    if not (_op_has_perm("student_view") and _op_has_perm("delete_students")):
        return jsonify(ok=False, error="Không có quyền xoá học sinh khỏi lớp."), 403
    with engine.begin() as conn:
        removed = _remove_enrollments(conn, and_(enrollments.c.class_id == class_id,
                                                 enrollments.c.student_id == student_id),
                                      note=f"op:{session.get('operator_id')}")
        if not removed:
            return jsonify(ok=False, error="Học sinh không còn trong lớp này."), 404
    _bump()
    return jsonify(ok=True)


# ---------------------------------------------------------------------------
# Student routes
# ---------------------------------------------------------------------------

_gv = teachers.alias("gv")   # a class's proposer (GVCN), distinct from the class's own teacher


def _phase3_mode() -> bool:
    """GĐ3 (Hiệu chỉnh môn học) is the active phase."""
    return (get_setting("supplement_reg_open", "0") == "1"
            and get_setting("student_reg_open", "0") != "1")


def _propose_only_mode() -> bool:
    """GĐ3 'Chỉ đề xuất': students cannot self-register or self-cancel; only GVCN proposals
    which the student confirms / declines."""
    return _phase3_mode() and get_setting("propose_only", "0") == "1"


def _teacher_view_enrollments_on() -> bool:
    """'GV xem danh sách đăng ký' for the active phase (GĐ3 has its own switch)."""
    key = "p3_teacher_view_enrollments" if _phase3_mode() else "teacher_view_enrollments"
    return get_setting(key, "0") == "1"


def _proposal_confirm_open() -> bool:
    """Students may answer a proposal (Tham gia / Không tham gia) while GĐ2 or GĐ3 is open."""
    return get_setting("student_reg_open", "0") == "1" or _phase3_mode()


def _registered_clause():
    """An enrollment that counts as a registration. A class proposed by a teacher/admin that the student has not
    confirmed yet (confirm_status = 'pending') is only a proposal, not a registration."""
    return or_(enrollments.c.confirm_status.is_(None), enrollments.c.confirm_status == "accepted")


def _student_visible_clause(student_id, phase3):
    """Which classes a student may see: GĐ2 uses is_published; GĐ3 uses phase3_published
    (classes the student is already enrolled in always stay visible)."""
    if phase3:
        return or_(
            classes.c.phase3_published == 1,
            classes.c.id.in_(select(enrollments.c.class_id).where(enrollments.c.student_id == student_id)),
        )
    return classes.c.is_published == 1


@app.route("/student")
@student_required
def student_dashboard():
    student_id = session["user_id"]
    student_grade = session.get("grade")
    phase3_mode = _phase3_mode()

    with engine.connect() as conn:
        student_row = conn.execute(
            select(students).where(students.c.id == student_id)
        ).fetchone()

        published_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(
                _student_visible_clause(student_id, phase3_mode),
                classes.c.grade == student_grade,
            ))
            .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

        enrollment_counts = {}
        for c in published_classes:
            cnt = conn.execute(
                select(func.count()).where(enrollments.c.class_id == c.id)
            ).scalar()
            enrollment_counts[c.id] = cnt

        my_enrollments = conn.execute(
            select(enrollments.c.class_id, enrollments.c.attend_periods, enrollments.c.confirm_status)
            .where(enrollments.c.student_id == student_id)
        ).fetchall()
        my_class_ids = {row.class_id for row in my_enrollments}
        # proposals the student has not confirmed yet are not registrations (no timetable slot, no covered subject)
        registered_ids = {row.class_id for row in my_enrollments if row.confirm_status != "pending"}
        my_attend = {row.class_id: row.attend_periods for row in my_enrollments}

        student_schedule = {}
        my_attend_notes = {}
        for c in published_classes:
            if c.id in registered_ids:
                eff = sorted(_periods(c.start_session, c.duration, my_attend.get(c.id)))   # split attendance: only these periods
                partial = len(eff) < c.duration
                if partial:
                    my_attend_notes[c.id] = f"Chỉ học tiết {_fmt_periods(eff)} (học tách tiết)"
                for i, tiet in enumerate(eff):
                    key = f"{c.day_of_week}_{c.session_type}_{tiet}"
                    if i == 0:
                        student_schedule[key] = {"status": "start", "cls": c, "rowspan": len(eff), "partial": partial,
                                                 "note": my_attend_notes.get(c.id, ""), "short": f"T{_fmt_periods(eff)}"}
                    else:
                        student_schedule[key] = {"status": "blocked"}

    # Filter published_classes based on per-subject schedule enforcement
    with engine.connect() as _enf_conn:
        _enf_rows = _enf_conn.execute(
            select(subject_schedule_settings.c.subject)
            .where(subject_schedule_settings.c.schedule_enforced == 1)
        ).fetchall()
        _enforced = {r.subject for r in _enf_rows}
        if _enforced and student_row and student_row.class_name:
            _allowed_rows = _enf_conn.execute(
                select(
                    class_subject_slots.c.subject,
                    class_subject_slots.c.day_of_week,
                    class_subject_slots.c.session_type,
                    class_subject_slots.c.start_session,
                ).where(
                    class_subject_slots.c.class_name == student_row.class_name,
                    class_subject_slots.c.subject.in_(_enforced),
                )
            ).fetchall()
            _allowed_map: dict = {}
            for _r in _allowed_rows:
                _allowed_map.setdefault(_r.subject, set()).add(
                    (_r.day_of_week, _r.session_type, _r.start_session)
                )
            published_classes = [
                c for c in published_classes
                if (c.subject or "") not in _enforced
                or (c.day_of_week, c.session_type, c.start_session)
                    in _allowed_map.get(c.subject or "", set())
            ]

    student_reg_open    = get_setting("student_reg_open",    "0") == "1"
    supplement_reg_open = phase3_mode
    propose_only = _propose_only_mode()
    require_5_subjects  = get_setting("require_5_subjects",  "1") == "1" and not phase3_mode
    # Per-homeroom-class access for the open phase (GĐ2 → phase2_enabled, GĐ3 → phase3_enabled)
    phase2_allowed = True
    if student_reg_open or supplement_reg_open:
        with engine.connect() as conn:
            hroom = conn.execute(
                select(homeroom_classes.c.phase2_enabled, homeroom_classes.c.phase3_enabled)
                .where(homeroom_classes.c.class_name == student_row.class_name)
            ).fetchone()
            if hroom is not None:
                phase2_allowed = bool(hroom.phase3_enabled if supplement_reg_open else hroom.phase2_enabled)
    # GĐ3: subjects registered before the adjustment phase are hard-locked (cannot be cancelled);
    # with "Chỉ đề xuất" ON every registered subject is locked (students only answer proposals).
    locked_class_ids = set()
    if supplement_reg_open:
        with engine.connect() as conn:
            _lq = (select(enrollments.c.class_id)
                   .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id))
                   .where(enrollments.c.student_id == student_id))
            if not propose_only:
                # locked: registered before GĐ3, or the class is not open in GĐ3
                _lq = _lq.where(or_(enrollments.c.phase3_added == 0, classes.c.phase3_published != 1))
            locked_class_ids = {r.class_id for r in conn.execute(_lq).fetchall()}
    needs_email = (
        get_setting("require_email_check", "0") == "1"
        and not phase3_mode
        and not (student_row.email or "").strip()
    )
    # Required = all distinct subjects available for this grade
    required_subjects = sorted({
        c.subject_group or c.subject or ""
        for c in published_classes if (c.subject_group or c.subject)
    })
    # Covered = subjects the student already has at least 1 enrollment for
    covered_subjects = {
        c.subject_group or c.subject or ""
        for c in published_classes
        if c.id in registered_ids and (c.subject_group or c.subject)
    }
    with engine.connect() as conn:
        pending_confirms = conn.execute(
            select(classes.c.id.label("class_id"), classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type,
                   classes.c.start_session, classes.c.duration, classes.c.location,
                   teachers.c.full_name.label("teacher_name"), teachers.c.subject_group,
                   enrollments.c.enrolled_at, enrollments.c.proposed_by_teacher_id,
                   _gv.c.full_name.label("proposer_name"))
            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                         .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
                         .outerjoin(_gv, _gv.c.id == enrollments.c.proposed_by_teacher_id))
            .where(and_(enrollments.c.student_id == student_id, enrollments.c.confirm_status == "pending"))
            .order_by(classes.c.day_of_week, classes.c.start_session)
        ).fetchall()
    return render_template(
        "student/dashboard.html",
        student=student_row,
        pending_confirms=pending_confirms,
        published_classes=published_classes,
        enrollment_counts=enrollment_counts,
        my_class_ids=my_class_ids,
        student_schedule=student_schedule,
        my_attend_notes=my_attend_notes,
        student_reg_open=student_reg_open,
        supplement_reg_open=supplement_reg_open,
        propose_only=propose_only,
        confirm_open=_proposal_confirm_open(),
        locked_class_ids=locked_class_ids,
        require_5_subjects=require_5_subjects,
        needs_email=needs_email,
        required_subjects=required_subjects,
        covered_subjects=list(covered_subjects),
        day_name=day_name,
        session_label=session_label,
        phase2_allowed=phase2_allowed,
        reg_locked=bool(student_row.reg_locked if student_row and hasattr(student_row, 'reg_locked') and student_row.reg_locked else 0),
    )


def _build_schedule_wb(title, subtitle, slots):
    """Build openpyxl timetable workbook. slots: list of dicts with day/session/start/duration/line1/line2/line3"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="CBD5E1")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    days       = [2, 3, 4, 5, 6, 7]
    day_labels = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"]

    lookup = {}
    for s in slots:
        for i in range(s['duration']):
            lookup[(s['day'], s['session'], s['start'] + i)] = (s, i == 0)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Thời khoá biểu"

    # Title row
    ws.merge_cells("A1:G1")
    c = ws["A1"]; c.value = title
    c.font = Font(bold=True, size=13, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="065F46")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Subtitle row
    ws.merge_cells("A2:G2")
    c = ws["A2"]; c.value = subtitle
    c.font = Font(size=10, color="065F46", italic=True)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # Day-header row
    c = ws.cell(row=3, column=1, value="")
    c.fill = PatternFill("solid", fgColor="F8FAFC"); c.border = bdr
    hfill = PatternFill("solid", fgColor="10B981")
    hfont = Font(bold=True, color="FFFFFF", size=10)
    for ci, (_, dl) in enumerate(zip(days, day_labels), 2):
        cell = ws.cell(row=3, column=ci, value=dl)
        cell.font = hfont; cell.fill = hfill; cell.border = bdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 24

    cur = 4
    for sess_type, sess_label, sess_color in [
        ("morning",   "BUỔI SÁNG",  "C2410C"),
        ("afternoon", "BUỔI CHIỀU", "1D4ED8"),
    ]:
        ws.merge_cells(f"A{cur}:G{cur}")
        dc = ws[f"A{cur}"]; dc.value = sess_label
        dc.font = Font(bold=True, size=10, color="FFFFFF")
        dc.fill = PatternFill("solid", fgColor=sess_color)
        dc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[cur].height = 20
        cur += 1

        for tiet in range(1, MAX_TIET + 1):
            lc = ws.cell(row=cur, column=1, value=f"Tiết {tiet}")
            lc.font = Font(size=9, color="64748B")
            lc.alignment = Alignment(horizontal="center", vertical="center")
            lc.fill = PatternFill("solid", fgColor="F8FAFC"); lc.border = bdr
            ws.row_dimensions[cur].height = 48

            for ci, d in enumerate(days, 2):
                key = (d, sess_type, tiet)
                col_l = get_column_letter(ci)
                if key in lookup:
                    sl, is_first = lookup[key]
                    if is_first:
                        lines = [sl['line1'], sl['line2']] + ([f"📍 {sl['line3']}"] if sl['line3'] else [])
                        cell = ws.cell(row=cur, column=ci, value="\n".join(lines))
                        cell.font = Font(bold=True, size=9, color="065F46")
                        cell.fill = PatternFill("solid", fgColor="DCFCE7")
                        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
                        cell.border = bdr
                        if sl['duration'] > 1 and tiet == sl['start']:
                            ws.merge_cells(f"{col_l}{cur}:{col_l}{cur + sl['duration'] - 1}")
                else:
                    cell = ws.cell(row=cur, column=ci)
                    cell.fill = PatternFill("solid", fgColor="F8FAFC"); cell.border = bdr
            cur += 1

    ws.column_dimensions["A"].width = 9
    for ci in range(2, 8):
        ws.column_dimensions[get_column_letter(ci)].width = 18
    ws.freeze_panes = "B4"
    return wb


def _build_schedule_docx(title, subtitle, slots):
    """Build python-docx timetable. Returns BytesIO."""
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
    except ImportError:
        return None

    def _cell_bg(cell, hex_color):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), hex_color); shd.set(qn('w:val'), 'clear')
        tcPr.append(shd)

    def _cell_text(cell, text, bold=False, sz=9, color='000000', center=True):
        for p in cell.paragraphs:
            for r in p.runs: p._element.remove(r._element)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
        run = para.add_run(text)
        run.bold = bold; run.font.size = Pt(sz)
        run.font.color.rgb = RGBColor.from_string(color)

    lookup = {}
    for s in slots:
        for i in range(s['duration']):
            lookup[(s['day'], s['session'], s['start'] + i)] = (s, i == 0)

    days       = [2, 3, 4, 5, 6, 7]
    day_labels = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"]

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(29.7); sec.page_height = Cm(21)
    sec.left_margin = sec.right_margin = Cm(1.5)
    sec.top_margin  = sec.bottom_margin = Cm(1.5)
    sec.orientation = 1  # landscape

    h = doc.add_heading(title, level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph(subtitle)
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Table: (2 + 2×MAX_TIET) rows × 7 cols
    ROW_HEADER = 0
    ROW_MORN   = 1
    TIETS_MORN = list(range(2, 2 + MAX_TIET))                 # rows for morning tiets
    ROW_AFT    = 2 + MAX_TIET
    TIETS_AFT  = list(range(ROW_AFT + 1, ROW_AFT + 1 + MAX_TIET))  # rows for afternoon tiets

    tbl = doc.add_table(rows=ROW_AFT + 1 + MAX_TIET, cols=7)
    tbl.style = 'Table Grid'

    # Header row
    _cell_bg(tbl.cell(ROW_HEADER, 0), 'F8FAFC')
    _cell_text(tbl.cell(ROW_HEADER, 0), '', sz=9)
    for ci, dl in enumerate(day_labels, 1):
        _cell_bg(tbl.cell(ROW_HEADER, ci), '10B981')
        _cell_text(tbl.cell(ROW_HEADER, ci), dl, bold=True, sz=9, color='FFFFFF')

    # Session dividers
    for ri, (label, color) in [(ROW_MORN, ("BUỔI SÁNG", 'C2410C')), (ROW_AFT, ("BUỔI CHIỀU", '1D4ED8'))]:
        merged = tbl.cell(ri, 0).merge(tbl.cell(ri, 6))
        _cell_bg(merged, color)
        _cell_text(merged, label, bold=True, sz=10, color='FFFFFF')

    # Tiet rows
    for sess_type, tiet_rows in [("morning", TIETS_MORN), ("afternoon", TIETS_AFT)]:
        for ti, ri in enumerate(tiet_rows):
            tiet = ti + 1
            _cell_bg(tbl.cell(ri, 0), 'F8FAFC')
            _cell_text(tbl.cell(ri, 0), f'Tiết {tiet}', sz=9, color='64748B')
            for ci, d in enumerate(days, 1):
                key = (d, sess_type, tiet)
                if key in lookup:
                    sl, is_first = lookup[key]
                    if is_first:
                        lines = [sl['line1'], sl['line2']] + ([f"📍 {sl['line3']}"] if sl['line3'] else [])
                        dur = sl['duration']
                        if dur > 1:
                            end_ri = ri + dur - 1
                            cell = tbl.cell(ri, ci).merge(tbl.cell(end_ri, ci))
                        else:
                            cell = tbl.cell(ri, ci)
                        _cell_bg(cell, 'DCFCE7')
                        _cell_text(cell, "\n".join(lines), bold=True, sz=8, color='065F46')
                    # else: covered by merge
                else:
                    _cell_bg(tbl.cell(ri, ci), 'F8FAFC')

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


@app.route("/student/export-schedule")
@student_required
def student_export_schedule():
    fmt = request.args.get('fmt', 'xlsx')
    student_id = session["user_id"]
    with engine.connect() as conn:
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        enrolled = conn.execute(
            select(classes, enrollments.c.attend_periods, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .join(enrollments, classes.c.id == enrollments.c.class_id)
            .where(and_(enrollments.c.student_id == student_id, _registered_clause()))
            .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

    def _stu_slot(c):
        eff = sorted(_periods(c.start_session, c.duration or 1, c.attend_periods))
        return {'day': c.day_of_week, 'session': c.session_type, 'start': eff[0], 'duration': len(eff),
                'line1': (c.subject or c.subject_group or '—') + (f"\nChuyên đề: {c.chuyen_de}" if c.chuyen_de else ''),
                'line2': _name_fmt(c.teacher_name),
                'line3': f"Chỉ học tiết {_fmt_periods(eff)} (học tách tiết)" if len(eff) < (c.duration or 1) else ''}
    slots = [_stu_slot(c) for c in enrolled]
    title    = "THỜI KHOÁ BIỂU"
    subtitle = f"{_name_fmt(st.full_name)} — Lớp {st.class_name}"
    slug     = st.cccd

    if fmt == 'xlsx':
        wb  = _build_schedule_wb(title, subtitle, slots)
        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"tkb_{slug}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    elif fmt == 'docx':
        buf = _build_schedule_docx(title, subtitle, slots)
        if not buf:
            flash("Lỗi tạo file DOCX.", "error"); return redirect(url_for("student_dashboard"))
        return send_file(buf, as_attachment=True, download_name=f"tkb_{slug}.docx",
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    return "Định dạng không hỗ trợ", 400


@app.route("/teacher/export-schedule")
@teacher_required
def teacher_export_schedule():
    fmt = request.args.get('fmt', 'xlsx')
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        tv = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        tclasses = conn.execute(
            select(classes).where(classes.c.teacher_id == teacher_id)
            .order_by(classes.c.grade, classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

    slots = [{'day': c.day_of_week, 'session': c.session_type, 'start': c.start_session,
               'duration': c.duration or 1, 'line1': tv.subject_group or '—',
               'line2': f"Khối {c.grade}" + (f" · CĐ: {c.chuyen_de}" if c.chuyen_de else ''), 'line3': c.location or ''}
             for c in tclasses]
    title    = "THỜI KHOÁ BIỂU GIẢNG DẠY"
    subtitle = f"{_name_fmt(tv.full_name)} — {tv.subject_group}"
    slug     = tv.cccd if hasattr(tv, 'cccd') else str(teacher_id)

    if fmt == 'xlsx':
        wb  = _build_schedule_wb(title, subtitle, slots)
        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"tkb_{slug}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    elif fmt == 'docx':
        buf = _build_schedule_docx(title, subtitle, slots)
        if not buf:
            flash("Lỗi tạo file DOCX.", "error"); return redirect(url_for("teacher_dashboard"))
        return send_file(buf, as_attachment=True, download_name=f"tkb_{slug}.docx",
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    return "Định dạng không hỗ trợ", 400


@app.route("/student/enroll", methods=["POST"])
@student_required
def student_enroll():
    reg_open = get_setting("student_reg_open", "0") == "1"
    suppl_open = get_setting("supplement_reg_open", "0") == "1"
    if not reg_open and not suppl_open:
        return jsonify(ok=False, error="Chưa mở đăng ký.")
    phase3 = suppl_open and not reg_open
    if phase3 and get_setting("propose_only", "0") == "1":
        return jsonify(ok=False, error="Hiện chỉ cho phép giáo viên chủ nhiệm đề xuất, học sinh không thể tự đăng ký.")
    # Per-homeroom-class access gate (GĐ2 → phase2_enabled, GĐ3 → phase3_enabled)
    student_id_check = session.get("user_id")
    with engine.connect() as conn:
        st = conn.execute(select(students.c.class_name).where(students.c.id == student_id_check)).fetchone()
        if st:
            hroom = conn.execute(
                select(homeroom_classes.c.phase2_enabled, homeroom_classes.c.phase3_enabled)
                .where(homeroom_classes.c.class_name == st.class_name)
            ).fetchone()
            if hroom is not None:
                if phase3 and not hroom.phase3_enabled:
                    return jsonify(ok=False, error="Lớp của bạn chưa được mở khoá để hiệu chỉnh môn học (giai đoạn 3).")
                if not phase3 and not hroom.phase2_enabled:
                    return jsonify(ok=False, error="Lớp của bạn chưa được mở khoá để đăng ký giai đoạn 2.")

    with engine.connect() as conn:
        _st_lock = conn.execute(
            select(students.c.reg_locked).where(students.c.id == session.get("user_id"))
        ).fetchone()
        if _st_lock and _st_lock.reg_locked:
            return jsonify(ok=False, error="Tài khoản của bạn đang bị khoá đăng ký. Vui lòng liên hệ nhà trường.")

    data = request.get_json(force=True)
    student_id = session["user_id"]
    student_grade = session.get("grade")

    try:
        class_id = int(data["class_id"])
    except (KeyError, ValueError, TypeError):
        return jsonify(ok=False, error="Dữ liệu không hợp lệ.")

    with engine.connect() as conn:
        cls = conn.execute(
            select(classes).where(classes.c.id == class_id)
        ).fetchone()

        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        if not (cls.phase3_published if phase3 else cls.is_published):
            return jsonify(ok=False, error="Lớp chưa được mở đăng ký.")
        if cls.grade != student_grade:
            return jsonify(ok=False, error="Lớp không thuộc khối của bạn.")

        # Check already enrolled
        existing = conn.execute(
            select(enrollments).where(
                and_(enrollments.c.student_id == student_id,
                     enrollments.c.class_id == class_id)
            )
        ).fetchone()
        if existing:
            return jsonify(ok=False, error="Bạn đã đăng ký lớp này rồi.")

        # One class per subject. GĐ2: only when require_5_subjects is ON and allow_multi_class OFF.
        # GĐ3: governed solely by its own "Đăng ký thêm giờ" switch.
        if phase3:
            one_per_subject = get_setting("p3_allow_multi_class", "1") != "1"
        else:
            one_per_subject = get_setting("require_5_subjects", "1") == "1" and get_setting("allow_multi_class", "1") != "1"
        if one_per_subject:
            cls_group = conn.execute(
                select(teachers.c.subject_group).where(teachers.c.id == cls.teacher_id)
            ).scalar()
            this_subject = cls.subject or cls_group or ""
            if this_subject:
                dup = conn.execute(
                    select(classes.c.id)
                    .select_from(
                        enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                        .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
                    )
                    .where(and_(
                        enrollments.c.student_id == student_id,
                        func.coalesce(classes.c.subject, teachers.c.subject_group, "") == this_subject,
                    ))
                ).fetchone()
                if dup:
                    return jsonify(
                        ok=False,
                        error=f"Bạn đã đăng ký 1 lớp môn {this_subject} rồi. Hiện không cho phép đăng ký thêm giờ cho cùng 1 môn.",
                    )

        # Check capacity
        if cls.max_capacity is not None:
            cnt = conn.execute(
                select(func.count()).where(enrollments.c.class_id == class_id)
            ).scalar()
            if cnt >= cls.max_capacity:
                return jsonify(ok=False, error="Lớp đã đầy.")

    # Check time conflict (outside lock — read-only, OK to be slightly stale)
    conflict = _time_conflict(student_id, {
        "id": cls.id,
        "day_of_week": cls.day_of_week,
        "session_type": cls.session_type,
        "start_session": cls.start_session,
        "duration": cls.duration,
    })
    if conflict:
        with engine.connect() as conn:
            conflict_info = conn.execute(
                select(
                    classes.c.subject,
                    classes.c.chuyen_de,
                    classes.c.day_of_week,
                    classes.c.session_type,
                    classes.c.start_session,
                    classes.c.duration,
                    teachers.c.full_name.label("teacher_name"),
                    teachers.c.subject_group,
                )
                .join(teachers, classes.c.teacher_id == teachers.c.id)
                .where(classes.c.id == conflict.id)
            ).fetchone()
        subject = (conflict_info.subject or conflict_info.subject_group) if conflict_info else f"Lớp {conflict.id}"
        if conflict_info and conflict_info.chuyen_de:
            subject += f" (chuyên đề: {conflict_info.chuyen_de})"
        teacher = conflict_info.teacher_name if conflict_info else ""
        return jsonify(
            ok=False,
            error=f"Lịch của bạn đã bị trùng với môn {subject}.",
            conflict_subject=subject,
            conflict_teacher=teacher,
            conflict_schedule=session_label(
                conflict_info.session_type,
                conflict_info.start_session,
                conflict_info.duration,
            ) + f" – {day_name(conflict_info.day_of_week)}" if conflict_info else "",
        )

    # Per-class lock: prevent race condition on capacity check + insert
    try:
        with _get_class_lock(class_id):
            with engine.begin() as conn:
                # Re-check capacity inside lock to avoid over-enrollment
                if cls.max_capacity is not None:
                    cnt = conn.execute(
                        select(func.count()).where(enrollments.c.class_id == class_id)
                    ).scalar()
                    if cnt >= cls.max_capacity:
                        return jsonify(ok=False, error="Lớp đã đầy.")
                # Re-check already enrolled (guard against double-submit)
                already = conn.execute(
                    select(enrollments.c.id).where(
                        and_(enrollments.c.student_id == student_id,
                             enrollments.c.class_id == class_id)
                    )
                ).fetchone()
                if already:
                    return jsonify(ok=False, error="Bạn đã đăng ký lớp này rồi.")
                ts = now_vn()
                conn.execute(
                    insert(enrollments).values(
                        student_id=student_id,
                        class_id=class_id,
                        enrolled_at=ts,
                        phase3_added=1 if phase3 else 0,
                    )
                )
                conn.execute(insert(student_enroll_log).values(
                    student_id=student_id, class_id=class_id, action='A', ts=ts
                ))
    except IntegrityError:
        # Two requests raced (e.g. double click across workers); the DB unique index kept only one row
        return jsonify(ok=False, error="Bạn đã đăng ký lớp này rồi.")
    with engine.connect() as conn:
        covered = _student_covered_subjects(conn, student_id, student_grade)

    return jsonify(ok=True, covered_subjects=covered)


def _student_covered_subjects(conn, student_id, student_grade):
    """Return list of subject_group values the student has ≥1 enrollment in."""
    rows = conn.execute(
        select(teachers.c.subject_group)
        .join(classes, classes.c.teacher_id == teachers.c.id)
        .join(enrollments, enrollments.c.class_id == classes.c.id)
        .where(and_(
            enrollments.c.student_id == student_id,
            classes.c.grade == student_grade,
            _registered_clause(),
            _student_visible_clause(student_id, _phase3_mode()),
        ))
    ).fetchall()
    return list({r.subject_group for r in rows if r.subject_group})


@app.route("/student/confirm/<int:class_id>", methods=["POST"])
@student_required
def student_confirm_class(class_id):
    """Student answers an admin-added registration: accept ("Tham gia") or decline ("Không tham gia")."""
    action = (request.get_json(silent=True) or {}).get("action")
    if action not in ("accept", "decline"):
        return jsonify(ok=False, error="Yêu cầu không hợp lệ."), 400
    if not _proposal_confirm_open():
        return jsonify(ok=False, error="Hiện chưa trong thời gian xác nhận (Giai đoạn 2 và 3 đang đóng).")
    student_id = session["user_id"]
    with engine.begin() as conn:
        row = conn.execute(
            select(enrollments.c.id, enrollments.c.proposed_by_teacher_id).where(and_(
                enrollments.c.student_id == student_id, enrollments.c.class_id == class_id,
                enrollments.c.confirm_status == "pending"))
        ).fetchone()
        if not row:
            return jsonify(ok=False, error="Không có yêu cầu xác nhận cho lớp này (có thể đã được xử lý).")
        ts = now_vn()
        if action == "accept":
            conn.execute(update(enrollments).where(enrollments.c.id == row.id)
                         .values(confirm_status="accepted", confirm_at=ts))
        else:
            conn.execute(delete(enrollments).where(enrollments.c.id == row.id))
        conn.execute(insert(student_enroll_log).values(
            student_id=student_id, class_id=class_id, action="Y" if action == "accept" else "N", ts=ts,
            note=f"gvcn:{row.proposed_by_teacher_id}" if row.proposed_by_teacher_id else "admin"))
    _bump()
    return jsonify(ok=True, action=action)


@app.route("/student/enroll/<int:class_id>", methods=["DELETE"])
@student_required
def student_cancel_enroll(class_id):
    reg_open   = get_setting("student_reg_open",   "0") == "1"
    suppl_open = get_setting("supplement_reg_open", "0") == "1"
    if not reg_open and not suppl_open:
        return jsonify(ok=False, error="Đăng ký đã đóng.")
    student_id   = session["user_id"]
    student_grade = session.get("grade")
    phase3_now = suppl_open and not reg_open
    with engine.connect() as conn:
        # Same gates as enrolling: per-homeroom-class phase switch and account lock
        st = conn.execute(select(students.c.class_name, students.c.reg_locked)
                          .where(students.c.id == student_id)).fetchone()
        if st:
            if st.reg_locked:
                return jsonify(ok=False, error="Tài khoản của bạn đang bị khoá đăng ký. Vui lòng liên hệ nhà trường.")
            hroom = conn.execute(
                select(homeroom_classes.c.phase2_enabled, homeroom_classes.c.phase3_enabled)
                .where(homeroom_classes.c.class_name == st.class_name)
            ).fetchone()
            if hroom is not None and not (hroom.phase3_enabled if phase3_now else hroom.phase2_enabled):
                return jsonify(ok=False, error="Lớp của bạn chưa được mở khoá cho giai đoạn này nên không thể huỷ môn.")
        # GĐ3: only subjects added during this phase can be cancelled; earlier ones (GĐ2) are hard-locked.
        # With "Chỉ đề xuất" ON students cannot cancel anything themselves.
        if suppl_open and not reg_open:
            if get_setting("propose_only", "0") == "1":
                return jsonify(ok=False, error="Hiện chỉ cho phép giáo viên chủ nhiệm đề xuất, học sinh không thể tự huỷ môn.")
            row = conn.execute(
                select(enrollments.c.phase3_added, classes.c.phase3_published)
                .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id))
                .where(and_(enrollments.c.student_id == student_id, enrollments.c.class_id == class_id))
            ).fetchone()
            if row and not row.phase3_added:
                return jsonify(ok=False, error="Môn này đã đăng ký từ trước nên bị khoá trong giai đoạn hiệu chỉnh, không thể huỷ.")
            if row and not row.phase3_published:
                return jsonify(ok=False, error="Lớp này hiện không mở trong giai đoạn hiệu chỉnh nên không thể huỷ.")
        pend = conn.execute(select(enrollments.c.proposed_by_teacher_id).where(and_(
            enrollments.c.student_id == student_id, enrollments.c.class_id == class_id,
            enrollments.c.confirm_status == "pending"))).fetchone()
        conn.execute(
            delete(enrollments).where(
                and_(enrollments.c.student_id == student_id,
                     enrollments.c.class_id == class_id)
            )
        )
        if pend is not None:      # cancelling an unanswered proposal counts as "Không tham gia"
            conn.execute(insert(student_enroll_log).values(
                student_id=student_id, class_id=class_id, action='N', ts=now_vn(),
                note=f"gvcn:{pend.proposed_by_teacher_id}" if pend.proposed_by_teacher_id else "admin"))
        else:
            conn.execute(insert(student_enroll_log).values(
                student_id=student_id, class_id=class_id, action='D', ts=now_vn(), note="student"
            ))
        conn.commit()
        covered = _student_covered_subjects(conn, student_id, student_grade)
    if pend is not None:
        _bump()
    return jsonify(ok=True, covered_subjects=covered)


@app.route("/api/class-counts")
def api_class_counts():
    is_admin = session.get("is_admin") is True
    user_type = session.get("user_type")
    if not is_admin and not user_type:
        return jsonify({}), 401

    if is_admin:
        cache_key = "admin"
    elif user_type == "student":
        cache_key = f"student:{session.get('grade')}:{'p3' if _phase3_mode() else 'p2'}"
    elif user_type == "teacher":
        cache_key = f"teacher:{session.get('user_id')}"
    else:
        return jsonify({})

    cached = _counts_cache_get(cache_key)
    if cached is not None:
        return jsonify(cached)

    with engine.connect() as conn:
        if is_admin:
            where_clause = or_(classes.c.is_published == 1, classes.c.phase3_published == 1)
        elif user_type == "student":
            where_clause = and_(
                or_(classes.c.is_published == 1, classes.c.phase3_published == 1)
                if _phase3_mode() else classes.c.is_published == 1,
                classes.c.grade == session.get("grade"),
            )
        else:
            where_clause = classes.c.teacher_id == session.get("user_id")

        # Single query: join enrollments and GROUP BY to avoid N+1
        rows = conn.execute(
            select(
                classes.c.id,
                classes.c.location,
                classes.c.max_capacity,
                func.count(enrollments.c.id).label("cnt"),
            )
            .outerjoin(enrollments, classes.c.id == enrollments.c.class_id)
            .where(where_clause)
            .group_by(classes.c.id, classes.c.location, classes.c.max_capacity)
        ).fetchall()

    counts = {
        str(r.id): {
            "count": r.cnt,
            "location": r.location or "",
            "max_capacity": r.max_capacity,
        }
        for r in rows
    }
    _counts_cache_set(cache_key, counts)
    return jsonify(counts)

# ---------------------------------------------------------------------------
# Admin routes
# ---------------------------------------------------------------------------

@app.route("/admin/login", methods=["GET"])
def admin_login_page():
    return render_template("admin/login.html")


@app.route("/admin/login", methods=["POST"])
def admin_login():
    password = request.form.get("password", "")
    admin_pw = get_setting("admin_password", "Admin@123")
    if password == admin_pw:
        session["is_admin"] = True
        return redirect(url_for("admin_index"))
    flash("Sai mật khẩu.", "error")
    return redirect(url_for("admin_login_page"))


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    session.pop("is_admin", None)
    return redirect(url_for("admin_login_page"))


@app.route("/admin/seed-data", methods=["POST"])
@admin_required
def admin_seed_data():
    try:
        with engine.connect() as conn:
            # Clear all data first so reseed always works
            for tbl in ("enrollments", "student_enroll_log", "teacher_class_log", "classes", "students", "teachers", "rooms"):
                conn.execute(text(f"DELETE FROM {tbl}"))
            # Reset PG sequences to 0 before re-seeding explicit IDs
            if not DATABASE_URL.startswith("sqlite"):
                for tbl in ("teachers", "students", "classes", "enrollments"):
                    conn.execute(text(
                        f"SELECT setval(pg_get_serial_sequence('{tbl}', 'id'), 1, false)"
                    ))
            conn.commit()
            _seed_sample_data(conn)
        return jsonify(ok=True, message="Đã tạo dữ liệu mẫu thành công: 8 giáo viên, 14 học sinh, 19 lớp học, 13 đăng ký, 46 phòng.")
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500


@app.route("/admin/rooms/upload", methods=["POST"])
@admin_required
def admin_rooms_upload():
    f = request.files.get("file")
    if not f:
        return jsonify(ok=False, error="Không có file.")
    try:
        import openpyxl as _openpyxl
        wb = _openpyxl.load_workbook(f, data_only=True)
        ws = wb.active
        headers = [str(c.value or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1))]
        name_col = None
        for i, h in enumerate(headers):
            if "PHÒNG" in h.upper() or "TÊN" in h.upper():
                name_col = i
                break
        if name_col is None:
            return jsonify(ok=False, error="Không tìm thấy cột tên phòng.")
        added = skipped = 0
        with engine.connect() as conn:
            for row in ws.iter_rows(min_row=2, values_only=True):
                name = str(row[name_col] or "").strip()
                if not name:
                    continue
                try:
                    conn.execute(insert(rooms).values(name=name))
                    conn.commit()
                    added += 1
                except Exception:
                    conn.rollback()
                    skipped += 1
        return jsonify(ok=True, added=added, skipped=skipped)
    except Exception as e:
        return jsonify(ok=False, error=str(e))


@app.route("/admin/rooms/clear", methods=["POST"])
@admin_required
def admin_rooms_clear():
    with engine.connect() as conn:
        conn.execute(text("DELETE FROM rooms"))
        conn.execute(text("DELETE FROM room_external_busy"))
        conn.execute(text("DELETE FROM room_grade_slots"))
        conn.commit()
    return jsonify(ok=True)


@app.route("/admin/rooms/delete", methods=["POST"])
@admin_required
def admin_rooms_delete_one():
    room_name = (request.get_json(force=True).get("room_name") or "").strip()
    if not room_name:
        return jsonify(ok=False, error="Thiếu tên phòng.")
    with engine.begin() as conn:
        conn.execute(text("DELETE FROM rooms WHERE name = :n"), {"n": room_name})
        conn.execute(
            delete(room_external_busy).where(room_external_busy.c.room_name == room_name)
        )
    _bump(event_type="schedule")
    return jsonify(ok=True)


# Header columns in the busy-rooms Excel (cols 4-15, 1-indexed):
# Sáng T2, Sáng T3, Sáng T4, Sáng T5, Sáng T6, Sáng T7,
# Chiều T2, Chiều T3, Chiều T4, Chiều T5, Chiều T6, Chiều T7
_BUSY_COL_MAP = [
    ("morning", 2), ("morning", 3), ("morning", 4),
    ("morning", 5), ("morning", 6), ("morning", 7),
    ("afternoon", 2), ("afternoon", 3), ("afternoon", 4),
    ("afternoon", 5), ("afternoon", 6), ("afternoon", 7),
]


@app.route("/admin/rooms/busy-upload", methods=["POST"])
@admin_required
def admin_rooms_busy_upload():
    f = request.files.get("file")
    if not f:
        return jsonify(ok=False, error="Không có file"), 400
    try:
        import openpyxl, io
        wb = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=True)
        ws = wb.active

        # Detect column mapping from header row
        # Find which columns correspond to the 12 sessions
        header = [str(c).strip() if c else "" for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        # Map column index → (session_type, day_of_week)
        # Try to detect from header, fallback to fixed positions
        col_map = {}  # 0-indexed col → (session_type, day)
        for ci, h in enumerate(header):
            h_low = h.lower()
            ses = "morning" if "sáng" in h_low or "sang" in h_low else \
                  "afternoon" if "chiều" in h_low or "chieu" in h_low else None
            for dow, kw in [(2, "2"), (3, "3"), (4, "4"), (5, "5"), (6, "6"), (7, "7")]:
                if kw in h:
                    if ses:
                        col_map[ci] = (ses, dow)
                    break

        # Tiết column: auto-detected from the header (also accepts old files that still have a "Kt xung đột" column)
        conflict_col = None
        tiet_col = 2  # default: col C (index 2)
        for ci, h in enumerate(header):
            hl = h.lower()
            if any(k in hl for k in ("xung đột", "xung dot", "conflict", "kt xung", "kt.xung")):
                conflict_col = ci          # ignored now; only used to locate the day columns of old files
            if "tiết" in hl or "tiet" in hl:
                tiet_col = ci

        # Fallback: if header detection fails, use fixed col positions
        if len(col_map) < 12:
            # Old file with the extra "Kt xung đột" column: sessions at cols 4-15; otherwise cols 3-14
            offset = 4 if conflict_col is not None else 3
            col_map = {offset + i: v for i, v in enumerate(_BUSY_COL_MAP)}

        added = 0
        current_room = None
        rows_data = list(ws.iter_rows(min_row=2, values_only=True))
        seen_rooms = []

        def _is_busy_mark(raw):
            """A cell is either free (blank) or busy. 'x' (or any other text) = busy.
            Old grade marks such as '10' / '10-11' meant 'only these grades are free' → now simply free."""
            s_ = str(raw).strip().lower()
            if not s_ or s_ == "none":
                return False
            return not re.fullmatch(r"[\d\s,\-–]+", s_)

        with engine.begin() as conn:
            conn.execute(text("DELETE FROM room_external_busy"))
            conn.execute(text("DELETE FROM room_grade_slots"))
            for row in rows_data:
                # Column B (index 1) = room name
                if row[1] and str(row[1]).strip():
                    current_room = str(row[1]).strip()
                    if current_room not in seen_rooms:
                        seen_rooms.append(current_room)
                # tiết column (auto-detected or fallback)
                tiet_val = row[tiet_col] if tiet_col < len(row) else None
                if not current_room or not tiet_val:
                    continue
                try:
                    tiet = int(tiet_val)
                except (ValueError, TypeError):
                    continue
                if tiet not in range(1, MAX_TIET + 1):
                    continue

                for ci, (ses, dow) in col_map.items():
                    raw = row[ci] if ci < len(row) else None
                    if raw is None or not _is_busy_mark(raw):
                        continue           # blank → phòng rảnh
                    conn.execute(insert(room_external_busy).values(
                        room_name=current_room, day_of_week=dow, session_type=ses, tiet=tiet,
                    ))
                    added += 1

            # Sync room names into the rooms table
            for rn in seen_rooms:
                conn.execute(text(
                    "INSERT INTO rooms (name, conflict_check) VALUES (:n, 1) "
                    "ON CONFLICT (name) DO UPDATE SET conflict_check=1"
                ), {"n": rn})

        _bump(event_type="schedule")
        return jsonify(ok=True, added=added, rooms_synced=len(seen_rooms))
    except Exception as e:
        return jsonify(ok=False, error=str(e))


@app.route("/admin/rooms/busy-clear", methods=["POST"])
@admin_required
def admin_rooms_busy_clear():
    with engine.begin() as conn:
        conn.execute(text("DELETE FROM room_external_busy"))
        conn.execute(text("DELETE FROM room_grade_slots"))
    return jsonify(ok=True)


@app.route("/admin/rooms/schedule")
@admin_required
def admin_rooms_schedule():
    """Room schedule editor data: the rooms and, per room, the busy (room, day, session, tiết) cells. Everything else is free."""
    with engine.connect() as conn:
        all_rooms = [r.name for r in conn.execute(select(rooms).order_by(rooms.c.name)).fetchall()]
        busy_rows = conn.execute(select(room_external_busy)).fetchall()
    busy_map = {}
    for r in busy_rows:
        busy_map.setdefault(r.room_name, []).append(f"{r.day_of_week}_{r.session_type}_{r.tiet}")
    return jsonify(rooms=all_rooms, busy=busy_map)


@app.route("/admin/rooms/schedule", methods=["POST"])
@admin_required
def admin_rooms_schedule_save():
    data = request.get_json(force=True)
    room_list = [str(r).strip() for r in data.get("rooms", []) if str(r).strip()]
    busy_map  = data.get("busy", {})
    VALID_SESS = ("morning", "afternoon")
    VALID_TIET = tuple(range(1, MAX_TIET + 1))
    with engine.begin() as conn:
        conn.execute(text("DELETE FROM rooms"))
        conn.execute(text("DELETE FROM room_external_busy"))
        conn.execute(text("DELETE FROM room_grade_slots"))        # legacy per-grade restrictions no longer exist
        for rn in room_list:
            conn.execute(text("INSERT INTO rooms (name, conflict_check) VALUES (:n, 1)"), {"n": rn})
            for key in busy_map.get(rn, []):
                parts = key.split("_", 2)
                if len(parts) != 3:
                    continue
                try:
                    dow, ses, tiet = int(parts[0]), parts[1], int(parts[2])
                except ValueError:
                    continue
                if dow not in range(2, 8) or ses not in VALID_SESS or tiet not in VALID_TIET:
                    continue
                conn.execute(insert(room_external_busy).values(
                    room_name=rn, day_of_week=dow, session_type=ses, tiet=tiet,
                ))
    _bump(event_type="schedule")
    return jsonify(ok=True)


@app.route("/admin/rooms/busy-set", methods=["POST"])
@admin_required
def admin_rooms_busy_set():
    """Mark single cells of the room schedule busy / free: {"changes": [{room, day, session, tiet, busy}]}.
    A cell is only ever busy or free. A cell that already hosts a class cannot be made busy (remove the class's room first)."""
    data = request.get_json(force=True, silent=True) or {}
    changes = data.get("changes")
    if not isinstance(changes, list) or not changes:
        return jsonify(ok=False, error="Không có thay đổi nào.")
    if len(changes) > 600:
        return jsonify(ok=False, error="Quá nhiều ô cùng lúc.")
    applied = {"busy": 0, "free": 0}
    rejected, touched = [], {}
    with engine.begin() as conn:
        room_names = {r.name for r in conn.execute(select(rooms.c.name)).fetchall()}
        for ch in changes:
            try:
                room, dow, ses, tiet, busy = str(ch["room"]), int(ch["day"]), ch["session"], int(ch["tiet"]), bool(ch["busy"])
            except (KeyError, TypeError, ValueError):
                continue
            if room not in room_names or dow not in range(2, 8) or ses not in ("morning", "afternoon") or tiet not in range(1, MAX_TIET + 1):
                continue
            key = and_(room_external_busy.c.room_name == room, room_external_busy.c.day_of_week == dow,
                       room_external_busy.c.session_type == ses, room_external_busy.c.tiet == tiet)
            exists = conn.execute(select(room_external_busy.c.id).where(key)).fetchone() is not None
            if busy:
                hosted = conn.execute(select(classes.c.id).where(and_(
                    classes.c.location == room, classes.c.day_of_week == dow, classes.c.session_type == ses,
                    classes.c.start_session <= tiet, (classes.c.start_session + classes.c.duration - 1) >= tiet))).fetchone()
                if hosted:
                    rejected.append({"room": room, "day": dow, "session": ses, "tiet": tiet, "reason": "phòng đang có lớp"})
                    continue
                if not exists:
                    conn.execute(insert(room_external_busy).values(room_name=room, day_of_week=dow, session_type=ses, tiet=tiet))
                    applied["busy"] += 1
                    touched.setdefault(room, [0, 0])[0] += 1
            elif exists:
                conn.execute(delete(room_external_busy).where(key))
                applied["free"] += 1
                touched.setdefault(room, [0, 0])[1] += 1
        if touched:
            detail = "; ".join(f"{r}: +{a} bận, +{b} rảnh" for r, (a, b) in touched.items())
            _log_admin_action(conn, "room_schedule", "Chỉnh lịch phòng — " + detail[:480])
    if touched:
        _bump(event_type="schedule")
    return jsonify(ok=True, applied=applied, rejected=rejected)


@app.route("/admin/rooms/add-manual", methods=["POST"])
@admin_required
def admin_rooms_add_manual():
    data = request.get_json(force=True)
    room_name     = (data.get("room_name") or "").strip()
    if not room_name:
        return jsonify(ok=False, error="Tên phòng không được để trống.")
    busy          = data.get("busy", [])  # [{day_of_week, session_type, tiet}, ...]

    with engine.begin() as conn:
        conn.execute(text(
            "INSERT INTO rooms (name, conflict_check) VALUES (:n, 1) "
            "ON CONFLICT (name) DO UPDATE SET conflict_check=1"
        ), {"n": room_name})
        conn.execute(delete(room_external_busy).where(room_external_busy.c.room_name == room_name))
        for slot in busy:
            try:
                dow  = int(slot["day_of_week"])
                ses  = slot["session_type"]
                tiet = int(slot["tiet"])
            except (KeyError, ValueError, TypeError):
                continue
            if dow not in range(2, 8) or ses not in ("morning", "afternoon") or tiet not in range(1, MAX_TIET + 1):
                continue
            conn.execute(insert(room_external_busy).values(
                room_name=room_name,
                day_of_week=dow,
                session_type=ses,
                tiet=tiet,
            ))
    return jsonify(ok=True)


@app.route("/admin/rooms/busy-template")
@admin_required
def admin_rooms_busy_template():
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    import io as _io

    wb = Workbook()
    ws = wb.active
    ws.title = "Lịch phòng bận"

    header_fill  = PatternFill("solid", fgColor="1E40AF")
    morning_fill = PatternFill("solid", fgColor="DBEAFE")
    afternoon_fill = PatternFill("solid", fgColor="FEF3C7")
    bold_white = Font(bold=True, color="FFFFFF")
    bold_dark  = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="9CA3AF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    busy_fill     = PatternFill("solid", fgColor="FEE2E2")
    legend_fill   = PatternFill("solid", fgColor="F8FAFC")

    # Row 1: merged headers (STT | Phòng | Tiết | Buổi Sáng T2-T7 | Buổi Chiều T2-T7)
    ws.merge_cells("A1:A2"); ws["A1"] = "STT"
    ws.merge_cells("B1:B2"); ws["B1"] = "Phòng"
    ws.merge_cells("C1:C2"); ws["C1"] = "Tiết"
    ws.merge_cells("D1:I1"); ws["D1"] = "Buổi Sáng"
    ws.merge_cells("J1:O1"); ws["J1"] = "Buổi Chiều"

    # Row 2: day headers
    days = ["T2", "T3", "T4", "T5", "T6", "T7"]
    for i, d in enumerate(days):
        ws.cell(row=2, column=4 + i).value  = d  # morning D-I
        ws.cell(row=2, column=10 + i).value = d  # afternoon J-O

    # Style row 1 + 2 headers
    for col in range(1, 16):
        c1 = ws.cell(row=1, column=col)
        c2 = ws.cell(row=2, column=col)
        c1.fill = header_fill; c1.font = bold_white; c1.alignment = center; c1.border = border
        c2.fill = header_fill; c2.font = bold_white; c2.alignment = center; c2.border = border

    # Sample data rows (2 rooms × MAX_TIET tiết). A cell is either blank (rảnh) or 'x' (bận).
    sample = [
        ("A101", {(1, 4, "morning"): "x", (2, 4, "morning"): "x", (3, 5, "morning"): "x"}),     # T2 sáng tiết 1-2, T3 sáng tiết 3
        ("A102", {(4, 11, "afternoon"): "x", (5, 11, "afternoon"): "x"}),                       # T3 chiều tiết 4-5
    ]
    row = 3
    for stt, (room, marks) in enumerate(sample, start=1):
        first_row = row
        for tiet in range(1, MAX_TIET + 1):
            ws.cell(row=row, column=3).value = tiet  # col C = Tiết
            for col in range(4, 10):                 # morning D-I
                c = ws.cell(row=row, column=col)
                c.fill = morning_fill; c.alignment = center; c.border = border
            for col in range(10, 16):                # afternoon J-O
                c = ws.cell(row=row, column=col)
                c.fill = afternoon_fill; c.alignment = center; c.border = border
            for (t, col, ses), val in marks.items():
                if t == tiet:
                    c = ws.cell(row=row, column=col)
                    c.value = val
                    c.fill = busy_fill
                    c.font = Font(bold=True, color="991B1B")
            c3 = ws.cell(row=row, column=3); c3.alignment = center; c3.border = border
            row += 1
        last_row = row - 1
        ws.merge_cells(f"A{first_row}:A{last_row}")
        ws.merge_cells(f"B{first_row}:B{last_row}")
        ws[f"A{first_row}"] = stt
        ws[f"B{first_row}"] = room
        for col in (1, 2):
            c = ws.cell(row=first_row, column=col)
            c.alignment = center; c.border = border

    # Legend
    legend_row = row + 1
    ws.merge_cells(f"A{legend_row}:O{legend_row}")
    lc = ws[f"A{legend_row}"]
    lc.value = "Hướng dẫn: mỗi phòng có 5 dòng tương ứng tiết 1–5. Ô lịch để trống = phòng rảnh; điền 'x' = phòng bận (không xếp lớp được)."
    lc.fill = legend_fill; lc.font = Font(italic=True, color="475569", size=8)

    # Column widths
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 6
    for col in range(4, 16):
        ws.column_dimensions[get_column_letter(col)].width = 7

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 18

    buf = _io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="mau_phong_ban.xlsx",
    )


@app.route("/api/slot-impact-grid")
@teacher_required
def api_slot_impact_grid():
    """Return combo counts for ALL valid slots at once (for mini slot-picker grid)."""
    grade = request.args.get("grade", type=int)
    dur   = request.args.get("duration", type=int)
    if grade not in (10, 11, 12):
        return jsonify(error="Khối không hợp lệ"), 400
    if dur not in range(1, MAX_TIET + 1):
        return jsonify(error=f"Số tiết phải từ 1 đến {MAX_TIET}"), 400

    teacher_id = session["user_id"]
    subject = _norm_subj(session.get("subject_group") or "")
    by_subj = _build_by_subj(grade)
    max_combos = count_combos_max(grade, subject)

    # Build set of slots already occupied by this teacher
    with engine.connect() as conn:
        teacher_classes = conn.execute(
            select(classes.c.day_of_week, classes.c.session_type,
                   classes.c.start_session, classes.c.duration, classes.c.subject)
            .where(classes.c.teacher_id == teacher_id)
        ).fetchall()
    teacher_occupied = set()
    for c in teacher_classes:
        if _is_pe_subject(subject) and _is_pe_subject(c.subject):
            continue        # Thể dục classes may overlap each other
        end = c.start_session + c.duration - 1
        for t in range(c.start_session, end + 1):
            teacher_occupied.add((c.day_of_week, c.session_type, t))

    # Subject group custom schedule blocking
    sg_blocked_tiets = set()
    sg_settings = {"schedule_type": "room", "slot_mode": "free", "fixed_slots": 1}
    if subject:
        with engine.connect() as _c:
            sg_settings = _get_subj_grp_setting(_c, subject)
        if sg_settings["schedule_type"] == "custom":
            with engine.connect() as _c:
                sg_rows = _c.execute(
                    select(subject_group_slots).where(subject_group_slots.c.subject_group == subject)
                ).fetchall()
            free_map = {(r.day_of_week, r.session_type, r.tiet): r.free_grades for r in sg_rows}
            for _dow in range(2, 8):
                for _ses in ("morning", "afternoon"):
                    for _t in range(1, MAX_TIET + 1):
                        fg = free_map.get((_dow, _ses, _t), "")
                        if not fg or str(grade) not in [x.strip() for x in fg.split(",")]:
                            sg_blocked_tiets.add((_dow, _ses, _t))

    def _teacher_conflict(dow, ses, start):
        """True nếu GV đã có lớp chồng tiết với slot [start, start+dur-1]."""
        end = start + dur - 1
        return any((dow, ses, t) in teacher_occupied for t in range(start, end + 1))

    def _combos_for_slot(dow, ses, start):
        new_slot = {"day_of_week": dow, "session_type": ses,
                    "start_session": start, "duration": dur}
        tmp = {k: list(v) for k, v in by_subj.items()}
        tmp.setdefault(subject, []).append(new_slot)
        others = sorted(s for s in tmp if s != subject)
        count = [0]
        _backtrack(tmp, others, 0, [new_slot], count, 100)
        return count[0]

    valid_starts = list(range(1, MAX_TIET - dur + 2))
    grid = {}
    for dow in range(2, 8):
        for ses in ("morning", "afternoon"):
            for start in range(1, MAX_TIET + 1):
                key = f"{dow}_{ses}_{start}"
                if start not in valid_starts:
                    grid[key] = -1
                elif _teacher_conflict(dow, ses, start):
                    grid[key] = -1
                elif sg_settings.get("schedule_type") == "custom" and any(
                    (dow, ses, t) in sg_blocked_tiets for t in range(start, start + dur)
                ):
                    grid[key] = -1
                else:
                    grid[key] = _combos_for_slot(dow, ses, start)
    return jsonify(grid=grid, max_combos=max_combos, sg_settings=sg_settings)


@app.route("/api/available-rooms")
def api_available_rooms():
    if not (session.get("is_admin") or session.get("user_type") == "teacher"):
        return jsonify([]), 401
    try:
        dow   = int(request.args["day_of_week"])
        st    = request.args["session_type"]
        ss    = int(request.args["start_session"])
        dur   = int(request.args["duration"])
        grade = int(request.args.get("grade", 0))
        exclude_class_id = request.args.get("exclude_class_id")
        exclude_class_id = int(exclude_class_id) if exclude_class_id else None
    except (KeyError, ValueError):
        return jsonify([]), 400
    subject = request.args.get("subject")
    with engine.connect() as conn:
        if subject is None and exclude_class_id:
            subject = conn.execute(select(classes.c.subject).where(classes.c.id == exclude_class_id)).scalar()
        all_rooms, unavailable = _available_rooms(conn, dow, st, ss, dur, grade, subject, exclude_class_id)
    return jsonify([r for r in all_rooms if r not in unavailable])


@app.route("/api/slot-impact")
@teacher_required
def api_slot_impact():
    try:
        grade = int(request.args["grade"])
        dow   = int(request.args["day_of_week"])
        sess  = request.args["session_type"]
        start = int(request.args["start_session"])
        dur   = int(request.args["duration"])
    except (KeyError, ValueError, TypeError):
        return jsonify(error="Params không hợp lệ"), 400
    if grade not in (10, 11, 12):
        return jsonify(error="Khối không hợp lệ"), 400
    if sess not in ("morning", "afternoon"):
        return jsonify(error="Buổi không hợp lệ"), 400
    if _slot_error(dur, start):
        return jsonify(error="Tiết không hợp lệ"), 400

    subject = session.get("subject_group")
    new_cls = {"subject": subject, "day_of_week": dow, "session_type": sess,
               "start_session": start, "duration": dur}
    combos = count_combos_including(grade, new_cls)
    return jsonify(combos=combos, cap=100)


@app.route("/api/room-schedule")
def api_room_schedule():
    if not (session.get("is_admin") or session.get("user_type") == "teacher"):
        return jsonify({}), 401
    with engine.connect() as conn:
        all_rooms = sorted(
            [r.name for r in conn.execute(select(rooms)).fetchall()],
            key=_room_sort_key,
        )
        rows = conn.execute(
            select(
                classes.c.location,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.grade,
                classes.c.subject,
                teachers.c.full_name.label("teacher_name"),
            )
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(classes.c.location.isnot(None))
        ).fetchall()
        ext_busy_rows = conn.execute(select(room_external_busy)).fetchall()
    bookings = [
        {
            "room": r.location,
            "day": r.day_of_week,
            "session": r.session_type,
            "start": r.start_session,
            "duration": r.duration,
            "label": (
                f"Khối {r.grade}"
                + (f" - {r.subject}" if r.subject else "")
                + f" ({r.teacher_name})"
            ),
            "type": "class",
        }
        for r in rows
    ]
    for r in ext_busy_rows:
        bookings.append({
            "room": r.room_name,
            "day": r.day_of_week,
            "session": r.session_type,
            "start": r.tiet,
            "duration": 1,
            "label": "Bận (lịch ngoài)",
            "type": "external",
        })
    return jsonify({"rooms": all_rooms, "bookings": bookings})


@app.route("/admin")
@admin_required
def admin_index():
    with engine.connect() as conn:
        _counts = conn.execute(text("""
            SELECT
                (SELECT COUNT(*) FROM teachers) as teacher_count,
                (SELECT COUNT(*) FROM students)  as student_count,
                (SELECT COUNT(*) FROM classes)   as class_count,
                (SELECT COUNT(*) FROM enrollments WHERE confirm_status IS NULL OR confirm_status = 'accepted') as enrollment_count,
                (SELECT COUNT(*) FROM teachers WHERE is_first_login=0 AND password_hash IS NOT NULL) as teacher_active,
                (SELECT COUNT(*) FROM students  WHERE is_first_login=0 AND password_hash IS NOT NULL) as student_active
        """)).fetchone()
        teacher_count   = _counts.teacher_count
        student_count   = _counts.student_count
        class_count     = _counts.class_count
        enrollment_count = _counts.enrollment_count
        teacher_active  = _counts.teacher_active
        student_active  = _counts.student_active

        teacher_list = conn.execute(
            select(teachers).order_by(teachers.c.full_name)
        ).fetchall()
        student_list = conn.execute(
            select(students).order_by(students.c.grade, students.c.class_name, students.c.full_name)
        ).fetchall()
        room_list  = sorted(conn.execute(select(rooms)).fetchall(), key=lambda r: _room_sort_key(r.name))
        room_count = len(room_list)
        _hrooms = conn.execute(select(homeroom_classes)).fetchall()
        import re as _re
        homeroom_list = sorted(_hrooms, key=lambda h: (
            -(int(_re.match(r'^(\d+)', h.class_name).group(1)) if _re.match(r'^(\d+)', h.class_name) else 0),
            h.class_name
        ))
        # Build class stats from students for GVCN table (direct SQL)
        from sqlalchemy import case as _case
        _stats_rows = conn.execute(
            select(
                students.c.class_name,
                func.count().label("total"),
                func.sum(_case((students.c.gender == "Nam", 1), else_=0)).label("nam"),
                func.sum(_case((students.c.gender == "Nữ", 1), else_=0)).label("nu"),
            ).group_by(students.c.class_name)
        ).fetchall()
        class_stats = {r.class_name: {"total": r.total, "nam": r.nam, "nu": r.nu} for r in _stats_rows}
        homeroom_map = {h.class_name: h for h in homeroom_list}  # for template lookup

    teacher_reg_open     = get_setting("teacher_reg_open", "0") == "1"
    student_reg_open     = get_setting("student_reg_open", "0") == "1"
    supplement_reg_open  = get_setting("supplement_reg_open", "0") == "1"
    propose_only = get_setting("propose_only", "0") == "1"
    maintenance = get_setting("maintenance_mode", "0") == "1"
    schedule_constraint = get_setting("schedule_constraint", "1") == "1"
    allow_multi_class = get_setting("allow_multi_class", "1") == "1"
    require_5_subjects = get_setting("require_5_subjects", "1") == "1"
    require_email_check = get_setting("require_email_check", "0") == "1"
    teacher_view_enrollments = get_setting("teacher_view_enrollments", "0") == "1"
    p3_allow_multi_class = get_setting("p3_allow_multi_class", "1") == "1"
    p3_teacher_view_enrollments = get_setting("p3_teacher_view_enrollments", "0") == "1"
    p3_gvcn_propose = get_setting("p3_gvcn_propose", "0") == "1"
    p2_gvcn_propose = get_setting("p2_gvcn_propose", "0") == "1"
    teacher_room_select = get_setting("teacher_room_select", "0") == "1"
    with engine.connect() as conn2:
        busy_room_count = conn2.execute(
            select(func.count()).select_from(room_external_busy)
        ).scalar() or 0
    subject_groups = sorted({
        t.subject_group for t in teacher_list
        if t.subject_group and t.cccd != _UNASSIGNED_CCCD
    })
    teachers_for_modal = sorted(
        [{"name": t.full_name, "subject": t.subject_group or ""}
         for t in teacher_list if t.cccd != _UNASSIGNED_CCCD and t.full_name],
        key=lambda x: (x["subject"], x["name"])
    )
    return render_template(
        "admin/index.html",
        stats={
            "teachers": teacher_count,
            "students": student_count,
            "classes": class_count,
            "enrollments": enrollment_count,
            "teacher_active": teacher_active,
            "student_active": student_active,
        },
        teacher_list=teacher_list,
        student_list=student_list,
        teacher_reg_open=teacher_reg_open,
        student_reg_open=student_reg_open,
        supplement_reg_open=supplement_reg_open,
        propose_only=propose_only,
        maintenance=maintenance,
        schedule_constraint=schedule_constraint,
        allow_multi_class=allow_multi_class,
        require_5_subjects=require_5_subjects,
        require_email_check=require_email_check,
        teacher_view_enrollments=teacher_view_enrollments,
        p3_allow_multi_class=p3_allow_multi_class,
        p3_teacher_view_enrollments=p3_teacher_view_enrollments,
        p3_gvcn_propose=p3_gvcn_propose,
        p2_gvcn_propose=p2_gvcn_propose,
        teacher_room_select=teacher_room_select,
        room_list=room_list,
        homeroom_list=homeroom_list,
        class_stats=class_stats,
        homeroom_map=homeroom_map,
        gvcn_col_settings=get_gvcn_col_settings(),
        room_count=room_count,
        busy_room_count=busy_room_count,
        subject_groups=subject_groups,
        teachers_for_modal=teachers_for_modal,
    )

# --- Admin: Teacher management ---

@app.route("/admin/teachers/upload", methods=["POST"])
@admin_required
def admin_teachers_upload():
    file = request.files.get("file")
    if not file:
        flash("Chưa chọn file.", "warning")
        return redirect(url_for("admin_index"))

    wb = openpyxl.load_workbook(file)
    ws = wb.active
    headers = [str(cell.value).strip() if cell.value else "" for cell in ws[1]]

    required = ["Họ và tên", "Mã đăng nhập", "Giới tính", "Tổ bộ môn"]
    for r in required:
        if r not in headers:
            flash(f"Thiếu cột: {r}", "error")
            return redirect(url_for("admin_index"))

    idx = {h: headers.index(h) for h in required}
    count = 0
    with engine.connect() as conn:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            full_name = str(row[idx["Họ và tên"]] or "").strip()
            cccd = str(row[idx["Mã đăng nhập"]] or "").strip()
            gender = str(row[idx["Giới tính"]] or "").strip()
            subject_group = str(row[idx["Tổ bộ môn"]] or "").strip()
            if not full_name or not cccd:
                continue

            existing = conn.execute(
                select(teachers).where(teachers.c.cccd == cccd)
            ).fetchone()
            if existing:
                conn.execute(
                    update(teachers).where(teachers.c.cccd == cccd).values(
                        full_name=full_name,
                        gender=gender,
                        subject_group=subject_group,
                    )
                )
            else:
                conn.execute(
                    insert(teachers).values(
                        full_name=full_name,
                        cccd=cccd,
                        gender=gender,
                        subject_group=subject_group,
                        email=None,
                        password_hash=_DEFAULT_PW_HASH,
                        is_first_login=1,
                    )
                )
            count += 1
        conn.commit()

    flash(f"Đã nhập {count} giáo viên.", "success")
    return redirect(url_for("admin_index"))


@app.route("/admin/teachers/import-login-codes", methods=["POST"])
@admin_required
def admin_teachers_import_login_codes():
    """Cập nhật Mã đăng nhập (cột cccd) của giáo viên từ file "Danh sách tài khoản người
    dùng" xuất ra từ Vietschool — dùng cột "Tên đăng nhập" làm mã đăng nhập mới, khớp
    giáo viên theo họ tên (cột "Tên hiển thị"). Mã đăng nhập cũ được giữ lại trong
    old_login_code (chỉ ghi lần đầu, không bao giờ xóa/ghi đè dữ liệu cũ)."""
    file = request.files.get("file")
    if not file:
        return jsonify(ok=False, error="Chưa chọn file.")

    try:
        wb = openpyxl.load_workbook(file, data_only=True)
    except Exception:
        return jsonify(ok=False, error="Không đọc được file Excel.")
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))

    header_idx = None
    for i, row in enumerate(rows):
        if row and "Tên đăng nhập" in row and "Tên hiển thị" in row:
            header_idx = i
            break
    if header_idx is None:
        return jsonify(ok=False, error="Không tìm thấy dòng tiêu đề (cần có cột 'Tên đăng nhập' và 'Tên hiển thị').")

    header = rows[header_idx]
    idx = {h: i for i, h in enumerate(header) if h}

    # Không lọc theo "Nhóm quyền" — nhãn đó trên Vietschool không đáng tin cậy để biết ai là
    # giáo viên (ví dụ một giáo viên vẫn có thể bị gắn nhãn "Quản trị"). Việc có khớp được với
    # giáo viên đã có sẵn trong mynhc hay không (bên dưới, theo tên) mới là điều kiện thật sự.
    entries = []
    for row in rows[header_idx + 1:]:
        if not row or not any(row):
            continue
        login_code = str(row[idx["Tên đăng nhập"]] or "").strip()
        display_name = str(row[idx["Tên hiển thị"]] or "").strip()
        if not login_code or not display_name:
            continue
        entries.append((login_code, display_name))

    updated, unmatched, unchanged = [], [], 0
    with engine.begin() as conn:
        db_rows = conn.execute(select(teachers.c.id, teachers.c.full_name, teachers.c.cccd, teachers.c.old_login_code)).fetchall()
        by_name = {}
        for r in db_rows:
            by_name.setdefault(_fold(r.full_name), []).append(r)

        for login_code, display_name in entries:
            cands = by_name.get(_fold(display_name), [])
            if not cands:
                unmatched.append(f"{display_name} — không tìm thấy giáo viên")
                continue
            if len(cands) > 1:
                unmatched.append(f"{display_name} — trùng tên với {len(cands)} giáo viên")
                continue
            t = cands[0]
            if t.cccd == login_code:
                unchanged += 1
                continue
            try:
                conn.execute(update(teachers).where(teachers.c.id == t.id).values(
                    cccd=login_code,
                    old_login_code=t.old_login_code or t.cccd,
                ))
                updated.append(display_name)
            except Exception:
                unmatched.append(f"{display_name} — mã đăng nhập '{login_code}' đã dùng cho tài khoản khác")

    return jsonify(ok=True, total=len(entries), updated=len(updated), unchanged=unchanged, unmatched=unmatched)


@app.route("/admin/teachers/template")
@admin_required
def admin_teachers_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Giáo viên"
    ws.append(["Họ và tên", "Mã đăng nhập", "Giới tính", "Tổ bộ môn"])
    ws.append(["Nguyễn Văn A", "012345678901", "Nam", "Toán"])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="mau_giao_vien.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/teachers/export")
@admin_required
def admin_teachers_export():
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    with engine.connect() as conn:
        rows = conn.execute(
            select(teachers).order_by(teachers.c.subject_group, teachers.c.full_name)
        ).fetchall()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách GV"
    HEADERS = ["STT", "Họ và tên", "Tổ bộ môn", "Giới tính", "Mã đăng nhập (CCCD)"]
    hfill = PatternFill("solid", fgColor="0EA5E9")
    hfont = Font(bold=True, color="FFFFFF", size=10)
    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = hfont; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 22
    ws.row_dimensions[1].height = 24
    for i, r in enumerate(rows, 1):
        ws.append([i, r.full_name, r.subject_group, getattr(r, "gender", ""), r.cccd])
    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name="danh_sach_giao_vien.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/teachers/add", methods=["POST"])
@admin_required
def admin_teachers_add():
    full_name = request.form.get("full_name", "").strip()
    cccd = request.form.get("cccd", "").strip()
    gender = request.form.get("gender", "").strip()
    subject_group = request.form.get("subject_group", "").strip()

    if not full_name or not cccd:
        flash("Vui lòng nhập đầy đủ thông tin.", "warning")
        return redirect(url_for("admin_index"))

    with engine.connect() as conn:
        existing = conn.execute(
            select(teachers).where(teachers.c.cccd == cccd)
        ).fetchone()
        if existing:
            conn.execute(
                update(teachers).where(teachers.c.cccd == cccd).values(
                    full_name=full_name,
                    gender=gender,
                    subject_group=subject_group,
                )
            )
            flash("Đã cập nhật giáo viên.", "success")
        else:
            conn.execute(
                insert(teachers).values(
                    full_name=full_name,
                    cccd=cccd,
                    gender=gender,
                    subject_group=subject_group,
                    email=None,
                    password_hash=_DEFAULT_PW_HASH,
                    is_first_login=1,
                )
            )
            flash("Đã thêm giáo viên.", "success")
        conn.commit()

    return redirect(url_for("admin_index"))


@app.route("/admin/teachers/<int:teacher_id>/reset", methods=["POST"])
@admin_required
def admin_teachers_reset(teacher_id):
    with engine.connect() as conn:
        # Get all classes for this teacher
        teacher_classes = conn.execute(
            select(classes.c.id).where(classes.c.teacher_id == teacher_id)
        ).fetchall()
        class_ids = [c.id for c in teacher_classes]

        # Delete enrollments for those classes
        if class_ids:
            conn.execute(
                delete(enrollments).where(enrollments.c.class_id.in_(class_ids))
            )
            conn.execute(
                delete(classes).where(classes.c.teacher_id == teacher_id)
            )

        # Reset teacher account
        conn.execute(
            update(teachers).where(teachers.c.id == teacher_id).values(
                email=None,
                password_hash=None,
                is_first_login=1,
            )
        )
        conn.commit()

    flash("Đã reset tài khoản giáo viên.", "success")
    return redirect(url_for("admin_index"))


@app.route("/admin/teachers/<int:teacher_id>/reset-password", methods=["POST"])
@admin_required
def admin_teachers_reset_password(teacher_id):
    with engine.connect() as conn:
        teacher = conn.execute(
            select(teachers.c.id, teachers.c.full_name, teachers.c.is_first_login)
            .where(teachers.c.id == teacher_id)
        ).fetchone()
    if not teacher:
        return jsonify(ok=False, error="Không tìm thấy giáo viên.")
    if teacher.is_first_login:
        return jsonify(ok=False, error="Tài khoản chưa kích hoạt, không cần khôi phục mật khẩu.")

    temp_pw = generate_temp_password()
    with engine.begin() as conn:
        conn.execute(
            update(teachers).where(teachers.c.id == teacher_id).values(
                password_hash=generate_password_hash(temp_pw),
                must_change_password=1,
            )
        )
    return jsonify(ok=True, new_password=temp_pw, name=teacher.full_name)


@app.route("/admin/teachers/<int:teacher_id>", methods=["DELETE"])
@admin_required
def admin_teachers_delete(teacher_id):
    with engine.begin() as conn:
        teacher_classes = conn.execute(
            select(classes.c.id).where(classes.c.teacher_id == teacher_id)
        ).fetchall()
        class_ids = [c.id for c in teacher_classes]

        if class_ids:
            _remove_enrollments(conn, enrollments.c.class_id.in_(class_ids), note="teacher-deleted")
            conn.execute(
                delete(classes).where(classes.c.teacher_id == teacher_id)
            )

        conn.execute(delete(teacher_class_log).where(teacher_class_log.c.teacher_id == teacher_id))
        conn.execute(delete(teachers).where(teachers.c.id == teacher_id))
    _bump()
    return jsonify(ok=True)

@app.route("/admin/teachers/clear", methods=["POST"])
@admin_required
def admin_teachers_clear():
    with engine.begin() as conn:
        all_class_ids = [r.id for r in conn.execute(select(classes.c.id)).fetchall()]
        if all_class_ids:
            conn.execute(delete(enrollments).where(enrollments.c.class_id.in_(all_class_ids)))
        conn.execute(delete(classes))
        conn.execute(delete(teacher_class_log))
        conn.execute(delete(teachers))
    _bump()
    flash("Đã xóa toàn bộ danh sách giáo viên.", "success")
    return redirect(url_for("admin_index"))


# --- Admin: Student management ---

@app.route("/admin/students/upload", methods=["POST"])
@admin_required
def admin_students_upload():
    file = request.files.get("file")
    if not file:
        flash("Chưa chọn file.", "warning")
        return redirect(url_for("admin_index"))

    wb = openpyxl.load_workbook(file)
    ws = wb.active
    headers = [str(cell.value).strip() if cell.value else "" for cell in ws[1]]

    required = ["Họ và tên", "Mã đăng nhập", "Lớp", "Khối"]
    for r in required:
        if r not in headers:
            flash(f"Thiếu cột: {r}", "error")
            return redirect(url_for("admin_index"))

    idx = {h: headers.index(h) for h in required}
    opt_idx = {}
    for opt in ["Giới tính", "Ngày sinh", "Email"]:
        if opt in headers:
            opt_idx[opt] = headers.index(opt)

    count = 0
    with engine.connect() as conn:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            full_name = _name_fmt(str(row[idx["Họ và tên"]] or "").strip())
            cccd = str(row[idx["Mã đăng nhập"]] or "").strip()
            class_name = str(row[idx["Lớp"]] or "").strip()
            try:
                grade = int(row[idx["Khối"]] or 0)
            except (ValueError, TypeError):
                grade = 0
            if not full_name or not cccd:
                continue

            gender = str(row[opt_idx["Giới tính"]] or "").strip() if "Giới tính" in opt_idx else None
            dob = str(row[opt_idx["Ngày sinh"]] or "").strip() if "Ngày sinh" in opt_idx else None
            email = str(row[opt_idx["Email"]] or "").strip() if "Email" in opt_idx else None
            dob = dob if dob else None
            email = email if email else None
            gender = gender if gender else None

            existing = conn.execute(
                select(students).where(students.c.cccd == cccd)
            ).fetchone()
            if existing:
                conn.execute(
                    update(students).where(students.c.cccd == cccd).values(
                        full_name=full_name,
                        class_name=class_name,
                        grade=grade,
                        **({'gender': gender} if gender is not None else {}),
                        **({'dob': dob} if dob is not None else {}),
                        **({'email': email} if email is not None else {}),
                    )
                )
            else:
                conn.execute(
                    insert(students).values(
                        full_name=full_name,
                        cccd=cccd,
                        class_name=class_name,
                        grade=grade,
                        gender=gender,
                        dob=dob,
                        email=email,
                        password_hash=_DEFAULT_PW_HASH,
                    )
                )
            count += 1
        conn.commit()

    flash(f"Đã nhập {count} học sinh.", "success")
    return redirect(url_for("admin_index"))


@app.route("/admin/students/template")
@admin_required
def admin_students_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Học sinh"
    ws.append(["Họ và tên", "Mã đăng nhập", "Lớp", "Khối", "Giới tính", "Ngày sinh"])
    ws.append(["Trần Thị B", "098765432109", "10A1", 10, "Nữ", "06/02/2011"])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="mau_hoc_sinh.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/students/add", methods=["POST"])
@admin_required
def admin_students_add():
    full_name = request.form.get("full_name", "").strip()
    cccd = request.form.get("cccd", "").strip()
    class_name = request.form.get("class_name", "").strip()
    try:
        grade = int(request.form.get("grade", 0))
    except ValueError:
        grade = 0

    if not full_name or not cccd:
        flash("Vui lòng nhập đầy đủ thông tin.", "warning")
        return redirect(url_for("admin_index"))

    with engine.connect() as conn:
        existing = conn.execute(
            select(students).where(students.c.cccd == cccd)
        ).fetchone()
        if existing:
            conn.execute(
                update(students).where(students.c.cccd == cccd).values(
                    full_name=full_name,
                    class_name=class_name,
                    grade=grade,
                )
            )
            flash("Đã cập nhật học sinh.", "success")
        else:
            conn.execute(
                insert(students).values(
                    full_name=full_name,
                    cccd=cccd,
                    class_name=class_name,
                    grade=grade,
                    password_hash=_DEFAULT_PW_HASH,
                )
            )
            flash("Đã thêm học sinh.", "success")
        conn.commit()

    return redirect(url_for("admin_index"))


@app.route("/admin/students/<int:student_id>/reset", methods=["POST"])
@admin_required
def admin_students_reset(student_id):
    with engine.begin() as conn:
        _remove_enrollments(conn, enrollments.c.student_id == student_id, note="admin-reset")
        conn.execute(
            update(students).where(students.c.id == student_id).values(
                password_hash=None, is_first_login=1
            )
        )
    _bump()
    flash("Đã reset tài khoản và xóa đăng ký của học sinh.", "success")
    return redirect(url_for("admin_index"))


@app.route("/admin/students/<int:student_id>/reset-password", methods=["POST"])
@admin_required
def admin_students_reset_password(student_id):
    with engine.connect() as conn:
        student = conn.execute(
            select(students.c.id, students.c.full_name, students.c.is_first_login)
            .where(students.c.id == student_id)
        ).fetchone()
    if not student:
        return jsonify(ok=False, error="Không tìm thấy học sinh.")
    if student.is_first_login:
        return jsonify(ok=False, error="Tài khoản chưa kích hoạt, không cần khôi phục mật khẩu.")

    temp_pw = generate_temp_password()
    with engine.begin() as conn:
        conn.execute(
            update(students).where(students.c.id == student_id).values(
                password_hash=generate_password_hash(temp_pw),
                must_change_password=1,
            )
        )
    return jsonify(ok=True, new_password=temp_pw, name=student.full_name)


@app.route("/admin/students/<int:student_id>", methods=["DELETE"])
@admin_required
def admin_students_delete(student_id):
    with engine.begin() as conn:
        conn.execute(delete(enrollments).where(enrollments.c.student_id == student_id))
        # the student is gone for good: drop their history too, so a reused id never inherits it
        conn.execute(delete(student_enroll_log).where(student_enroll_log.c.student_id == student_id))
        conn.execute(delete(students).where(students.c.id == student_id))
    _bump()
    return jsonify(ok=True)


@app.route("/admin/students/reset-all", methods=["POST"])
@admin_required
def admin_students_reset_all():
    with engine.begin() as conn:
        conn.execute(delete(enrollments))
        conn.execute(
            update(students).values(
                is_first_login=1,
                must_change_password=0,
                password_hash=None,
                activated_at=None,
                last_seen_at=None,
            )
        )
    _bump()
    flash("Đã reset toàn bộ tài khoản học sinh.", "success")
    return redirect(url_for("admin_index"))


@app.route("/admin/students/clear", methods=["POST"])
@admin_required
def admin_students_clear():
    with engine.begin() as conn:
        conn.execute(delete(enrollments))
        conn.execute(delete(student_enroll_log))
        conn.execute(delete(students))
    _bump()
    flash("Đã xóa toàn bộ danh sách học sinh.", "success")
    return redirect(url_for("admin_index"))


# ---------------------------------------------------------------------------
# Homeroom class (GVCN) management
# ---------------------------------------------------------------------------

@app.route("/admin/homeroom/upload", methods=["POST"])
@admin_required
def admin_homeroom_upload():
    f = request.files.get("file")
    if not f or not f.filename.endswith((".xlsx", ".xls")):
        flash("Vui lòng chọn file Excel (.xlsx/.xls).", "error")
        return redirect(url_for("admin_index") + "#gvcn")
    try:
        wb = openpyxl.load_workbook(f, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(min_row=1, values_only=True))
    except Exception:
        flash("Không đọc được file Excel.", "error")
        return redirect(url_for("admin_index") + "#gvcn")

    # Detect column positions by header names (row 1)
    # Fallback to positional detection if headers not found
    _lop_idx = _gvcn_idx = _to_idx = None
    if all_rows:
        header_row = [str(v).strip().lower() if v else "" for v in all_rows[0]]
        for i, h in enumerate(header_row):
            if _lop_idx is None and ("lớp" in h or "class" in h):
                _lop_idx = i
            if _gvcn_idx is None and ("gvcn" in h or "họ và tên" in h or "tên gvcn" in h or "giáo viên" in h):
                _gvcn_idx = i
            if _to_idx is None and ("tổ" in h or "bộ môn" in h or "môn" in h):
                _to_idx = i
    _has_headers = _lop_idx is not None and _gvcn_idx is not None
    data_start = 2 if _has_headers else 1  # skip header row if found
    rows = all_rows[data_start - 1:]

    inserted = updated = 0
    with engine.begin() as conn:
        for row in rows:
            if not row or not any(row):
                continue
            if _has_headers:
                # Header-based extraction (most reliable)
                class_name    = str(row[_lop_idx]).strip() if _lop_idx < len(row) and row[_lop_idx] else ""
                gvcn_name     = str(row[_gvcn_idx]).strip() if _gvcn_idx < len(row) and row[_gvcn_idx] else ""
                subject_group = str(row[_to_idx]).strip() if _to_idx is not None and _to_idx < len(row) and row[_to_idx] else ""
            elif isinstance(row[0], (int, float)):
                # STT-prefixed positional: A=STT, B=Lớp, C=skip, D=GVCN, E=Tổ
                class_name    = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                gvcn_name     = str(row[3]).strip() if len(row) > 3 and row[3] else ""
                subject_group = str(row[4]).strip() if len(row) > 4 and row[4] else ""
            else:
                # Simple positional: A=Lớp, B=GVCN, C=Tổ
                class_name    = str(row[0]).strip()
                gvcn_name     = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                subject_group = str(row[2]).strip() if len(row) > 2 and row[2] else ""
            if not class_name:
                continue
            existing = conn.execute(
                select(homeroom_classes).where(homeroom_classes.c.class_name == class_name)
            ).fetchone()
            if existing:
                conn.execute(
                    update(homeroom_classes).where(homeroom_classes.c.class_name == class_name)
                    .values(gvcn_name=gvcn_name or None, subject_group=subject_group or None)
                )
                updated += 1
            else:
                conn.execute(insert(homeroom_classes).values(
                    class_name=class_name, gvcn_name=gvcn_name or None, subject_group=subject_group or None
                ))
                inserted += 1
    flash(f"Đã nhập {inserted} lớp mới, cập nhật {updated} lớp.", "success")
    return redirect(url_for("admin_index") + "#gvcn")


def _homeroom_available(conn):
    """Return (classes without a GVCN, teachers not yet assigned as GVCN)."""
    hrooms = conn.execute(select(homeroom_classes)).fetchall()
    assigned_classes = {h.class_name for h in hrooms if (h.gvcn_name or "").strip()}
    assigned_names = {_norm_name(h.gvcn_name) for h in hrooms if (h.gvcn_name or "").strip()}
    all_classes = {r.class_name for r in conn.execute(
        select(students.c.class_name).where(students.c.class_name.isnot(None)).distinct()
    ).fetchall() if r.class_name}
    all_classes |= {h.class_name for h in hrooms}
    free_classes = sorted(all_classes - assigned_classes)
    free_teachers = [
        t for t in conn.execute(
            select(teachers.c.id, teachers.c.full_name, teachers.c.subject_group)
            .where(teachers.c.cccd != _UNASSIGNED_CCCD)
            .order_by(teachers.c.full_name)
        ).fetchall()
        if _norm_name(t.full_name) not in assigned_names
    ]
    return free_classes, free_teachers


@app.route("/admin/homeroom/options")
@admin_required
def admin_homeroom_options():
    with engine.connect() as conn:
        free_classes, free_teachers = _homeroom_available(conn)
    return jsonify(
        ok=True,
        classes=free_classes,
        teachers=[{"id": t.id, "name": _name_fmt(t.full_name), "subject_group": t.subject_group or ""}
                  for t in free_teachers],
    )


@app.route("/admin/homeroom/add", methods=["POST"])
@admin_required
def admin_homeroom_add():
    data = request.get_json(force=True) or {}
    class_name = (data.get("class_name") or "").strip()
    try:
        teacher_id = int(data.get("teacher_id"))
    except (TypeError, ValueError):
        teacher_id = None
    if not class_name or not teacher_id:
        return jsonify(ok=False, error="Vui lòng chọn lớp và giáo viên chủ nhiệm.")
    with engine.begin() as conn:
        free_classes, free_teachers = _homeroom_available(conn)
        if class_name not in free_classes:
            return jsonify(ok=False, error="Lớp này đã có giáo viên chủ nhiệm hoặc không tồn tại.")
        teacher = next((t for t in free_teachers if t.id == teacher_id), None)
        if not teacher:
            return jsonify(ok=False, error="Giáo viên này đã chủ nhiệm lớp khác hoặc không tồn tại.")
        existing = conn.execute(
            select(homeroom_classes.c.id).where(homeroom_classes.c.class_name == class_name)
        ).fetchone()
        if existing:
            conn.execute(
                update(homeroom_classes).where(homeroom_classes.c.class_name == class_name)
                .values(gvcn_name=teacher.full_name, subject_group=teacher.subject_group or None)
            )
        else:
            tab_on = conn.execute(
                select(func.count()).select_from(homeroom_classes)
                .where(homeroom_classes.c.show_student_tab == 1)
            ).scalar() or 0
            conn.execute(insert(homeroom_classes).values(
                class_name=class_name, gvcn_name=teacher.full_name,
                subject_group=teacher.subject_group or None,
                show_student_tab=1 if tab_on else 0,
            ))
    return jsonify(ok=True)


@app.route("/admin/homeroom/clear", methods=["POST"])
@admin_required
def admin_homeroom_clear():
    with engine.begin() as conn:
        conn.execute(delete(homeroom_classes))
    flash("Đã xóa toàn bộ danh sách GVCN.", "success")
    return redirect(url_for("admin_index") + "#gvcn")


@app.route("/admin/homeroom/delete", methods=["POST"])
@admin_required
def admin_homeroom_delete():
    class_name = (request.get_json(force=True).get("class_name") or "").strip()
    if not class_name:
        return jsonify(ok=False, error="Thiếu tên lớp.")
    with engine.begin() as conn:
        conn.execute(delete(homeroom_classes).where(homeroom_classes.c.class_name == class_name))
    return jsonify(ok=True)


@app.route("/admin/homeroom/toggle-student-tab", methods=["POST"])
@admin_required
def admin_homeroom_toggle_student_tab():
    class_name = (request.get_json(force=True).get("class_name") or "").strip()
    if not class_name:
        return jsonify(ok=False, error="Thiếu tên lớp.")
    with engine.begin() as conn:
        row = conn.execute(
            select(homeroom_classes).where(homeroom_classes.c.class_name == class_name)
        ).fetchone()
        if not row:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        new_val = 0 if row.show_student_tab else 1
        conn.execute(
            update(homeroom_classes)
            .where(homeroom_classes.c.class_name == class_name)
            .values(show_student_tab=new_val)
        )
    return jsonify(ok=True, enabled=bool(new_val))


@app.route("/admin/homeroom/toggle-student-tab-all", methods=["POST"])
@admin_required
def admin_homeroom_toggle_student_tab_all():
    enable = request.get_json(force=True).get("enable")
    new_val = 1 if enable else 0
    with engine.begin() as conn:
        conn.execute(update(homeroom_classes).values(show_student_tab=new_val))
    return jsonify(ok=True, enabled=bool(new_val))


@app.route("/admin/phase2-class-access")
@admin_required
def admin_phase2_class_access_get():
    with engine.connect() as conn:
        rows = conn.execute(
            select(homeroom_classes).order_by(homeroom_classes.c.class_name)
        ).fetchall()
    result = []
    for r in rows:
        try:
            grade = int(r.class_name[:2])
        except (ValueError, TypeError):
            grade = 0
        result.append({
            "class_name": r.class_name,
            "grade": grade,
            "phase2_enabled": bool(r.phase2_enabled),
            "phase3_enabled": bool(r.phase3_enabled),
        })
    return jsonify(ok=True, classes=result)


@app.route("/admin/phase2-class-access", methods=["POST"])
@admin_required
def admin_phase2_class_access_set():
    data = request.get_json(force=True) or {}
    class_name = (data.get("class_name") or "").strip()
    enabled = 1 if data.get("enabled") else 0
    col = "phase3_enabled" if str(data.get("phase")) == "3" else "phase2_enabled"
    if not class_name:
        return jsonify(ok=False, error="Thiếu tên lớp.")
    with engine.begin() as conn:
        conn.execute(
            update(homeroom_classes)
            .where(homeroom_classes.c.class_name == class_name)
            .values({col: enabled})
        )
    return jsonify(ok=True)


_GVCN_COL_DEFAULTS = {
    "gender": True,
    "dob": False,
    "email": False,
    "status": True,
    "enrolled_count": True,
    "schedule": True,       # chi tiết lịch học (nút xem + Excel sheet 2..N)
    "activity_log": True,   # lịch sử thao tác (nút đồng hồ)
}

def get_gvcn_col_settings():
    import json as _json
    raw = get_setting("gvcn_visible_columns", None)
    if raw:
        try:
            d = _json.loads(raw)
            return {k: d.get(k, v) for k, v in _GVCN_COL_DEFAULTS.items()}
        except Exception:
            pass
    return dict(_GVCN_COL_DEFAULTS)


@app.route("/admin/homeroom/column-settings", methods=["POST"])
@admin_required
def admin_homeroom_column_settings():
    import json as _json
    data = request.get_json(force=True)
    cols = {k: bool(data.get(k, _GVCN_COL_DEFAULTS[k])) for k in _GVCN_COL_DEFAULTS}
    set_setting("gvcn_visible_columns", _json.dumps(cols))
    return jsonify(ok=True, cols=cols)


@app.route("/api/teacher/homeroom-students/<int:student_id>/reset-password", methods=["POST"])
@teacher_required
def api_teacher_homeroom_reset_password(student_id):
    """GVCN resets the password of a student in their own homeroom class."""
    with engine.connect() as conn:
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == session["user_id"])).fetchone()
        hroom = conn.execute(
            select(homeroom_classes).where(and_(
                homeroom_classes.c.gvcn_name == teacher_row.full_name if teacher_row else False,
                homeroom_classes.c.show_student_tab == 1,
            ))
        ).fetchone() if teacher_row else None
        if not hroom:
            return jsonify(ok=False, error="Không có quyền."), 403
        student = conn.execute(
            select(students.c.id, students.c.full_name, students.c.is_first_login)
            .where(and_(students.c.id == student_id, students.c.class_name == hroom.class_name))
        ).fetchone()
    if not student:
        return jsonify(ok=False, error="Học sinh không thuộc lớp chủ nhiệm của bạn."), 404
    if student.is_first_login:
        return jsonify(ok=False, error="Tài khoản chưa kích hoạt, không cần khôi phục mật khẩu.")
    temp_pw = generate_temp_password()
    with engine.begin() as conn:
        conn.execute(
            update(students).where(students.c.id == student_id).values(
                password_hash=generate_password_hash(temp_pw),
                must_change_password=1,
            )
        )
    return jsonify(ok=True, new_password=temp_pw, name=_name_fmt(student.full_name))


def _gvcn_context(conn):
    """(teacher_row, homeroom_row, grade) for the logged-in teacher if they are a GVCN with the student tab enabled."""
    t = conn.execute(select(teachers).where(teachers.c.id == session["user_id"])).fetchone()
    if not t:
        return None, None, None
    h = conn.execute(select(homeroom_classes).where(and_(
        homeroom_classes.c.gvcn_name == t.full_name, homeroom_classes.c.show_student_tab == 1))).fetchone()
    if not h:
        return t, None, None
    return t, h, _grade_from_classname(h.class_name)


def _gvcn_open_class_clause(grade):
    """Classes of the GVCN's grade that students can currently register for."""
    col = classes.c.phase3_published if _phase3_mode() else classes.c.is_published
    return and_(classes.c.grade == grade, col == 1)


def _slot_dict(c):
    return {"subject": c.subject or getattr(c, "subject_group", None) or "—",
            "chuyen_de": getattr(c, "chuyen_de", None) or "",
            "teacher": _name_fmt(c.teacher_name) if getattr(c, "teacher_name", None) else "",
            "day_label": day_name(c.day_of_week),
            "session_label": "Sáng" if c.session_type == "morning" else "Chiều",
            "start_session": c.start_session, "end_session": c.start_session + c.duration - 1,
            "location": c.location or ""}


@app.route("/api/teacher/gvcn/open-classes")
@teacher_required
def api_gvcn_open_classes():
    """Classes of the homeroom's grade that are currently open, with how many of my students attend each."""
    with engine.connect() as conn:
        t, h, grade = _gvcn_context(conn)
        if not h:
            return jsonify(ok=False, error="Không phải GVCN."), 403
        rows = conn.execute(
            select(classes.c.id, classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week,
                   classes.c.session_type, classes.c.start_session, classes.c.duration, classes.c.location,
                   classes.c.max_capacity, classes.c.is_published, classes.c.phase3_published,
                   classes.c.gvcn_propose, classes.c.gvcn_propose_p2,
                   teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(_gvcn_open_class_clause(grade))
            .order_by(classes.c.day_of_week, classes.c.session_type.desc(), classes.c.start_session)
        ).fetchall()
        ids = [r.id for r in rows] or [0]
        totals = {r.class_id: r.n for r in conn.execute(
            select(enrollments.c.class_id, func.count().label("n")).where(enrollments.c.class_id.in_(ids))
            .group_by(enrollments.c.class_id)).fetchall()}
        mine = {}
        for r in conn.execute(
            select(enrollments.c.class_id, enrollments.c.confirm_status, func.count().label("n"))
            .join(students, students.c.id == enrollments.c.student_id)
            .where(and_(students.c.class_name == h.class_name, enrollments.c.class_id.in_(ids)))
            .group_by(enrollments.c.class_id, enrollments.c.confirm_status)).fetchall():
            d = mine.setdefault(r.class_id, {"total": 0, "pending": 0})
            d["total"] += r.n
            if r.confirm_status == "pending":
                d["pending"] += r.n
    out = []
    for r in rows:
        m = mine.get(r.id, {"total": 0, "pending": 0})
        why = _gvcn_propose_block_reason(r)
        out.append({"id": r.id, **_slot_dict(r), "enrolled": totals.get(r.id, 0), "max_capacity": r.max_capacity,
                    "my_count": m["total"], "my_pending": m["pending"],
                    "can_propose": why is None, "propose_reason": why or ""})
    phase = _gvcn_propose_phase()
    return jsonify(ok=True, grade=grade, home_class=h.class_name, phase3_open=_phase3_mode(), phase=phase,
                   propose_enabled=bool(phase) and get_setting("p2_gvcn_propose" if phase == 2 else "p3_gvcn_propose", "0") == "1",
                   classes=out)


def _gvcn_propose_phase():
    """Phase in which a GVCN may currently propose: 2 (student registration open), 3 (adjustment) or None."""
    if get_setting("student_reg_open", "0") == "1":
        return 2
    return 3 if _phase3_mode() else None


def _gvcn_propose_block_reason(cls):
    """None when GVCN may propose students into `cls` in the active phase; otherwise the reason
    (shown to the teacher). Every proposal path (class list, candidate list, propose) uses this check."""
    phase = _gvcn_propose_phase()
    if phase is None:
        return "Chỉ đề xuất được khi Giai đoạn 2 hoặc Giai đoạn 3 đang mở."
    if get_setting("p2_gvcn_propose" if phase == 2 else "p3_gvcn_propose", "0") != "1":
        return f"Quản trị chưa bật chức năng GVCN đề xuất học sinh (Giai đoạn {phase})."
    if not (cls.is_published if phase == 2 else cls.phase3_published):
        return "Lớp này hiện không mở đăng ký."
    if not (cls.gvcn_propose_p2 if phase == 2 else cls.gvcn_propose):
        return "Quản trị chưa cho phép đề xuất học sinh vào lớp này."
    return None


def _gvcn_class_or_error(conn, class_id):
    t, h, grade = _gvcn_context(conn)
    if not h:
        return None, None, (jsonify(ok=False, error="Không phải GVCN."), 403)
    cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
    if not cls or cls.grade != grade:
        return None, None, (jsonify(ok=False, error="Không tìm thấy lớp trong khối của bạn."), 404)
    return t, (h, cls), None


@app.route("/api/teacher/gvcn/class/<int:class_id>/students")
@teacher_required
def api_gvcn_class_students(class_id):
    """My homeroom students attending this class, with their confirmation status."""
    with engine.connect() as conn:
        t, ctx, err = _gvcn_class_or_error(conn, class_id)
        if err:
            return err
        h, cls = ctx
        rows = conn.execute(
            select(students.c.id, students.c.full_name, enrollments.c.confirm_status, enrollments.c.enrolled_at,
                   enrollments.c.confirm_at, enrollments.c.proposed_by_teacher_id)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(and_(enrollments.c.class_id == class_id, students.c.class_name == h.class_name))
        ).fetchall()
    declined = [d for d in _declined_cases(class_id) if d["home_class"] == h.class_name]
    out = [{"student_id": r.id, "full_name": _name_fmt(r.full_name),
            "status": r.confirm_status or "registered",
            "source": "me" if r.proposed_by_teacher_id == t.id else ("gvcn" if r.proposed_by_teacher_id else
                                                                      ("admin" if r.confirm_status else "self")),
            "can_withdraw": r.confirm_status == "pending" and r.proposed_by_teacher_id == t.id,
            "at": r.confirm_at or r.enrolled_at} for r in rows]
    out += [{"student_id": d["student_id"], "full_name": d["full_name"], "status": "declined",
             "source": "me" if d["proposer_id"] == t.id else d["source"], "can_withdraw": False,
             "at": d["at"]} for d in declined]
    order = {"pending": 0, "accepted": 1, "declined": 2, "registered": 3}
    out.sort(key=lambda x: (order.get(x["status"], 9), _fold(x["full_name"])))
    return jsonify(ok=True, class_info={"id": cls.id, **_slot_dict(cls)}, students=out)


@app.route("/api/teacher/gvcn/class/<int:class_id>/candidates")
@teacher_required
def api_gvcn_class_candidates(class_id):
    """Every homeroom student with whether they can be proposed for this class (time clash, already in, full)."""
    with engine.connect() as conn:
        t, ctx, err = _gvcn_class_or_error(conn, class_id)
        if err:
            return err
        h, cls = ctx
        studs = conn.execute(select(students.c.id, students.c.full_name)
                             .where(students.c.class_name == h.class_name)).fetchall()
        sids = [x.id for x in studs] or [0]
        sched = conn.execute(
            select(enrollments.c.student_id, enrollments.c.class_id, enrollments.c.confirm_status,
                   enrollments.c.proposed_by_teacher_id, enrollments.c.attend_periods,
                   classes.c.subject, classes.c.day_of_week, classes.c.session_type, classes.c.start_session,
                   classes.c.duration, teachers.c.subject_group)
            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                         .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(enrollments.c.student_id.in_(sids))).fetchall()
        enrolled_n = conn.execute(select(func.count()).where(enrollments.c.class_id == class_id)).scalar() or 0
    full = cls.max_capacity is not None and enrolled_n >= cls.max_capacity
    declined = {d["student_id"] for d in _declined_cases(class_id)}
    by_student = {}
    for r in sched:
        by_student.setdefault(r.student_id, []).append(r)
    new_start, new_end = cls.start_session, cls.start_session + cls.duration - 1
    out = []
    for st in studs:
        state, detail, mine = "ok", None, False
        for r in by_student.get(st.id, []):
            if r.class_id == class_id:
                state = r.confirm_status or "registered"
                mine = state == "pending" and r.proposed_by_teacher_id == t.id
                break
            if (r.day_of_week == cls.day_of_week and r.session_type == cls.session_type
                    and _periods(r.start_session, r.duration, r.attend_periods) & set(range(new_start, new_end + 1))):
                state = "conflict"
                detail = f"{r.subject or r.subject_group or 'Lớp khác'} · {day_name(r.day_of_week)} " \
                         f"{'Sáng' if r.session_type == 'morning' else 'Chiều'}, tiết {r.start_session}" \
                         f"{'–' + str(r.start_session + r.duration - 1) if r.duration > 1 else ''}"
        if state == "ok" and full:
            state = "full"
        out.append({"student_id": st.id, "full_name": _name_fmt(st.full_name), "state": state, "detail": detail,
                    "can_withdraw": mine, "declined_before": st.id in declined})
    out.sort(key=lambda x: _fold(x["full_name"]))
    why = _gvcn_propose_block_reason(cls)
    return jsonify(ok=True, class_info={"id": cls.id, **_slot_dict(cls)}, students=out,
                   can_propose=why is None, propose_reason=why or "")


@app.route("/api/teacher/gvcn/class/<int:class_id>/propose", methods=["POST"])
@teacher_required
def api_gvcn_propose(class_id):
    """GVCN proposes one of their students for an open class; the student must then confirm."""
    try:
        student_id = int((request.get_json(silent=True) or {}).get("student_id"))
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Thiếu học sinh."), 400
    with engine.connect() as conn:
        t, ctx, err = _gvcn_class_or_error(conn, class_id)
        if err:
            return err
        h, cls = ctx
        why = _gvcn_propose_block_reason(cls)
        if why:
            return jsonify(ok=False, error=why)
        if not conn.execute(select(classes.c.id).where(and_(classes.c.id == class_id,
                                                           _gvcn_open_class_clause(cls.grade)))).fetchone():
            return jsonify(ok=False, error="Lớp này hiện không mở đăng ký.")
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not st or st.class_name != h.class_name:
            return jsonify(ok=False, error="Học sinh không thuộc lớp chủ nhiệm của bạn."), 403
    ok, error, _ = _admin_enroll_student(cls, st, allow_conflict=False, proposed_by=t.id)
    if ok:
        _bump()
    return jsonify(ok=ok, error=error)


@app.route("/api/teacher/gvcn/class/<int:class_id>/propose/<int:student_id>", methods=["DELETE"])
@teacher_required
def api_gvcn_withdraw_proposal(class_id, student_id):
    """GVCN withdraws a proposal they made, while the student has not answered it yet."""
    with engine.begin() as conn:
        t, ctx, err = _gvcn_class_or_error(conn, class_id)
        if err:
            return err
        h, cls = ctx
        st = conn.execute(select(students.c.class_name).where(students.c.id == student_id)).fetchone()
        if not st or st.class_name != h.class_name:
            return jsonify(ok=False, error="Học sinh không thuộc lớp chủ nhiệm của bạn."), 403
        row = conn.execute(select(enrollments.c.id, enrollments.c.confirm_status, enrollments.c.proposed_by_teacher_id)
                           .where(and_(enrollments.c.student_id == student_id,
                                       enrollments.c.class_id == class_id))).fetchone()
        if not row:
            return jsonify(ok=False, error="Không còn đề xuất nào cho học sinh này (có thể học sinh đã từ chối hoặc đã được xử lý).")
        if row.confirm_status != "pending":
            return jsonify(ok=False, error="Học sinh đã xác nhận tham gia nên không thể thu hồi.")
        if row.proposed_by_teacher_id != t.id:
            return jsonify(ok=False, error="Chỉ thu hồi được đề xuất do chính bạn gửi.")
        # conditional delete: if the student answered in the meantime, nothing is removed
        res = conn.execute(delete(enrollments).where(and_(enrollments.c.id == row.id,
                                                          enrollments.c.confirm_status == "pending")))
        if not res.rowcount:
            return jsonify(ok=False, error="Học sinh vừa phản hồi đề xuất, vui lòng tải lại danh sách.")
        conn.execute(insert(student_enroll_log).values(
            student_id=student_id, class_id=class_id, action="W", ts=now_vn(), note=f"gvcn:{t.id}"))
    _bump()
    return jsonify(ok=True)


@app.route("/api/teacher/homeroom-students/export")
@teacher_required
def api_teacher_homeroom_export():
    """Export homeroom student list as Excel.
    Sheet 1: student overview.
    Sheet 2..N: one sheet per subject, grouped by class section with header row.
    """
    from openpyxl import Workbook as _WB
    from openpyxl.styles import Font as _Font, PatternFill as _PF, Alignment as _Align, Border as _Border, Side as _Side
    from openpyxl.utils import get_column_letter as _gcl
    from collections import defaultdict as _dd
    from io import BytesIO as _BIO

    teacher_id = session["user_id"]
    cols = get_gvcn_col_settings()

    with engine.connect() as conn:
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        if not teacher_row:
            return jsonify(ok=False, error="Không tìm thấy giáo viên"), 404
        hroom = conn.execute(
            select(homeroom_classes).where(and_(
                homeroom_classes.c.gvcn_name == teacher_row.full_name,
                homeroom_classes.c.show_student_tab == 1,
            ))
        ).fetchone()
        if not hroom:
            return jsonify(ok=False, error="Không có quyền"), 403

        hs_list = conn.execute(
            select(students).where(students.c.class_name == hroom.class_name)
            .order_by(students.c.full_name)
        ).fetchall()
        hs_by_id = {s.id: s for s in hs_list}

        # All enrollments for homeroom students, with class + teacher info
        all_enrolls = []
        enroll_counts = {s.id: 0 for s in hs_list}
        if hs_list:
            student_ids = [s.id for s in hs_list]
            rows = conn.execute(
                select(
                    enrollments.c.student_id,
                    classes.c.id.label("class_id"),
                    classes.c.subject,
                    classes.c.chuyen_de,
                    classes.c.day_of_week,
                    classes.c.session_type,
                    classes.c.start_session,
                    classes.c.duration,
                    classes.c.location,
                    teachers.c.full_name.label("teacher_name"),
                )
                .join(classes, enrollments.c.class_id == classes.c.id)
                .join(teachers, classes.c.teacher_id == teachers.c.id)
                .where(and_(enrollments.c.student_id.in_(student_ids), _registered_clause()))
                .order_by(classes.c.subject, classes.c.day_of_week, classes.c.start_session)
            ).fetchall()
            for r in rows:
                all_enrolls.append(r)
                enroll_counts[r.student_id] = enroll_counts.get(r.student_id, 0) + 1

    # ── Style helpers ────────────────────────────────────────────────────
    DAY = {2:"Thứ 2", 3:"Thứ 3", 4:"Thứ 4", 5:"Thứ 5", 6:"Thứ 6", 7:"Thứ 7"}
    def _thin_border(color="D1D5DB"):
        s = _Side(style="thin", color=color)
        return _Border(left=s, right=s, top=s, bottom=s)
    THIN = _thin_border()
    HDR_F  = _PF(patternType="solid", fgColor="1D4ED8")
    HDR_FN = _Font(bold=True, color="FFFFFF", size=10)
    CLS_F  = _PF(patternType="solid", fgColor="DBEAFE")   # class header: light blue
    CLS_FN = _Font(bold=True, color="1E3A8A", size=9)
    ALT_F  = _PF(patternType="solid", fgColor="F0F9FF")   # alternating row
    CTR    = _Align(horizontal="center", vertical="center")
    MID    = _Align(vertical="center")

    def _style_row(ws, row_idx, ncols, fill=None, font=None, border=THIN, align=MID):
        for ci in range(1, ncols+1):
            c = ws.cell(row_idx, ci)
            if fill:  c.fill  = fill
            if font:  c.font  = font
            c.border = border
            c.alignment = align

    wb = _WB()

    # Build subject list per student (sorted) for Sheet 1 "Môn học" column
    subjects_by_student = {}
    if cols["schedule"]:
        _subj_map = _dd(set)
        for r in all_enrolls:
            _subj_map[r.student_id].add(f"{r.subject} ({r.chuyen_de})" if r.chuyen_de else r.subject)
        subjects_by_student = {sid: " - ".join(sorted(subjs)) for sid, subjs in _subj_map.items()}

    # ══ Sheet 1: Danh sách học sinh ════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "Danh sách HS"
    ncols1 = 2 + sum([cols["gender"], cols["dob"], cols["email"], cols["status"], cols["enrolled_count"], cols["schedule"]])
    ws1.append([f"Danh sách học sinh lớp {hroom.class_name}  —  GVCN: {hroom.gvcn_name}"])
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols1)
    ws1["A1"].font = _Font(bold=True, size=12, color="1D4ED8")
    ws1["A1"].alignment = CTR
    ws1.append([])

    hdrs1 = ["STT", "Họ và tên"]
    if cols["gender"]:         hdrs1.append("Giới tính")
    if cols["dob"]:            hdrs1.append("Ngày sinh")
    if cols["email"]:          hdrs1.append("Email")
    if cols["status"]:         hdrs1.append("Trạng thái TK")
    if cols["enrolled_count"]: hdrs1.append("Số môn ĐK")
    if cols["schedule"]:       hdrs1.append("Môn học")
    ws1.append(hdrs1)
    _style_row(ws1, 3, len(hdrs1), fill=HDR_F, font=HDR_FN, align=CTR)

    for i, s in enumerate(hs_list, 1):
        row = [i, _name_fmt(s.full_name)]
        if cols["gender"]:         row.append(s.gender or "")
        if cols["dob"]:            row.append(s.dob or "")
        if cols["email"]:          row.append(s.email or "")
        if cols["status"]:
            row.append("Đã kích hoạt" if (s.password_hash and not s.is_first_login) else "Chưa kích hoạt")
        if cols["enrolled_count"]: row.append(enroll_counts.get(s.id, 0))
        if cols["schedule"]:       row.append(subjects_by_student.get(s.id, ""))
        ws1.append(row)
        _style_row(ws1, ws1.max_row, len(row),
                   fill=ALT_F if i % 2 == 0 else None)

    ws1.column_dimensions["A"].width = 5
    ws1.column_dimensions["B"].width = 28
    for ci in range(3, len(hdrs1)+1):
        col_letter = _gcl(ci)
        # wider for "Môn học" column (last one if schedule enabled)
        is_mon_hoc = cols["schedule"] and ci == len(hdrs1)
        ws1.column_dimensions[col_letter].width = 36 if is_mon_hoc else 18
    ws1.row_dimensions[1].height = 22
    ws1.row_dimensions[3].height = 18

    # ══ Sheet 2..N: Theo môn học ═══════════════════════════════════════════
    if cols["schedule"] and all_enrolls:
        # Group enrollments: subject → class_id → [student_id, ...]
        by_subject = _dd(lambda: _dd(list))   # subject → class_id → [student_ids]
        class_info = {}                        # class_id → row (day, session, start, dur, loc, teacher)
        for r in all_enrolls:
            by_subject[r.subject][r.class_id].append(r.student_id)
            if r.class_id not in class_info:
                class_info[r.class_id] = r

        stu_hdrs = ["STT", "Họ và tên"]
        if cols["gender"]:  stu_hdrs.append("Giới tính")
        if cols["dob"]:     stu_hdrs.append("Ngày sinh")
        if cols["status"]:  stu_hdrs.append("Trạng thái TK")
        ncols_s = len(stu_hdrs)

        for subject in sorted(by_subject.keys()):
            # Truncate sheet name to 31 chars (Excel limit)
            sheet_name = subject[:31]
            ws = wb.create_sheet(sheet_name)
            # Sheet title
            ws.append([f"{subject}  —  Lớp {hroom.class_name}  —  GVCN: {hroom.gvcn_name}"])
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols_s)
            ws["A1"].font = _Font(bold=True, size=12, color="1D4ED8")
            ws["A1"].alignment = CTR
            ws.row_dimensions[1].height = 22
            cur_row = 2

            cls_map = by_subject[subject]
            # Sort classes by day then start_session
            sorted_classes = sorted(cls_map.keys(),
                key=lambda cid: (class_info[cid].day_of_week, class_info[cid].start_session))

            for cls_idx, class_id in enumerate(sorted_classes):
                ci_row = class_info[class_id]
                buoi = "Sáng" if ci_row.session_type == "morning" else "Chiều"
                day_str = DAY.get(ci_row.day_of_week, str(ci_row.day_of_week))
                tiet_str = f"Tiết {ci_row.start_session}–{ci_row.start_session + ci_row.duration - 1}"
                loc_str = ci_row.location or "Chưa xếp phòng"
                cd_str = f"Chuyên đề: {ci_row.chuyen_de}   |   " if ci_row.chuyen_de else ""
                cls_header = (
                    f"{cd_str}GV: {ci_row.teacher_name}   |   "
                    f"{day_str} – {buoi} – {tiet_str}   |   "
                    f"Phòng: {loc_str}"
                )
                # Blank separator between classes (except first)
                if cls_idx > 0:
                    ws.append([""])
                    cur_row += 1

                # Class header row (merged)
                ws.append([cls_header])
                ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=ncols_s)
                for ci in range(1, ncols_s+1):
                    c = ws.cell(cur_row, ci)
                    c.fill = CLS_F; c.font = CLS_FN
                    c.border = _thin_border("93C5FD")
                    c.alignment = MID
                ws.row_dimensions[cur_row].height = 18
                cur_row += 1

                # Column header row
                ws.append(stu_hdrs)
                _style_row(ws, cur_row, ncols_s, fill=HDR_F, font=HDR_FN, align=CTR)
                ws.row_dimensions[cur_row].height = 16
                cur_row += 1

                # Student rows
                student_ids_in_class = cls_map[class_id]
                # Sort by name
                stu_rows = sorted(
                    [hs_by_id[sid] for sid in student_ids_in_class if sid in hs_by_id],
                    key=lambda s: s.full_name
                )
                for stt, s in enumerate(stu_rows, 1):
                    row = [stt, _name_fmt(s.full_name)]
                    if cols["gender"]:  row.append(s.gender or "")
                    if cols["dob"]:     row.append(s.dob or "")
                    if cols["status"]:
                        row.append("Đã KH" if (s.password_hash and not s.is_first_login) else "Chưa KH")
                    ws.append(row)
                    _style_row(ws, cur_row, ncols_s,
                               fill=ALT_F if stt % 2 == 0 else None)
                    cur_row += 1

            # Column widths
            ws.column_dimensions["A"].width = 5
            ws.column_dimensions["B"].width = 28
            for ci in range(3, ncols_s+1):
                ws.column_dimensions[_gcl(ci)].width = 16

    buf = _BIO()
    wb.save(buf)
    buf.seek(0)
    import unicodedata as _ud
    from datetime import datetime as _dt
    _ts = _dt.now().strftime("%Y%m%d_%H%M")
    filename = f"DanhSach_{_ud.normalize('NFC', hroom.class_name)}_{_ts}.xlsx"
    from flask import send_file as _sf
    return _sf(buf, as_attachment=True, download_name=filename,
               mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/homeroom/template")
@admin_required
def admin_homeroom_template():
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GVCN"
    hfill = PatternFill("solid", fgColor="0369A1")
    hfont = Font(bold=True, color="FFFFFF", size=10)
    headers = ["Lớp", "GVCN", "Tổ Bộ Môn"]
    widths  = [12, 28, 20]
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = hfill and hfont; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    samples = [("10A1", "Nguyễn Văn A", "Toán"), ("10A2", "Lê Thị B", "Ngữ Văn")]
    for i, row in enumerate(samples):
        for c, v in enumerate(row, 1):
            ws.cell(row=i+2, column=c, value=v)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="mau_gvcn.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# Operator account management
# ---------------------------------------------------------------------------

@app.route("/admin/operators")
@admin_required
def admin_operators():
    with engine.connect() as conn:
        ops = conn.execute(select(operators).order_by(operators.c.id)).fetchall()
    return render_template("admin/operators.html", operators=ops)


@app.route("/admin/operators", methods=["POST"])
@admin_required
def admin_operators_create():
    full_name   = (request.form.get("full_name")   or "").strip()
    login_code  = (request.form.get("login_code")  or "").strip()
    password    = (request.form.get("password")    or "").strip()
    if not full_name or not login_code or not password:
        flash("Vui lòng nhập đầy đủ Họ tên, Mã đăng nhập và Mật khẩu.", "danger")
        return redirect(url_for("admin_operators"))
    pw_hash = generate_password_hash(password)
    perm_room_assign     = 1 if request.form.get("perm_room_assign")     else 0
    perm_room_swap       = 1 if request.form.get("perm_room_swap")       else 0
    perm_room_schedule   = 1 if request.form.get("perm_room_schedule")   else 0
    perm_attendance_mark = 1 if request.form.get("perm_attendance_mark") else 0
    perm_student_view    = 1 if request.form.get("perm_student_view")    else 0
    # Tải DS / Xoá HS là quyền cấp dưới của "Xem DS học sinh"
    perm_student_export  = 1 if (perm_student_view and request.form.get("perm_student_export")) else 0
    perm_manage_teachers = 1 if request.form.get("perm_manage_teachers") else 0
    perm_manage_students = 1 if request.form.get("perm_manage_students") else 0
    perm_delete_students = 1 if (perm_student_view and request.form.get("perm_delete_students")) else 0
    try:
        with engine.begin() as conn:
            conn.execute(insert(operators).values(
                full_name=full_name, login_code=login_code, password_hash=pw_hash,
                perm_room_assign=perm_room_assign, perm_room_swap=perm_room_swap, perm_room_schedule=perm_room_schedule, perm_attendance_mark=perm_attendance_mark,
                perm_student_view=perm_student_view, perm_student_export=perm_student_export,
                perm_manage_teachers=perm_manage_teachers, perm_manage_students=perm_manage_students,
                perm_delete_students=perm_delete_students,
            ))
        flash(f"Đã tạo tài khoản '{full_name}'.", "success")
    except Exception:
        flash("Mã đăng nhập đã tồn tại.", "danger")
    return redirect(url_for("admin_operators"))


@app.route("/admin/operators/<int:op_id>/reset-password", methods=["POST"])
@admin_required
def admin_operators_reset_pw(op_id):
    password = (request.form.get("password") or "").strip()
    if not password:
        return jsonify(ok=False, error="Mật khẩu không được để trống.")
    with engine.begin() as conn:
        conn.execute(update(operators).where(operators.c.id == op_id).values(
            password_hash=generate_password_hash(password)
        ))
    return jsonify(ok=True)


@app.route("/admin/operators/<int:op_id>/update-name", methods=["POST"])
@admin_required
def admin_operators_update_name(op_id):
    full_name = (request.form.get("full_name") or "").strip()
    if not full_name:
        return jsonify(ok=False, error="Họ và tên không được để trống.")
    with engine.begin() as conn:
        conn.execute(update(operators).where(operators.c.id == op_id).values(full_name=full_name))
    return jsonify(ok=True, full_name=full_name)


@app.route("/admin/operators/<int:op_id>", methods=["DELETE"])
@admin_required
def admin_operators_delete(op_id):
    with engine.begin() as conn:
        conn.execute(delete(operators).where(operators.c.id == op_id))
    return jsonify(ok=True)


@app.route("/admin/operators/<int:op_id>/permissions", methods=["POST"])
@admin_required
def admin_operators_update_perms(op_id):
    data = request.get_json(force=True)
    with engine.begin() as conn:
        conn.execute(update(operators).where(operators.c.id == op_id).values(
            perm_room_assign     = 1 if data.get("perm_room_assign")     else 0,
            perm_room_swap       = 1 if data.get("perm_room_swap")       else 0,
            perm_room_schedule   = 1 if data.get("perm_room_schedule")   else 0,
            perm_attendance_mark = 1 if data.get("perm_attendance_mark") else 0,
            perm_student_view    = 1 if data.get("perm_student_view")    else 0,
            perm_student_export  = 1 if (data.get("perm_student_view") and data.get("perm_student_export")) else 0,
            perm_manage_teachers = 1 if data.get("perm_manage_teachers") else 0,
            perm_manage_students = 1 if data.get("perm_manage_students") else 0,
            perm_delete_students = 1 if (data.get("perm_student_view") and data.get("perm_delete_students")) else 0,
        ))
    return jsonify(ok=True)


# --- Admin: Class registration management ---

@app.route("/admin/room-grid")
@admin_required
def admin_room_grid():
    with engine.connect() as conn:
        all_rooms = sorted([r.name for r in conn.execute(select(rooms)).fetchall()], key=_room_sort_key)
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(classes.c.location.isnot(None))
        ).fetchall()
        ext_busy_rows = conn.execute(select(room_external_busy)).fetchall()
    return jsonify(
        rooms=all_rooms,
        bookings=[{
            "class_id": r.id,
            "room": r.location,
            "day": r.day_of_week,
            "session": r.session_type,
            "start": r.start_session,
            "duration": r.duration,
            "grade": r.grade,
            "subject": r.subject or r.subject_group or "",
            "chuyen_de": r.chuyen_de or "",
            "teacher": r.teacher_name,
        } for r in rows],
        ext_busy=[{
            "room": r.room_name, "day": r.day_of_week,
            "session": r.session_type, "tiet": r.tiet,
        } for r in ext_busy_rows],
    )


def _teachers_json_list(conn):
    all_teachers = conn.execute(select(teachers).order_by(teachers.c.full_name)).fetchall()
    return [{"id": t.id, "full_name": t.full_name, "subject_group": t.subject_group or ""} for t in all_teachers]


@app.route("/admin/room-detail")
@admin_required
def admin_room_detail():
    with engine.connect() as conn:
        tj = _teachers_json_list(conn)
    return render_template("admin/room_grid.html",
                           teachers_json=tj,
                           is_operator_session=False,
                           api_room_grid=url_for("admin_room_grid"),
                           api_register_class=url_for("admin_register_class"),
                           api_available_for_slot=url_for("admin_classes_available_for_slot"),
                           api_assigned_for_slot=url_for("admin_classes_assigned_for_slot"),
                           api_assign_room="/admin/classes",
                           api_class_base="/admin/classes",
                           api_export_url=url_for("admin_room_detail_export"),
                           perm_room_assign=True,
                           perm_room_swap=True,
                           perm_room_schedule=True,
                           api_busy_set=url_for("admin_rooms_busy_set"),
                           perm_student_view=True,
                           perm_student_export=True,
                           perm_manage_teachers=False,
                           perm_manage_students=False)


@app.route("/admin/room-detail/export")
@admin_required
def admin_room_detail_export():
    with engine.connect() as conn:
        all_rooms = sorted([r.name for r in conn.execute(select(rooms)).fetchall()], key=_room_sort_key)
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(classes.c.location.isnot(None))
        ).fetchall()
        ext_busy_rows = conn.execute(select(room_external_busy)).fetchall()

    DAYS   = [2, 3, 4, 5, 6, 7]
    DNAMES = {2:"Thứ Hai", 3:"Thứ Ba", 4:"Thứ Tư", 5:"Thứ Năm", 6:"Thứ Sáu", 7:"Thứ Bảy"}
    TIETS  = list(range(1, MAX_TIET + 1))     # one column per tiết, classes / busy blocks are merged across their tiết
    NT     = len(TIETS)
    NCOL   = 1 + len(DAYS) * NT
    busy_set = {(e.session_type, e.room_name, e.day_of_week, e.tiet) for e in ext_busy_rows}
    cover = {}                                # (ses, room, day, tiet) -> booking
    for r in rows:
        for t_ in range(r.start_session, min(r.start_session + r.duration - 1, MAX_TIET) + 1):
            cover.setdefault((r.session_type, r.location, r.day_of_week, t_), r)

    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    wb = openpyxl.Workbook()
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    grade_colors = {10: "DBEAFE", 11: "DCFCE7", 12: "FFF7ED"}

    for ses, ses_label in [("morning", "Buổi Sáng"), ("afternoon", "Buổi Chiều")]:
        ws = wb.create_sheet(ses_label)
        ws.append(["Phòng"] + sum(([DNAMES[d]] + [""] * (NT - 1) for d in DAYS), []))
        ws.append([""] + [f"T{t_}" for _ in DAYS for t_ in TIETS])
        for i, d in enumerate(DAYS):
            col = 2 + i * NT
            ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + NT - 1)
        hdr_fill  = PatternFill("solid", fgColor="075985")
        hdr_font  = Font(color="FFFFFF", bold=True, size=9)
        hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row_idx in (1, 2):
            for col_idx in range(1, NCOL + 1):
                c = ws.cell(row_idx, col_idx)
                c.fill, c.font, c.alignment, c.border = hdr_fill, hdr_font, hdr_align, border
        ws.row_dimensions[1].height = 18
        ws.row_dimensions[2].height = 16
        ws.column_dimensions["A"].width = 18
        for col_idx in range(2, NCOL + 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = 9

        for room in all_rooms:
            ws.append([room])
            r_idx = ws.max_row
            ws.row_dimensions[r_idx].height = 44
            a_cell = ws.cell(r_idx, 1)
            a_cell.font = Font(bold=True, size=8)
            a_cell.alignment = Alignment(horizontal="left", vertical="center")
            for col_idx in range(1, NCOL + 1):
                ws.cell(r_idx, col_idx).border = border
            for di, d in enumerate(DAYS):
                t_ = 1
                while t_ <= NT:
                    col = 2 + di * NT + (t_ - 1)
                    bk = cover.get((ses, room, d, t_))
                    if bk:
                        e = min(bk.start_session + bk.duration - 1, NT)
                        subj = bk.subject or bk.subject_group or ""
                        txt = f"K{bk.grade} – {subj}\n{_name_fmt(bk.teacher_name)}" + (f"\nCĐ: {bk.chuyen_de}" if bk.chuyen_de else "")
                        fill = PatternFill("solid", fgColor=grade_colors.get(bk.grade, "F1F5F9"))
                    elif (ses, room, d, t_) in busy_set:
                        e = t_
                        while e + 1 <= NT and (ses, room, d, e + 1) in busy_set and (ses, room, d, e + 1) not in cover:
                            e += 1
                        txt, fill = "Bận", PatternFill("solid", fgColor="E5E7EB")
                    else:
                        t_ += 1
                        continue
                    if e > t_:
                        ws.merge_cells(start_row=r_idx, start_column=col, end_row=r_idx, end_column=col + (e - t_))
                    c = ws.cell(r_idx, col)
                    c.value, c.fill = txt, fill
                    c.font = Font(size=8)
                    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    t_ = e + 1

    # Remove default empty sheet
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="lich_phong_chi_tiet.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/register-class", methods=["POST"])
@admin_required
def admin_register_class():
    data = request.get_json(force=True)
    try:
        teacher_id    = int(data["teacher_id"])
        grade         = int(data["grade"])
        day_of_week   = int(data["day_of_week"])
        session_type  = data["session_type"]
        start_session = int(data["start_session"])
        duration      = int(data.get("duration", 2))
        location      = (data.get("location") or "").strip() or None
    except (KeyError, ValueError, TypeError):
        return jsonify(ok=False, error="Dữ liệu không hợp lệ.")

    if grade not in (10, 11, 12):
        return jsonify(ok=False, error="Khối phải là 10, 11 hoặc 12.")
    if session_type not in ("morning", "afternoon"):
        return jsonify(ok=False, error="Buổi không hợp lệ.")
    _err = _slot_error(duration, start_session)
    if _err:
        return jsonify(ok=False, error=_err)

    end_session = start_session + duration - 1
    with engine.begin() as conn:
        teacher = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).first()
        if not teacher:
            return jsonify(ok=False, error="Giáo viên không tồn tại.")
        if location:
            if _room_slot_booked(conn, location, day_of_week, session_type, start_session, end_session,
                                 teacher.subject_group):
                return jsonify(ok=False, error=f"Phòng {location} đã bị đặt trong khung giờ này.")
        result = conn.execute(
            insert(classes).values(
                teacher_id=teacher_id, grade=grade, duration=duration,
                day_of_week=day_of_week, session_type=session_type,
                start_session=start_session,
                subject=teacher.subject_group,
                location=location, max_capacity=50,
                extra_data=None, is_published=1,
            )
        )
        class_id = result.inserted_primary_key[0]
        ses_lbl = "Sáng" if session_type == "morning" else "Chiều"
        _log_admin_action(conn, "create_class",
            f"K{grade} · {_name_fmt(teacher.full_name)} · T{day_of_week} {ses_lbl} T{start_session}",
            class_id=class_id)
    _bump(event_type="class", grade=grade)
    return jsonify(ok=True, class_id=class_id)


@app.route("/admin/class-reg")
@admin_required
def admin_class_reg():
    with engine.connect() as conn:
        all_teachers = conn.execute(
            select(teachers)
            .where(teachers.c.cccd != _UNASSIGNED_CCCD)
            .order_by(teachers.c.subject_group, teachers.c.full_name)
        ).fetchall()

        all_classes_raw = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group, teachers.c.email.label("teacher_email"),
                   teachers.c.cccd.label("teacher_cccd"))
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .order_by(teachers.c.subject_group, teachers.c.full_name, classes.c.start_session)
        ).fetchall()

        _ecnt_rows = conn.execute(
            select(enrollments.c.class_id, func.count().label("cnt"))
            .group_by(enrollments.c.class_id)
        ).fetchall()
        enrollment_counts = {r.class_id: r.cnt for r in _ecnt_rows}

    unassigned_classes = sorted(
        [c for c in all_classes_raw if c.teacher_cccd == _UNASSIGNED_CCCD],
        key=lambda c: (c.grade, c.day_of_week, 0 if c.session_type == "morning" else 1,
                       c.start_session, c.subject or "")
    )
    all_classes = [c for c in all_classes_raw if c.teacher_cccd != _UNASSIGNED_CCCD]

    conflict_info = {}
    for c in all_classes + unassigned_classes:
        cls_dict = {"subject": c.subject, "day_of_week": c.day_of_week,
                    "session_type": c.session_type, "start_session": c.start_session,
                    "duration": c.duration}
        conflict_info[c.id] = _class_impact(c.grade, cls_dict)

    teacher_reg_open = get_setting("teacher_reg_open", "0") == "1"
    teachers_json = [
        {"id": t.id, "full_name": t.full_name, "subject_group": t.subject_group or ""}
        for t in all_teachers
    ]
    return render_template(
        "admin/class_reg.html",
        all_teachers=all_teachers,
        all_classes=all_classes,
        unassigned_classes=unassigned_classes,
        enrollment_counts=enrollment_counts,
        conflict_info=conflict_info,
        teacher_reg_open=teacher_reg_open,
        teachers_json=teachers_json,
        day_name=day_name,
        session_label=session_label,
    )


@app.route("/admin/class-reg/export")
@admin_required
def admin_class_reg_export():
    with engine.connect() as conn:
        all_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group, teachers.c.email.label("teacher_email"))
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .order_by(classes.c.grade, classes.c.day_of_week,
                      classes.c.session_type, classes.c.start_session)
        ).fetchall()
        enroll_rows = conn.execute(
            select(enrollments.c.class_id, func.count().label("cnt"))
            .group_by(enrollments.c.class_id)
        ).fetchall()
    enroll_counts = {r.class_id: r.cnt for r in enroll_rows}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Đăng ký mở lớp"
    headers = ["STT", "Họ và tên GV", "Email GV", "Tổ bộ môn", "Khối", "Thứ",
               "Buổi / Tiết", "Số tiết", "Môn học", "Chuyên đề", "Địa điểm",
               "Sĩ số", "HS đăng ký", "Thời gian đăng ký"]
    ws.append(headers)
    from openpyxl.styles import PatternFill, Font, Alignment
    hdr_fill = PatternFill("solid", fgColor="0369A1")
    hdr_font = Font(color="FFFFFF", bold=True)
    for col_idx, _ in enumerate(headers, 1):
        cell = ws.cell(1, col_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for idx, c in enumerate(all_classes, 1):
        buoi = "Sáng" if c.session_type == "morning" else "Chiều"
        end_ses = c.start_session + c.duration - 1
        tiet_label = f"Tiết {c.start_session}" if c.duration == 1 else f"Tiết {c.start_session}-{end_ses}"
        ws.append([
            idx,
            c.teacher_name,
            c.teacher_email or "",
            c.subject_group or c.subject or "",
            f"Khối {c.grade}",
            day_name(c.day_of_week),
            f"{buoi} – {tiet_label}",
            c.duration,
            c.subject or "",
            c.chuyen_de or "",
            c.location or "",
            c.max_capacity or "",
            enroll_counts.get(c.id, 0),
            c.created_at or "",
        ])
    for col, width in zip(range(1, 15),
                          [5, 22, 26, 14, 7, 8, 16, 7, 16, 22, 20, 7, 10, 20]):
        ws.column_dimensions[get_column_letter(col)].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="dang_ky_mo_lop.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/classes/import-rooms", methods=["POST"])
@admin_required
def admin_classes_import_rooms():
    file = request.files.get("file")
    if not file:
        flash("Chưa chọn file.", "warning")
        return redirect(url_for("admin_class_reg"))
    wb = openpyxl.load_workbook(file)
    ws = wb.active
    headers = [str(cell.value).strip() if cell.value else "" for cell in ws[1]]
    if "id" not in headers or "Địa điểm" not in headers or "Sĩ số" not in headers:
        flash("File thiếu cột: cần có 'id', 'Địa điểm', 'Sĩ số'.", "error")
        return redirect(url_for("admin_class_reg"))
    count = 0
    with engine.connect() as conn:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            try:
                class_id = int(row[headers.index("id")] or 0)
            except (ValueError, TypeError):
                continue
            location = str(row[headers.index("Địa điểm")] or "").strip() or None
            try:
                max_capacity = int(row[headers.index("Sĩ số")] or 0) or 50
            except (ValueError, TypeError):
                max_capacity = 50
            conn.execute(
                update(classes).where(classes.c.id == class_id).values(
                    location=location, max_capacity=max_capacity
                )
            )
            count += 1
        conn.commit()
    flash(f"Đã cập nhật phòng học cho {count} lớp.", "success")
    return redirect(url_for("admin_class_reg"))


@app.route("/admin/classes/bulk-capacity", methods=["POST"])
@admin_required
def admin_bulk_capacity():
    data = request.get_json(force=True, silent=True) or {}
    try:
        cap = int(data.get("capacity") or 0)
    except (TypeError, ValueError):
        cap = 0
    if cap <= 0:
        return jsonify(ok=False, error="Sĩ số phải lớn hơn 0.")
    with engine.begin() as conn:
        # Only update classes assigned to real teachers (not the placeholder)
        conn.execute(
            update(classes)
            .where(classes.c.teacher_id.in_(
                select(teachers.c.id).where(teachers.c.cccd != _UNASSIGNED_CCCD)
            ))
            .values(max_capacity=cap)
        )
    _bump(event_type="class_update")
    return jsonify(ok=True, capacity=cap)


@app.route("/admin/classes/<int:class_id>/edit-options")
@admin_required
def admin_class_edit_options(class_id):
    """Everything the 'edit class' popup needs: current values, teachers without a time clash, rooms."""
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        end = cls.start_session + cls.duration - 1
        pe = _is_pe_subject(cls.subject)
        enrolled = conn.execute(select(func.count()).select_from(enrollments)
                                .where(enrollments.c.class_id == class_id)).scalar() or 0
        busy_ids = {r.teacher_id for r in conn.execute(
            select(classes.c.teacher_id, classes.c.subject).where(and_(
                classes.c.id != class_id, _slot_overlap(cls.day_of_week, cls.session_type, cls.start_session, end)))
        ).fetchall() if not (pe and _is_pe_subject(r.subject))}
        tlist = conn.execute(select(teachers).where(teachers.c.cccd != _UNASSIGNED_CCCD)
                             .order_by(teachers.c.subject_group, teachers.c.full_name)).fetchall()
        cur_t = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        all_rooms, unavailable = _available_rooms(conn, cls.day_of_week, cls.session_type, cls.start_session,
                                                  cls.duration, cls.grade, cls.subject, exclude_class_id=class_id)
    return jsonify(
        ok=True,
        cls={"id": cls.id, "grade": cls.grade, "subject": cls.subject or "", "chuyen_de": cls.chuyen_de or "",
             "location": cls.location or "", "max_capacity": cls.max_capacity or 0, "enrolled": enrolled,
             "teacher_id": cls.teacher_id,
             "teacher_name": _name_fmt(cur_t.full_name) if cur_t else "",
             "teacher_unassigned": bool(cur_t and cur_t.cccd == _UNASSIGNED_CCCD),
             "day_label": day_name(cls.day_of_week), "session_type": cls.session_type,
             "start_session": cls.start_session, "duration": cls.duration, "is_pe": pe},
        teachers=[{"id": t.id, "full_name": _name_fmt(t.full_name), "subject_group": t.subject_group or "",
                   "current": t.id == cls.teacher_id}
                  for t in tlist if t.id not in busy_ids or t.id == cls.teacher_id],
        rooms=[{"name": r, "available": r not in unavailable, "reason": unavailable.get(r, ""),
                "current": r == cls.location} for r in all_rooms],
    )


@app.route("/admin/classes/<int:class_id>", methods=["PATCH"])
@admin_required
def admin_class_update(class_id):
    """Edit a class: location, capacity, teacher and/or chuyen_de. All fields are validated
    first and applied together, so a failed check never leaves the class half-updated."""
    data = request.get_json(force=True, silent=True) or {}
    if not any(k in data for k in ("location", "max_capacity", "teacher_id", "chuyen_de")):
        return jsonify(ok=True)
    with engine.begin() as conn:
        row = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not row:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        end_session = row.start_session + row.duration - 1
        updates, notes = {}, []

        if "max_capacity" in data:
            raw = data.get("max_capacity")
            if raw in (None, "", 0, "0"):
                updates["max_capacity"] = None
            else:
                try:
                    cap = int(raw)
                except (ValueError, TypeError):
                    return jsonify(ok=False, error="Sĩ số không hợp lệ.")
                if cap < 1:
                    return jsonify(ok=False, error="Sĩ số phải lớn hơn 0.")
                enrolled = conn.execute(select(func.count()).select_from(enrollments)
                                        .where(enrollments.c.class_id == class_id)).scalar() or 0
                if cap < enrolled:
                    return jsonify(ok=False, error=f"Sĩ số không thể nhỏ hơn số học sinh đã đăng ký ({enrolled}).")
                updates["max_capacity"] = cap
            if updates["max_capacity"] != row.max_capacity:
                notes.append(f"sĩ số {row.max_capacity or '∞'} → {updates['max_capacity'] or '∞'}")

        if "chuyen_de" in data:
            cd = (data.get("chuyen_de") or "").strip() or None
            if cd and len(cd) > 200:
                return jsonify(ok=False, error="Tên chuyên đề quá dài (tối đa 200 ký tự).")
            updates["chuyen_de"] = cd
            if cd != (row.chuyen_de or None):
                notes.append(f"chuyên đề '{row.chuyen_de or ''}' → '{cd or ''}'")

        new_teacher = None
        if "teacher_id" in data and str(data.get("teacher_id")) != str(row.teacher_id):
            raw = data.get("teacher_id")
            if raw == "unassigned":
                new_teacher = conn.execute(select(teachers).where(teachers.c.cccd == _UNASSIGNED_CCCD)).fetchone()
                if not new_teacher:
                    return jsonify(ok=False, error="Không tìm thấy bản ghi 'Do trường phân công'.")
            else:
                try:
                    new_teacher = conn.execute(select(teachers).where(teachers.c.id == int(raw))).fetchone()
                except (ValueError, TypeError):
                    return jsonify(ok=False, error="Giáo viên không hợp lệ.")
                if not new_teacher:
                    return jsonify(ok=False, error="Không tìm thấy giáo viên.")
                if new_teacher.cccd != _UNASSIGNED_CCCD and _teacher_slot_busy(
                        conn, new_teacher.id, row.day_of_week, row.session_type, row.start_session,
                        end_session, row.subject, exclude_class_id=class_id):
                    return jsonify(ok=False, error=f"{_name_fmt(new_teacher.full_name)} đã có lớp khác trong khung giờ này.")
            updates["teacher_id"] = new_teacher.id

        if "location" in data:
            loc = (data.get("location") or "").strip() or None
            if loc and loc != row.location:
                all_rooms, unavailable = _available_rooms(conn, row.day_of_week, row.session_type, row.start_session,
                                                          row.duration, row.grade, row.subject, exclude_class_id=class_id)
                if loc not in all_rooms:
                    return jsonify(ok=False, error=f"Phòng {loc} không có trong danh sách phòng.")
                if loc in unavailable:
                    return jsonify(ok=False, error=f"Phòng {loc} {unavailable[loc]} trong khung giờ này.")
            updates["location"] = loc
            if loc != (row.location or None):
                notes.append(f"địa điểm '{row.location or ''}' → '{loc or ''}'")

        conn.execute(update(classes).where(classes.c.id == class_id).values(**updates))

        if new_teacher is not None:
            old_t = conn.execute(select(teachers).where(teachers.c.id == row.teacher_id)).fetchone() if row.teacher_id else None
            slot, ts = _cls_slot(row), now_vn()
            if old_t and old_t.cccd != _UNASSIGNED_CCCD:
                conn.execute(insert(teacher_class_log).values(
                    teacher_id=old_t.id, class_id=class_id, action='U', slot=slot, ts=ts))
            if new_teacher.cccd != _UNASSIGNED_CCCD:
                conn.execute(insert(teacher_class_log).values(
                    teacher_id=new_teacher.id, class_id=class_id, action='A', slot=slot, ts=ts))
            notes.append(f"GV {_name_fmt(old_t.full_name) if old_t else '—'} → {_name_fmt(new_teacher.full_name)}")
        if notes:
            _log_admin_action(conn, "update_class", f"#{class_id} K{row.grade}: " + "; ".join(notes), class_id=class_id)
        out = conn.execute(select(classes, teachers.c.full_name.label("teacher_name"))
                           .select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
                           .where(classes.c.id == class_id)).fetchone()
    _bump(event_type="class_update", grade=row.grade)
    return jsonify(ok=True, location=out.location, max_capacity=out.max_capacity, chuyen_de=out.chuyen_de or "",
                   teacher_id=out.teacher_id, teacher_name=_name_fmt(out.teacher_name) if out.teacher_name else "")


# ---------------------------------------------------------------------------
# Đổi giờ học của lớp (2 bước: kiểm tra → xác nhận)
# ---------------------------------------------------------------------------

def _slot_text(day, session, start, dur):
    return f"{day_name(day)} {'Sáng' if session == 'morning' else 'Chiều'} tiết {start}" + (f"–{start + dur - 1}" if dur > 1 else "")


def _parse_new_slot(data):
    """(slot dict, error). Same time rules as creating a class."""
    try:
        day = int(data.get("day_of_week")); start = int(data.get("start_session")); dur = int(data.get("duration"))
    except (TypeError, ValueError):
        return None, "Vui lòng chọn đủ thứ, tiết bắt đầu và thời lượng."
    ses = data.get("session_type")
    if not (2 <= day <= 7):
        return None, "Thứ phải từ 2 đến 7."
    if ses not in ("morning", "afternoon"):
        return None, "Buổi không hợp lệ."
    _err = _slot_error(dur, start)
    if _err:
        return None, _err
    return {"day": day, "session": ses, "start": start, "dur": dur}, None


def _reschedule_analysis(conn, cls, new):
    """Conflicts of moving `cls` to the `new` slot. Each: {code, level: block|warn, title, detail, items, resolution}.
    Only level 'block' stops the change; everything else is applied with a recorded warning."""
    end = new["start"] + new["dur"] - 1
    old_txt = _slot_text(cls.day_of_week, cls.session_type, cls.start_session, cls.duration)
    new_txt = _slot_text(new["day"], new["session"], new["start"], new["dur"])
    out = []
    teacher = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
    pe = _is_pe_subject(cls.subject)

    # 2) Giáo viên bận → chặn cứng
    if teacher is not None and teacher.cccd != _UNASSIGNED_CCCD:
        rows = conn.execute(select(classes.c.id, classes.c.grade, classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week,
                                   classes.c.session_type, classes.c.start_session, classes.c.duration)
                            .where(and_(classes.c.teacher_id == teacher.id, classes.c.id != cls.id,
                                        _slot_overlap(new["day"], new["session"], new["start"], end)))).fetchall()
        if pe:
            rows = [r for r in rows if not _is_pe_subject(r.subject)]
        if rows:
            out.append({"code": "teacher", "level": "block", "title": "Giáo viên đã có lớp khác trong khung giờ mới",
                        "detail": f"{_name_fmt(teacher.full_name)} đang dạy {len(rows)} lớp trùng với {new_txt}.",
                        "items": [f"Lớp #{r.id} · K{r.grade} · {r.subject or ''}{(' (CĐ: ' + r.chuyen_de + ')') if r.chuyen_de else ''} · {_slot_text(r.day_of_week, r.session_type, r.start_session, r.duration)}" for r in rows],
                        "resolution": "Không thể đổi giờ. Hãy điều chỉnh lịch của giáo viên này trước (đổi giờ/đổi giáo viên của lớp đang trùng), hoặc chọn khung giờ khác."})

    # 3) Phòng không dùng được → cảnh báo, gỡ phòng
    room_removed = False
    if cls.location:
        all_rooms, unavailable = _available_rooms(conn, new["day"], new["session"], new["start"], new["dur"],
                                                  cls.grade, cls.subject, exclude_class_id=cls.id)
        if cls.location not in all_rooms or cls.location in unavailable:
            room_removed = True
            out.append({"code": "room", "level": "warn", "title": "Phòng hiện tại không dùng được ở khung giờ mới",
                        "detail": f"Phòng {cls.location}: " + (unavailable.get(cls.location) or "không có trong danh sách phòng") + f" ({new_txt}).",
                        "items": [],
                        "resolution": "Khi xác nhận, hệ thống sẽ gỡ phòng khỏi lớp. Quản trị viên cần xếp phòng lại sau."})

    # Enrolled students
    members = conn.execute(select(students.c.id, students.c.full_name, students.c.class_name,
                                  enrollments.c.confirm_status)
                           .select_from(students.join(enrollments, enrollments.c.student_id == students.c.id))
                           .where(enrollments.c.class_id == cls.id)
                           .order_by(students.c.class_name, students.c.full_name)).fetchall()
    sids = [m.id for m in members]
    name_of = {m.id: m for m in members}

    # 1) Học sinh trùng giờ → cảnh báo, giữ nguyên
    clash = {}
    for i in range(0, len(sids), 500):
        for r in conn.execute(select(enrollments.c.student_id, enrollments.c.attend_periods, classes.c.id.label("cid"), classes.c.subject,
                                     classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type, classes.c.start_session,
                                     classes.c.duration)
                              .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id))
                              .where(and_(enrollments.c.student_id.in_(sids[i:i + 500]), classes.c.id != cls.id,
                                          _slot_overlap(new["day"], new["session"], new["start"], end)))).fetchall():
            if _periods(r.start_session, r.duration, r.attend_periods) & set(range(new["start"], end + 1)):
                clash.setdefault(r.student_id, []).append(r)
    if clash:
        items = []
        for sid in sorted(clash, key=lambda x: (name_of[x].class_name or "", _fold(name_of[x].full_name))):
            m = name_of[sid]
            for r in clash[sid]:
                items.append(f"{_name_fmt(m.full_name)} ({m.class_name or '—'}) trùng với {r.subject or 'môn khác'}{(' (CĐ: ' + r.chuyen_de + ')') if r.chuyen_de else ''} · {_slot_text(r.day_of_week, r.session_type, r.start_session, r.duration)}")
        out.append({"code": "student", "level": "warn", "count": len(clash),
                    "title": f"{len(clash)} học sinh sẽ bị trùng giờ",
                    "detail": f"Các em đã đăng ký lớp khác trùng với {new_txt}.",
                    "items": items,
                    "resolution": "Giữ nguyên học sinh trong lớp. Các em sẽ hiện ở tab “Học sinh trùng giờ” (Giai đoạn 3) để quản trị viên xử lý từng trường hợp."})

    # 1b) Học sinh đang học tách tiết lớp này → trở về học đủ tiết
    nsplit = conn.execute(select(func.count()).where(and_(enrollments.c.class_id == cls.id,
                                                           enrollments.c.attend_periods.isnot(None)))).scalar() or 0
    if nsplit:
        out.append({"code": "split", "level": "warn", "title": f"{nsplit} học sinh đang học tách tiết lớp này",
                    "detail": "Các em được cho học một phần số tiết của lớp này để tránh trùng giờ.",
                    "items": [],
                    "resolution": "Khi đổi giờ, quyền học tách tiết của lớp này bị xoá (học đủ tiết). Nếu sau đó trùng giờ, các em sẽ hiện lại ở tab “Học sinh trùng giờ” để xử lý lại."})

    # 4) Khung giờ ngoài quy định của môn
    teacher_group = teacher.subject_group if teacher is not None and teacher.cccd != _UNASSIGNED_CCCD else None
    if teacher_group:
        sg = _get_subj_grp_setting(conn, teacher_group)
        if sg.get("schedule_type") == "custom":
            free = {(r.day_of_week, r.session_type, r.tiet): r.free_grades for r in conn.execute(
                select(subject_group_slots).where(subject_group_slots.c.subject_group == teacher_group)).fetchall()}
            bad = [t for t in range(new["start"], end + 1)
                   if str(cls.grade) not in [x.strip() for x in (free.get((new["day"], new["session"], t), "") or "").split(",")]]
            if bad:
                out.append({"code": "slot_rule", "level": "warn", "title": "Khung giờ mới nằm ngoài lịch trống của tổ bộ môn",
                            "detail": f"Tổ {teacher_group} không đăng ký trống khối {cls.grade} ở tiết {', '.join(map(str, bad))} ({new_txt}).",
                            "items": [],
                            "resolution": "Vẫn cho đổi giờ nếu bạn xác nhận. Hệ thống ghi nhận lớp nằm ngoài lịch trống của tổ."})
    enforced = conn.execute(select(subject_schedule_settings.c.schedule_enforced)
                            .where(subject_schedule_settings.c.subject == (cls.subject or ""))).fetchone()
    if enforced and enforced.schedule_enforced and members:
        allowed = {}
        for r in conn.execute(select(class_subject_slots.c.class_name, class_subject_slots.c.day_of_week,
                                     class_subject_slots.c.session_type, class_subject_slots.c.start_session)
                              .where(class_subject_slots.c.subject == cls.subject)).fetchall():
            allowed.setdefault(r.class_name, set()).add((r.day_of_week, r.session_type, r.start_session))
        old_key = (cls.day_of_week, cls.session_type, cls.start_session)
        new_key = (new["day"], new["session"], new["start"])
        hit = [m for m in members if old_key in allowed.get(m.class_name, set()) and new_key not in allowed.get(m.class_name, set())]
        if hit:
            out.append({"code": "slot_rule", "level": "warn", "count": len(hit),
                        "title": f"{len(hit)} học sinh sẽ nằm ngoài khung giờ môn được phép của lớp chủ nhiệm",
                        "detail": f"Môn {cls.subject} đang bật “ép lịch”: khung giờ mới không nằm trong khung đã gán cho lớp chủ nhiệm của các em.",
                        "items": [f"{_name_fmt(m.full_name)} ({m.class_name})" for m in hit],
                        "resolution": "Giữ nguyên học sinh trong lớp. Nếu cần, cập nhật khung giờ của lớp chủ nhiệm cho môn này."})

    # 5) Dữ liệu đã chốt → cảnh báo + ghi lại
    acc = sum(1 for m in members if m.confirm_status == "accepted")
    pend = sum(1 for m in members if m.confirm_status == "pending")
    if members or cls.is_published or cls.phase3_published:
        phase = "Giai đoạn 2" if get_setting("student_reg_open", "0") == "1" else (
                "Giai đoạn 3" if get_setting("supplement_reg_open", "0") == "1" else "không có giai đoạn đăng ký nào đang mở")
        items = [f"{len(members)} học sinh đang đăng ký lớp này ({acc} đã xác nhận tham gia, {pend} đang chờ xác nhận)." if members else "Lớp chưa có học sinh đăng ký.",
                 f"Đang mở: {phase}. Lớp " + ("đang mở đăng ký" if (cls.is_published or cls.phase3_published) else "chưa mở đăng ký") + "."]
        out.append({"code": "data", "level": "warn", "title": "Thay đổi ảnh hưởng đến dữ liệu đã đăng ký",
                    "detail": f"Giờ học đổi từ {old_txt} sang {new_txt}.", "items": items,
                    "resolution": "Hệ thống ghi lại: nhật ký quản trị, nhật ký giáo viên và mục “Lớp đổi giờ” trong lịch sử của từng học sinh trong lớp."})
    return {"conflicts": out, "room_removed": room_removed, "members": [m.id for m in members],
            "old_txt": old_txt, "new_txt": new_txt}


@app.route("/admin/classes/<int:class_id>/reschedule/check", methods=["POST"])
@admin_required
def admin_class_reschedule_check(class_id):
    """Bước 1 → 2: kiểm tra giờ học mới, trả về các xung đột và hướng giải quyết (không ghi gì)."""
    new, err = _parse_new_slot(request.get_json(force=True, silent=True) or {})
    if err:
        return jsonify(ok=False, error=err)
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        if (new["day"], new["session"], new["start"], new["dur"]) == (cls.day_of_week, cls.session_type, cls.start_session, cls.duration):
            return jsonify(ok=False, error="Giờ học mới trùng với giờ học hiện tại.")
        res = _reschedule_analysis(conn, cls, new)
    blocked = any(c["level"] == "block" for c in res["conflicts"])
    return jsonify(ok=True, old=res["old_txt"], new=res["new_txt"], conflicts=res["conflicts"],
                   can_apply=not blocked, enrolled=len(res["members"]))


@app.route("/admin/classes/<int:class_id>/reschedule", methods=["POST"])
@admin_required
def admin_class_reschedule(class_id):
    """Bước 2: áp dụng đổi giờ. Kiểm tra lại ở server; xung đột loại 'block' (giáo viên bận) luôn bị từ chối."""
    new, err = _parse_new_slot(request.get_json(force=True, silent=True) or {})
    if err:
        return jsonify(ok=False, error=err)
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        if (new["day"], new["session"], new["start"], new["dur"]) == (cls.day_of_week, cls.session_type, cls.start_session, cls.duration):
            return jsonify(ok=False, error="Giờ học mới trùng với giờ học hiện tại.")
        res = _reschedule_analysis(conn, cls, new)
        blockers = [c for c in res["conflicts"] if c["level"] == "block"]
        if blockers:
            return jsonify(ok=False, error="Không thể đổi giờ: " + blockers[0]["title"] + ". Hãy điều chỉnh lịch của giáo viên trước.",
                           conflicts=res["conflicts"]), 409
        values = dict(day_of_week=new["day"], session_type=new["session"], start_session=new["start"], duration=new["dur"])
        if res["room_removed"]:
            values["location"] = None
        conn.execute(update(classes).where(classes.c.id == class_id).values(**values))
        ts = now_vn()
        warn_codes = sorted({c["code"] for c in res["conflicts"]})
        detail = f"#{class_id} K{cls.grade} {cls.subject or ''}: {res['old_txt']} → {res['new_txt']}"
        if res["room_removed"]:
            detail += f"; gỡ phòng {cls.location}"
        if warn_codes:
            detail += " (cảnh báo: " + ", ".join({"room": "phòng", "student": "học sinh trùng giờ", "slot_rule": "ngoài khung môn", "data": "dữ liệu đã đăng ký", "split": "học sinh học tách tiết"}[c] for c in warn_codes) + ")"
        _log_admin_action(conn, "reschedule_class", detail, class_id=class_id)
        teacher = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        if teacher is not None and teacher.cccd != _UNASSIGNED_CCCD:
            new_row = type("R", (), dict(day_of_week=new["day"], session_type=new["session"], start_session=new["start"],
                                         duration=new["dur"], grade=cls.grade, subject=cls.subject))()
            conn.execute(insert(teacher_class_log).values(teacher_id=teacher.id, class_id=class_id, action="M",
                                                          slot=_cls_slot(new_row), ts=ts))
        conn.execute(update(enrollments).where(and_(enrollments.c.class_id == class_id, enrollments.c.attend_periods.isnot(None)))
                     .values(attend_periods=None))
        if res["members"]:
            note = f"admin: {res['old_txt']} → {res['new_txt']}"
            conn.execute(insert(student_enroll_log), [
                {"student_id": sid, "class_id": class_id, "action": "T", "ts": ts, "note": note} for sid in res["members"]])
    _counts_cache_invalidate()
    _bump(event_type="class_update", grade=cls.grade)
    return jsonify(ok=True, room_removed=res["room_removed"], students=len(res["members"]))



@app.route("/admin/classes/import-template")
@admin_required
def admin_import_classes_template():
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách lớp"
    hfill = PatternFill("solid", fgColor="0EA5E9")
    hfont = Font(bold=True, color="FFFFFF", size=10)
    thin  = Side(style="thin", color="CBD5E1")
    bdr   = Border(left=thin, right=thin, top=thin, bottom=thin)
    HEADERS = ["Tên giáo viên", "Môn (đầy đủ)", "Chuyên đề", "Khối", "Buổi", "Thứ", "Tiết bắt đầu", "Số tiết", "Sĩ số", "Địa điểm"]
    WIDTHS  = [30, 16, 22, 8, 10, 8, 16, 10, 10, 30]
    NOTES   = [
        "Để trống nếu do trường phân công",
        "Tiếng Anh / Ngữ Văn / Vật lý / Hóa học / Toán",
        "VD: Văn học dân gian, Đại số và giải tích... (không bắt buộc)",
        "10, 11 hoặc 12",
        "Sáng hoặc Chiều",
        "2 đến 7 (Thứ Hai đến Thứ Bảy)",
        "1 (Tiết 1-2) hoặc 3 (Tiết 3-4)",
        "Thường là 2",
        "Mặc định 50 nếu bỏ trống",
        "Tên phòng đúng như sheet 'Danh sách phòng'. Để trống, sai tên hoặc trùng phòng cùng khung giờ → chưa xếp phòng",
    ]
    for c, (h, w) in enumerate(zip(HEADERS, WIDTHS), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = hfont; cell.fill = hfill; cell.border = bdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c)].width = w
    # Note row
    note_fill = PatternFill("solid", fgColor="FFFBEB")
    for c, note in enumerate(NOTES, 1):
        cell = ws.cell(row=2, column=c, value=note)
        cell.fill = note_fill; cell.border = bdr
        cell.font = Font(size=9, color="92400E", italic=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 64
    with engine.connect() as _c:
        room_names = sorted([r.name for r in _c.execute(select(rooms.c.name)).fetchall()], key=_room_sort_key)
    r1 = room_names[0] if room_names else "Phòng 1 - Khu A- Tầng 1"
    r2 = room_names[1] if len(room_names) > 1 else "Phòng 2 - Khu A- Tầng 1"
    # Sample rows
    samples = [
        ("Nguyễn Văn A", "Toán", "Đại số và giải tích", 10, "Chiều", 3, 1, 2, 50, r1),
        ("Lê Thị B", "Tiếng Anh", "", 11, "Chiều", 4, 3, 2, 40, r2),
        ("", "Ngữ Văn", "Văn học dân gian", 12, "Sáng", 7, 1, 2, "", ""),
    ]
    sfill_a = PatternFill("solid", fgColor="F0F9FF")
    sfill_b = PatternFill("solid", fgColor="FFFFFF")
    for i, row in enumerate(samples):
        fill = sfill_a if i % 2 == 0 else sfill_b
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=i+3, column=c, value=v)
            cell.fill = fill; cell.border = bdr
            cell.font = Font(size=10)
            cell.alignment = Alignment(horizontal="center" if 3 <= c <= 9 else "left", vertical="center")
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A1:J{len(samples)+2}"
    # Sheet 2: valid room names, to copy into the "Địa điểm" column
    ws2 = wb.create_sheet("Danh sách phòng")
    for c, h in enumerate(["STT", "Tên phòng"], 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = hfont; cell.fill = hfill; cell.border = bdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for n, name in enumerate(room_names, 1):
        ws2.cell(row=n + 1, column=1, value=n).border = bdr
        ws2.cell(row=n + 1, column=2, value=name).border = bdr
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 40
    ws2.freeze_panes = "A2"
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name="mau_import_lop.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/api/class-available-teachers/<int:class_id>")
@admin_required
def api_class_available_teachers(class_id):
    """Return all real teachers with a conflict flag for the given class's time slot."""
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp"), 404
        end_session = cls.start_session + cls.duration - 1
        busy_ids = {r.teacher_id for r in conn.execute(
            select(classes.c.teacher_id, classes.c.subject).where(and_(
                classes.c.id != class_id,
                classes.c.day_of_week == cls.day_of_week,
                classes.c.session_type == cls.session_type,
                classes.c.start_session <= end_session,
                (classes.c.start_session + classes.c.duration - 1) >= cls.start_session,
            ))
        ).fetchall() if not (_is_pe_subject(cls.subject) and _is_pe_subject(r.subject))}
        all_teachers = conn.execute(
            select(teachers)
            .where(teachers.c.cccd != _UNASSIGNED_CCCD)
            .order_by(teachers.c.subject_group, teachers.c.full_name)
        ).fetchall()
    class_subject = cls.subject or ""
    return jsonify(ok=True, class_subject=class_subject, teachers=[{
        "id": t.id,
        "full_name": _name_fmt(t.full_name),
        "subject_group": t.subject_group or "",
        "has_conflict": t.id in busy_ids,
    } for t in all_teachers])


@app.route("/admin/classes/<int:class_id>/reassign-teacher", methods=["POST"])
@admin_required
def admin_class_reassign_teacher(class_id):
    """Move a class to another teacher (or to 'Do truong phan cong') without changing room/capacity."""
    data = request.get_json(force=True)
    raw = data.get("teacher_id")
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        if raw == "unassigned":
            ua = conn.execute(
                select(teachers).where(teachers.c.cccd == _UNASSIGNED_CCCD)
            ).fetchone()
            if not ua:
                return jsonify(ok=False, error="Không tìm thấy bản ghi 'Do trường phân công'.")
            new_teacher_id = ua.id
            new_name = ua.full_name
        else:
            try:
                new_teacher_id = int(raw)
            except (TypeError, ValueError):
                return jsonify(ok=False, error="Thiếu ID giáo viên.")
            t = conn.execute(select(teachers).where(teachers.c.id == new_teacher_id)).fetchone()
            if not t:
                return jsonify(ok=False, error="Không tìm thấy giáo viên.")
            # Check teacher time conflict
            end_session = cls.start_session + cls.duration - 1
            if _teacher_slot_busy(conn, new_teacher_id, cls.day_of_week, cls.session_type, cls.start_session,
                                  end_session, cls.subject, exclude_class_id=class_id):
                return jsonify(ok=False, error=f"{_name_fmt(t.full_name)} đã có lớp khác trong khung giờ này.")
            new_name = t.full_name
        old_t = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone() if cls.teacher_id else None
        old_name = _name_fmt(old_t.full_name) if old_t else "—"
        conn.execute(update(classes).where(classes.c.id == class_id).values(teacher_id=new_teacher_id))
        _log_admin_action(conn, "reassign_teacher",
            f"#{class_id} K{cls.grade}: {old_name} → {_name_fmt(new_name)}",
            class_id=class_id)
    _bump(event_type="class_update", grade=cls.grade)
    return jsonify(ok=True, new_teacher_name=new_name)


@app.route("/admin/classes/<int:class_id>/assign-teacher", methods=["POST"])
@admin_required
def admin_class_assign_teacher(class_id):
    data       = request.get_json(force=True)
    teacher_id = data.get("teacher_id")
    location   = (data.get("location") or "").strip() or None   # None = keep the room the class already has
    if not teacher_id:
        return jsonify(ok=False, error="Chưa chọn giáo viên.")
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        if not teacher_row:
            return jsonify(ok=False, error="Không tìm thấy giáo viên.")
        # Check teacher time conflict
        if teacher_row.cccd != _UNASSIGNED_CCCD:
            end_session = cls.start_session + cls.duration - 1
            t_conflict = _teacher_slot_busy(conn, teacher_id, cls.day_of_week, cls.session_type,
                                            cls.start_session, end_session,
                                            teacher_row.subject_group or cls.subject, exclude_class_id=class_id)
            if t_conflict:
                return jsonify(ok=False, error=f"{_name_fmt(teacher_row.full_name)} đã có lớp khác trong khung giờ này.")
        keep_room = location is None
        location  = cls.location if keep_room else location
        if location:
            end_session = cls.start_session + cls.duration - 1
            if _room_slot_booked(conn, location, cls.day_of_week, cls.session_type, cls.start_session,
                                 end_session, teacher_row.subject_group or cls.subject, exclude_class_id=class_id):
                msg = (f"Phòng {location} (phòng hiện tại của lớp) không còn phù hợp sau khi đổi giáo viên. Vui lòng chọn phòng khác."
                       if keep_room else f"Phòng {location} đã bị đặt trong khung giờ này.")
                return jsonify(ok=False, error=msg)
        conn.execute(
            update(classes).where(classes.c.id == class_id).values(
                teacher_id=teacher_id,
                subject=teacher_row.subject_group,
                location=location,
            )
        )
        slot = _cls_slot(cls)
        ts   = now_vn()
        # If class had a real teacher before (not unassigned placeholder), log unassign for them
        old_teacher = conn.execute(
            select(teachers).where(teachers.c.id == cls.teacher_id)
        ).fetchone()
        if old_teacher and old_teacher.cccd != _UNASSIGNED_CCCD and cls.teacher_id != teacher_id:
            conn.execute(insert(teacher_class_log).values(
                teacher_id=cls.teacher_id, class_id=class_id, action='U', slot=slot, ts=ts
            ))
        conn.execute(insert(teacher_class_log).values(
            teacher_id=teacher_id, class_id=class_id, action='A', slot=slot, ts=ts
        ))
    _bump(event_type="class", grade=cls.grade)
    return jsonify(ok=True, teacher_name=teacher_row.full_name, subject=teacher_row.subject_group)


@app.route("/api/admin/merge-options/<int:class_id>")
@admin_required
def api_admin_merge_options(class_id):
    with engine.connect() as conn:
        base = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not base:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404

        # Mergeable classes: same grade, subject, day, session, start, duration — not the base itself
        mergeable_raw = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.cccd.label("teacher_cccd"))
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(
                classes.c.grade == base.grade,
                classes.c.subject == base.subject,
                classes.c.day_of_week == base.day_of_week,
                classes.c.session_type == base.session_type,
                classes.c.start_session == base.start_session,
                classes.c.duration == base.duration,
                classes.c.id != class_id,
            ))
        ).fetchall()

        # Enrollment counts for mergeable classes
        all_ids = [class_id] + [c.id for c in mergeable_raw]
        cnt_rows = conn.execute(
            select(enrollments.c.class_id, func.count().label("cnt"))
            .where(enrollments.c.class_id.in_(all_ids))
            .group_by(enrollments.c.class_id)
        ).fetchall()
        cnt_map = {r.class_id: r.cnt for r in cnt_rows}

        # Available teachers: check conflicts
        base_teacher = conn.execute(select(teachers).where(teachers.c.id == base.teacher_id)).fetchone()
        subject_group = base_teacher.subject_group if base_teacher else None
        all_teachers = conn.execute(
            select(teachers).where(teachers.c.cccd != _UNASSIGNED_CCCD)
            .order_by(teachers.c.subject_group, teachers.c.full_name)
        ).fetchall()

        # Check conflicts for each teacher
        teacher_list = []
        for t in all_teachers:
            conflict = conn.execute(
                select(classes.c.id).where(and_(
                    classes.c.teacher_id == t.id,
                    classes.c.day_of_week == base.day_of_week,
                    classes.c.session_type == base.session_type,
                    classes.c.start_session < base.start_session + base.duration,
                    classes.c.start_session + classes.c.duration > base.start_session,
                    classes.c.id != class_id,
                ))
            ).fetchone()
            teacher_list.append({
                "id": t.id, "full_name": t.full_name,
                "subject_group": t.subject_group or "",
                "same_group": t.subject_group == subject_group,
                "has_conflict": conflict is not None,
            })

        # Available rooms: not occupied at same time slot
        busy_rows = conn.execute(
            select(classes.c.location).where(and_(
                classes.c.location != None,
                classes.c.location != '',
                classes.c.day_of_week == base.day_of_week,
                classes.c.session_type == base.session_type,
                classes.c.start_session < base.start_session + base.duration,
                classes.c.start_session + classes.c.duration > base.start_session,
                classes.c.id != class_id,
            ))
        ).fetchall()
        busy_rooms = {r.location for r in busy_rows}

        all_rooms_rows = conn.execute(
            select(classes.c.location).distinct().where(
                and_(classes.c.location != None, classes.c.location != '')
            )
        ).fetchall()
        all_rooms = sorted({r.location for r in all_rooms_rows} - busy_rooms)

    base_enrolled = cnt_map.get(class_id, 0)
    base_subject_group = base_teacher.subject_group if base_teacher else ""
    return jsonify(
        ok=True,
        base={
            "id": base.id,
            "grade": base.grade,
            "subject": base.subject or "",
            "chuyen_de": base.chuyen_de or "",
            "subject_group": base_subject_group or "",
            "day_of_week": base.day_of_week,
            "session_type": base.session_type,
            "start_session": base.start_session,
            "duration": base.duration,
            "max_capacity": base.max_capacity,
            "location": base.location or "",
            "teacher_id": base.teacher_id,
            "enrolled": base_enrolled,
        },
        mergeable=[{
            "id": c.id,
            "teacher_name": c.teacher_name,
            "teacher_cccd": c.teacher_cccd,
            "max_capacity": c.max_capacity,
            "location": c.location or "",
            "enrolled": cnt_map.get(c.id, 0),
        } for c in mergeable_raw],
        teachers=teacher_list,
        rooms=all_rooms,
    )


@app.route("/api/admin/merge-classes", methods=["POST"])
@admin_required
def api_admin_merge_classes():
    data = request.get_json(silent=True) or {}
    base_class_id   = data.get("base_class_id")
    source_ids      = data.get("source_class_ids", [])  # classes to absorb
    teacher_id_raw  = data.get("teacher_id", "unassigned")
    location        = (data.get("location") or "").strip()
    max_capacity    = data.get("max_capacity")

    if not base_class_id or not source_ids:
        return jsonify(ok=False, error="Thiếu thông tin lớp gộp."), 400

    with engine.connect() as conn:
        base = conn.execute(select(classes).where(classes.c.id == base_class_id)).fetchone()
        if not base:
            return jsonify(ok=False, error="Không tìm thấy lớp gốc."), 404

        # Resolve teacher
        if teacher_id_raw == "unassigned":
            unassigned = conn.execute(
                select(teachers).where(teachers.c.cccd == _UNASSIGNED_CCCD)
            ).fetchone()
            new_teacher_id = unassigned.id if unassigned else base.teacher_id
        else:
            try:
                new_teacher_id = int(teacher_id_raw)
            except (ValueError, TypeError):
                new_teacher_id = base.teacher_id

        # Validate source classes (must be same grade/subject/slot)
        valid_sources = conn.execute(
            select(classes).where(and_(
                classes.c.id.in_(source_ids),
                classes.c.grade == base.grade,
                classes.c.subject == base.subject,
                classes.c.day_of_week == base.day_of_week,
                classes.c.session_type == base.session_type,
                classes.c.start_session == base.start_session,
            ))
        ).fetchall()
        valid_source_ids = [c.id for c in valid_sources]

        # Count total enrolled (for capacity validation)
        total_enrolled = conn.execute(
            select(func.count()).where(
                enrollments.c.class_id.in_([base_class_id] + valid_source_ids)
            )
        ).scalar() or 0

        if max_capacity is not None and int(max_capacity) < total_enrolled:
            return jsonify(ok=False, error=f"Sĩ số tối thiểu phải ≥ {total_enrolled} (tổng HS đăng ký)."), 400

        # Get existing base enrollments to avoid duplicates
        base_enrolled_ids = {r.student_id for r in conn.execute(
            select(enrollments.c.student_id).where(enrollments.c.class_id == base_class_id)
        ).fetchall()}

    ts = now_vn()
    with engine.begin() as conn:
        # Move enrollments from source classes to base, skip duplicates
        for src_id in valid_source_ids:
            src_students = conn.execute(
                select(enrollments).where(enrollments.c.class_id == src_id)
            ).fetchall()
            for row in src_students:
                if row.student_id not in base_enrolled_ids:
                    conn.execute(update(enrollments).where(enrollments.c.id == row.id).values(class_id=base_class_id))
                    conn.execute(insert(student_enroll_log).values(
                        student_id=row.student_id, class_id=base_class_id, action="A", ts=ts
                    ))
                    base_enrolled_ids.add(row.student_id)
                else:
                    # Duplicate: just delete from source
                    conn.execute(delete(enrollments).where(enrollments.c.id == row.id))
                conn.execute(insert(student_enroll_log).values(
                    student_id=row.student_id, class_id=src_id, action="D", ts=ts
                ))

        # Delete source classes
        conn.execute(delete(classes).where(classes.c.id.in_(valid_source_ids)))

        # Update base class: teacher, location, max_capacity
        update_vals = {"teacher_id": new_teacher_id}
        if location and location != "Xếp sau":
            update_vals["location"] = location
        if max_capacity is not None:
            update_vals["max_capacity"] = int(max_capacity)
        conn.execute(update(classes).where(classes.c.id == base_class_id).values(**update_vals))
        src_str = ", ".join(f"#{i}" for i in valid_source_ids)
        _log_admin_action(conn, "merge_class",
            f"Gộp {src_str} vào #{base_class_id} K{base.grade} ({total_enrolled} HS)",
            class_id=base_class_id)

    _bump(event_type="class", grade=base.grade)
    return jsonify(ok=True, base_class_id=base_class_id, merged_count=len(valid_source_ids))


@app.route("/admin/classes/<int:class_id>/split", methods=["POST"])
@admin_required
def admin_class_split(class_id):
    import random as _random
    data     = request.get_json(force=True)
    original = data.get("original", {})
    splits   = data.get("splits", [])
    if not splits:
        return jsonify(ok=False, error="Không có lớp tách nào.")
    orig_teacher_id = original.get("teacher_id")
    orig_location   = (original.get("location") or "").strip() or None   # None = keep current room
    orig_capacity   = int(original.get("max_capacity") or 0) or None
    if not orig_teacher_id:
        return jsonify(ok=False, error="Chưa chọn giáo viên cho lớp gốc.")
    for i, sp in enumerate(splits, 1):
        if not sp.get("teacher_id"):
            return jsonify(ok=False, error=f"Chưa chọn giáo viên cho lớp tách {i}.")
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        orig_teacher = conn.execute(select(teachers).where(teachers.c.id == orig_teacher_id)).fetchone()
        if not orig_teacher:
            return jsonify(ok=False, error="Không tìm thấy giáo viên.")
        enrolled = conn.execute(
            select(enrollments.c.id, enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
        ).fetchall()
        enroll_list = list(enrolled)
        _random.shuffle(enroll_list)
        s_code = 'S' if cls.session_type == 'morning' else 'C'
        ts = now_vn()
        new_class_ids = []
        offset = 0
        for sp in splits:
            sp_teacher_id = int(sp["teacher_id"])
            sp_location   = (sp.get("location") or "").strip() or None
            sp_capacity   = int(sp.get("max_capacity") or 50)
            sp_teacher = conn.execute(select(teachers).where(teachers.c.id == sp_teacher_id)).fetchone()
            sp_subj = (sp_teacher.subject_group if sp_teacher else None) or cls.subject or ""
            result = conn.execute(insert(classes).values(
                teacher_id    = sp_teacher_id,
                grade         = cls.grade,
                duration      = cls.duration,
                day_of_week   = cls.day_of_week,
                session_type  = cls.session_type,
                start_session = cls.start_session,
                subject       = sp_subj,
                location      = sp_location,
                max_capacity  = sp_capacity,
                extra_data    = None,
                is_published  = cls.is_published,
                phase3_published = cls.phase3_published,
                created_at    = ts,
            ))
            new_cid = result.inserted_primary_key[0]
            new_class_ids.append(new_cid)
            batch = enroll_list[offset:offset + sp_capacity]
            for row in batch:
                conn.execute(
                    update(enrollments).where(enrollments.c.id == row.id).values(class_id=new_cid)
                )
            offset += sp_capacity
            conn.execute(insert(teacher_class_log).values(
                teacher_id=sp_teacher_id, class_id=new_cid, action='C',
                slot=f"T{cls.day_of_week}{s_code}{cls.start_session}x{cls.duration}|G{cls.grade}|{sp_subj}",
                ts=ts,
            ))
        orig_subj = orig_teacher.subject_group or cls.subject or ""
        conn.execute(update(classes).where(classes.c.id == class_id).values(
            teacher_id  =orig_teacher_id,
            subject     =orig_subj,
            location    =orig_location if orig_location else cls.location,
            max_capacity=orig_capacity,
        ))
        conn.execute(insert(teacher_class_log).values(
            teacher_id=orig_teacher_id, class_id=class_id, action='A',
            slot=f"T{cls.day_of_week}{s_code}{cls.start_session}x{cls.duration}|G{cls.grade}|{orig_subj}",
            ts=ts,
        ))
        new_str = ", ".join(f"#{i}" for i in new_class_ids)
        _log_admin_action(conn, "split_class",
            f"Tách #{class_id} K{cls.grade} → {new_str} ({len(enroll_list)} HS phân chia)",
            class_id=class_id)
    _bump(event_type="class", grade=cls.grade)
    return jsonify(ok=True, new_class_ids=new_class_ids)


@app.route("/admin/classes/available-for-slot")
@admin_required
def admin_classes_available_for_slot():
    """Return unassigned classes (location IS NULL) matching a given slot."""
    session_type  = request.args.get("session")
    day_of_week   = request.args.get("day",   type=int)
    start_session = request.args.get("start", type=int)
    if not all([session_type, day_of_week, start_session]):
        return jsonify(ok=False, error="Thiếu tham số.")
    with engine.connect() as conn:
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(
                classes.c.session_type  == session_type,
                classes.c.day_of_week   == day_of_week,
                classes.c.start_session <= start_session,
                (classes.c.start_session + classes.c.duration - 1) >= start_session,
                classes.c.location.is_(None),
            ))
            .order_by(classes.c.grade, teachers.c.subject_group, teachers.c.full_name)
        ).fetchall()
        class_ids = [r.id for r in rows]
        enrolled_map: dict = {}
        if class_ids:
            ecnt = conn.execute(
                select(enrollments.c.class_id, func.count().label("cnt"))
                .where(enrollments.c.class_id.in_(class_ids))
                .group_by(enrollments.c.class_id)
            ).fetchall()
            enrolled_map = {r.class_id: r.cnt for r in ecnt}
    return jsonify(ok=True, classes=[
        {"id": r.id, "teacher": r.teacher_name,
         "subject": r.subject_group or r.subject or "",
         "chuyen_de": r.chuyen_de or "",
         "grade": r.grade,
         "enrolled": enrolled_map.get(r.id, 0),
         "max_capacity": r.max_capacity}
        for r in rows
    ])


@app.route("/admin/classes/<int:class_id>/unassign-room", methods=["POST"])
@admin_required
def admin_class_unassign_room(class_id):
    """Clear room assignment for a class (set location=NULL) without deleting the class."""
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        old_room = cls.location or "—"
        conn.execute(update(classes).where(classes.c.id == class_id).values(location=None))
        _log_admin_action(conn, "unassign_room",
            f"#{class_id} K{cls.grade}: gỡ phòng {old_room}",
            class_id=class_id)
        _bump("class_update", cls.grade)
    return jsonify(ok=True)


@app.route("/admin/classes/<int:class_id>/assign-room", methods=["POST"])
@admin_required
def admin_class_assign_room(class_id):
    """Assign an existing (location=NULL) class to a room, with conflict check."""
    data     = request.get_json(force=True)
    location = (data.get("location") or "").strip()
    if not location:
        return jsonify(ok=False, error="Chưa chọn phòng.")
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        end_session = cls.start_session + cls.duration - 1
        if _room_slot_booked(conn, location, cls.day_of_week, cls.session_type, cls.start_session,
                             end_session, cls.subject, exclude_class_id=class_id):
            return jsonify(ok=False, error=f"Phòng {location} đã bị đặt trong khung giờ này.")
        conn.execute(
            update(classes).where(classes.c.id == class_id).values(location=location)
        )
        old_room = cls.location or "—"
        _log_admin_action(conn, "assign_room",
            f"#{class_id} K{cls.grade}: {old_room} → {location}",
            class_id=class_id)
    _bump(event_type="class", grade=cls.grade)
    return jsonify(ok=True)


@app.route("/teacher/classes/<int:class_id>/assign-room", methods=["POST"])
@teacher_required
def teacher_class_assign_room(class_id):
    """Allow teacher to self-assign a room when teacher_room_select setting is on."""
    if get_setting("teacher_room_select", "0") != "1":
        return jsonify(ok=False, error="Chức năng chọn phòng chưa được bật.")
    data     = request.get_json(force=True)
    location = (data.get("location") or "").strip() or None
    teacher_id = session["user_id"]
    with engine.begin() as conn:
        cls = conn.execute(
            select(classes).where(and_(classes.c.id == class_id, classes.c.teacher_id == teacher_id))
        ).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp.")
        if location:
            end_session = cls.start_session + cls.duration - 1
            if _room_slot_booked(conn, location, cls.day_of_week, cls.session_type, cls.start_session,
                                 end_session, cls.subject, exclude_class_id=class_id):
                return jsonify(ok=False, error=f"Phòng {location} đã được xếp cho lớp khác trong khung giờ này.")
            ext_conflict = conn.execute(
                select(room_external_busy.c.id).where(and_(
                    room_external_busy.c.room_name    == location,
                    room_external_busy.c.day_of_week  == cls.day_of_week,
                    room_external_busy.c.session_type == cls.session_type,
                    room_external_busy.c.tiet >= cls.start_session,
                    room_external_busy.c.tiet <= end_session,
                ))
            ).fetchone()
            if ext_conflict:
                return jsonify(ok=False, error=f"Phòng {location} đang bận (lịch ngoài) trong khung giờ này.")
        conn.execute(update(classes).where(classes.c.id == class_id).values(location=location))
    _bump(event_type="class", grade=cls.grade)
    return jsonify(ok=True)


@app.route("/api/teacher/homeroom-students")
@teacher_required
def api_teacher_homeroom_students():
    """Return homeroom students with enrollment counts for real-time refresh."""
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        if not teacher_row:
            return jsonify(ok=False, error="Không tìm thấy giáo viên"), 404
        hroom = conn.execute(
            select(homeroom_classes).where(homeroom_classes.c.gvcn_name == teacher_row.full_name)
        ).fetchone()
        if not hroom:
            return jsonify(ok=False, error="Không phải GVCN"), 403
        hs = conn.execute(
            select(students)
            .where(students.c.class_name == hroom.class_name)
            .order_by(students.c.full_name)
        ).fetchall()
        _cnt_map = {}
        if hs:
            _stu_ids = [s.id for s in hs]
            _cnt_rows = conn.execute(
                select(enrollments.c.student_id, func.count().label("cnt"))
                .where(and_(enrollments.c.student_id.in_(_stu_ids), _registered_clause()))
                .group_by(enrollments.c.student_id)
            ).fetchall()
            _cnt_map = {r.student_id: r.cnt for r in _cnt_rows}
        att_map = _att_absence_counts(conn, [x.id for x in hs]) if hs else {}
        result = []
        for s in hs:
            cnt = _cnt_map.get(s.id, 0)
            result.append({
                "absent": att_map.get(s.id, {}).get("abs", 0),
                "late": att_map.get(s.id, {}).get("late", 0),
                "id": s.id,
                "full_name": _name_fmt(s.full_name),
                "cccd": s.cccd,
                "gender": s.gender or "—",
                "enrolled_count": cnt,
                "activated": bool(s.password_hash and not s.is_first_login),
                "last_seen_at": s.last_seen_at,
            })
    return jsonify(ok=True, class_name=hroom.class_name, students=result)


@app.route("/api/teacher/student/<int:student_id>/schedule")
@teacher_required
def api_teacher_student_schedule(student_id):
    """Return student's enrolled schedule. Verifies student is in teacher's homeroom."""
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not st:
            return jsonify(ok=False, error="Không tìm thấy học sinh"), 404
        # verify homeroom ownership
        hroom = conn.execute(
            select(homeroom_classes).where(homeroom_classes.c.gvcn_name == teacher_row.full_name)
        ).fetchone()
        if not hroom or st.class_name != hroom.class_name:
            return jsonify(ok=False, error="Không có quyền xem học sinh này"), 403
        enrolled = conn.execute(
            select(
                classes.c.id.label("class_id"),
                classes.c.grade, classes.c.day_of_week, classes.c.session_type,
                classes.c.start_session, classes.c.duration, classes.c.subject, classes.c.chuyen_de, classes.c.location,
                teachers.c.full_name.label("teacher_name"), teachers.c.subject_group,
                enrollments.c.enrolled_at,
                enrollments.c.attend_periods,
            )
            .join(enrollments, classes.c.id == enrollments.c.class_id)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(enrollments.c.student_id == student_id)
            .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()
    schedule = [{
        "class_id": e.class_id,
        "subject": e.subject or e.subject_group or "—",
        "chuyen_de": e.chuyen_de or "",
        "teacher": _name_fmt(e.teacher_name),
        "day_label": day_name(e.day_of_week),
        "session_type": e.session_type,
        "session_label": "Sáng" if e.session_type == "morning" else "Chiều",
        "start_session": e.start_session,
        "end_session": e.start_session + e.duration - 1,
        "location": e.location or "—",
    } for e in enrolled]
    return jsonify(ok=True, student={
        "id": st.id, "full_name": _name_fmt(st.full_name),
        "cccd": st.cccd, "class_name": st.class_name, "grade": st.grade,
    }, schedule=schedule)


@app.route("/api/teacher/student/<int:student_id>/log")
@teacher_required
def api_teacher_student_log(student_id):
    """Return student activity log. Verifies student is in teacher's homeroom."""
    teacher_id = session["user_id"]
    with engine.connect() as conn:
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == teacher_id)).fetchone()
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not st:
            return jsonify(ok=False, error="Không tìm thấy học sinh"), 404
        hroom = conn.execute(
            select(homeroom_classes).where(homeroom_classes.c.gvcn_name == teacher_row.full_name)
        ).fetchone()
        if not hroom or st.class_name != hroom.class_name:
            return jsonify(ok=False, error="Không có quyền"), 403
        rows = conn.execute(
            select(student_enroll_log, classes.c.day_of_week, classes.c.session_type,
                   classes.c.start_session, classes.c.duration, classes.c.subject, classes.c.chuyen_de,
                   teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .outerjoin(classes, student_enroll_log.c.class_id == classes.c.id)
            .outerjoin(teachers, classes.c.teacher_id == teachers.c.id)
            .where(student_enroll_log.c.student_id == student_id)
            .order_by(student_enroll_log.c.id.desc()).limit(200)
        ).fetchall()
    result = []
    for r in rows:
        subject = r.subject or r.subject_group or "—"
        slot_label = (session_label(r.session_type, r.start_session, r.duration) + f" – {day_name(r.day_of_week)}") if r.day_of_week else "—"
        result.append({
            "action": _ENROLL_LABEL.get(r.action, r.action),
            "subject": subject,
            "chuyen_de": r.chuyen_de or "",
            "teacher": _name_fmt(r.teacher_name) if r.teacher_name else "—",
            "slot": slot_label,
            "ts": r.ts,
        })
    return jsonify(ok=True, log=result)


@app.route("/admin/classes/add-manual", methods=["POST"])
@admin_required
def admin_add_class_manual():
    data = request.get_json(force=True)
    teacher_name  = (data.get("teacher_name") or "").strip()
    school_assign = not teacher_name   # empty name → school-assigned placeholder
    subject_input = (data.get("subject") or "").strip()
    chuyen_de_input = (data.get("chuyen_de") or "").strip()
    notes_input   = (data.get("notes") or "").strip()
    grade         = data.get("grade")
    session_type  = data.get("session_type")
    day_of_week   = data.get("day_of_week")
    start_session = data.get("start_session")
    duration      = int(data.get("duration") or 2)

    if not all([grade, session_type, day_of_week, start_session]):
        return jsonify(ok=False, error="Thiếu thông tin bắt buộc.")
    if not teacher_name and not subject_input:
        return jsonify(ok=False, error="Khi chọn 'Do trường phân công', phải chọn môn học.")

    try:
        grade         = int(grade)
        day_of_week   = int(day_of_week)
        start_session = int(start_session)
    except (ValueError, TypeError):
        return jsonify(ok=False, error="Dữ liệu không hợp lệ.")

    with engine.connect() as conn:
        if school_assign:
            # Validate subject_input exists as a subject_group in teachers table (case-insensitive)
            valid_groups_rows = conn.execute(
                select(teachers.c.subject_group)
                .where(teachers.c.cccd != _UNASSIGNED_CCCD)
            ).fetchall()
            valid_groups_ci = {r.subject_group.lower(): r.subject_group
                               for r in valid_groups_rows if r.subject_group}
            if subject_input:
                canonical = valid_groups_ci.get(subject_input.lower())
                if not canonical:
                    return jsonify(ok=False, error=f"Môn '{subject_input}' không có trong tổ bộ môn của bất kỳ giáo viên nào trong hệ thống.")
                subject_input = canonical  # normalize
            teacher_row = conn.execute(
                select(teachers).where(teachers.c.cccd == _UNASSIGNED_CCCD)
            ).fetchone()
            if not teacher_row:
                return jsonify(ok=False, error="Không tìm thấy bản ghi 'Do trường phân công' trong hệ thống.")
        else:
            def _sdiac(s):
                import unicodedata as _ud
                return ''.join(c for c in _ud.normalize('NFD', s) if _ud.category(c) != 'Mn').lower()
            teacher_row = conn.execute(
                select(teachers).where(func.lower(func.trim(teachers.c.full_name)) == teacher_name.lower())
            ).fetchone()
            if not teacher_row:
                # diacritic-stripped fallback
                all_t = conn.execute(select(teachers)).fetchall()
                stripped_q = _sdiac(teacher_name)
                teacher_row = next((t for t in all_t if _sdiac(t.full_name) == stripped_q), None)
            if not teacher_row:
                return jsonify(ok=False, error=f"Không tìm thấy giáo viên '{teacher_name}'.")

        if school_assign:
            # School-assigned: allow multiple classes at same slot+subject IF chuyen_de differs
            existing_same = conn.execute(
                select(classes.c.id, classes.c.chuyen_de).where(and_(
                    classes.c.teacher_id    == teacher_row.id,
                    classes.c.grade         == grade,
                    classes.c.day_of_week   == day_of_week,
                    classes.c.session_type  == session_type,
                    classes.c.start_session == start_session,
                    classes.c.subject       == subject_input,
                ))
            ).fetchall()
            if existing_same:
                if not chuyen_de_input:
                    return jsonify(ok=False,
                        error="Đã có lớp cùng môn cùng khung giờ. Nhập Chuyên đề để phân biệt hai lớp.")
                taken = {(r.chuyen_de or "").strip() for r in existing_same}
                if chuyen_de_input in taken:
                    return jsonify(ok=False,
                        error=f"Chuyên đề '{chuyen_de_input}' đã tồn tại ở môn này cùng khung giờ.")
            # No time-overlap check for school-assigned placeholder
        else:
            # Normal teacher: strict duplicate + time-overlap check (Thể dục: overlap allowed, told apart by Chuyên đề)
            _pe_new = _is_pe_subject(subject_input or teacher_row.subject_group)
            dup_cond = and_(
                classes.c.teacher_id    == teacher_row.id,
                classes.c.grade         == grade,
                classes.c.day_of_week   == day_of_week,
                classes.c.session_type  == session_type,
                classes.c.start_session == start_session,
            )
            if _pe_new:
                dup_cond = and_(dup_cond, func.coalesce(classes.c.chuyen_de, "") == (chuyen_de_input or ""))
            dup = conn.execute(select(classes.c.id).where(dup_cond)).fetchone()
            if dup:
                return jsonify(ok=False, error="Lớp này đã tồn tại (trùng giáo viên / khối / thời gian).")
            conflict = None
            _ov = conn.execute(
                select(classes.c.grade.label("g"), classes.c.start_session.label("s"),
                       classes.c.duration.label("d"), classes.c.subject.label("subj")).where(and_(
                    classes.c.teacher_id   == teacher_row.id,
                    classes.c.day_of_week  == day_of_week,
                    classes.c.session_type == session_type,
                    classes.c.start_session < start_session + duration,
                    (classes.c.start_session + classes.c.duration) > start_session,
                ))
            ).fetchall()
            if _pe_new:
                _ov = [r for r in _ov if not _is_pe_subject(r.subj)]
            conflict = _ov[0] if _ov else None
            if conflict:
                return jsonify(ok=False,
                    error=f"Giáo viên đã có lớp K{conflict.g} tiết {conflict.s}–{conflict.s+conflict.d-1}"
                          f" trùng khung giờ tiết {start_session}–{start_session+duration-1}.")

        subject = subject_input or teacher_row.subject_group or ""
        try:
            max_capacity = int(data.get("max_capacity") or 50) or 50
        except (ValueError, TypeError):
            max_capacity = 50
        # Optional room: must exist and be free for this slot (same rule as assigning a room later)
        location_input = (data.get("location") or "").strip()
        if location_input:
            _all_r, _unavail = _available_rooms(conn, day_of_week, session_type, start_session,
                                                duration, grade, subject)
            if location_input not in _all_r:
                return jsonify(ok=False, error=f"Phòng '{location_input}' không có trong danh sách phòng.")
            if location_input in _unavail:
                return jsonify(ok=False, error=f"Phòng '{location_input}' không dùng được: {_unavail[location_input]}.")
        result = conn.execute(insert(classes).values(
            teacher_id    = teacher_row.id,
            grade         = grade,
            subject       = subject,
            day_of_week   = day_of_week,
            session_type  = session_type,
            start_session = start_session,
            duration      = duration,
            location      = location_input or None,
            max_capacity  = max_capacity,
            chuyen_de     = chuyen_de_input or None,
            notes         = notes_input or None,
            is_published  = 1,
            created_at    = now_vn(),
        ))
        new_class_id = result.inserted_primary_key[0]
        if not school_assign:
            s_code = 'S' if session_type == 'morning' else 'C'
            conn.execute(insert(teacher_class_log).values(
                teacher_id=teacher_row.id, class_id=new_class_id,
                action='C', slot=f"T{day_of_week}{s_code}{start_session}x{duration}|G{grade}|{subject}",
                ts=now_vn()
            ))
        ses_lbl = "Sáng" if session_type == "morning" else "Chiều"
        _log_admin_action(conn, "create_class",
            f"K{grade} · {_name_fmt(teacher_row.full_name)} · T{day_of_week} {ses_lbl} T{start_session} (thủ công)",
            class_id=new_class_id)
        conn.commit()
    return jsonify(ok=True)


@app.route("/admin/classes/import-excel", methods=["POST"])
@admin_required
def admin_import_classes_excel():
    import openpyxl, io
    f = request.files.get("file")
    if not f:
        return jsonify(ok=False, error="Không có file.")

    SUBJ_NORM = {
        "tiếng anh": "Tiếng Anh", "anh": "Tiếng Anh",
        "ngữ văn": "Ngữ Văn", "văn": "Ngữ Văn",
        "vật lý": "Vật lý", "lý": "Vật lý",
        "hóa học": "Hóa học", "hóa": "Hóa học",
        "toán": "Toán",
    }
    BUOI_MAP  = {"sáng": "morning", "chiều": "afternoon"}
    THU_MAP   = {str(i): i for i in range(2, 8)}

    try:
        wb = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(min_row=2, values_only=True))
    except Exception as e:
        return jsonify(ok=False, error=f"Không đọc được file: {e}")

    # Detect columns: try both formats
    # Format A (reformatted): teacher | subject | [chuyen_de] | grade | buoi | thu | tiet | so_tiet | si_so
    # Format B (original form): timestamp | teacher | subject_short | grade | time_string
    header_row = [str(c).strip().lower() if c else "" for c in (list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0] or [])]
    is_format_b = "dấu thời gian" in header_row or "họ và tên" in " ".join(header_row)
    # Detect if new format with "Chuyên đề" column (col 3 = index 2)
    has_chuyen_de_col = any("chuy" in h for h in header_row[:4])
    # Optional "Địa điểm" column (anywhere in the sheet; older files simply don't have it)
    loc_idx = next((k for k, h in enumerate(header_row) if "địa điểm" in h or "dia diem" in h
                    or h in ("phòng", "phòng học")), None)

    imported, skipped, errors_list = 0, 0, []
    warnings_list, room_assigned, room_unassigned = [], 0, 0

    BUOI_LABEL = {"morning": "Sáng", "afternoon": "Chiều"}

    def parse_time_string(s):
        import re
        s = str(s).strip()
        buoi = "morning" if "sáng" in s.lower() else ("afternoon" if "chiều" in s.lower() else None)
        thu_m = re.search(r'[Tt](\d)', s)
        thu = int(thu_m.group(1)) if thu_m else None
        tiet_m = re.search(r'[Tt]iết\s*(\d)', s)
        tiet = int(tiet_m.group(1)) if tiet_m else None
        return buoi, thu, tiet

    def _strip_diacritics(s):
        import unicodedata as _ud
        return ''.join(c for c in _ud.normalize('NFD', s) if _ud.category(c) != 'Mn').lower()

    with engine.connect() as conn:
        all_teachers = conn.execute(select(teachers)).fetchall()
        teacher_map_exact    = {t.full_name.strip().lower(): t for t in all_teachers}
        teacher_map_stripped = {_strip_diacritics(t.full_name): t for t in all_teachers}
        placeholder_teacher  = (teacher_map_exact.get("do trường phân công")
                                or teacher_map_exact.get("trường phân công"))
        valid_subjects = {t.subject_group for t in all_teachers
                          if t.subject_group and t.cccd != _UNASSIGNED_CCCD}
        # Case-insensitive lookup: lowercase → canonical form
        valid_subjects_ci = {sg.lower(): sg for sg in valid_subjects}

        def _find_teacher(name):
            if not name.strip():
                return placeholder_teacher
            return (teacher_map_exact.get(name.strip().lower()) or
                    teacher_map_stripped.get(_strip_diacritics(name)))

        # room name lookup tolerant to case / accents / spacing / dashes ("Phòng 1 - Khu A- Tầng 1")
        def _room_key(v):
            import re as _re2
            return _re2.sub(r'[^0-9a-z]', '', _strip_diacritics(str(v or '')))
        room_by_key = {_room_key(r.name): r.name for r in conn.execute(select(rooms.c.name)).fetchall()}

        total_rows = sum(1 for row in rows if any(row))
        for i, row in enumerate(rows, start=2):
            if not any(row):
                continue
            try:
                if is_format_b:
                    _, teacher_name, subj_raw, grade_raw, time_raw = (row + (None,)*5)[:5]
                    buoi, thu, tiet = parse_time_string(time_raw or "")
                    so_tiet = 2
                    max_capacity = 50
                    chuyen_de_raw = None
                else:
                    if has_chuyen_de_col:
                        teacher_name, subj_raw, chuyen_de_raw, grade_raw, buoi_str, thu_raw, tiet_raw, so_tiet, si_so_raw = (row + (None,)*9)[:9]
                    else:
                        teacher_name, subj_raw, grade_raw, buoi_str, thu_raw, tiet_raw, so_tiet, si_so_raw = (row + (None,)*8)[:8]
                        chuyen_de_raw = None
                    buoi    = BUOI_MAP.get(str(buoi_str or "").strip().lower())
                    thu     = int(thu_raw) if thu_raw else None
                    tiet    = int(tiet_raw) if tiet_raw else None
                    so_tiet = int(so_tiet) if so_tiet else 2
                    try:
                        max_capacity = int(float(si_so_raw)) if si_so_raw not in (None, "") else 50
                        if max_capacity <= 0:
                            max_capacity = 50
                    except (ValueError, TypeError):
                        max_capacity = 50
                chuyen_de_val = str(chuyen_de_raw or "").strip() or None

                teacher_name = str(teacher_name or "").strip()
                grade        = int(float(grade_raw)) if grade_raw else None

                # Validate required fields (teacher_name empty is OK → placeholder)
                missing = []
                if not grade:  missing.append("khối")
                if not buoi:   missing.append("buổi")
                if not thu:    missing.append("thứ")
                if not tiet:   missing.append("tiết bắt đầu")
                if missing:
                    errors_list.append(f"Dòng {i}: Thiếu {', '.join(missing)}.")
                    continue

                # Validate grade range
                if grade not in (10, 11, 12):
                    errors_list.append(f"Dòng {i}: Khối '{grade}' không hợp lệ (chỉ chấp nhận 10, 11, 12).")
                    continue

                # Validate day/session/slot
                if thu not in range(2, 8):
                    errors_list.append(f"Dòng {i}: Thứ '{thu}' không hợp lệ.")
                    continue
                if tiet not in range(1, MAX_TIET + 1):
                    errors_list.append(f"Dòng {i}: Tiết bắt đầu '{tiet}' không hợp lệ (phải từ 1 đến {MAX_TIET}).")
                    continue

                # Resolve teacher
                teacher_row = _find_teacher(teacher_name)
                if not teacher_row:
                    errors_list.append(
                        f"Dòng {i}: GV '{teacher_name}' không có trong hệ thống."
                        " Kiểm tra lại tên hoặc thêm GV trước khi import."
                    )
                    continue

                buoi_label = BUOI_LABEL.get(buoi, buoi)

                # Resolve subject early (needed for dup check and school-assign validation)
                subj_key       = str(subj_raw or "").strip().lower()
                subj_raw_clean = str(subj_raw or "").strip()
                subject        = SUBJ_NORM.get(subj_key) or subj_raw_clean or teacher_row.subject_group or ""

                is_school_assign = teacher_name.strip() == ""
                if is_school_assign:
                    if not subject:
                        errors_list.append(f"Dòng {i}: Thiếu môn học (bắt buộc khi không có giáo viên).")
                        continue
                    canonical = valid_subjects_ci.get(subject.lower())
                    if not canonical:
                        errors_list.append(f"Dòng {i}: Môn '{subject}' không có trong tổ bộ môn của bất kỳ GV nào trong hệ thống.")
                        continue
                    subject = canonical  # normalize to DB canonical form

                # Check duplicate
                if is_school_assign:
                    # School-assigned: allow multiple at same slot+subject if chuyen_de differs
                    existing_slot = conn.execute(
                        select(classes.c.id, classes.c.chuyen_de).where(and_(
                            classes.c.teacher_id    == teacher_row.id,
                            classes.c.grade         == grade,
                            classes.c.subject       == subject,
                            classes.c.day_of_week   == thu,
                            classes.c.session_type  == buoi,
                            classes.c.start_session == tiet,
                        ))
                    ).fetchall()
                    if existing_slot:
                        taken_cd = {(r.chuyen_de or "").strip() for r in existing_slot}
                        cur_cd   = (chuyen_de_val or "").strip()
                        if cur_cd in taken_cd:
                            skipped += 1
                            continue
                        if not cur_cd:
                            errors_list.append(f"Dòng {i}: Đã có lớp cùng môn cùng khung giờ. Cần nhập Chuyên đề để phân biệt.")
                            continue
                else:
                    _dup_cond = and_(
                        classes.c.teacher_id    == teacher_row.id,
                        classes.c.grade         == grade,
                        classes.c.subject       == subject,
                        classes.c.day_of_week   == thu,
                        classes.c.session_type  == buoi,
                        classes.c.start_session == tiet,
                    )
                    if _is_pe_subject(subject):       # Thể dục: same slot allowed when Chuyên đề differs
                        _dup_cond = and_(_dup_cond, func.coalesce(classes.c.chuyen_de, "") == (chuyen_de_val or ""))
                    dup = conn.execute(select(classes.c.id).where(_dup_cond)).fetchone()
                    if dup:
                        skipped += 1
                        continue

                # Check teacher time conflict (skip for placeholder — admin assigns real teacher later)
                if teacher_row.cccd != _UNASSIGNED_CCCD:
                    _ov = conn.execute(
                        select(
                            classes.c.grade.label("g"),
                            classes.c.start_session.label("s"),
                            classes.c.duration.label("d"),
                            classes.c.subject.label("subj"),
                        ).where(and_(
                            classes.c.teacher_id   == teacher_row.id,
                            classes.c.day_of_week  == thu,
                            classes.c.session_type == buoi,
                            classes.c.start_session < tiet + so_tiet,
                            (classes.c.start_session + classes.c.duration) > tiet,
                        ))
                    ).fetchall()
                    if _is_pe_subject(subject):       # Thể dục classes may overlap each other
                        _ov = [r for r in _ov if not _is_pe_subject(r.subj)]
                    conflict = _ov[0] if _ov else None
                    if conflict:
                        errors_list.append(
                            f"Dòng {i}: GV '{teacher_row.full_name}' đã có lớp K{conflict.g}"
                            f" {buoi_label} T{thu} tiết {conflict.s}–{conflict.s + conflict.d - 1}"
                            f" → trùng giờ với lớp đang import (tiết {tiet}–{tiet + so_tiet - 1})."
                        )
                        continue

                # Location: must be an existing room AND free in this time slot, otherwise the class
                # is still imported but left without a room (admin assigns one later).
                location = None
                loc_raw = str(row[loc_idx]).strip() if (loc_idx is not None and loc_idx < len(row) and row[loc_idx] is not None) else ""
                if loc_raw:
                    room_name = room_by_key.get(_room_key(loc_raw))
                    slot_txt = f"{buoi_label} T{thu} tiết {tiet}–{tiet + so_tiet - 1}"
                    if not room_name:
                        warnings_list.append(f"Dòng {i}: Địa điểm '{loc_raw}' không có trong danh sách phòng học → chưa xếp phòng.")
                        room_unassigned += 1
                    else:
                        _all, _unavail = _available_rooms(conn, thu, buoi, tiet, so_tiet, grade, subject)
                        if room_name in _unavail:
                            warnings_list.append(f"Dòng {i}: Phòng '{room_name}' {_unavail[room_name]} trong khung giờ {slot_txt} → chưa xếp phòng.")
                            room_unassigned += 1
                        else:
                            location = room_name
                            room_assigned += 1

                conn.execute(insert(classes).values(
                    teacher_id    = teacher_row.id,
                    grade         = grade,
                    subject       = subject,
                    chuyen_de     = chuyen_de_val,
                    day_of_week   = thu,
                    session_type  = buoi,
                    start_session = tiet,
                    duration      = so_tiet,
                    location      = location,
                    max_capacity  = max_capacity,
                    is_published  = 1,
                    created_at    = now_vn(),
                ))
                imported += 1
            except Exception as e:
                errors_list.append(f"Dòng {i}: Lỗi không xác định — {e}")

        if imported:
            _log_admin_action(conn, "import_excel",
                f"Nhập Excel: {imported}/{total_rows} lớp thành công, {len(errors_list)} lỗi, "
                f"{room_assigned} lớp đã xếp phòng, {room_unassigned} lớp chưa xếp phòng")
        conn.commit()

    return jsonify(
        ok=True,
        total=total_rows,
        imported=imported,
        skipped=skipped,
        errors=errors_list,
        error_count=len(errors_list),
        warnings=warnings_list,
        room_assigned=room_assigned,
        room_unassigned=room_unassigned,
    )


def _build_class_schedule_grid(conn):
    """Shared helper: build grid_json + enrollment_counts. Returns (grid_json, all_subjects)."""
    all_classes = conn.execute(
        select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
        .join(teachers, classes.c.teacher_id == teachers.c.id)
        .order_by(classes.c.grade, teachers.c.subject_group, classes.c.start_session)
    ).fetchall()
    enrollment_counts = {
        r.class_id: r.cnt
        for r in conn.execute(
            select(enrollments.c.class_id, func.count().label("cnt"))
            .group_by(enrollments.c.class_id)
        ).fetchall()
    }
    grid_json = {}
    for ses in ("morning", "afternoon"):
        grid_json[ses] = {}
        for d in range(2, 8):
            for s in range(1, MAX_TIET + 1):
                grid_json[ses][f"{d}_{s}"] = []
    for c in all_classes:
        key = f"{c.day_of_week}_{c.start_session}"
        if key in grid_json.get(c.session_type, {}):
            ca_raw = getattr(c, "created_at", None)
            if ca_raw:
                try:
                    dt = datetime.strptime(str(ca_raw)[:16], "%Y-%m-%d %H:%M")
                    ca_fmt = dt.strftime("%-d/%m, %H:%M")
                except Exception:
                    ca_fmt = str(ca_raw)[:16]
            else:
                ca_fmt = None
            grid_json[c.session_type][key].append({
                "id": c.id,
                "grade": c.grade,
                "subject": c.subject_group or c.subject or "",
                "chuyen_de": c.chuyen_de or "",
                "teacher": c.teacher_name,
                "location": c.location or "",
                "enrollment": enrollment_counts.get(c.id, 0),
                "max_capacity": c.max_capacity or 0,
                "day_of_week": c.day_of_week,
                "session_type": c.session_type,
                "start_session": c.start_session,
                "duration": c.duration,
                "created_at": ca_fmt,
                "created_at_raw": str(ca_raw) if ca_raw else "",
            })
    for ses in grid_json:
        for key in grid_json[ses]:
            grid_json[ses][key].sort(key=lambda x: x["created_at_raw"] or "9999")
    all_subjects = sorted({
        c.subject_group or c.subject or "" for c in all_classes if (c.subject_group or c.subject)
    })
    return grid_json, all_subjects


@app.route("/api/class-schedule-data")
@admin_required
def api_class_schedule_data():
    """Lightweight JSON endpoint for SSE-driven refresh on class-schedule page."""
    with engine.connect() as conn:
        grid_json, _ = _build_class_schedule_grid(conn)
    return jsonify(grid=grid_json)


@app.route("/admin/rooms/fix-conflicts", methods=["POST"])
@admin_required
def admin_rooms_fix_conflicts():
    """Scan for classes sharing the same room in the same time slot; keep oldest, clear rest."""
    cleared = []
    with engine.begin() as conn:
        all_cls = conn.execute(
            select(classes).where(classes.c.location.isnot(None))
        ).fetchall()
        # group by (day_of_week, session_type, location)
        from collections import defaultdict
        groups = defaultdict(list)
        for c in all_cls:
            end = c.start_session + c.duration - 1
            groups[(c.day_of_week, c.session_type, c.location)].append(c)
        for (dow, ses, loc), grp in groups.items():
            if len(grp) < 2:
                continue
            # Find actual overlapping pairs
            grp_sorted = sorted(grp, key=lambda c: c.id)
            keep = grp_sorted[0]
            for c in grp_sorted[1:]:
                # check overlap
                keep_end = keep.start_session + keep.duration - 1
                c_end    = c.start_session + c.duration - 1
                if keep.start_session <= c_end and c.start_session <= keep_end:
                    conn.execute(update(classes).where(classes.c.id == c.id).values(location=None))
                    cleared.append({"class_id": c.id, "location": loc})
    if cleared:
        _bump(event_type="class_update")
    return jsonify(ok=True, cleared=cleared, count=len(cleared))


@app.route("/admin/class-schedule")
@admin_required
def admin_class_schedule():
    with engine.connect() as conn:
        grid_json, all_subjects = _build_class_schedule_grid(conn)
    return render_template(
        "admin/class_schedule.html",
        grid_json=grid_json,
        all_subjects=all_subjects,
        day_name=day_name,
    )


@app.route("/admin/class-schedule/export")
@admin_required
def admin_class_schedule_export():
    with engine.connect() as conn:
        all_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .order_by(classes.c.session_type, classes.c.day_of_week,
                      classes.c.start_session, classes.c.grade)
        ).fetchall()

    wb = openpyxl.Workbook()
    DAYS = [2, 3, 4, 5, 6, 7]
    DAY_NAMES_VN = {2: "Thứ 2", 3: "Thứ 3", 4: "Thứ 4", 5: "Thứ 5", 6: "Thứ 6", 7: "Thứ 7"}
    SLOTS = [(1, "Tiết 1-2"), (3, "Tiết 3-4")]
    SESSION_VN = {"morning": "Buổi Sáng", "afternoon": "Buổi Chiều"}

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="0EA5E9")
    sub_fill = PatternFill("solid", fgColor="EFF6FF")

    for ses_key in ("morning", "afternoon"):
        ws = wb.create_sheet(SESSION_VN[ses_key])
        # Header row 1: empty + day names (colspan 2 each — we'll just repeat)
        ws.append(["Tiết"] + [n for d in DAYS for n in [DAY_NAMES_VN[d], ""]])
        # Header row 2: slot label + (start_session) repeated
        ws.append([""] + ["Tiết 1-2", "Tiết 3-4"] * len(DAYS))

        # Build lookup
        grid = {}
        for c in all_classes:
            if c.session_type != ses_key:
                continue
            k = (c.day_of_week, c.start_session)
            grid.setdefault(k, []).append(c)

        for slot_start, slot_label in SLOTS:
            # Collect max items per column to know how many rows
            max_items = max(
                (len(grid.get((d, slot_start), [])) for d in DAYS),
                default=1
            )
            for i in range(max(max_items, 1)):
                row = [slot_label if i == 0 else ""]
                for d in DAYS:
                    items = grid.get((d, slot_start), [])
                    if i < len(items):
                        c = items[i]
                        row.append(f"K{c.grade} — {c.teacher_name}" + (f"\nCĐ: {c.chuyen_de}" if c.chuyen_de else ""))
                    else:
                        row.append("")
                ws.append(row)

        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = hdr_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 12
        for col in range(2, 2 + len(DAYS)):
            ws.column_dimensions[get_column_letter(col)].width = 22

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        download_name="lich_dang_ky.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/class-reg/toggle", methods=["POST"])
@admin_required
def admin_class_reg_toggle():
    current = get_setting("teacher_reg_open", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("teacher_reg_open", new_val)
    return jsonify(ok=True, open=new_val == "1")


@app.route("/admin/classes/clear-all", methods=["POST"])
@admin_required
def admin_classes_clear_all():
    """Xoá toàn bộ lớp học GV đã đăng ký mở (và đăng ký học phần liên quan)."""
    with engine.begin() as conn:
        deleted = conn.execute(text("SELECT COUNT(*) FROM classes")).scalar()
        conn.execute(text("DELETE FROM enrollments"))
        conn.execute(text("DELETE FROM classes"))
        _log_admin_action(conn, "clear_all", f"Xóa toàn bộ {deleted} lớp")
    _bump(event_type="class")
    return jsonify(ok=True, deleted=deleted)


@app.route("/admin/maintenance/toggle", methods=["POST"])
@admin_required
def admin_maintenance_toggle():
    current = get_setting("maintenance_mode", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("maintenance_mode", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/schedule-constraint/toggle", methods=["POST"])
@admin_required
def admin_schedule_constraint_toggle():
    current = get_setting("schedule_constraint", "1")
    new_val = "0" if current == "1" else "1"
    set_setting("schedule_constraint", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/allow-multi-class/toggle", methods=["POST"])
@admin_required
def admin_allow_multi_class_toggle():
    current = get_setting("allow_multi_class", "1")
    new_val = "0" if current == "1" else "1"
    set_setting("allow_multi_class", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/require-5-subjects/toggle", methods=["POST"])
@admin_required
def admin_require_5_subjects_toggle():
    current = get_setting("require_5_subjects", "1")
    new_val = "0" if current == "1" else "1"
    set_setting("require_5_subjects", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/require-email-check/toggle", methods=["POST"])
@admin_required
def admin_require_email_check_toggle():
    current = get_setting("require_email_check", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("require_email_check", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/teacher-view-enrollments/toggle", methods=["POST"])
@admin_required
def admin_teacher_view_enrollments_toggle():
    current = get_setting("teacher_view_enrollments", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("teacher_view_enrollments", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/teacher-room-select/toggle", methods=["POST"])
@admin_required
def admin_teacher_room_select_toggle():
    current = get_setting("teacher_room_select", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("teacher_room_select", new_val)
    return jsonify(ok=True, on=new_val == "1")


@app.route("/student/set-email", methods=["POST"])
@student_required
def student_set_email():
    data = request.get_json(force=True, silent=True) or {}
    email = (data.get("email") or "").strip()
    if not email:
        return jsonify(ok=False, error="Vui lòng nhập email.")
    if "@" not in email or "." not in email.split("@")[-1]:
        return jsonify(ok=False, error="Email không hợp lệ.")
    student_id = session["user_id"]
    with engine.begin() as conn:
        conn.execute(
            update(students).where(students.c.id == student_id).values(email=email)
        )
    return jsonify(ok=True)


@app.route("/admin/subject-group-settings")
@admin_required
def admin_subj_grp_settings():
    with engine.connect() as conn:
        all_teachers = conn.execute(select(teachers.c.subject_group)).fetchall()
        groups = sorted({r.subject_group for r in all_teachers if r.subject_group})
        result = []
        for name in groups:
            s = _get_subj_grp_setting(conn, name)
            result.append({"name": name, **s})
    return jsonify(groups=result)

@app.route("/admin/subject-group-settings/<path:group_name>", methods=["POST"])
@admin_required
def admin_subj_grp_settings_update(group_name):
    data = request.get_json(force=True) or {}
    updates = {}
    if "can_register" in data:
        updates["can_register"] = 1 if data["can_register"] else 0
    if "schedule_type" in data and data["schedule_type"] in ("room", "custom"):
        updates["schedule_type"] = data["schedule_type"]
    if "slot_mode" in data and data["slot_mode"] in ("free", "fixed"):
        updates["slot_mode"] = data["slot_mode"]
    if "fixed_slots" in data and data["fixed_slots"] in (1, 2):
        updates["fixed_slots"] = data["fixed_slots"]
    with engine.begin() as conn:
        _upsert_subj_grp(conn, group_name, **updates)
    return jsonify(ok=True)

@app.route("/admin/subject-group-schedule/<path:group_name>")
@admin_required
def admin_subj_grp_schedule_get(group_name):
    with engine.connect() as conn:
        rows = conn.execute(
            select(subject_group_slots).where(subject_group_slots.c.subject_group == group_name)
        ).fetchall()
        slot_map = {f"{r.day_of_week}_{r.session_type}_{r.tiet}": r.free_grades for r in rows}
    return jsonify(slot_map=slot_map)

@app.route("/admin/subject-group-schedule/<path:group_name>", methods=["POST"])
@admin_required
def admin_subj_grp_schedule_set(group_name):
    data = request.get_json(force=True) or {}
    slot_map = data.get("slot_map", {})
    with engine.begin() as conn:
        conn.execute(text("DELETE FROM subject_group_slots WHERE subject_group = :g"), {"g": group_name})
        for key, free_grades in slot_map.items():
            if not free_grades:
                continue
            parts = key.split("_")
            if len(parts) != 3:
                continue
            dow_s, ses, tiet_s = parts
            try:
                dow_i, tiet_i = int(dow_s), int(tiet_s)
            except ValueError:
                continue
            if ses not in ("morning", "afternoon"):
                continue
            conn.execute(
                text("INSERT OR REPLACE INTO subject_group_slots "
                     "(subject_group, day_of_week, session_type, tiet, free_grades) "
                     "VALUES (:g, :d, :s, :t, :fg)"),
                {"g": group_name, "d": dow_i, "s": ses, "t": tiet_i, "fg": free_grades}
            )
    return jsonify(ok=True)


@app.route("/admin/gd2-classes", methods=["GET"])
@admin_required
def admin_gd2_classes():
    with engine.connect() as conn:
        rows = conn.execute(
            select(
                classes.c.id,
                classes.c.grade,
                classes.c.subject,
                classes.c.chuyen_de,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.max_capacity,
                classes.c.is_published,
                classes.c.phase3_published,
                classes.c.gvcn_propose,
                classes.c.gvcn_propose_p2,
                teachers.c.full_name.label("teacher_name"),
            )
            .select_from(classes.outerjoin(teachers, classes.c.teacher_id == teachers.c.id))
            .order_by(classes.c.grade, classes.c.subject, classes.c.day_of_week, classes.c.start_session)
        ).fetchall()

        enroll_counts = {
            r.class_id: r.cnt
            for r in conn.execute(
                select(enrollments.c.class_id, func.count().label("cnt"))
                .group_by(enrollments.c.class_id)
            ).fetchall()
        }

        schedule_settings = {
            r.subject: bool(r.schedule_enforced)
            for r in conn.execute(select(subject_schedule_settings)).fetchall()
        }

    result = [
        {
            "id": r.id,
            "grade": r.grade,
            "subject": r.subject or "",
            "chuyen_de": r.chuyen_de or "",
            "teacher": r.teacher_name or "",
            "day_of_week": r.day_of_week,
            "session_type": r.session_type,
            "start_session": r.start_session,
            "duration": r.duration,
            "max_capacity": r.max_capacity or 0,
            "enrolled": enroll_counts.get(r.id, 0),
            "is_published": bool(r.is_published),
            "phase3_published": bool(r.phase3_published),
            "gvcn_propose": bool(r.gvcn_propose),
            "gvcn_propose_p2": bool(r.gvcn_propose_p2),
        }
        for r in rows
    ]
    return jsonify(ok=True, classes=result, schedule_settings=schedule_settings)


@app.route("/admin/classes/<int:class_id>/publish", methods=["POST"])
@admin_required
def admin_class_publish(class_id):
    data = request.get_json(force=True, silent=True) or {}
    publish = 1 if data.get("publish") else 0
    col = "phase3_published" if str(data.get("phase")) == "3" else "is_published"
    with engine.begin() as conn:
        conn.execute(
            update(classes).where(classes.c.id == class_id).values({col: publish})
        )
    _counts_cache_invalidate()
    return jsonify(ok=True, is_published=bool(publish))


@app.route("/admin/subject-slots", methods=["GET"])
@admin_required
def admin_subject_slots_get():
    subject = request.args.get("subject", "").strip()
    try:
        grade = int(request.args.get("grade", 0))
    except (ValueError, TypeError):
        grade = 0
    with engine.connect() as conn:
        q = select(class_subject_slots).where(class_subject_slots.c.subject == subject)
        if grade != 0:
            q = q.where(class_subject_slots.c.grade == grade)
        rows = conn.execute(q).fetchall()
    return jsonify(ok=True, slots=[
        {"class_name": r.class_name, "day_of_week": r.day_of_week,
         "session_type": r.session_type, "start_session": r.start_session}
        for r in rows
    ])


def _grade_from_classname(cn: str):
    m = re.match(r'^(10|11|12)', cn)
    return int(m.group(1)) if m else None


@app.route("/admin/subject-slots", methods=["POST"])
@admin_required
def admin_subject_slots_save():
    data = request.get_json(force=True, silent=True) or {}
    subject = (data.get("subject") or "").strip()
    try:
        grade = int(data.get("grade") or 0)
    except (ValueError, TypeError):
        grade = 0
    slots = data.get("slots") or []
    if not subject:
        return jsonify(ok=False, error="Thiếu tên môn học")
    with engine.begin() as conn:
        if grade == 0:
            # Delete all grades for this subject and re-derive from class_name
            conn.execute(delete(class_subject_slots).where(
                class_subject_slots.c.subject == subject,
            ))
            for s in slots:
                cn  = (s.get("class_name") or "").strip()
                dow = int(s.get("day_of_week") or 0)
                ses = (s.get("session_type") or "").strip()
                st  = int(s.get("start_session") or 0)
                cls_grade = _grade_from_classname(cn)
                if cn and cls_grade and 2 <= dow <= 7 and ses in ("morning", "afternoon") and 1 <= st <= MAX_TIET:
                    conn.execute(insert(class_subject_slots).values(
                        subject=subject, grade=cls_grade,
                        class_name=cn, day_of_week=dow,
                        session_type=ses, start_session=st,
                    ))
        else:
            conn.execute(delete(class_subject_slots).where(
                class_subject_slots.c.subject == subject,
                class_subject_slots.c.grade == grade,
            ))
            for s in slots:
                cn  = (s.get("class_name") or "").strip()
                dow = int(s.get("day_of_week") or 0)
                ses = (s.get("session_type") or "").strip()
                st  = int(s.get("start_session") or 0)
                if cn and 2 <= dow <= 7 and ses in ("morning", "afternoon") and 1 <= st <= MAX_TIET:
                    conn.execute(insert(class_subject_slots).values(
                        subject=subject, grade=grade,
                        class_name=cn, day_of_week=dow,
                        session_type=ses, start_session=st,
                    ))
    return jsonify(ok=True)


@app.route("/admin/subject-slots/upload", methods=["POST"])
@admin_required
def admin_subject_slots_upload():
    import re as _re_slots
    f = request.files.get("file")
    if not f:
        return jsonify(ok=False, error="Không có file")
    try:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        ws = wb.active
        raw_rows = list(ws.iter_rows(values_only=True))
    except Exception as e:
        return jsonify(ok=False, error=f"Không đọc được file: {e}")
    if len(raw_rows) < 2:
        return jsonify(ok=False, error="File quá ngắn")

    # Header row → day_of_week per column index
    col_day = {}
    for i, cell in enumerate(raw_rows[0]):
        if i == 0 or cell is None:
            continue
        m = _re_slots.search(r'(\d)', str(cell))
        if m:
            d = int(m.group(1))
            if 2 <= d <= 7:
                col_day[i] = d

    if not col_day:
        return jsonify(ok=False, error="Không tìm thấy cột Thứ trong dòng đầu tiên")

    PREFIX_GRADE = {"C": 10, "B": 11, "A": 12}

    def parse_cell(cell):
        if cell is None:
            return []
        codes = _re_slots.split(r'[,;\-\s/]+', str(cell).strip())
        result = []
        for code in codes:
            code = code.strip().upper()
            if not code:
                continue
            m = _re_slots.match(r'^([ABC])(\d+)$', code)
            if m:
                g = PREFIX_GRADE.get(m.group(1))
                if g:
                    result.append((f"{g}{m.group(1)}{m.group(2)}", g))
        return result

    slots = []
    for row in raw_rows[1:]:
        if not row or row[0] is None:
            continue
        label = str(row[0]).strip().lower()
        if "sáng" in label or "sang" in label:
            session = "morning"
        elif "chiều" in label or "chieu" in label:
            session = "afternoon"
        else:
            continue
        m = _re_slots.search(r'(\d)', label)
        if not m:
            continue
        start = int(m.group(1))
        if not (1 <= start <= MAX_TIET):
            continue
        for col_i, day in col_day.items():
            if col_i >= len(row):
                continue
            for cn, _g in parse_cell(row[col_i]):
                slots.append({"class_name": cn, "day_of_week": day,
                               "session_type": session, "start_session": start})

    return jsonify(ok=True, slots=slots, count=len(slots))


@app.route("/admin/subject-schedule-enforce", methods=["POST"])
@admin_required
def admin_subject_schedule_enforce():
    data = request.get_json(force=True, silent=True) or {}
    subject = (data.get("subject") or "").strip()
    if not subject:
        return jsonify(ok=False, error="Thiếu tên môn học")
    enforced = 1 if data.get("enforced") else 0
    with engine.begin() as conn:
        existing = conn.execute(
            select(subject_schedule_settings.c.subject)
            .where(subject_schedule_settings.c.subject == subject)
        ).fetchone()
        if existing:
            conn.execute(
                update(subject_schedule_settings)
                .where(subject_schedule_settings.c.subject == subject)
                .values(schedule_enforced=enforced)
            )
        else:
            conn.execute(
                insert(subject_schedule_settings).values(
                    subject=subject, schedule_enforced=enforced
                )
            )
    return jsonify(ok=True, enforced=bool(enforced))


@app.route("/admin/classes/<int:class_id>", methods=["DELETE"])
@admin_required
def admin_class_delete(class_id):
    with engine.begin() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        teacher_name = ""
        if cls and cls.teacher_id:
            t = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone()
            if t:
                teacher_name = _name_fmt(t.full_name)
                if t.cccd != _UNASSIGNED_CCCD:
                    subj = cls.subject or t.subject_group or ""
                    conn.execute(insert(teacher_class_log).values(
                        teacher_id=cls.teacher_id, class_id=None, action='D',
                        slot=f"{_cls_slot(cls)}|G{cls.grade}|{subj}", ts=now_vn()
                    ))
        if cls:
            ses_lbl = "Sáng" if cls.session_type == "morning" else "Chiều"
            _log_admin_action(conn, "delete_class",
                f"K{cls.grade} · {teacher_name} · T{cls.day_of_week} {ses_lbl} T{cls.start_session}",
                class_id=class_id)
        _remove_enrollments(conn, enrollments.c.class_id == class_id, note="class-deleted")
        conn.execute(delete(classes).where(classes.c.id == class_id))
    _bump(event_type="class_update", grade=cls.grade if cls else None)
    return jsonify(ok=True)


@app.route("/admin/classes/assigned-for-slot")
@admin_required
def admin_classes_assigned_for_slot():
    """Return classes already assigned to a room in the given slot (for swap/move mode)."""
    session_type  = request.args.get("session")
    day_of_week   = request.args.get("day",   type=int)
    start_session = request.args.get("start", type=int)
    exclude_room  = request.args.get("exclude_room", "") or ""
    if not all([session_type, day_of_week, start_session]):
        return jsonify(ok=False, error="Thiếu tham số.")
    end_session = start_session      # the clicked tiết
    with engine.connect() as conn:
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(
                classes.c.session_type  == session_type,
                classes.c.day_of_week   == day_of_week,
                classes.c.start_session <= end_session,
                (classes.c.start_session + classes.c.duration - 1) >= start_session,
                classes.c.location.isnot(None),
                classes.c.location      != exclude_room,
                classes.c.is_published  == 1,
            ))
            .order_by(classes.c.grade, classes.c.location)
        ).fetchall()
        class_ids = [r.id for r in rows]
        enrolled_map: dict = {}
        if class_ids:
            ecnt = conn.execute(
                select(enrollments.c.class_id, func.count().label("cnt"))
                .where(enrollments.c.class_id.in_(class_ids))
                .group_by(enrollments.c.class_id)
            ).fetchall()
            enrolled_map = {r.class_id: r.cnt for r in ecnt}
    return jsonify(ok=True, classes=[
        {"id": r.id, "teacher": r.teacher_name,
         "subject": r.subject_group or r.subject or "",
         "chuyen_de": r.chuyen_de or "",
         "grade": r.grade, "current_room": r.location,
         "enrolled": enrolled_map.get(r.id, 0), "max_capacity": r.max_capacity}
        for r in rows
    ])


# ---------------------------------------------------------------------------
# Operator routes — separate /op/ namespace, never exposes /admin/ to operators
# ---------------------------------------------------------------------------

@app.route("/op/room-detail")
@operator_required
def op_room_detail():
    with engine.connect() as conn:
        tj = _teachers_json_list(conn)
    return render_template("admin/room_grid.html",
                           teachers_json=tj,
                           is_operator_session=True,
                           api_room_grid=url_for("op_room_grid"),
                           api_register_class=url_for("op_register_class"),
                           api_available_for_slot=url_for("admin_classes_available_for_slot"),
                           api_assigned_for_slot=url_for("op_classes_assigned_for_slot"),
                           api_assign_room="/op/classes",
                           api_class_base="/op/classes",
                           api_export_url=url_for("op_room_detail_export"),
                           perm_room_assign=_op_has_perm("room_assign"),
                           perm_room_swap=_op_has_perm("room_swap"),
                           perm_room_schedule=_op_has_perm("room_schedule"),
                           api_busy_set=url_for("op_rooms_busy_set"),
                           perm_student_view=_op_has_perm("student_view"),
                           perm_student_export=_op_has_perm("student_export"),
                           perm_manage_teachers=_op_has_perm("manage_teachers"),
                           perm_manage_students=_op_has_perm("manage_students"),
                           api_class_page=url_for("op_class_students_page", class_id=0).rsplit("/", 1)[0] + "/")


@app.route("/op/classes-attendance")
@operator_required
def op_classes_attendance():
    """'Quản lý lớp học' tab of the giám thị: every class with its weekly attendance status; click a class to view / take attendance."""
    if not _op_has_perm("attendance_mark"):
        return "Không có quyền điểm danh lớp học.", 403
    return render_template("admin/op_classes_attendance.html")


@app.route("/op/rooms/busy-set", methods=["POST"])
@operator_required
def op_rooms_busy_set():
    if not _op_has_perm("room_schedule"):
        return jsonify(ok=False, error="Không có quyền chỉnh lịch phòng."), 403
    return admin_rooms_busy_set.__wrapped__()


@app.route("/op/room-grid")
@operator_required
def op_room_grid():
    return admin_room_grid.__wrapped__()


@app.route("/op/room-detail/export")
@operator_required
def op_room_detail_export():
    return admin_room_detail_export.__wrapped__()


@app.route("/op/register-class", methods=["POST"])
@operator_required
def op_register_class():
    return admin_register_class.__wrapped__()


@app.route("/op/classes/<int:class_id>", methods=["DELETE"])
@operator_required
def op_class_delete(class_id):
    return admin_class_delete.__wrapped__(class_id)


@app.route("/op/classes/<int:class_id>/unassign-room", methods=["POST"])
@operator_required
def op_class_unassign_room(class_id):
    if not _op_has_perm("room_assign"):
        return jsonify(ok=False, error="Không có quyền gỡ phòng.")
    return admin_class_unassign_room.__wrapped__(class_id)


@app.route("/op/classes/<int:class_id>/assign-room", methods=["POST"])
@operator_required
def op_class_assign_room(class_id):
    can_assign = _op_has_perm("room_assign")
    can_swap   = _op_has_perm("room_swap")
    if not can_assign and not can_swap:
        return jsonify(ok=False, error="Không có quyền xếp phòng.")
    if not can_assign:
        # Swap mode: class must already have a room (moving, not assigning fresh)
        with engine.connect() as conn:
            cls = conn.execute(select(classes.c.location).where(classes.c.id == class_id)).fetchone()
            if not cls or not cls.location:
                return jsonify(ok=False, error="Chỉ được phép đổi phòng cho lớp đã có phòng.")
    return admin_class_assign_room.__wrapped__(class_id)


@app.route("/op/classes/assigned-for-slot")
@operator_required
def op_classes_assigned_for_slot():
    """Return classes already assigned to a room in the given slot (for swap mode)."""
    if not _op_has_perm("room_swap"):
        return jsonify(ok=False, error="Không có quyền."), 403
    session_type  = request.args.get("session")
    day_of_week   = request.args.get("day",   type=int)
    start_session = request.args.get("start", type=int)
    exclude_room  = request.args.get("exclude_room", "") or ""
    if not all([session_type, day_of_week, start_session]):
        return jsonify(ok=False, error="Thiếu tham số.")
    end_session = start_session      # the clicked tiết
    with engine.connect() as conn:
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(
                classes.c.session_type  == session_type,
                classes.c.day_of_week   == day_of_week,
                classes.c.start_session <= end_session,
                (classes.c.start_session + classes.c.duration - 1) >= start_session,
                classes.c.location.isnot(None),
                classes.c.location      != exclude_room,
                classes.c.is_published  == 1,
            ))
            .order_by(classes.c.grade, classes.c.location)
        ).fetchall()
        class_ids = [r.id for r in rows]
        enrolled_map: dict = {}
        if class_ids:
            ecnt = conn.execute(
                select(enrollments.c.class_id, func.count().label("cnt"))
                .where(enrollments.c.class_id.in_(class_ids))
                .group_by(enrollments.c.class_id)
            ).fetchall()
            enrolled_map = {r.class_id: r.cnt for r in ecnt}
    return jsonify(ok=True, classes=[
        {"id": r.id, "teacher": r.teacher_name,
         "subject": r.subject_group or r.subject or "",
         "chuyen_de": r.chuyen_de or "",
         "grade": r.grade, "current_room": r.location,
         "enrolled": enrolled_map.get(r.id, 0), "max_capacity": r.max_capacity}
        for r in rows
    ])


@app.route("/op/teachers")
@operator_required
def op_teachers():
    if not _op_has_perm("manage_teachers"):
        return "Không có quyền.", 403
    with engine.connect() as conn:
        teacher_list = conn.execute(
            select(teachers).order_by(teachers.c.full_name)
        ).fetchall()
    return render_template("admin/op_teachers.html", teacher_list=teacher_list)


@app.route("/op/teachers/<int:teacher_id>/reset-password", methods=["POST"])
@operator_required
def op_teachers_reset_password(teacher_id):
    if not _op_has_perm("manage_teachers"):
        return jsonify(ok=False, error="Không có quyền."), 403
    with engine.connect() as conn:
        teacher = conn.execute(
            select(teachers.c.id, teachers.c.full_name, teachers.c.is_first_login)
            .where(teachers.c.id == teacher_id)
        ).fetchone()
    if not teacher:
        return jsonify(ok=False, error="Không tìm thấy giáo viên.")
    if teacher.is_first_login:
        return jsonify(ok=False, error="Tài khoản chưa kích hoạt.")
    temp_pw = generate_temp_password()
    with engine.begin() as conn:
        conn.execute(
            update(teachers).where(teachers.c.id == teacher_id).values(
                password_hash=generate_password_hash(temp_pw),
                must_change_password=1,
            )
        )
    return jsonify(ok=True, new_password=temp_pw, name=teacher.full_name)


@app.route("/op/students")
@operator_required
def op_students():
    if not _op_has_perm("manage_students"):
        return "Không có quyền.", 403
    with engine.connect() as conn:
        student_list = conn.execute(
            select(students).order_by(students.c.grade, students.c.class_name, students.c.full_name)
        ).fetchall()
    return render_template("admin/op_students.html", student_list=student_list,
                           can_view_classes=_op_student_classes_perm(),
                           can_delete=_op_has_perm("delete_students"))


def _op_student_classes_perm():
    """Operator may open a student's class list when they manage students and can view student lists."""
    return _op_has_perm("manage_students") and _op_has_perm("student_view")


@app.route("/op/students/<int:student_id>/classes")
@operator_required
def op_student_classes(student_id):
    if not _op_student_classes_perm():
        return jsonify(ok=False, error="Không có quyền xem danh sách lớp của học sinh."), 403
    with engine.connect() as conn:
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not st:
            return jsonify(ok=False, error="Không tìm thấy học sinh."), 404
        rows = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"), enrollments.c.confirm_status)
            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                         .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(enrollments.c.student_id == student_id)
            .order_by(classes.c.day_of_week, classes.c.session_type.desc(), classes.c.start_session)
        ).fetchall()
    return jsonify(ok=True, student={"id": st.id, "full_name": _name_fmt(st.full_name), "class_name": st.class_name or ""},
                   can_delete=_op_has_perm("delete_students"),
                   classes=[{"class_id": c.id, "subject": c.subject or "", "chuyen_de": c.chuyen_de or "", "grade": c.grade,
                             "teacher": _name_fmt(c.teacher_name) if c.teacher_name else "",
                             "day_label": day_name(c.day_of_week),
                             "session_label": "Sáng" if c.session_type == "morning" else "Chiều",
                             "start_session": c.start_session, "end_session": c.start_session + c.duration - 1,
                             "location": c.location or "", "confirm_status": c.confirm_status or ""} for c in rows])


@app.route("/op/students/<int:student_id>/classes/<int:class_id>", methods=["DELETE"])
@operator_required
def op_student_class_remove(student_id, class_id):
    """Same effect (and same log entry) as removing the student from the class page."""
    if not (_op_student_classes_perm() and _op_has_perm("delete_students")):
        return jsonify(ok=False, error="Không có quyền xoá học sinh khỏi lớp."), 403
    with engine.begin() as conn:
        removed = _remove_enrollments(conn, and_(enrollments.c.class_id == class_id,
                                                 enrollments.c.student_id == student_id),
                                      note=f"op:{session.get('operator_id')}")
        if not removed:
            return jsonify(ok=False, error="Học sinh không còn trong lớp này."), 404
    _bump()
    return jsonify(ok=True)


@app.route("/op/students/<int:student_id>/reset-password", methods=["POST"])
@operator_required
def op_students_reset_password(student_id):
    if not _op_has_perm("manage_students"):
        return jsonify(ok=False, error="Không có quyền."), 403
    with engine.connect() as conn:
        student = conn.execute(
            select(students.c.id, students.c.full_name, students.c.is_first_login)
            .where(students.c.id == student_id)
        ).fetchone()
    if not student:
        return jsonify(ok=False, error="Không tìm thấy học sinh.")
    if student.is_first_login:
        return jsonify(ok=False, error="Tài khoản chưa kích hoạt.")
    temp_pw = generate_temp_password()
    with engine.begin() as conn:
        conn.execute(
            update(students).where(students.c.id == student_id).values(
                password_hash=generate_password_hash(temp_pw),
                must_change_password=1,
            )
        )
    return jsonify(ok=True, new_password=temp_pw, name=student.full_name)


# --- Admin: Enrollment management ---

@app.route("/admin/enrollment")
@admin_required
def admin_enrollment():
    return _enrollment_page(2)


@app.route("/admin/adjustment")
@admin_required
def admin_adjustment():
    """GĐ3 — Hiệu chỉnh môn học: same overview as GĐ2 but for the GĐ3 open-class set."""
    return _enrollment_page(3)


def _enrollment_page(phase):
    open_col = classes.c.phase3_published if phase == 3 else classes.c.is_published
    with engine.connect() as conn:
        published_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(open_col == 1)
            .order_by(classes.c.grade, classes.c.day_of_week,
                      classes.c.session_type, classes.c.start_session)
        ).fetchall()

        _ecnt_rows = conn.execute(
            select(enrollments.c.class_id, func.count().label("cnt"))
            .group_by(enrollments.c.class_id)
        ).fetchall()
        enrollment_counts = {r.class_id: r.cnt for r in _ecnt_rows}

        student_list_raw = conn.execute(
            select(students).order_by(students.c.grade, students.c.class_name, students.c.full_name)
        ).fetchall()

        enrolled_counts_by_student = {}
        for row in conn.execute(
            select(enrollments.c.student_id, func.count().label("cnt"))
            .where(_registered_clause())
            .group_by(enrollments.c.student_id)
        ).fetchall():
            enrolled_counts_by_student[row.student_id] = row.cnt

    # Collect extra_data column names across all published classes
    extra_columns = set()
    class_subjects = set()
    class_topics = set()
    for c in published_classes:
        if c.extra_data:
            try:
                d = json.loads(c.extra_data)
                extra_columns.update(d.keys())
            except Exception:
                pass
        subj = c.subject or c.subject_group or ""
        if subj:
            class_subjects.add(subj)
        if c.chuyen_de and c.chuyen_de.strip():
            class_topics.add(c.chuyen_de.strip())

    student_reg_open    = get_setting("student_reg_open",    "0") == "1"
    supplement_reg_open = get_setting("supplement_reg_open", "0") == "1"
    return render_template(
        "admin/enrollment.html",
        published_classes=published_classes,
        enrollment_counts=enrollment_counts,
        extra_columns=sorted(extra_columns),
        class_subjects=sorted(class_subjects),
        class_topics=sorted(class_topics),
        student_list=student_list_raw,
        enrolled_counts_by_student=enrolled_counts_by_student,
        student_reg_open=student_reg_open,
        supplement_reg_open=supplement_reg_open,
        phase=phase,
        day_name=day_name,
        session_label=session_label,
    )


@app.route("/admin/enrollment/upload", methods=["POST"])
@admin_required
def admin_enrollment_upload():
    file = request.files.get("file")
    if not file:
        flash("Chưa chọn file.", "warning")
        return redirect(url_for("admin_enrollment"))

    wb = openpyxl.load_workbook(file)
    ws = wb.active
    headers = [str(cell.value).strip() if cell.value else "" for cell in ws[1]]

    required = ["id", "Địa điểm", "Sĩ số"]
    for r in required:
        if r not in headers:
            flash(f"Thiếu cột: {r}", "error")
            return redirect(url_for("admin_enrollment"))

    extra_cols = [h for h in headers if h not in required and h]
    count = 0
    with engine.connect() as conn:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            try:
                class_id = int(row[headers.index("id")] or 0)
            except (ValueError, TypeError):
                continue
            location = str(row[headers.index("Địa điểm")] or "").strip()
            try:
                max_capacity = int(row[headers.index("Sĩ số")] or 0) or 50
            except (ValueError, TypeError):
                max_capacity = 50

            extra = {}
            for col in extra_cols:
                val = row[headers.index(col)]
                if val is not None:
                    extra[col] = str(val)

            extra_data_json = json.dumps(extra, ensure_ascii=False) if extra else None

            conn.execute(
                update(classes).where(classes.c.id == class_id).values(
                    location=location,
                    max_capacity=max_capacity,
                    extra_data=extra_data_json,
                    is_published=1,
                )
            )
            count += 1
        conn.commit()

    flash(f"Đã cập nhật {count} lớp và mở đăng ký cho học sinh.", "success")
    return redirect(url_for("admin_enrollment"))


@app.route("/admin/enrollment/add", methods=["POST"])
@admin_required
def admin_enrollment_add():
    data = request.get_json(force=True)
    try:
        teacher_id = int(data["teacher_id"])
        grade = int(data["grade"])
        day_of_week = int(data["day_of_week"])
        session_type = data["session_type"]
        start_session = int(data["start_session"])
        duration = int(data["duration"])
        subject = (data.get("subject") or "").strip() or None
        location = (data.get("location") or "").strip() or None
        max_capacity = int(data["max_capacity"]) if data.get("max_capacity") else 50
        extra_data_json = data.get("extra_data_json") or None
    except (KeyError, ValueError, TypeError) as e:
        return jsonify(ok=False, error=f"Dữ liệu không hợp lệ: {e}")

    with engine.connect() as conn:
        result = conn.execute(
            insert(classes).values(
                teacher_id=teacher_id,
                grade=grade,
                duration=duration,
                day_of_week=day_of_week,
                session_type=session_type,
                start_session=start_session,
                subject=subject,
                location=location,
                max_capacity=max_capacity,
                extra_data=extra_data_json,
                is_published=1,
                created_at=now_vn(),
            )
        )
        conn.commit()
        class_id = result.inserted_primary_key[0]

    return jsonify(ok=True, class_id=class_id)


@app.route("/admin/enrollment/export")
@admin_required
def admin_enrollment_export():
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="CBD5E1")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr_cell(ws, row, col, val, bg="065F46", fg="FFFFFF", sz=10, bold=True, align="center"):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(bold=bold, color=fg, size=sz)
        c.fill      = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        c.border    = bdr
        return c

    def data_cell(ws, row, col, val, align="left", bold=False, color="000000", sz=10, fill_color=None):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(bold=bold, color=color, size=sz)
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border    = bdr
        if fill_color:
            c.fill = PatternFill("solid", fgColor=fill_color)
        return c

    with engine.connect() as conn:
        published_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group, teachers.c.email.label("teacher_email"))
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where((classes.c.phase3_published if request.args.get("phase") == "3" else classes.c.is_published) == 1)
            .order_by(classes.c.grade, classes.c.day_of_week,
                      classes.c.session_type, classes.c.start_session)
        ).fetchall()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    summary_rows = []

    with engine.connect() as conn:
        for cls in published_classes:
            buoi = "Sáng" if cls.session_type == "morning" else "Chiều"
            tiet_end = cls.start_session + (cls.duration or 1) - 1
            tiet_str = f"Tiết {cls.start_session}" if tiet_end == cls.start_session else f"Tiết {cls.start_session}–{tiet_end}"

            enrolled_students = conn.execute(
                select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at)
                .join(enrollments, students.c.id == enrollments.c.student_id)
                .where(enrollments.c.class_id == cls.id)
                .order_by(students.c.class_name, students.c.full_name)
            ).fetchall()

            enrolled_count = len(enrolled_students)
            summary_rows.append([
                cls.id,
                cls.subject or "",
                cls.chuyen_de or "",
                cls.teacher_name,
                cls.subject_group or cls.subject or "",
                cls.grade,
                day_name(cls.day_of_week),
                buoi,
                tiet_str,
                cls.location or "",
                enrolled_count,
                cls.max_capacity or "",
            ])

            # ── Detail sheet ──────────────────────────────────────────
            raw_name = f"{cls.id}_{cls.subject_group or cls.subject or 'lop'}_K{cls.grade}"
            sheet_name = raw_name[:31]
            ws = wb.create_sheet(title=sheet_name)

            # Title row (merged A1:E1)
            ws.merge_cells("A1:E1")
            c = ws["A1"]
            c.value = f"DANH SÁCH HỌC SINH ĐĂNG KÝ — {cls.subject_group or cls.subject or ''} Khối {cls.grade}"
            c.font      = Font(bold=True, size=13, color="FFFFFF")
            c.fill      = PatternFill("solid", fgColor="065F46")
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 30

            # Info block (rows 2-6)
            info_bg   = "ECFDF5"
            info_data = [
                ("Giáo viên",  cls.teacher_name),
                ("Tổ bộ môn", cls.subject_group or cls.subject or "—"),
                *([("Chuyên đề", cls.chuyen_de)] if cls.chuyen_de else []),
                ("Thời gian",  f"{day_name(cls.day_of_week)}, {buoi}, {tiet_str}"),
                ("Địa điểm",   cls.location or "—"),
                ("Sĩ số",      f"{enrolled_count} / {cls.max_capacity or '—'}"),
            ]
            for offset, (label, val) in enumerate(info_data):
                r = 2 + offset
                lc = ws.cell(row=r, column=1, value=label)
                lc.font      = Font(bold=True, size=10, color="065F46")
                lc.fill      = PatternFill("solid", fgColor=info_bg)
                lc.alignment = Alignment(horizontal="right", vertical="center")
                lc.border    = bdr
                ws.merge_cells(f"B{r}:E{r}")
                vc = ws.cell(row=r, column=2, value=val)
                vc.font      = Font(size=10)
                vc.alignment = Alignment(horizontal="left", vertical="center")
                vc.border    = bdr

            # Blank separator row
            sep_row = 2 + len(info_data) + 1   # row 8

            # Student table header (row 8)
            tbl_cols = ["STT", "Họ tên", "Lớp", "Khối", "Thời gian đăng ký"]
            for ci, col_label in enumerate(tbl_cols, 1):
                hdr_cell(ws, sep_row, ci, col_label, bg="10B981")
            ws.row_dimensions[sep_row].height = 22

            # Student data rows
            for i, s in enumerate(enrolled_students, 1):
                r = sep_row + i
                row_bg = "F0FDF4" if i % 2 == 0 else "FFFFFF"
                enrolled_at = str(s.enrolled_at)[:16] if s.enrolled_at else "—"
                vals = [i, s.full_name, s.class_name, s.grade, enrolled_at]
                aligns = ["center", "left", "center", "center", "center"]
                for ci, (v, al) in enumerate(zip(vals, aligns), 1):
                    data_cell(ws, r, ci, v, align=al, fill_color=row_bg)

            # Column widths
            ws.column_dimensions["A"].width = 6
            ws.column_dimensions["B"].width = 30
            ws.column_dimensions["C"].width = 10
            ws.column_dimensions["D"].width = 8
            ws.column_dimensions["E"].width = 20
            ws.freeze_panes = f"A{sep_row + 1}"

    # ── Summary sheet (index 0) ────────────────────────────────────────
    ws_sum = wb.create_sheet(title="Tổng hợp", index=0)

    # Title
    ws_sum.merge_cells("A1:L1")
    tc = ws_sum["A1"]
    tc.value     = "TỔNG HỢP ĐĂNG KÝ MÔN HỌC"
    tc.font      = Font(bold=True, size=14, color="FFFFFF")
    tc.fill      = PatternFill("solid", fgColor="065F46")
    tc.alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 32

    sum_headers = ["ID Lớp", "Môn", "Chuyên đề", "Giáo viên", "Tổ bộ môn", "Khối", "Thứ", "Buổi",
                   "Tiết", "Địa điểm", "Sĩ số ĐK", "Sĩ số tối đa"]
    sum_widths  = [9, 16, 22, 28, 16, 8, 8, 8, 14, 20, 12, 14]
    for ci, (h, w) in enumerate(zip(sum_headers, sum_widths), 1):
        hdr_cell(ws_sum, 2, ci, h, bg="10B981")
        ws_sum.column_dimensions[get_column_letter(ci)].width = w
    ws_sum.row_dimensions[2].height = 22

    for ri, row in enumerate(summary_rows, 3):
        fill_bg = "F0FDF4" if ri % 2 == 0 else "FFFFFF"
        aligns  = ["center", "left", "left", "left", "center", "center", "center",
                   "center", "center", "left", "center", "center"]
        for ci, (v, al) in enumerate(zip(row, aligns), 1):
            data_cell(ws_sum, ri, ci, v, align=al, fill_color=fill_bg)

    ws_sum.freeze_panes = "A3"
    ws_sum.auto_filter.ref = f"A2:L{1 + len(summary_rows) + 1}"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="danh_sach_dang_ky.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/enrollment/delete-all", methods=["POST"])
@admin_required
def admin_enrollment_delete_all():
    with engine.begin() as conn:
        result = conn.execute(delete(enrollments))
        deleted = result.rowcount
    _bump()
    return jsonify(ok=True, deleted=deleted)


@app.route("/admin/enrollment/toggle", methods=["POST"])
@admin_required
def admin_enrollment_toggle():
    current = get_setting("student_reg_open", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("student_reg_open", new_val)
    # Closing phase 2 also closes phase 3 (and vice-versa: opening phase 2 closes phase 3)
    if new_val == "1":
        set_setting("supplement_reg_open", "0")
    return jsonify(ok=True, open=new_val == "1")


_P3_TOGGLES = {"multi_class": ("p3_allow_multi_class", "1"),
               "teacher_view": ("p3_teacher_view_enrollments", "0"),
               "gvcn_propose": ("p3_gvcn_propose", "0"),
               "gvcn_propose_p2": ("p2_gvcn_propose", "0")}


@app.route("/admin/phase3-setting/<key>/toggle", methods=["POST"])
@admin_required
def admin_phase3_setting_toggle(key):
    if key not in _P3_TOGGLES:
        return jsonify(ok=False, error="Cài đặt không hợp lệ."), 404
    setting, dflt = _P3_TOGGLES[key]
    new_val = "0" if get_setting(setting, dflt) == "1" else "1"
    set_setting(setting, new_val)
    _bump()
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/classes/gvcn-propose", methods=["POST"])
@admin_required
def admin_classes_gvcn_propose():
    """Allow / forbid GVCN proposals for one or many classes: {ids: [..], on: true|false, phase: 2|3}."""
    data = request.get_json(silent=True) or {}
    try:
        ids = [int(i) for i in (data.get("ids") or [])]
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Danh sách lớp không hợp lệ."), 400
    if not ids:
        return jsonify(ok=False, error="Chưa chọn lớp."), 400
    on = 1 if data.get("on") else 0
    flag = classes.c.gvcn_propose_p2 if str(data.get("phase")) == "2" else classes.c.gvcn_propose
    with engine.begin() as conn:
        res = conn.execute(update(classes).where(classes.c.id.in_(ids)).values({flag.key: on}))
    _bump()
    return jsonify(ok=True, updated=res.rowcount, on=bool(on))


@app.route("/admin/enrollment/toggle-propose-only", methods=["POST"])
@admin_required
def admin_enrollment_toggle_propose_only():
    new_val = "0" if get_setting("propose_only", "0") == "1" else "1"
    set_setting("propose_only", new_val)
    _bump()
    return jsonify(ok=True, on=new_val == "1")


@app.route("/admin/enrollment/toggle-supplement", methods=["POST"])
@admin_required
def admin_enrollment_toggle_supplement():
    current = get_setting("supplement_reg_open", "0")
    new_val = "0" if current == "1" else "1"
    set_setting("supplement_reg_open", new_val)
    # Opening phase 3 closes phase 2
    if new_val == "1":
        set_setting("student_reg_open", "0")
    return jsonify(ok=True, open=new_val == "1")


@app.route("/api/admin/student-schedule/<int:student_id>")
@admin_required
def api_admin_student_schedule(student_id):
    with engine.connect() as conn:
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not st:
            return jsonify(ok=False, error="Không tìm thấy học sinh"), 404

        enrolled = conn.execute(
            select(
                enrollments.c.id.label("enrollment_id"),
                classes.c.id.label("class_id"),
                classes.c.grade,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.subject,
                classes.c.chuyen_de,
                classes.c.location,
                teachers.c.full_name.label("teacher_name"),
                teachers.c.subject_group,
                enrollments.c.enrolled_at,
                enrollments.c.attend_periods,
                enrollments.c.confirm_status,
            )
            .join(enrollments, classes.c.id == enrollments.c.class_id)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(enrollments.c.student_id == student_id)
            .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

    schedule = []
    for e in enrolled:
        schedule.append({
            "enrollment_id": e.enrollment_id,
            "class_id": e.class_id,
            "subject": e.subject or e.subject_group or "—",
            "chuyen_de": e.chuyen_de or "",
            "teacher": _name_fmt(e.teacher_name),
            "grade": e.grade,
            "day_of_week": e.day_of_week,
            "day_label": day_name(e.day_of_week),
            "session_type": e.session_type,
            "session_label": "Sáng" if e.session_type == "morning" else "Chiều",
            "start_session": e.start_session,
            "end_session": e.start_session + e.duration - 1,
            "attend": sorted(_periods(e.start_session, e.duration, e.attend_periods)),
            "partial": bool(e.attend_periods),
            "location": e.location or "—",
            "enrolled_at": e.enrolled_at,
            "pending": e.confirm_status == "pending",
        })

    log = sorted(schedule, key=lambda x: x["enrolled_at"] or "", reverse=True)

    return jsonify(ok=True, student={
        "id": st.id,
        "full_name": _name_fmt(st.full_name),
        "cccd": st.cccd,
        "class_name": st.class_name,
        "grade": st.grade,
    }, schedule=schedule, log=log)


@app.route("/api/admin/enrollment/<int:enrollment_id>", methods=["DELETE"])
@admin_required
def api_admin_enrollment_delete(enrollment_id):
    """Admin deletes a single enrollment. Syncs SSE and logs."""
    with engine.begin() as conn:
        row = conn.execute(
            select(enrollments).where(enrollments.c.id == enrollment_id)
        ).fetchone()
        if not row:
            return jsonify(ok=False, error="Không tìm thấy đăng ký."), 404
        student_id = row.student_id
        class_id   = row.class_id
        _remove_enrollments(conn, enrollments.c.id == enrollment_id, note="admin")
    _bump()
    return jsonify(ok=True, enrollment_id=enrollment_id,
                   student_id=student_id, class_id=class_id)


@app.route("/api/admin/student-enroll-counts")
@admin_required
def api_admin_student_enroll_counts():
    """{student_id: number of enrolled classes} for live refresh of the student tab."""
    with engine.connect() as conn:
        rows = conn.execute(
            select(enrollments.c.student_id, func.count().label("cnt")).where(_registered_clause())
            .group_by(enrollments.c.student_id)
        ).fetchall()
    return jsonify(ok=True, counts={str(r.student_id): r.cnt for r in rows})


def _declined_cases(class_id=None):
    """Admin-added registrations the student declined (enrollment removed). Latest event per student/class must be the decline."""
    with engine.connect() as conn:
        q = select(student_enroll_log.c.student_id, student_enroll_log.c.class_id,
                   student_enroll_log.c.ts, student_enroll_log.c.note).where(student_enroll_log.c.action == "N")
        if class_id is not None:
            q = q.where(student_enroll_log.c.class_id == class_id)
        latest_n = {}
        for r in conn.execute(q.order_by(student_enroll_log.c.ts, student_enroll_log.c.id)).fetchall():
            latest_n[(r.student_id, r.class_id)] = r          # keep the newest decline per student/class
        declines = list(latest_n.values())
        if not declines:
            return []
        gv_names = {t.id: t.full_name for t in conn.execute(select(teachers.c.id, teachers.c.full_name)).fetchall()}
        sids = sorted({d.student_id for d in declines})
        latest, enrolled_now, info = {}, set(), {}
        for i in range(0, len(sids), 500):
            chunk = sids[i:i + 500]
            for r in conn.execute(select(student_enroll_log.c.student_id, student_enroll_log.c.class_id,
                                         func.max(student_enroll_log.c.ts).label("ts"))
                                  .where(student_enroll_log.c.student_id.in_(chunk))
                                  .group_by(student_enroll_log.c.student_id, student_enroll_log.c.class_id)).fetchall():
                latest[(r.student_id, r.class_id)] = r.ts
            for r in conn.execute(select(enrollments.c.student_id, enrollments.c.class_id)
                                  .where(enrollments.c.student_id.in_(chunk))).fetchall():
                enrolled_now.add((r.student_id, r.class_id))
            for r in conn.execute(select(students.c.id, students.c.full_name, students.c.class_name)
                                  .where(students.c.id.in_(chunk))).fetchall():
                info[r.id] = r
    out = []
    for d in declines:
        key = (d.student_id, d.class_id)
        if key in enrolled_now or latest.get(key, d.ts) > d.ts or d.student_id not in info:
            continue
        st = info[d.student_id]
        note = d.note or "admin"
        gv_id = int(note.split(":", 1)[1]) if note.startswith("gvcn:") and note.split(":", 1)[1].isdigit() else None
        out.append({"student_id": d.student_id, "class_id": d.class_id, "full_name": _name_fmt(st.full_name),
                    "home_class": st.class_name or "", "at": d.ts,
                    "source": "gvcn" if note.startswith("gvcn:") else "admin",
                    "proposer_id": gv_id,
                    "proposer_name": _name_fmt(gv_names[gv_id]) if gv_id in gv_names else ""})
    out.sort(key=lambda r: r["at"], reverse=True)
    return out


def _confirmation_items():
    """GĐ3: admin-added / GVCN-proposed registrations and the student's answer (pending / accepted / declined),
    sorted pending → declined → accepted. Returns (items, summary)."""
    with engine.connect() as conn:
        rows = conn.execute(
            select(enrollments.c.student_id, enrollments.c.class_id, enrollments.c.confirm_status,
                   enrollments.c.enrolled_at, enrollments.c.confirm_at, enrollments.c.proposed_by_teacher_id,
                   _gv.c.full_name.label("proposer_name"),
                   students.c.full_name, students.c.class_name.label("home_class"),
                   classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type, classes.c.start_session,
                   classes.c.duration, classes.c.location, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .select_from(enrollments.join(students, students.c.id == enrollments.c.student_id)
                         .join(classes, classes.c.id == enrollments.c.class_id)
                         .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
                         .outerjoin(_gv, _gv.c.id == enrollments.c.proposed_by_teacher_id))
            .where(enrollments.c.confirm_status.isnot(None))
        ).fetchall()
        declined = _declined_cases()
        cls_info = {c.id: c for c in conn.execute(
            select(classes.c.id, classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type,
                   classes.c.start_session, classes.c.duration, classes.c.location,
                   teachers.c.full_name.label("teacher_name"), teachers.c.subject_group)
            .select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(classes.c.id.in_([d["class_id"] for d in declined] or [0]))).fetchall()}

    def slot(c):
        return {"subject": c.subject or c.subject_group or "—", "chuyen_de": c.chuyen_de or "",
                "teacher": _name_fmt(c.teacher_name) if c.teacher_name else "",
                "day_label": day_name(c.day_of_week), "session_label": "Sáng" if c.session_type == "morning" else "Chiều",
                "start_session": c.start_session, "end_session": c.start_session + c.duration - 1,
                "location": c.location or ""}
    items = [dict(student_id=r.student_id, class_id=r.class_id, full_name=_name_fmt(r.full_name), home_class=r.home_class or "",
                  status=r.confirm_status, added_at=r.enrolled_at, decided_at=r.confirm_at,
                  source="gvcn" if r.proposed_by_teacher_id else "admin",
                  note="Đề xuất bởi GVCN" if r.proposed_by_teacher_id else "",
                  proposer_name=_name_fmt(r.proposer_name) if r.proposer_name else "", **slot(r)) for r in rows]
    for d in declined:
        c = cls_info.get(d["class_id"])
        if c is not None:
            items.append(dict(student_id=d["student_id"], class_id=d["class_id"], full_name=d["full_name"],
                              home_class=d["home_class"], status="declined", added_at=None, decided_at=d["at"],
                              source=d["source"], note="Đề xuất bởi GVCN" if d["source"] == "gvcn" else "",
                              proposer_name=d["proposer_name"], **slot(c)))
    order = {"pending": 0, "declined": 1, "accepted": 2}
    items.sort(key=lambda x: (order.get(x["status"], 9), x["home_class"], _fold(x["full_name"])))
    summary = {"total": len(items)}
    for k in ("accepted", "pending", "declined"):
        summary[k] = sum(1 for x in items if x["status"] == k)
    return items, summary


@app.route("/admin/adjustment/confirmations")
@admin_required
def admin_adjustment_confirmations():
    """GĐ3 dashboard: admin-added registrations and the student's answer (accepted / pending / declined)."""
    items, summary = _confirmation_items()
    return jsonify(ok=True, summary=summary, items=items)


def _xlsx_styles():
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(style="thin", color="CBD5E1")
    return dict(hdr_fill=PatternFill("solid", fgColor="1E40AF"), hdr_font=Font(bold=True, color="FFFFFF"),
                center=Alignment(horizontal="center", vertical="center", wrap_text=True),
                left=Alignment(horizontal="left", vertical="center", wrap_text=True),
                border=Border(left=thin, right=thin, top=thin, bottom=thin), bold=Font(bold=True, size=13))


def _write_table_sheet(ws, title, headers, rows, widths):
    """Title row, header row, data rows (bordered), frozen header + autofilter."""
    st = _xlsx_styles()
    n = len(headers)
    ws.append([title]); ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws["A1"].font = st["bold"]; ws["A1"].alignment = st["left"]; ws.row_dimensions[1].height = 24
    ws.append(headers)
    for c in ws[2]:
        c.fill, c.font, c.alignment, c.border = st["hdr_fill"], st["hdr_font"], st["center"], st["border"]
    for r in rows:
        # spreadsheet formula injection: text starting with = + - @ would be executed by Excel
        ws.append(["'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@") else v for v in r])
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for c in row:
            c.border = st["border"]; c.alignment = st["center"] if c.column == 1 else st["left"]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    if rows:
        ws.auto_filter.ref = f"A2:{openpyxl.utils.get_column_letter(n)}{ws.max_row}"


@app.route("/admin/adjustment/confirmations/export")
@admin_required
def admin_adjustment_confirmations_export():
    """Excel: 4 sheets matching the 4 filters of the 'Xác nhận học sinh' tab."""
    items, _ = _confirmation_items()
    status_label = {"pending": "Chưa xác nhận", "accepted": "Xác nhận học", "declined": "Xác nhận huỷ"}
    headers = ["STT", "Học sinh", "Lớp", "Môn", "Chuyên đề", "Giáo viên", "Thứ", "Buổi", "Tiết", "Phòng",
               "Trạng thái", "Nguồn", "GVCN đề xuất", "Thời gian"]
    widths = [6, 26, 10, 18, 20, 24, 9, 9, 10, 12, 16, 14, 24, 18]

    def row(i, x):
        tiet = f"{x['start_session']}-{x['end_session']}" if x["end_session"] > x["start_session"] else str(x["start_session"])
        return [i, x["full_name"], x["home_class"], x["subject"], x.get("chuyen_de") or "", x["teacher"], x["day_label"], x["session_label"], tiet,
                x["location"], status_label.get(x["status"], x["status"]),
                "GVCN đề xuất" if x["source"] == "gvcn" else "Quản trị thêm", x["proposer_name"],
                str(x["decided_at"] or x["added_at"] or "")[:16]]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, key in (("Tất cả", None), ("Chưa xác nhận", "pending"), ("Xác nhận học", "accepted"), ("Xác nhận huỷ", "declined")):
        sub = [x for x in items if key is None or x["status"] == key]
        ws = wb.create_sheet(name)
        _write_table_sheet(ws, f"Xác nhận học sinh — {name} ({len(sub)})", headers,
                           [row(i, x) for i, x in enumerate(sub, 1)], widths)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="xac_nhan_hoc_sinh.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/enrollment/<int:class_id>/students")
@admin_required
def admin_enrollment_students(class_id):
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at, enrollments.c.id.label("enrollment_id"),
                   enrollments.c.confirm_status, enrollments.c.confirm_at,
                   enrollments.c.proposed_by_teacher_id, _gv.c.full_name.label("proposer_name"))
            .select_from(students.join(enrollments, students.c.id == enrollments.c.student_id)
                         .outerjoin(_gv, _gv.c.id == enrollments.c.proposed_by_teacher_id))
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()

    return jsonify(ok=True, students=[
        {
            "id": s.id,
            "full_name": _name_fmt(s.full_name),
            "cccd": s.cccd,
            "class_name": s.class_name,
            "grade": s.grade,
            "enrolled_at": s.enrolled_at,
            "enrollment_id": s.enrollment_id,
            "confirm_status": s.confirm_status,
            "confirm_at": s.confirm_at,
            "note": (f"GVCN đăng ký ({_name_fmt(s.proposer_name)})" if s.proposed_by_teacher_id and s.proposer_name
                      else "GVCN đăng ký" if s.proposed_by_teacher_id
                      else "Học sinh đăng ký" if s.confirm_status is None
                      else "Quản trị viên đăng ký"),
            "proposer_name": _name_fmt(s.proposer_name) if s.proposer_name else "",
            "attend_note": _attend_note(cls, s.attend_periods) if cls else "",
            "last_seen_at": s.last_seen_at if hasattr(s, "last_seen_at") else None,
        }
        for s in enrolled
    ], declined=_declined_cases(class_id))

def _fold(s: str) -> str:
    """Accent- and case-insensitive form for searching Vietnamese names."""
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if not unicodedata.combining(c)).replace("đ", "d").replace("Đ", "D")
    return " ".join(s.split()).lower()


def _admin_enroll_student(cls, student, allow_conflict=False, proposed_by=None):
    """Admin (or a GVCN proposing, proposed_by=teacher id) adds one student to a class as a pending
    registration. Returns (ok, error_message, overrode_time_conflict)."""
    if student.grade != cls.grade:
        return False, f"Học sinh thuộc khối {student.grade}, lớp này là khối {cls.grade}", False
    with engine.connect() as conn:
        if conn.execute(select(enrollments.c.id).where(and_(
                enrollments.c.student_id == student.id, enrollments.c.class_id == cls.id))).fetchone():
            return False, "Đã đăng ký lớp này", False
    conflict = _time_conflict(student.id, cls._mapping)
    if conflict is not None and not allow_conflict:
        return False, (f"Trùng lịch với môn {conflict.subject or ''}{(' (chuyên đề: ' + conflict.chuyen_de + ')') if conflict.chuyen_de else ''} "
                       f"({day_name(conflict.day_of_week)} {session_label(conflict.session_type, conflict.start_session, conflict.duration)})"), False
    with _get_class_lock(cls.id):
        with engine.begin() as conn:
            if conn.execute(select(enrollments.c.id).where(and_(
                    enrollments.c.student_id == student.id, enrollments.c.class_id == cls.id))).fetchone():
                return False, "Đã đăng ký lớp này", False
            if cls.max_capacity is not None:
                cnt = conn.execute(select(func.count()).where(enrollments.c.class_id == cls.id)).scalar()
                if cnt >= cls.max_capacity:
                    return False, "Lớp đã đầy", False
            ts = now_vn()
            try:
                with conn.begin_nested():
                    conn.execute(insert(enrollments).values(student_id=student.id, class_id=cls.id, enrolled_at=ts,
                                                            confirm_status="pending",
                                                            proposed_by_teacher_id=proposed_by))
            except IntegrityError:
                return False, "Đã đăng ký lớp này", False
            conn.execute(insert(student_enroll_log).values(student_id=student.id, class_id=cls.id, action='A', ts=ts,
                                                           note=f"gvcn:{proposed_by}" if proposed_by else "admin"))
    _counts_cache_invalidate()
    return True, None, conflict is not None


@app.route("/admin/students/search")
@admin_required
def admin_students_search():
    """Find students (same grade as the class) by CCCD or any part of the name."""
    q = (request.args.get("q") or "").strip()
    try:
        class_id = int(request.args.get("class_id"))
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Thiếu lớp."), 400
    if len(q) < 2:
        return jsonify(ok=True, students=[])
    with engine.connect() as conn:
        cls = conn.execute(select(classes.c.grade).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        rows = conn.execute(
            select(students.c.id, students.c.full_name, students.c.cccd, students.c.class_name)
            .where(students.c.grade == cls.grade)
        ).fetchall()
        enrolled_ids = {r.student_id for r in conn.execute(
            select(enrollments.c.student_id).where(enrollments.c.class_id == class_id)).fetchall()}
    tokens = _fold(q).split()
    ql = q.lower()
    out = []
    for r in rows:
        name_f = _fold(r.full_name)
        if (r.cccd and ql in r.cccd.lower()) or all(t in name_f for t in tokens):
            out.append(r)
    out.sort(key=lambda r: (_fold(r.full_name).split()[-1:] or [""], _fold(r.full_name)))
    return jsonify(ok=True, truncated=len(out) > 30, students=[
        {"id": r.id, "full_name": _name_fmt(r.full_name), "cccd": r.cccd or "",
         "class_name": r.class_name or "", "already": r.id in enrolled_ids}
        for r in out[:30]
    ])


@app.route("/admin/classes/<int:class_id>/add-student", methods=["POST"])
@admin_required
def admin_class_add_student(class_id):
    data = request.get_json(force=True, silent=True) or {}
    try:
        student_id = int(data.get("student_id"))
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Thiếu học sinh.")
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        student = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
    if not cls:
        return jsonify(ok=False, error="Không tìm thấy lớp.")
    if not student:
        return jsonify(ok=False, error="Không tìm thấy học sinh.")
    ok, err, overrode = _admin_enroll_student(cls, student, allow_conflict=bool(data.get("allow_conflict")))
    return jsonify(ok=ok, error=err, conflicted=overrode)


def _overlap_pairs(rows, current_class_id=None):
    """Every pair of one student's classes that share a day/session and overlap in the periods actually attended."""
    def brief(r):
        att = getattr(r, "attend_periods", None)
        eff = _periods(r.start_session, r.duration, att)
        return {"class_id": r.class_id, "subject": r.subject or r.subject_group or "—", "chuyen_de": r.chuyen_de or "",
                "start_session": min(eff), "end_session": max(eff),
                "partial": eff != set(range(r.start_session, r.start_session + r.duration)),
                "current": r.class_id == current_class_id}
    pairs = []
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            x, y = rows[i], rows[j]
            if x.class_id == y.class_id:      # same class twice is a duplicate record, not a time clash
                continue
            if (x.day_of_week == y.day_of_week and x.session_type == y.session_type
                    and _periods(x.start_session, x.duration, getattr(x, "attend_periods", None))
                    & _periods(y.start_session, y.duration, getattr(y, "attend_periods", None))):
                pairs.append({"day_label": day_name(x.day_of_week),
                              "session_label": "Sáng" if x.session_type == "morning" else "Chiều",
                              "a": brief(x), "b": brief(y), "can_split": bool(_split_options(x, y))})
    return pairs


def _all_time_conflicts():
    """Every student whose registered classes overlap in time (grade, class, name order)."""
    with engine.connect() as conn:
        sched = conn.execute(
            select(enrollments.c.student_id, enrollments.c.attend_periods, classes.c.id.label("class_id"), classes.c.subject,
                   classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type, classes.c.start_session,
                   classes.c.duration, teachers.c.subject_group)
            .join(classes, classes.c.id == enrollments.c.class_id)
            .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
        ).fetchall()
        per_student = {}
        for r in sched:
            per_student.setdefault(r.student_id, []).append(r)
        multi = [sid for sid, rows in per_student.items() if len(rows) > 1]
        info = {}
        for i in range(0, len(multi), 500):
            for st in conn.execute(
                select(students.c.id, students.c.full_name, students.c.class_name, students.c.grade)
                .where(students.c.id.in_(multi[i:i + 500]))
            ).fetchall():
                info[st.id] = st
    result = []
    for sid in multi:
        pairs = _overlap_pairs(per_student[sid])
        if pairs and sid in info:
            st = info[sid]
            result.append({"student_id": sid, "full_name": _name_fmt(st.full_name),
                           "class_name": st.class_name or "", "grade": st.grade, "pairs": pairs})
    result.sort(key=lambda r: (r["grade"] or 0, r["class_name"], _fold(r["full_name"])))
    return result


def _split_ctx(conn, student_id, class_a, class_b):
    """Both enrollments of one student for a pair of clashing classes. Returns (a, b, error)."""
    if class_a == class_b:
        return None, None, "Hai lớp phải khác nhau."
    rows = {r.class_id: r for r in conn.execute(
        select(enrollments.c.id.label("enr_id"), enrollments.c.attend_periods, classes.c.id.label("class_id"),
               classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type,
               classes.c.start_session, classes.c.duration, classes.c.grade, teachers.c.subject_group)
        .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                     .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
        .where(and_(enrollments.c.student_id == student_id, enrollments.c.class_id.in_((class_a, class_b))))).fetchall()}
    a, b = rows.get(class_a), rows.get(class_b)
    if not a or not b:
        return None, None, "Học sinh không đăng ký đủ hai lớp này."
    if a.day_of_week != b.day_of_week or a.session_type != b.session_type:
        return None, None, "Hai lớp không cùng buổi học."
    if not (_periods(a.start_session, a.duration, a.attend_periods) & _periods(b.start_session, b.duration, b.attend_periods)):
        return None, None, "Hai lớp hiện không trùng tiết (có thể đã được xử lý)."
    return a, b, None


def _split_label(r, ps):
    return f"{r.subject or r.subject_group or 'Lớp'}{(' (CĐ: ' + r.chuyen_de + ')') if r.chuyen_de else ''} · tiết {_fmt_periods(ps)}"


@app.route("/admin/adjustment/split/options", methods=["POST"])
@admin_required
def admin_split_options():
    """Bước 1: liệt kê các phương án chia tiết cho một cặp lớp trùng của học sinh."""
    data = request.get_json(force=True, silent=True) or {}
    try:
        sid, ca, cb = int(data.get("student_id")), int(data.get("class_a")), int(data.get("class_b"))
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Thiếu thông tin.")
    with engine.connect() as conn:
        st = conn.execute(select(students).where(students.c.id == sid)).fetchone()
        a, b, err = _split_ctx(conn, sid, ca, cb)
    if not st:
        return jsonify(ok=False, error="Không tìm thấy học sinh.")
    if err:
        return jsonify(ok=False, error=err)
    opts = _split_options(a, b)
    base = lambda r: {"class_id": r.class_id, "subject": r.subject or r.subject_group or "—", "chuyen_de": r.chuyen_de or "",
                      "start_session": r.start_session, "end_session": r.start_session + r.duration - 1,
                      "attend": sorted(_periods(r.start_session, r.duration, r.attend_periods))}
    return jsonify(ok=True, student={"id": st.id, "full_name": _name_fmt(st.full_name), "class_name": st.class_name or ""},
                   day_label=day_name(a.day_of_week), session_label="Sáng" if a.session_type == "morning" else "Chiều",
                   a=base(a), b=base(b),
                   options=[{"a": o["x"], "b": o["y"], "a_label": _split_label(a, o["x"]), "b_label": _split_label(b, o["y"])} for o in opts],
                   reason=None if opts else "Không có cách chia nào hợp lệ: chia tiết sẽ làm một lớp mất hết tiết hoặc bị đứt đoạn. "
                                            "Hãy huỷ một trong hai lớp.")


@app.route("/admin/adjustment/split/apply", methods=["POST"])
@admin_required
def admin_split_apply():
    """Bước 2: xác nhận một phương án. Server tính lại các phương án hợp lệ và chỉ chấp nhận phương án nằm trong đó."""
    data = request.get_json(force=True, silent=True) or {}
    try:
        sid, ca, cb = int(data.get("student_id")), int(data.get("class_a")), int(data.get("class_b"))
        pa = sorted({int(x) for x in data.get("a_periods") or []})
        pb = sorted({int(x) for x in data.get("b_periods") or []})
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Dữ liệu không hợp lệ.")
    with engine.begin() as conn:
        a, b, err = _split_ctx(conn, sid, ca, cb)
        if err:
            return jsonify(ok=False, error=err)
        if not any(o["x"] == pa and o["y"] == pb for o in _split_options(a, b)):
            return jsonify(ok=False, error="Phương án không hợp lệ (lớp mất hết tiết, bị đứt đoạn hoặc đã thay đổi). Hãy tải lại và chọn lại.")
        ts = now_vn()
        for r, ps, other, ops in ((a, pa, b, pb), (b, pb, a, pa)):
            full = set(range(r.start_session, r.start_session + r.duration))
            conn.execute(update(enrollments).where(enrollments.c.id == r.enr_id)
                         .values(attend_periods=None if set(ps) == full else ",".join(map(str, ps))))
            conn.execute(insert(student_enroll_log).values(
                student_id=sid, class_id=r.class_id, action="S", ts=ts,
                note=f"admin: học tiết {_fmt_periods(ps)} (nhường tiết {_fmt_periods(ops)} cho {other.subject or other.subject_group or 'lớp kia'})"))
        _log_admin_action(conn, "split_attendance",
                          f"HS #{sid}: {a.subject or ''} (#{a.class_id}) tiết {_fmt_periods(pa)} · {b.subject or ''} (#{b.class_id}) tiết {_fmt_periods(pb)}",
                          class_id=a.class_id)
    _counts_cache_invalidate()
    _bump(event_type="class_update", grade=a.grade)
    return jsonify(ok=True)


@app.route("/admin/adjustment/split/revoke", methods=["POST"])
@admin_required
def admin_split_revoke():
    """Huỷ cho phép học tách tiết: các lớp tách tiết của học sinh trong cùng buổi quay về học đủ tiết."""
    data = request.get_json(force=True, silent=True) or {}
    try:
        sid, cid = int(data.get("student_id")), int(data.get("class_id"))
    except (TypeError, ValueError):
        return jsonify(ok=False, error="Thiếu thông tin.")
    with engine.begin() as conn:
        me = conn.execute(select(classes.c.day_of_week, classes.c.session_type, classes.c.grade)
                          .select_from(classes.join(enrollments, enrollments.c.class_id == classes.c.id))
                          .where(and_(enrollments.c.student_id == sid, classes.c.id == cid,
                                      enrollments.c.attend_periods.isnot(None)))).fetchone()
        if not me:
            return jsonify(ok=False, error="Học sinh không còn học tách tiết lớp này.")
        rows = conn.execute(select(enrollments.c.id, classes.c.id.label("cid"), classes.c.subject)
                            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id))
                            .where(and_(enrollments.c.student_id == sid, enrollments.c.attend_periods.isnot(None),
                                        classes.c.day_of_week == me.day_of_week, classes.c.session_type == me.session_type))).fetchall()
        ts = now_vn()
        for r in rows:
            conn.execute(update(enrollments).where(enrollments.c.id == r.id).values(attend_periods=None))
            conn.execute(insert(student_enroll_log).values(student_id=sid, class_id=r.cid, action="S", ts=ts,
                                                           note="admin: huỷ học tách tiết (học đủ tiết)"))
        _log_admin_action(conn, "split_attendance", f"HS #{sid}: huỷ học tách tiết {len(rows)} lớp", class_id=cid)
    _counts_cache_invalidate()
    _bump(event_type="class_update", grade=me.grade)
    return jsonify(ok=True, reverted=len(rows))


def _split_students():
    """Students currently attending some classes only in part."""
    with engine.connect() as conn:
        rows = conn.execute(
            select(students.c.id.label("student_id"), students.c.full_name, students.c.class_name, students.c.grade,
                   enrollments.c.attend_periods, classes.c.id.label("class_id"), classes.c.subject, classes.c.chuyen_de,
                   classes.c.day_of_week, classes.c.session_type, classes.c.start_session, classes.c.duration)
            .select_from(enrollments.join(students, students.c.id == enrollments.c.student_id)
                         .join(classes, classes.c.id == enrollments.c.class_id))
            .where(enrollments.c.attend_periods.isnot(None))).fetchall()
    out = {}
    for r in rows:
        eff = _periods(r.start_session, r.duration, r.attend_periods)
        o = out.setdefault(r.student_id, {"student_id": r.student_id, "full_name": _name_fmt(r.full_name),
                                          "class_name": r.class_name or "", "grade": r.grade, "classes": []})
        o["classes"].append({"class_id": r.class_id, "subject": r.subject or "—", "chuyen_de": r.chuyen_de or "",
                             "day_label": day_name(r.day_of_week), "session_label": "Sáng" if r.session_type == "morning" else "Chiều",
                             "full": f"{r.start_session}–{r.start_session + r.duration - 1}", "attend": _fmt_periods(eff)})
    return sorted(out.values(), key=lambda x: (x["grade"] or 0, x["class_name"], _fold(x["full_name"])))


@app.route("/admin/adjustment/time-conflicts")
@admin_required
def admin_all_time_conflicts():
    """Overview for GĐ3: every student whose registered classes overlap in time."""
    return jsonify(ok=True, conflict_students=_all_time_conflicts(), split_students=_split_students())


@app.route("/admin/adjustment/time-conflicts/export")
@admin_required
def admin_all_time_conflicts_export():
    """Excel: one row per overlapping pair of classes (a student with several clashes gets several rows)."""
    def tiet(b):
        return f"{b['start_session']}-{b['end_session']}" if b["end_session"] > b["start_session"] else str(b["start_session"])
    rows, n = [], 0
    data = _all_time_conflicts()
    for st in data:
        for p in st["pairs"]:
            n += 1
            _lab = lambda b: b["subject"] + (f" (CĐ: {b['chuyen_de']})" if b.get("chuyen_de") else "")
            rows.append([n, st["full_name"], st["class_name"], st["grade"], p["day_label"], p["session_label"],
                         _lab(p["a"]), tiet(p["a"]), _lab(p["b"]), tiet(p["b"])])
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Học sinh trùng giờ"
    _write_table_sheet(ws, f"Học sinh trùng giờ — {len(data)} học sinh, {len(rows)} cặp lớp trùng",
                       ["STT", "Học sinh", "Lớp", "Khối", "Thứ", "Buổi", "Môn 1", "Tiết môn 1", "Môn 2", "Tiết môn 2"],
                       rows, [6, 26, 10, 7, 9, 9, 20, 12, 20, 12])
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="hoc_sinh_trung_gio.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/classes/<int:class_id>/time-conflicts")
@admin_required
def admin_class_time_conflicts(class_id):
    """Students of this class whose schedule has overlapping classes (any pair, not only this class)."""
    with engine.connect() as conn:
        cls = conn.execute(select(classes.c.id).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        members = conn.execute(
            select(students.c.id, students.c.full_name, students.c.class_name)
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
        ).fetchall()
        sid_list = [m.id for m in members]
        sched = []
        for i in range(0, len(sid_list), 500):
            sched += conn.execute(
                select(enrollments.c.student_id, enrollments.c.attend_periods, classes.c.id.label("class_id"), classes.c.subject,
                       classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type, classes.c.start_session,
                       classes.c.duration, teachers.c.subject_group)
                .join(classes, classes.c.id == enrollments.c.class_id)
                .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
                .where(enrollments.c.student_id.in_(sid_list[i:i + 500]))
            ).fetchall()
    per_student = {}
    for r in sched:
        per_student.setdefault(r.student_id, []).append(r)

    member_map = {m.id: m for m in members}
    result = []
    for sid, rows in per_student.items():
        pairs = _overlap_pairs(rows, class_id)
        if pairs:
            m = member_map[sid]
            result.append({"student_id": sid, "full_name": _name_fmt(m.full_name),
                           "class_name": m.class_name or "", "pairs": pairs,
                           "involves_current": any(p["a"]["current"] or p["b"]["current"] for p in pairs)})
    result.sort(key=lambda r: (not r["involves_current"], r["class_name"], _fold(r["full_name"])))
    return jsonify(ok=True, total=len(members), conflict_students=result)


@app.route("/admin/enrollment/students-template")
@admin_required
def admin_enrollment_students_template():
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách học sinh"
    ws.append(["STT", "Họ và tên", "Lớp"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E40AF")
        c.alignment = Alignment(horizontal="center")
    ws.append([1, "Nguyễn Văn An", "12A01"])
    ws.append([2, "Trần Thị Bình", "12A02"])
    for col, w in zip("ABC", (8, 32, 12)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="mau_them_hoc_sinh.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/classes/<int:class_id>/add-students-upload", methods=["POST"])
@admin_required
def admin_class_add_students_upload(class_id):
    f = request.files.get("file")
    if not f or not (f.filename or "").lower().endswith(".xlsx"):
        return jsonify(ok=False, error="Vui lòng chọn file Excel (.xlsx).")
    try:
        ws = openpyxl.load_workbook(f, data_only=True).active
        rows = list(ws.iter_rows(values_only=True))
    except Exception:
        return jsonify(ok=False, error="Không đọc được file Excel.")
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        all_students = conn.execute(
            select(students.c.id, students.c.full_name, students.c.class_name, students.c.grade)
        ).fetchall() if cls else []
    if not cls:
        return jsonify(ok=False, error="Không tìm thấy lớp.")

    def cell(row, i):
        return str(row[i]).strip() if len(row) > i and row[i] is not None else ""

    start = 0
    if rows and (cell(rows[0], 0).lower() in ("stt", "số thứ tự") or "họ" in cell(rows[0], 1).lower()):
        start = 1
    data_rows = rows[start:]
    if len(data_rows) > 2000:
        return jsonify(ok=False, error="File quá lớn (tối đa 2000 dòng).")

    by_exact, by_fold = {}, {}
    for st in all_students:
        cn = (st.class_name or "").strip().lower()
        by_exact.setdefault((_norm_name(st.full_name), cn), []).append(st)
        by_fold.setdefault((_fold(st.full_name), cn), []).append(st)

    allow_conflict = request.form.get("allow_conflict") == "1"
    added, conflicted, errors = 0, 0, []
    for idx, row in enumerate(data_rows, start=start + 1):
        name, homeroom = cell(row, 1), cell(row, 2)
        if not name and not homeroom:
            continue
        def fail(reason):
            errors.append({"row": idx, "full_name": name, "class_name": homeroom, "reason": reason})
        if not name or not homeroom:
            fail("Thiếu họ tên hoặc lớp"); continue
        key_c = homeroom.lower()
        matches = by_exact.get((_norm_name(name), key_c)) or by_fold.get((_fold(name), key_c)) or []
        if not matches:
            fail("Không tìm thấy học sinh"); continue
        if len(matches) > 1:
            fail("Trùng tên trong lớp, không xác định được học sinh"); continue
        ok, err, overrode = _admin_enroll_student(cls, matches[0], allow_conflict=allow_conflict)
        if ok:
            added += 1
            conflicted += 1 if overrode else 0
        else:
            fail(err)
    return jsonify(ok=True, added=added, conflicted=conflicted, failed=len(errors), errors=errors)


# ---------------------------------------------------------------------------
# Activity log APIs
# ---------------------------------------------------------------------------

_ACTION_LABEL = {'A': 'Phân công', 'U': 'Gỡ bỏ (đổi GV)', 'C': 'Tạo lớp', 'D': 'Xóa lớp', 'M': 'Đổi giờ lớp'}
_ENROLL_LABEL = {'A': 'Đăng ký', 'D': 'Hủy đăng ký', 'Y': 'Xác nhận tham gia', 'N': 'Từ chối tham gia',
                 'W': 'GVCN thu hồi đề xuất', 'T': 'Lớp đổi giờ', 'S': 'Học tách tiết'}

def _decode_slot(slot: str) -> str:
    """Decode compact slot 'T3S1x2' → 'T3 Sáng T1–2' (ignores extended pipe fields)"""
    if not slot:
        return '—'
    base = slot.split('|')[0]
    try:
        day   = int(base[1])
        ses   = 'Sáng' if base[2] == 'S' else 'Chiều'
        rest  = base[3:].split('x')
        start = int(rest[0])
        dur   = int(rest[1]) if len(rest) > 1 else 1
        end   = start + dur - 1
        t_str = f"T{start}" if dur == 1 else f"T{start}–{end}"
        return f"T{day} {ses} {t_str}"
    except Exception:
        return base

def _parse_slot_extra(slot: str):
    """Parse extended slot 'T3S1x2|G11|Vật lý' → (grade_or_None, subject_or_None)"""
    if not slot:
        return None, None
    parts = slot.split('|')
    grade = None
    subject = None
    for p in parts[1:]:
        if p.startswith('G') and p[1:].isdigit():
            grade = int(p[1:])
        elif p:
            subject = p
    return grade, subject


@app.route("/admin/teacher/<int:teacher_id>/log")
@admin_required
def admin_teacher_log(teacher_id):
    with engine.connect() as conn:
        rows = conn.execute(
            select(
                teacher_class_log,
                classes.c.grade,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.subject,
                classes.c.chuyen_de,
                teachers.c.subject_group,
            )
            .outerjoin(classes, teacher_class_log.c.class_id == classes.c.id)
            .outerjoin(teachers, teacher_class_log.c.teacher_id == teachers.c.id)
            .where(teacher_class_log.c.teacher_id == teacher_id)
            .order_by(teacher_class_log.c.id.desc())
            .limit(200)
        ).fetchall()

    result = []
    for r in rows:
        if r.day_of_week:
            slot_label = (
                session_label(r.session_type, r.start_session, r.duration)
                + f" – {day_name(r.day_of_week)}"
            )
            grade   = r.grade
            subject = r.subject or r.subject_group or "—"
        else:
            slot_label = _decode_slot(r.slot)
            slot_grade, slot_subject = _parse_slot_extra(r.slot)
            grade   = slot_grade
            subject = slot_subject or r.subject_group or "—"
        result.append({
            "action":      _ACTION_LABEL.get(r.action, r.action),
            "action_code": r.action,
            "subject":     subject,
            "chuyen_de":   (r.chuyen_de or "") if r.day_of_week else "",
            "slot":        slot_label,
            "grade":       grade,
            "ts":          r.ts,
        })
    return jsonify(ok=True, log=result)


@app.route("/admin/student/<int:student_id>/log")
@admin_required
def admin_student_log(student_id):
    with engine.connect() as conn:
        rows = conn.execute(
            select(
                student_enroll_log,
                classes.c.grade,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.subject,
                classes.c.chuyen_de,
                teachers.c.full_name.label("teacher_name"),
                teachers.c.subject_group,
            )
            .outerjoin(classes, student_enroll_log.c.class_id == classes.c.id)
            .outerjoin(teachers, classes.c.teacher_id == teachers.c.id)
            .where(student_enroll_log.c.student_id == student_id)
            .order_by(student_enroll_log.c.id.desc())
            .limit(200)
        ).fetchall()

    result = []
    for r in rows:
        subject = r.subject or r.subject_group or "—"
        if r.day_of_week:
            slot_label = (
                session_label(r.session_type, r.start_session, r.duration)
                + f" – {day_name(r.day_of_week)}"
            )
        else:
            slot_label = "—"
        result.append({
            "action":      _ENROLL_LABEL.get(r.action, r.action),
            "action_code": r.action,
            "subject":     subject,
            "chuyen_de":   r.chuyen_de or "",
            "teacher":     _name_fmt(r.teacher_name) if r.teacher_name else "—",
            "slot":        slot_label,
            "grade":       r.grade,
            "ts":          r.ts,
            "actor":       _log_actor(r.action, r.note),
            "detail":      (r.note or "").split(":", 1)[-1].strip() if r.action in ("T", "S") else "",
        })
    return jsonify(ok=True, log=result)


# ---------------------------------------------------------------------------
# Admin diagnostic endpoint — temporary, admin-only
# ---------------------------------------------------------------------------

@app.route("/admin/diagnose-student/<cccd>")
@admin_required
def admin_diagnose_student(cccd):
    """Return full enrollment diagnostic for a student by CCCD."""
    with engine.connect() as conn:
        s = conn.execute(select(students).where(students.c.cccd == cccd)).fetchone()
        if not s:
            return jsonify(ok=False, error=f"Không tìm thấy học sinh với CCCD {cccd}")

        enrolled_ids = {r.class_id for r in conn.execute(
            select(enrollments.c.class_id).where(enrollments.c.student_id == s.id)
        ).fetchall()}

        pub_classes = conn.execute(
            select(classes, teachers.c.full_name.label("teacher_name"),
                   teachers.c.subject_group)
            .join(teachers, classes.c.teacher_id == teachers.c.id)
            .where(and_(classes.c.is_published == 1, classes.c.grade == s.grade))
            .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)
        ).fetchall()

        cls_details = []
        for c in pub_classes:
            cnt = conn.execute(
                select(func.count(enrollments.c.id))
                .where(enrollments.c.class_id == c.id)
            ).scalar()
            reasons = []
            if c.id in enrolled_ids:
                reasons.append("đã đăng ký")
            elif c.max_capacity is not None and cnt >= c.max_capacity:
                reasons.append(f"đã đầy ({cnt}/{c.max_capacity})")
            else:
                conflict = _time_conflict(s.id, {
                    "id": c.id,
                    "day_of_week": c.day_of_week,
                    "session_type": c.session_type,
                    "start_session": c.start_session,
                    "duration": c.duration,
                })
                if conflict:
                    reasons.append(f"trùng lịch với lớp {conflict.id}")
            subj_label = c.subject or c.subject_group or "—"
            cls_details.append({
                "id": c.id,
                "subject": subj_label,
                "chuyen_de": c.chuyen_de or "",
                "teacher": _name_fmt(c.teacher_name),
                "slot": session_label(c.session_type, c.start_session, c.duration) + f" – {day_name(c.day_of_week)}",
                "count": cnt,
                "max": c.max_capacity,
                "enrolled": c.id in enrolled_ids,
                "blocked_reasons": reasons,
                "can_enroll": len(reasons) == 0,
            })

    return jsonify(
        ok=True,
        student={
            "id": s.id,
            "full_name": s.full_name,
            "cccd": s.cccd,
            "grade": s.grade,
            "class_name": s.class_name,
            "email": s.email,
            "is_first_login": s.is_first_login,
            "activated_at": s.activated_at,
        },
        settings={
            "student_reg_open": get_setting("student_reg_open", "0"),
            "require_5_subjects": get_setting("require_5_subjects", "1"),
            "allow_multi_class": get_setting("allow_multi_class", "1"),
            "schedule_constraint": get_setting("schedule_constraint", "1"),
        },
        enrolled_count=len(enrolled_ids),
        published_classes_for_grade=len(pub_classes),
        classes=cls_details,
    )


# ---------------------------------------------------------------------------
# Admin action log
# ---------------------------------------------------------------------------

@app.route("/admin/logs")
@admin_required
def admin_logs():
    page     = request.args.get("page", 1, type=int)
    per_page = 50
    action_filter = request.args.get("action", "")
    with engine.connect() as conn:
        q = select(admin_action_log).order_by(admin_action_log.c.id.desc())
        if action_filter:
            q = q.where(admin_action_log.c.action == action_filter)
        total = conn.execute(
            select(func.count()).select_from(
                q.alias()
            )
        ).scalar() or 0
        page = max(1, min(page, (total + per_page - 1) // per_page or 1))
        rows = conn.execute(q.offset((page - 1) * per_page).limit(per_page)).fetchall()
    total_pages = max(1, (total + per_page - 1) // per_page)
    return render_template("admin/logs.html",
                           logs=rows,
                           page=page,
                           total_pages=total_pages,
                           total=total,
                           action_filter=action_filter,
                           pages=_page_list(page, total_pages))


_ACTOR_LABEL = {"student": "Học sinh", "gvcn": "GVCN", "op": "Quản trị lớp học", "admin": "Quản trị viên",
                "system": "Hệ thống (xoá GV/lớp)", "unknown": "Không xác định (bản ghi cũ)"}


def _log_actor_key(action, note):
    """Who performed a student_enroll_log entry. Keep in sync with _log_actor_sql()."""
    note = note or ""
    if action in ("Y", "N"):
        return "student"
    if action in ("T", "S"):
        return "admin"
    if action == "W" or note.startswith("gvcn:"):
        return "gvcn"
    if note.startswith("op:"):
        return "op"
    if note in ("admin", "admin-reset"):
        return "admin"
    if note in ("teacher-deleted", "class-deleted"):
        return "system"
    if action == "A" or note == "student":
        return "student"
    return "unknown"


def _log_actor(action, note):
    return _ACTOR_LABEL[_log_actor_key(action, note)]


def _log_actor_sql(L):
    """SQL twin of _log_actor_key (so the actor filter works together with pagination)."""
    from sqlalchemy import case
    n = func.coalesce(L.c.note, "")
    return case(
        (L.c.action.in_(("Y", "N")), "student"),
        (L.c.action.in_(("T", "S")), "admin"),
        (or_(L.c.action == "W", n.like("gvcn:%")), "gvcn"),
        (n.like("op:%"), "op"),
        (n.in_(("admin", "admin-reset")), "admin"),
        (n.in_(("teacher-deleted", "class-deleted")), "system"),
        (or_(L.c.action == "A", n == "student"), "student"),
        else_="unknown")


def _page_list(page, total_pages):
    """[1, 2, '…', p-1, p, p+1, '…', n-1, n] — gaps of a single page are filled instead of elided."""
    keep = sorted({p for p in (1, 2, page - 1, page, page + 1, total_pages - 1, total_pages) if 1 <= p <= total_pages})
    out = []
    for p in keep:
        if out and isinstance(out[-1], int):
            gap = p - out[-1]
            if gap == 2:
                out.append(out[-1] + 1)
            elif gap > 2:
                out.append("…")
        out.append(p)
    return out


BASIC_TOPIC = "Cơ bản"      # shown as the chuyên đề of classes that have none


def _manage_students_compute(args):
    """Filtering for the 'Quản lý học sinh' page and its Excel export (same arguments → same list).
    Filters: q (tên / mã), grade, class_name, active (0|1), n (số môn đăng ký), subject, topic and a shared reg (has|not):
    "đã đăng ký" = has a registered class matching the chosen môn AND chuyên đề (an empty choice means any).
    Unconfirmed proposals are not registrations (see _registered_clause); classes without chuyên đề count as 'Cơ bản'."""
    q = (args.get("q") or "").strip()
    grade_filter = args.get("grade", type=int)
    class_filter = (args.get("class_name") or "").strip()
    subject = (args.get("subject") or "").strip()
    topic = (args.get("topic") or "").strip()
    reg_mode = "not" if args.get("reg") == "not" else "has"     # one shared "đã / chưa đăng ký" for môn + chuyên đề
    active_filter = args.get("active") if args.get("active") in ("0", "1") else ""
    n_filter = args.get("n", type=int)                                    # exact number of registered subjects

    with engine.connect() as conn:
        studs = conn.execute(
            select(students.c.id, students.c.full_name, students.c.class_name, students.c.grade, students.c.cccd,
                   students.c.is_first_login)
            .order_by(students.c.grade, students.c.class_name, students.c.full_name)).fetchall()
        enr = conn.execute(
            select(enrollments.c.student_id, func.coalesce(classes.c.subject, teachers.c.subject_group).label("subj"),
                   classes.c.chuyen_de)
            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                         .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(_registered_clause())).fetchall()      # unconfirmed proposals are not registrations
        # filter choices come from all classes, so "chưa đăng ký X" also works for a subject nobody has registered yet
        opt_rows = conn.execute(
            select(func.coalesce(classes.c.subject, teachers.c.subject_group).label("subj"), classes.c.chuyen_de)
            .select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id))).fetchall()

    all_subjects = {r.subj for r in opt_rows if r.subj}
    all_topics = {(r.chuyen_de or BASIC_TOPIC) for r in opt_rows}
    per = {}
    for r in enr:
        d = per.setdefault(r.student_id, {"n": 0, "pairs": set()})
        d["n"] += 1
        d["pairs"].add((r.subj or "", r.chuyen_de or BASIC_TOPIC))

    class_options = sorted({st.class_name for st in studs
                            if st.class_name and (not grade_filter or st.grade == grade_filter)})
    tokens = _fold(q).split()
    base = []      # rows after search / khối / lớp / môn / chuyên đề (everything except kích hoạt + số môn)
    for st in studs:
        d = per.get(st.id, {"n": 0, "pairs": set()})
        if grade_filter and st.grade != grade_filter:
            continue
        if class_filter and st.class_name != class_filter:
            continue
        if tokens:
            hay = _fold(st.full_name or "")
            if not (all(t in hay for t in tokens) or (st.cccd and q.lower() in st.cccd.lower())):
                continue
        if subject or topic:
            matched = any((not subject or sj == subject) and (not topic or tp == topic) for sj, tp in d["pairs"])
            if matched != (reg_mode == "has"):
                continue
        base.append({"id": st.id, "full_name": st.full_name, "cccd": st.cccd, "class_name": st.class_name or "",
                     "grade": st.grade, "count": d["n"], "active": not st.is_first_login})

    # statistics for the two counters: each excludes its own filter so it shows what a choice would give
    by_count = [r for r in base if n_filter is None or r["count"] == n_filter]
    n_active = sum(1 for r in by_count if r["active"])
    n_inactive = len(by_count) - n_active
    by_active = [r for r in base if not active_filter or r["active"] == (active_filter == "1")]
    count_dist = {}
    for r in by_active:
        count_dist[r["count"]] = count_dist.get(r["count"], 0) + 1
    count_options = sorted(set(count_dist) | ({n_filter} if n_filter is not None else set()))

    rows = [r for r in by_count if not active_filter or r["active"] == (active_filter == "1")]
    nav = []       # quick-jump navigation: one entry per class present in the (filtered) list, grouped by grade
    for r in rows:
        if not nav or nav[-1]["class_name"] != r["class_name"]:
            nav.append({"grade": r["grade"], "class_name": r["class_name"], "count": 0})
        nav[-1]["count"] += 1
    topic_options = sorted(all_topics, key=lambda x: (x != BASIC_TOPIC, _fold(x)))      # "Cơ bản" first
    return dict(
        items=rows, total=len(rows), nav=nav, all_total=len(studs),
        q=q, grade_filter=grade_filter, class_filter=class_filter, class_options=class_options,
        subject=subject, topic=topic, reg_mode=reg_mode, active_filter=active_filter, n_filter=n_filter,
        n_active=n_active, n_inactive=n_inactive, count_dist=count_dist, count_options=count_options,
        count_all=len(by_active), subject_options=sorted(all_subjects, key=_fold), topic_options=topic_options)


@app.route("/admin/manage-students")
@admin_required
def admin_manage_students():
    """Quản lý học sinh: danh sách học sinh + số môn đã đăng ký, bộ lọc, đi nhanh theo lớp."""
    return render_template("admin/manage_students.html", **_manage_students_compute(request.args))


@app.route("/admin/manage-students/export")
@admin_required
def admin_manage_students_export():
    """Excel of the list currently shown (same filters): 1 summary sheet + 1 detailed sheet per class."""
    ctx = _manage_students_compute(request.args)
    rows = ctx["items"]
    ids = [r["id"] for r in rows] or [0]
    DAYS = {2: "Thứ 2", 3: "Thứ 3", 4: "Thứ 4", 5: "Thứ 5", 6: "Thứ 6", 7: "Thứ 7"}
    reg, pend = {}, {}
    with engine.connect() as conn:
        for i in range(0, len(ids), 500):
            for r in conn.execute(
                select(enrollments.c.student_id, enrollments.c.confirm_status, enrollments.c.attend_periods,
                       func.coalesce(classes.c.subject, teachers.c.subject_group).label("subj"), classes.c.chuyen_de,
                       classes.c.day_of_week, classes.c.session_type, classes.c.start_session, classes.c.duration)
                .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)
                             .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
                .where(enrollments.c.student_id.in_(ids[i:i + 500]))
                .order_by(classes.c.subject, classes.c.day_of_week, classes.c.start_session)).fetchall():
                eff = sorted(_periods(r.start_session, r.duration, r.attend_periods))
                txt = (f"{r.subj or '—'} ({r.chuyen_de or BASIC_TOPIC}) · {DAYS.get(r.day_of_week, '')} "
                       f"{'Sáng' if r.session_type == 'morning' else 'Chiều'} tiết {_fmt_periods(eff)}")
                (pend if r.confirm_status == "pending" else reg).setdefault(r.student_id, []).append((r.subj or "—", r.chuyen_de or BASIC_TOPIC, txt))

    # ── filter description (so the file says what it contains)
    def _yn(mode): return "đã đăng ký" if mode == "has" else "chưa đăng ký"
    desc = []
    if ctx["q"]: desc.append(f"Tìm: {ctx['q']}")
    if ctx["grade_filter"]: desc.append(f"Khối {ctx['grade_filter']}")
    if ctx["class_filter"]: desc.append(f"Lớp {ctx['class_filter']}")
    if ctx["active_filter"]: desc.append("Đã kích hoạt" if ctx["active_filter"] == "1" else "Chưa kích hoạt")
    if ctx["n_filter"] is not None: desc.append("Chưa đăng ký môn nào" if ctx["n_filter"] == 0 else f"{ctx['n_filter']} môn đăng ký")
    if ctx["subject"] or ctx["topic"]:
        what = " · ".join(x for x in (f"môn {ctx['subject']}" if ctx["subject"] else "", f"chuyên đề {ctx['topic']}" if ctx["topic"] else "") if x)
        desc.append(f"{_yn(ctx['reg_mode']).capitalize()} {what}")
    desc_txt = " · ".join(desc) or "Tất cả học sinh (không lọc)"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st = _xlsx_styles()
    # ── Sheet 1: Tổng hợp
    ws = wb.create_sheet("Tổng hợp")
    n_act = sum(1 for r in rows if r["active"])
    n_none = sum(1 for r in rows if r["count"] == 0)
    total_reg = sum(r["count"] for r in rows)
    ws.append(["THỐNG KÊ HỌC SINH ĐANG HIỂN THỊ"]); ws["A1"].font = st["bold"]
    ws.append(["Bộ lọc", desc_txt])
    ws.append(["Xuất lúc", now_vn()[:16]])
    ws.append([])
    ws.append(["Chỉ số", "Giá trị"])
    for c in ws[ws.max_row]: c.fill, c.font, c.alignment, c.border = st["hdr_fill"], st["hdr_font"], st["center"], st["border"]
    for k, v in (("Tổng số học sinh", len(rows)), ("Đã kích hoạt", n_act), ("Chưa kích hoạt", len(rows) - n_act),
                 ("Chưa đăng ký môn nào", n_none), ("Đã đăng ký ít nhất 1 môn", len(rows) - n_none),
                 ("Tổng lượt đăng ký môn", total_reg),
                 ("Số môn đăng ký trung bình", round(total_reg / len(rows), 2) if rows else 0),
                 ("Số lượt chờ học sinh xác nhận (chưa tính)", sum(len(pend.get(r["id"], [])) for r in rows))):
        ws.append([k, v])
    for row in ws.iter_rows(min_row=6, max_row=ws.max_row, max_col=2):
        for c in row: c.border = st["border"]
    ws.append([])
    # per class
    ws.append(["Theo lớp"]); ws.cell(ws.max_row, 1).font = Font(bold=True, size=11) if False else st["bold"]
    hdr = ["Khối", "Lớp", "Số học sinh", "Đã kích hoạt", "Chưa kích hoạt", "Chưa đăng ký môn nào", "Trung bình số môn"]
    ws.append(hdr)
    for c in ws[ws.max_row]: c.fill, c.font, c.alignment, c.border = st["hdr_fill"], st["hdr_font"], st["center"], st["border"]
    by_class = {}
    for r in rows: by_class.setdefault((r["grade"], r["class_name"]), []).append(r)
    for (g, cn), lst in by_class.items():
        ws.append([g, cn, len(lst), sum(1 for r in lst if r["active"]), sum(1 for r in lst if not r["active"]),
                   sum(1 for r in lst if r["count"] == 0), round(sum(r["count"] for r in lst) / len(lst), 2)])
        for c in ws[ws.max_row]: c.border = st["border"]; c.alignment = st["center"]
    ws.append([])
    # per subject / chuyên đề
    subj_cnt, topic_cnt = {}, {}
    for r in rows:
        for sj in {x[0] for x in reg.get(r["id"], [])}: subj_cnt[sj] = subj_cnt.get(sj, 0) + 1
        for tp in {x[1] for x in reg.get(r["id"], [])}: topic_cnt[tp] = topic_cnt.get(tp, 0) + 1
    ws.append(["Số học sinh đã đăng ký theo môn"]); ws.cell(ws.max_row, 1).font = st["bold"]
    ws.append(["Môn học", "Số học sinh", "Chưa đăng ký"])
    for c in ws[ws.max_row]: c.fill, c.font, c.alignment, c.border = st["hdr_fill"], st["hdr_font"], st["center"], st["border"]
    for sj in sorted(ctx["subject_options"], key=_fold):
        ws.append([sj, subj_cnt.get(sj, 0), len(rows) - subj_cnt.get(sj, 0)])
        for c in ws[ws.max_row]: c.border = st["border"]
    ws.append([])
    ws.append(["Số học sinh đã đăng ký theo chuyên đề"]); ws.cell(ws.max_row, 1).font = st["bold"]
    ws.append(["Chuyên đề", "Số học sinh", "Chưa đăng ký"])
    for c in ws[ws.max_row]: c.fill, c.font, c.alignment, c.border = st["hdr_fill"], st["hdr_font"], st["center"], st["border"]
    for tp in ctx["topic_options"]:
        ws.append([tp, topic_cnt.get(tp, 0), len(rows) - topic_cnt.get(tp, 0)])
        for c in ws[ws.max_row]: c.border = st["border"]
    for col, w in zip("ABCDEFG", (34, 22, 14, 14, 16, 20, 18)): ws.column_dimensions[col].width = w

    # ── One sheet per class
    used = {"Tổng hợp"}
    headers = ["STT", "Họ và tên", "Mã đăng nhập", "Lớp", "Kích hoạt", "Số môn đăng ký", "Danh sách môn đăng ký", "Chờ học sinh xác nhận (chưa tính)"]
    widths = [6, 26, 16, 10, 14, 14, 70, 50]
    for (g, cn), lst in by_class.items():
        name = re.sub(r'[\\/*?:\[\]]', "-", cn or "Chưa có lớp")[:31] or "Lớp"
        base_name, k = name, 2
        while name in used: name = f"{base_name[:28]}_{k}"; k += 1
        used.add(name)
        wsc = wb.create_sheet(name)
        data = [[i, _name_fmt(r["full_name"]), r["cccd"], r["class_name"], "Đã kích hoạt" if r["active"] else "Chưa kích hoạt",
                 r["count"], "\n".join(x[2] for x in reg.get(r["id"], [])) or "—",
                 "\n".join(x[2] for x in pend.get(r["id"], []))]
                for i, r in enumerate(lst, 1)]
        _write_table_sheet(wsc, f"Lớp {cn} — {len(lst)} học sinh ({desc_txt})", headers, data, widths)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"quan_ly_hoc_sinh_{now_vn()[:10]}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ═══════════════════════════════════════════════════════════════════════════
# Điểm danh từng buổi học
# ═══════════════════════════════════════════════════════════════════════════
# Mã lưu trong DB giữ nguyên (P/L/E/A); ký hiệu hiển thị: C=có mặt, T=trễ, P=vắng có phép, V=vắng không phép
ATT_STATUS = {"P": "Có đi học đúng giờ (C)", "L": "Trễ (T)", "E": "Vắng có phép (P)", "A": "Vắng không phép (V)"}
ATT_EDIT_DAYS = 7                  # a supervisor (giám thị) may (re)mark a session for this many days after it took place; admin has no limit
ATT_WEEKS_BACK = 16                # how many weeks of class dates are offered in the picker


def _today_vn():
    return datetime.now(_VN_TZ).date()


def _att_parse_date(txt):
    try:
        return datetime.strptime(str(txt)[:10], "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return None


def _att_class_dates(cls, today=None, weeks=ATT_WEEKS_BACK):
    """Dates (newest first) of a class's weekly sessions up to today. day_of_week 2..7 = Monday..Saturday."""
    today = today or _today_vn()
    out = []
    for i in range(weeks * 7 + 1):
        d = today - timedelta(days=i)
        if d.weekday() + 2 == cls.day_of_week:
            out.append(d)
    return out


def _att_can_edit(role, d, today=None):
    """Who may mark / change a session: admin any past or current date; giám thị with the 'Điểm danh lớp học' permission
    within ATT_EDIT_DAYS days; subject teachers and view-only roles never (attendance is taken by the supervisors)."""
    today = today or _today_vn()
    if d > today:
        return False
    if role == "admin":
        return True
    if role == "op_mark":
        return (today - d).days <= ATT_EDIT_DAYS
    return False


def _att_role():
    """Role used for the shared attendance API: admin | op_mark | teacher | None."""
    if session.get("is_admin"):
        return "admin"
    ut = session.get("user_type")
    if ut == "operator":
        if session.get("op_perm_attendance_mark"):
            return "op_mark"
    if ut == "teacher":
        return "teacher"
    return None


def _att_roster(conn, class_id):
    """Students who count as registered in the class (an unconfirmed proposal is not a registration)."""
    return conn.execute(
        select(students.c.id, students.c.full_name, students.c.class_name, students.c.cccd)
        .select_from(students.join(enrollments, enrollments.c.student_id == students.c.id))
        .where(and_(enrollments.c.class_id == class_id, _registered_clause()))
        .order_by(students.c.class_name, students.c.full_name)).fetchall()


def _att_session_payload(conn, cls, d):
    """Roster + saved statuses for one session date. Students without a saved row default to 'P' (present)."""
    ds = d.isoformat()
    saved = {r.student_id: r for r in conn.execute(
        select(attendance).where(and_(attendance.c.class_id == cls.id, attendance.c.session_date == ds))).fetchall()}
    sess_row = conn.execute(select(attendance_sessions).where(and_(
        attendance_sessions.c.class_id == cls.id, attendance_sessions.c.session_date == ds))).fetchone()
    roster = list(_att_roster(conn, cls.id))
    ids = {r.id for r in roster}
    extra = [sid for sid in saved if sid not in ids]            # marked earlier, no longer registered
    if extra:
        roster += conn.execute(select(students.c.id, students.c.full_name, students.c.class_name, students.c.cccd)
                               .where(students.c.id.in_(extra))).fetchall()
    rows = []
    for r in roster:
        sv = saved.get(r.id)
        rows.append({"student_id": r.id, "full_name": _name_fmt(r.full_name), "class_name": r.class_name or "",
                     "status": sv.status if sv else "P", "note": (sv.note if sv else "") or "",
                     "saved": sv is not None, "left": r.id in extra})
    rows.sort(key=lambda x: (x["class_name"], _fold(x["full_name"])))
    return {"date": ds, "taken": sess_row is not None, "marked_by": sess_row.marked_by if sess_row else None,
            "marked_at": sess_row.marked_at if sess_row else None, "students": rows}


def _att_actor_label(actor):
    actor = actor or ""
    if actor.startswith("teacher:"):
        with engine.connect() as conn:
            t = conn.execute(select(teachers.c.full_name).where(teachers.c.id == int(actor.split(":")[1] or 0))).fetchone()
        return f"GV {_name_fmt(t.full_name)}" if t else "Giáo viên"
    if actor.startswith("op:"):
        with engine.connect() as conn:
            o = conn.execute(select(operators.c.full_name).where(operators.c.id == int(actor.split(":")[1] or 0))).fetchone()
        return f"Giám thị {_name_fmt(o.full_name)}" if o else "Giám thị"
    return "Quản trị viên" if actor == "admin" else (actor or "—")


def _att_save(conn, cls, d, records, actor):
    """Upsert one session's statuses. records: [{student_id, status, note}]. Only students of the class may be marked.
    Every change of status / note is written to attendance_log. Returns (saved_count, changed_count)."""
    ds, ts = d.isoformat(), now_vn()
    valid_ids = {r.id for r in _att_roster(conn, cls.id)} | {r.student_id for r in conn.execute(
        select(attendance.c.student_id).where(and_(attendance.c.class_id == cls.id, attendance.c.session_date == ds))).fetchall()}
    existing = {r.student_id: r for r in conn.execute(
        select(attendance).where(and_(attendance.c.class_id == cls.id, attendance.c.session_date == ds))).fetchall()}
    saved = changed = 0
    for rec in records:
        try:
            sid, status = int(rec.get("student_id")), str(rec.get("status") or "P").upper()
        except (TypeError, ValueError):
            continue
        if sid not in valid_ids or status not in ATT_STATUS:
            continue
        note = (rec.get("note") or "").strip()[:200] or None
        old = existing.get(sid)
        if old is None:
            conn.execute(insert(attendance).values(class_id=cls.id, student_id=sid, session_date=ds, status=status,
                                                   note=note, updated_by=actor, updated_at=ts))
            conn.execute(insert(attendance_log).values(class_id=cls.id, student_id=sid, session_date=ds, old_status=None,
                                                       new_status=status, old_note=None, new_note=note, actor=actor, ts=ts))
            changed += 1
        elif old.status != status or (old.note or None) != note:
            conn.execute(update(attendance).where(attendance.c.id == old.id)
                         .values(status=status, note=note, updated_by=actor, updated_at=ts))
            conn.execute(insert(attendance_log).values(class_id=cls.id, student_id=sid, session_date=ds, old_status=old.status,
                                                       new_status=status, old_note=old.note, new_note=note, actor=actor, ts=ts))
            changed += 1
        saved += 1
    sess = conn.execute(select(attendance_sessions).where(and_(
        attendance_sessions.c.class_id == cls.id, attendance_sessions.c.session_date == ds))).fetchone()
    if sess is None:
        conn.execute(insert(attendance_sessions).values(class_id=cls.id, session_date=ds, marked_by=actor, marked_at=ts, updated_at=ts))
    elif changed:
        conn.execute(update(attendance_sessions).where(attendance_sessions.c.id == sess.id).values(updated_at=ts))
    return saved, changed


def _att_absence_counts(conn, student_ids):
    """{student_id: {"abs": excused + unexcused absences, "late": late}} over every marked session."""
    out = {}
    ids = list(student_ids)
    for i in range(0, len(ids), 500):
        for r in conn.execute(select(attendance.c.student_id, attendance.c.status, func.count().label("n"))
                              .where(and_(attendance.c.student_id.in_(ids[i:i + 500]), attendance.c.status != "P"))
                              .group_by(attendance.c.student_id, attendance.c.status)).fetchall():
            d = out.setdefault(r.student_id, {"abs": 0, "late": 0})
            if r.status == "L": d["late"] += r.n
            else: d["abs"] += r.n
    return out


def _att_class_label(c):
    return f"Khối {c.grade} · {c.subject or '—'}" + (f" · {c.chuyen_de}" if c.chuyen_de else " · Cơ bản")


def _att_slot_text(c):
    return f"{day_name(c.day_of_week)} {session_label(c.session_type, c.start_session, c.duration)}"


# ── Giáo viên bộ môn ───────────────────────────────────────────────────────
def _att_teacher_class(conn, class_id):
    return conn.execute(select(classes).where(and_(classes.c.id == class_id, classes.c.teacher_id == session["user_id"]))).fetchone()


@app.route("/api/teacher/attendance/classes")
@teacher_required
def api_teacher_attendance_classes():
    """The teacher's classes with their roster size and the latest session that has been marked."""
    tid, today = session["user_id"], _today_vn()
    with engine.connect() as conn:
        cls_rows = conn.execute(select(classes).where(classes.c.teacher_id == tid)
                                .order_by(classes.c.grade, classes.c.day_of_week, classes.c.session_type, classes.c.start_session)).fetchall()
        n_by = {r.class_id: r.n for r in conn.execute(
            select(enrollments.c.class_id, func.count().label("n")).where(_registered_clause()).group_by(enrollments.c.class_id)).fetchall()}
        last = {r.class_id: r.d for r in conn.execute(
            select(attendance_sessions.c.class_id, func.max(attendance_sessions.c.session_date).label("d"))
            .group_by(attendance_sessions.c.class_id)).fetchall()}
        n_sessions = {r.class_id: r.n for r in conn.execute(
            select(attendance_sessions.c.class_id, func.count().label("n")).group_by(attendance_sessions.c.class_id)).fetchall()}
    out = []
    for c in cls_rows:
        dates = _att_class_dates(c, today, 1)
        out.append({"id": c.id, "label": _att_class_label(c), "slot": _att_slot_text(c), "location": c.location or "",
                    "grade": c.grade, "students": n_by.get(c.id, 0), "last_marked": last.get(c.id), "sessions": n_sessions.get(c.id, 0),
                    "today_is_class_day": c.day_of_week == today.weekday() + 2,
                    "today_taken": False})
    # mark which classes already have today's session
    with engine.connect() as conn:
        done = {r.class_id for r in conn.execute(select(attendance_sessions.c.class_id)
                .where(attendance_sessions.c.session_date == today.isoformat())).fetchall()}
    for o in out:
        o["today_taken"] = o["id"] in done
    return jsonify(ok=True, classes=out, today=today.isoformat())


# ── Shared attendance API: admin / giám thị (operator) / giáo viên bộ môn (view only) ──────────────
def _att_week_bounds(start):
    today = _today_vn()
    cur = _week_start(today)
    ws = max(min(_week_start(_att_parse_date(start) or today), cur), cur - timedelta(weeks=52))      # no future weeks
    return today, cur, ws


def _att_id_ok(x):
    return isinstance(x, int) and 0 < x < 2 ** 31


def _att_class_for(conn, class_id, role):
    if not _att_id_ok(class_id):
        return None
    cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
    if not cls or (role == "teacher" and cls.teacher_id != session.get("user_id")):
        return None
    return cls


def _att_class_week_payload(conn, cls, start, role):
    """The class's session of one week (the class's weekday of that Monday..Saturday): roster + statuses + who may edit it."""
    today, cur, ws = _att_week_bounds(start)
    d = ws + timedelta(days=cls.day_of_week - 2)
    p = _att_session_payload(conn, cls, d)
    cnt = {"P": 0, "L": 0, "E": 0, "A": 0}
    if p["taken"]:
        for x in p["students"]:
            cnt[x["status"]] = cnt.get(x["status"], 0) + 1
    p.update(ok=True, class_info={"id": cls.id, "label": _att_class_label(cls), "slot": _att_slot_text(cls), "location": cls.location or ""},
             week_start=ws.isoformat(), week_end=(ws + timedelta(days=5)).isoformat(), is_current=ws == cur,
             has_prev=ws > cur - timedelta(weeks=52), future=d > today, can_edit=_att_can_edit(role, d, today), edit_days=ATT_EDIT_DAYS,
             role=role, counts=cnt, rate=_att_rate(cnt), marked_by_label=_att_actor_label(p["marked_by"]) if p["marked_by"] else None)
    return p


def _att_class_weeks_payload(conn, cls, role, n=12):
    today, cur, _ = _att_week_bounds(None)
    n = max(1, min(int(n or 12), 52))
    first = cur - timedelta(weeks=n - 1)
    dmin = (first + timedelta(days=cls.day_of_week - 2)).isoformat()
    dmax = (cur + timedelta(days=cls.day_of_week - 2)).isoformat()
    cnt = {}
    for r in conn.execute(select(attendance.c.session_date, attendance.c.status, func.count().label("n"))
                          .where(and_(attendance.c.class_id == cls.id, attendance.c.session_date >= dmin, attendance.c.session_date <= dmax))
                          .group_by(attendance.c.session_date, attendance.c.status)).fetchall():
        cnt.setdefault(r.session_date, {})[r.status] = r.n
    taken = {r.session_date for r in conn.execute(select(attendance_sessions.c.session_date).where(and_(
        attendance_sessions.c.class_id == cls.id, attendance_sessions.c.session_date >= dmin, attendance_sessions.c.session_date <= dmax))).fetchall()}
    weeks = []
    for k in range(n - 1, -1, -1):
        ws = cur - timedelta(weeks=k)
        d = ws + timedelta(days=cls.day_of_week - 2)
        c = cnt.get(d.isoformat(), {})
        row = {"week_start": ws.isoformat(), "week_end": (ws + timedelta(days=5)).isoformat(), "date": d.isoformat(), "current": k == 0, "future": d > today,
               "taken": d.isoformat() in taken, "P": c.get("P", 0), "L": c.get("L", 0), "E": c.get("E", 0), "A": c.get("A", 0),
               "editable": _att_can_edit(role, d, today)}
        row["rate"] = _att_rate(row)
        weeks.append(row)
    return {"ok": True, "weeks": weeks, "class_info": {"id": cls.id, "label": _att_class_label(cls), "slot": _att_slot_text(cls)}}


def _att_json_body():
    """JSON body of an attendance write. Rejects non-JSON content types and cross-origin requests (CSRF defence in depth)."""
    if not request.is_json:
        return None, (jsonify(ok=False, error="Yêu cầu không hợp lệ."), 415)
    origin = request.headers.get("Origin")
    if origin and origin.split("://", 1)[-1] != request.host:
        return None, (jsonify(ok=False, error="Yêu cầu không hợp lệ."), 403)
    data = request.get_json(silent=True)
    return (data if isinstance(data, dict) else {}), None


def _att_class_save(class_id, role):
    today = _today_vn()
    data, bad = _att_json_body()
    if bad: return bad
    d = _att_parse_date(data.get("date"))
    with engine.begin() as conn:
        cls = _att_class_for(conn, class_id, role)
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        if d is None or d.weekday() + 2 != cls.day_of_week:
            return jsonify(ok=False, error="Ngày điểm danh phải trùng thứ học của lớp."), 400
        if d > today:
            return jsonify(ok=False, error="Chưa đến ngày học, không điểm danh trước."), 400
        if not _att_can_edit(role, d, today):
            msg = (f"Đã quá {ATT_EDIT_DAYS} ngày, giám thị không sửa được. Liên hệ quản trị viên." if role == "op_mark"
                   else "Bạn chỉ có quyền xem điểm danh. Việc điểm danh do giám thị thực hiện.")
            return jsonify(ok=False, error=msg), 403
        records = data.get("records")
        if not isinstance(records, list) or not records:
            return jsonify(ok=False, error="Chưa có dữ liệu điểm danh.")
        if len(records) > 600 or not all(isinstance(x, dict) for x in records):
            return jsonify(ok=False, error="Dữ liệu điểm danh không hợp lệ."), 400
        actor = "admin" if role == "admin" else f"op:{session.get('operator_id')}"
        saved, changed = _att_save(conn, cls, d, records, actor)
        if changed and role == "admin":
            _log_admin_action(conn, "attendance_edit", f"Sửa điểm danh {_att_class_label(cls)} ngày {d.isoformat()}: {changed} thay đổi", class_id=cls.id)
    return jsonify(ok=True, saved=saved, changed=changed)


def _att_class_delete(class_id, role):
    """Delete the result of one session (every student's row + the session marker): the session goes back to "chưa điểm danh".
    Same permission window as editing (giám thị: 7 days, admin: any past date). Each deleted row is written to attendance_log."""
    today = _today_vn()
    data, bad = _att_json_body()
    if bad: return bad
    d = _att_parse_date(data.get("date"))
    with engine.begin() as conn:
        cls = _att_class_for(conn, class_id, role)
        if not cls:
            return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        if d is None or d.weekday() + 2 != cls.day_of_week:
            return jsonify(ok=False, error="Ngày điểm danh phải trùng thứ học của lớp."), 400
        if not _att_can_edit(role, d, today):
            return jsonify(ok=False, error=f"Đã quá {ATT_EDIT_DAYS} ngày, giám thị không xóa được. Liên hệ quản trị viên."), 403
        ds = d.isoformat()
        sess = conn.execute(select(attendance_sessions).where(and_(attendance_sessions.c.class_id == cls.id, attendance_sessions.c.session_date == ds))).fetchone()
        rows = conn.execute(select(attendance).where(and_(attendance.c.class_id == cls.id, attendance.c.session_date == ds))).fetchall()
        if not sess and not rows:
            return jsonify(ok=False, error="Buổi học này chưa có kết quả điểm danh."), 400
        actor, ts = ("admin" if role == "admin" else f"op:{session.get('operator_id')}"), now_vn()
        for r in rows:
            conn.execute(insert(attendance_log).values(class_id=cls.id, student_id=r.student_id, session_date=ds, old_status=r.status,
                                                       new_status="X", old_note=r.note, new_note=None, actor=actor, ts=ts))
        conn.execute(delete(attendance).where(and_(attendance.c.class_id == cls.id, attendance.c.session_date == ds)))
        conn.execute(delete(attendance_sessions).where(and_(attendance_sessions.c.class_id == cls.id, attendance_sessions.c.session_date == ds)))
        if role == "admin":
            _log_admin_action(conn, "attendance_delete", f"Xóa kết quả điểm danh {_att_class_label(cls)} ngày {ds}: {len(rows)} học sinh", class_id=cls.id)
    return jsonify(ok=True, deleted=len(rows))


def _att_dash_classes(args, role):
    """Weekly overview of every class that has students: was the session marked, and the attendance numbers."""
    today, cur, ws = _att_week_bounds(args.get("start"))
    grade, subject, q = args.get("grade", type=int), (args.get("subject") or "").strip(), _fold((args.get("q") or "").strip())
    with engine.connect() as conn:
        cq = (select(classes, teachers.c.full_name.label("teacher_name")).select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
              .order_by(classes.c.grade, classes.c.subject, classes.c.day_of_week, classes.c.start_session))
        if grade: cq = cq.where(classes.c.grade == grade)
        if subject: cq = cq.where(classes.c.subject == subject)
        cls_rows = [c for c in conn.execute(cq).fetchall() if not q or q in _fold((c.teacher_name or "") + " " + (c.subject or "") + " " + (c.chuyen_de or ""))]
        n_by = {r.class_id: r.n for r in conn.execute(select(enrollments.c.class_id, func.count().label("n")).where(_registered_clause()).group_by(enrollments.c.class_id)).fetchall()}
        cls_rows = [c for c in cls_rows if n_by.get(c.id)]
        we = ws + timedelta(days=6)
        sess = {(r.class_id, r.session_date): r for r in conn.execute(select(attendance_sessions).where(and_(
            attendance_sessions.c.session_date >= ws.isoformat(), attendance_sessions.c.session_date <= we.isoformat()))).fetchall()}
        cnt = {}
        for r in conn.execute(select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, func.count().label("n"))
                              .where(and_(attendance.c.session_date >= ws.isoformat(), attendance.c.session_date <= we.isoformat()))
                              .group_by(attendance.c.class_id, attendance.c.session_date, attendance.c.status)).fetchall():
            cnt.setdefault((r.class_id, r.session_date), {})[r.status] = r.n
        subjects_all = sorted({x.subject for x in conn.execute(select(classes.c.subject).distinct()).fetchall() if x.subject}, key=_fold)
    rows, tot = [], {"P": 0, "L": 0, "E": 0, "A": 0}
    due = marked = 0
    for c in cls_rows:
        d = ws + timedelta(days=c.day_of_week - 2)
        ds = d.isoformat()
        sr = sess.get((c.id, ds))
        k = cnt.get((c.id, ds), {})
        row = {"class_id": c.id, "label": _att_class_label(c), "slot": _att_slot_text(c), "teacher": _name_fmt(c.teacher_name) if c.teacher_name else "—",
               "location": c.location or "", "grade": c.grade, "students": n_by.get(c.id, 0), "date": ds, "future": d > today, "taken": sr is not None,
               "P": k.get("P", 0), "L": k.get("L", 0), "E": k.get("E", 0), "A": k.get("A", 0), "editable": _att_can_edit(role, d, today),
               "marked_by": _att_actor_label(sr.marked_by) if sr else None, "updated_at": (sr.updated_at or "")[:16] if sr else ""}
        row["rate"] = _att_rate(row)
        if d <= today:
            due += 1
            if sr is not None:
                marked += 1
        for st in tot: tot[st] += row[st]
        rows.append(row)
    rows.sort(key=lambda r: (r["future"], r["taken"], r["grade"], r["label"]))      # due & not marked first
    stats = {"classes": len(rows), "due": due, "marked": marked, "not_marked": due - marked, "future": len(rows) - due,
             "coverage": round(100 * marked / due) if due else None, "rate": _att_rate(tot), **tot,
             "students_present": tot["P"] + tot["L"], "absent": tot["E"] + tot["A"]}
    return {"ok": True, "week_start": ws.isoformat(), "week_end": (ws + timedelta(days=5)).isoformat(), "is_current": ws == cur,
            "has_prev": ws > cur - timedelta(weeks=52), "stats": stats, "rows": rows, "subjects": subjects_all, "role": role}


def _att_dash_students(args):
    """Weekly overview of students: school-wide numbers, who was absent / late, per homeroom class, and a short trend."""
    today, cur, ws = _att_week_bounds(args.get("start"))
    grade, class_name = args.get("grade", type=int), (args.get("class_name") or "").strip()
    trend_n = 8
    first, we = cur - timedelta(weeks=trend_n - 1), ws + timedelta(days=6)
    with engine.connect() as conn:
        sq = select(students.c.id, students.c.full_name, students.c.class_name, students.c.grade).order_by(students.c.grade, students.c.class_name, students.c.full_name)
        if grade: sq = sq.where(students.c.grade == grade)
        if class_name: sq = sq.where(students.c.class_name == class_name)
        studs = conn.execute(sq).fetchall()
        ids = {x.id for x in studs}
        sched = [r for r in conn.execute(select(enrollments.c.student_id, classes.c.id.label("cid"), classes.c.subject, classes.c.chuyen_de, classes.c.grade,
                                                classes.c.day_of_week, classes.c.session_type, classes.c.start_session, classes.c.duration)
                                         .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id)).where(_registered_clause())).fetchall()
                 if r.student_id in ids]
        cids = list({r.cid for r in sched}) or [0]
        att = {(r.class_id, r.student_id, r.session_date): r.status for r in conn.execute(
            select(attendance.c.class_id, attendance.c.student_id, attendance.c.session_date, attendance.c.status)
            .where(and_(attendance.c.class_id.in_(cids), attendance.c.session_date >= first.isoformat(), attendance.c.session_date <= we.isoformat()))).fetchall()
            if r.student_id in ids}
        taken = {(r.class_id, r.session_date) for r in conn.execute(select(attendance_sessions.c.class_id, attendance_sessions.c.session_date)
                 .where(and_(attendance_sessions.c.class_id.in_(cids), attendance_sessions.c.session_date >= first.isoformat(),
                             attendance_sessions.c.session_date <= we.isoformat()))).fetchall()}
        classes_all = sorted({x.class_name for x in conn.execute(select(students.c.class_name).distinct()).fetchall() if x.class_name})

    def state(cid, sid, d):
        ds = d.isoformat()
        if d > today: return "future"
        if (cid, sid, ds) in att: return att[(cid, sid, ds)]
        return "none" if (cid, ds) in taken else "pending"

    per = {x.id: {"student_id": x.id, "full_name": _name_fmt(x.full_name), "class_name": x.class_name or "", "grade": x.grade, "P": 0, "L": 0, "E": 0, "A": 0, "pending": 0} for x in studs}
    by_class, tot = {}, {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
    for r in sched:
        st = state(r.cid, r.student_id, ws + timedelta(days=r.day_of_week - 2))
        if st in tot:
            per[r.student_id][st] += 1
            bc = by_class.setdefault(per[r.student_id]["class_name"], {"class_name": per[r.student_id]["class_name"], "students": set(), "P": 0, "L": 0, "E": 0, "A": 0, "pending": 0})
            bc[st] += 1; bc["students"].add(r.student_id); tot[st] += 1
    trend = []
    for k in range(trend_n - 1, -1, -1):
        w0 = cur - timedelta(weeks=k)
        c = {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
        for r in sched:
            st = state(r.cid, r.student_id, w0 + timedelta(days=r.day_of_week - 2))
            if st in c: c[st] += 1
        trend.append({"week_start": w0.isoformat(), "week_end": (w0 + timedelta(days=5)).isoformat(), "rate": _att_rate(c), "absent": c["E"] + c["A"], "late": c["L"], "current": k == 0})
    attention = []
    for v in per.values():
        v["rate"] = _att_rate(v)
        if v["E"] + v["A"] or v["L"]:
            attention.append(v)
    attention.sort(key=lambda v: (-(v["E"] + v["A"]), -v["L"], v["class_name"], _fold(v["full_name"])))
    bc_out = []
    for v in by_class.values():
        v["n"] = len(v.pop("students")); v["rate"] = _att_rate(v); bc_out.append(v)
    bc_out.sort(key=lambda v: (v["rate"] if v["rate"] is not None else 101, v["class_name"]))
    stats = {"students": len(studs), "with_registration": sum(1 for v in per.values() if v["P"] + v["L"] + v["E"] + v["A"] + v["pending"] > 0),
             "students_absent": sum(1 for v in per.values() if v["E"] + v["A"] > 0), "students_late": sum(1 for v in per.values() if v["L"] > 0),
             "rate": _att_rate(tot), **tot}
    return {"ok": True, "week_start": ws.isoformat(), "week_end": (ws + timedelta(days=5)).isoformat(), "is_current": ws == cur, "has_prev": ws > cur - timedelta(weeks=52),
            "stats": stats, "attention": attention[:80], "attention_total": len(attention), "by_class": bc_out, "trend": trend, "classes": classes_all}


def _att_admin_summary(args):
    """Admin-only aggregated dashboard over a period (default: last 8 weeks): coverage of the sessions that were due, attendance
    rates, a weekly trend and breakdowns by khối / môn / lớp chủ nhiệm / lớp học, plus who needs attention."""
    today = _today_vn()
    cur = _week_start(today)
    d_to = min(_att_parse_date(args.get("to")) or today, today)
    d_from = _att_parse_date(args.get("from")) or (cur - timedelta(weeks=7))
    d_from = max(min(d_from, d_to), cur - timedelta(weeks=104))
    grade, subject = args.get("grade", type=int), (args.get("subject") or "").strip()
    f_iso, t_iso = d_from.isoformat(), d_to.isoformat()
    with engine.connect() as conn:
        cq = (select(classes.c.id, classes.c.grade, classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type,
                     classes.c.start_session, classes.c.duration, teachers.c.full_name.label("teacher_name"))
              .select_from(classes.outerjoin(teachers, teachers.c.id == classes.c.teacher_id)))
        if grade: cq = cq.where(classes.c.grade == grade)
        if subject: cq = cq.where(classes.c.subject == subject)
        n_by = {r.class_id: r.n for r in conn.execute(select(enrollments.c.class_id, func.count().label("n")).where(_registered_clause()).group_by(enrollments.c.class_id)).fetchall()}
        cls_rows = [c for c in conn.execute(cq).fetchall() if n_by.get(c.id)]
        cids = [c.id for c in cls_rows] or [0]
        taken = {}
        for r in conn.execute(select(attendance_sessions.c.class_id, attendance_sessions.c.session_date, attendance_sessions.c.marked_by)
                              .where(and_(attendance_sessions.c.class_id.in_(cids), attendance_sessions.c.session_date >= f_iso,
                                          attendance_sessions.c.session_date <= t_iso))).fetchall():
            taken[(r.class_id, r.session_date)] = r.marked_by
        cnt = {}
        for r in conn.execute(select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, func.count().label("n"))
                              .where(and_(attendance.c.class_id.in_(cids), attendance.c.session_date >= f_iso, attendance.c.session_date <= t_iso))
                              .group_by(attendance.c.class_id, attendance.c.session_date, attendance.c.status)).fetchall():
            cnt.setdefault((r.class_id, r.session_date), {})[r.status] = r.n
        stu_rows = conn.execute(select(attendance.c.student_id, attendance.c.status, students.c.full_name, students.c.class_name, func.count().label("n"))
                                .select_from(attendance.join(students, students.c.id == attendance.c.student_id))
                                .where(and_(attendance.c.class_id.in_(cids), attendance.c.session_date >= f_iso, attendance.c.session_date <= t_iso))
                                .group_by(attendance.c.student_id, attendance.c.status, students.c.full_name, students.c.class_name)).fetchall()
        subjects_all = sorted({x.subject for x in conn.execute(select(classes.c.subject).distinct()).fetchall() if x.subject}, key=_fold)

    def new(): return {"P": 0, "L": 0, "E": 0, "A": 0, "due": 0, "marked": 0}
    tot, by_grade, by_subj, by_week, by_marker, per_class = new(), {}, {}, {}, {}, {}
    for c in cls_rows:
        pc = per_class.setdefault(c.id, {"class_id": c.id, "label": _att_class_label(c), "slot": _att_slot_text(c), "teacher": _name_fmt(c.teacher_name) if c.teacher_name else "—", **new()})
        # every weekly date of the class inside the period that has already arrived
        d = d_from + timedelta(days=(c.day_of_week - 2 - d_from.weekday()) % 7)
        while d <= d_to:
            ds = d.isoformat()
            ws = _week_start(d).isoformat()
            bw = by_week.setdefault(ws, new())
            targets = [tot, by_grade.setdefault(c.grade, new()), by_subj.setdefault(c.subject or "—", new()), bw, pc]
            for x in targets: x["due"] += 1
            if (c.id, ds) in taken:
                for x in targets: x["marked"] += 1
                mk = by_marker.setdefault(_att_actor_label(taken[(c.id, ds)]) if taken[(c.id, ds)] else "—", 0); by_marker[_att_actor_label(taken[(c.id, ds)]) if taken[(c.id, ds)] else "—"] = mk + 1
                for st, n in cnt.get((c.id, ds), {}).items():
                    for x in targets: x[st] += n
            d += timedelta(days=7)
    for x in [tot, *by_grade.values(), *by_subj.values(), *by_week.values(), *per_class.values()]:
        x["rate"] = _att_rate(x); x["coverage"] = round(100 * x["marked"] / x["due"]) if x["due"] else None
    per_stu, by_home = {}, {}
    for r in stu_rows:
        ps = per_stu.setdefault(r.student_id, {"student_id": r.student_id, "full_name": _name_fmt(r.full_name), "class_name": r.class_name or "", "P": 0, "L": 0, "E": 0, "A": 0})
        ps[r.status] += r.n
        bh = by_home.setdefault(r.class_name or "—", {"class_name": r.class_name or "—", "students": set(), "P": 0, "L": 0, "E": 0, "A": 0})
        bh[r.status] += r.n; bh["students"].add(r.student_id)
    bands = {"hi": 0, "mid": 0, "lo": 0}
    for v in per_stu.values():
        v["absent"] = v["E"] + v["A"]; v["rate"] = _att_rate(v)
        if v["rate"] is not None:
            bands["hi" if v["rate"] >= 90 else "mid" if v["rate"] >= 75 else "lo"] += 1
    attention = sorted((v for v in per_stu.values() if v["absent"] or v["L"]), key=lambda v: (-v["absent"], -v["L"], _fold(v["full_name"])))
    home_out = []
    for v in by_home.values():
        v["n"] = len(v.pop("students")); v["rate"] = _att_rate(v); home_out.append(v)
    home_out.sort(key=lambda v: (v["rate"] if v["rate"] is not None else 101, v["class_name"]))
    weeks = []
    w = _week_start(d_from)
    while w <= cur:
        b = by_week.get(w.isoformat()) or {**new(), "rate": None, "coverage": None}
        weeks.append({"week_start": w.isoformat(), "week_end": (w + timedelta(days=5)).isoformat(), "rate": b["rate"], "coverage": b["coverage"],
                      "absent": b["E"] + b["A"], "late": b["L"], "due": b["due"], "marked": b["marked"]})
        w += timedelta(weeks=1)
    needs = sorted((v for v in per_class.values() if v["due"] - v["marked"] > 0), key=lambda v: (-(v["due"] - v["marked"]), v["label"]))
    low = sorted((v for v in per_class.values() if v["rate"] is not None and v["rate"] < 90), key=lambda v: (v["rate"], v["label"]))
    stats = {**{k: tot[k] for k in ("P", "L", "E", "A", "due", "marked", "rate", "coverage")}, "not_marked": tot["due"] - tot["marked"], "classes": len(per_class),
             "students_marked": len(per_stu), "students_absent": sum(1 for v in per_stu.values() if v["absent"]),
             "students_3plus": sum(1 for v in per_stu.values() if v["absent"] >= 3), "absent": tot["E"] + tot["A"]}
    return {"ok": True, "from": f_iso, "to": t_iso, "stats": stats, "weeks": weeks, "bands": bands,
            "by_grade": [{"grade": g, **v} for g, v in sorted(by_grade.items())],
            "by_subject": sorted(({"subject": k, **v} for k, v in by_subj.items()), key=lambda v: (v["rate"] if v["rate"] is not None else 101, v["subject"])),
            "by_home": home_out[:30], "classes_not_marked": needs[:15], "classes_low": low[:15],
            "attention": attention[:20], "attention_total": len(attention),
            "markers": sorted(({"who": k, "sessions": v} for k, v in by_marker.items()), key=lambda v: -v["sessions"]), "subjects": subjects_all}


# ── handlers (one definition, registered below for /admin, /op and /api/teacher) ──
def _att_deny(msg="Không có quyền."):
    return jsonify(ok=False, error=msg), 403


def h_att_class_week(class_id):
    role = _att_role()
    if role is None: return _att_deny()
    with engine.connect() as conn:
        cls = _att_class_for(conn, class_id, role)
        if not cls: return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        return jsonify(_att_class_week_payload(conn, cls, request.args.get("start"), role))


def h_att_class_weeks(class_id):
    role = _att_role()
    if role is None: return _att_deny()
    with engine.connect() as conn:
        cls = _att_class_for(conn, class_id, role)
        if not cls: return jsonify(ok=False, error="Không tìm thấy lớp."), 404
        return jsonify(_att_class_weeks_payload(conn, cls, role, min(max(request.args.get("n", 12, type=int), 1), 52)))


def h_att_class_save(class_id):
    role = _att_role()
    if role not in ("admin", "op_mark"):
        return _att_deny("Bạn chỉ có quyền xem điểm danh. Việc điểm danh do giám thị thực hiện.")
    return _att_class_save(class_id, role)


def h_att_class_delete(class_id):
    role = _att_role()
    if role not in ("admin", "op_mark"):
        return _att_deny("Bạn không có quyền xóa kết quả điểm danh.")
    return _att_class_delete(class_id, role)


def h_att_dash_classes():
    role = _att_role()
    if role not in ("admin", "op_mark"): return _att_deny()
    return jsonify(_att_dash_classes(request.args, role))


def h_att_dash_students():
    role = _att_role()
    if role not in ("admin", "op_mark"): return _att_deny()
    return jsonify(_att_dash_students(request.args))


def h_att_student_week(student_id):
    if not _att_id_ok(student_id): return jsonify(ok=False, error="Không tìm thấy học sinh."), 404
    if _att_role() not in ("admin", "op_mark"): return _att_deny()
    return jsonify(_att_week_payload(student_id, request.args.get("start")))


def h_att_student_weeks(student_id):
    if not _att_id_ok(student_id): return jsonify(ok=False, error="Không tìm thấy học sinh."), 404
    if _att_role() not in ("admin", "op_mark"): return _att_deny()
    return jsonify(_att_weeks_payload(student_id, min(max(request.args.get("n", 12, type=int), 1), 52)))


def _att_register(prefix, deco, routes):
    for rule, view, methods in routes:
        app.add_url_rule(prefix + rule, endpoint="att_" + prefix.strip("/").replace("/", "_") + "_" + view.__name__, view_func=deco(view), methods=methods)


_ATT_ALL = [("/class/<int:class_id>/week", h_att_class_week, ["GET"]), ("/class/<int:class_id>/weeks", h_att_class_weeks, ["GET"]),
            ("/class/<int:class_id>/save", h_att_class_save, ["POST"]), ("/class/<int:class_id>/delete", h_att_class_delete, ["POST"]),
            ("/dashboard/classes", h_att_dash_classes, ["GET"]), ("/dashboard/students", h_att_dash_students, ["GET"]),
            ("/student/<int:student_id>/week", h_att_student_week, ["GET"]), ("/student/<int:student_id>/weeks", h_att_student_weeks, ["GET"])]
_att_register("/admin/attendance", admin_required, _ATT_ALL)
_att_register("/op/attendance", operator_required, _ATT_ALL)
# subject teachers: their own classes only, view only (the save route answers 403)
_att_register("/api/teacher/attendance", teacher_required, _ATT_ALL[:3])


def _att_class_summary(conn, cls):
    sessions_n = conn.execute(select(func.count()).where(attendance_sessions.c.class_id == cls.id)).scalar() or 0
    cnt = {}
    for r in conn.execute(select(attendance.c.student_id, attendance.c.status, func.count().label("n"))
                          .where(attendance.c.class_id == cls.id).group_by(attendance.c.student_id, attendance.c.status)).fetchall():
        cnt.setdefault(r.student_id, {}).update({r.status: r.n})
    roster = {r.id: r for r in _att_roster(conn, cls.id)}
    for sid in cnt:
        if sid not in roster:
            r = conn.execute(select(students.c.id, students.c.full_name, students.c.class_name, students.c.cccd).where(students.c.id == sid)).fetchone()
            if r: roster[sid] = r
    rows = []
    for sid, r in roster.items():
        c = cnt.get(sid, {})
        rows.append({"student_id": sid, "full_name": _name_fmt(r.full_name), "class_name": r.class_name or "",
                     "P": c.get("P", 0), "L": c.get("L", 0), "E": c.get("E", 0), "A": c.get("A", 0),
                     "absent": c.get("E", 0) + c.get("A", 0)})
    rows.sort(key=lambda x: (-x["absent"], x["class_name"], _fold(x["full_name"])))
    return {"sessions": sessions_n, "students": rows, "class_info": {"id": cls.id, "label": _att_class_label(cls), "slot": _att_slot_text(cls)}}


# ── GVCN: attendance of the students of the homeroom class ─────────────────
def _att_student_report(conn, student_id, limit=300):
    """Per-class totals + the individual (non-present) records of one student."""
    rows = conn.execute(
        select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, attendance.c.note,
               classes.c.subject, classes.c.chuyen_de, classes.c.grade, classes.c.day_of_week, classes.c.session_type,
               classes.c.start_session, classes.c.duration, teachers.c.full_name.label("teacher_name"))
        .select_from(attendance.join(classes, classes.c.id == attendance.c.class_id).outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
        .where(attendance.c.student_id == student_id).order_by(attendance.c.session_date.desc()).limit(limit * 4)).fetchall()
    per, recs = {}, []
    for r in rows:
        c = per.setdefault(r.class_id, {"class_id": r.class_id, "label": _att_class_label(r), "slot": _att_slot_text(r),
                                        "teacher": _name_fmt(r.teacher_name) if r.teacher_name else "—", "P": 0, "L": 0, "E": 0, "A": 0})
        c[r.status] = c.get(r.status, 0) + 1
        if r.status != "P" and len(recs) < limit:
            recs.append({"date": r.session_date, "class_label": _att_class_label(r), "status": r.status,
                         "status_label": ATT_STATUS.get(r.status, r.status), "note": r.note or ""})
    classes_out = []
    for c in per.values():
        c["total"] = c["P"] + c["L"] + c["E"] + c["A"]
        c["absent"] = c["E"] + c["A"]
        classes_out.append(c)
    classes_out.sort(key=lambda x: x["label"])
    return {"classes": classes_out, "records": recs,
            "totals": {k: sum(c[k] for c in classes_out) for k in ("P", "L", "E", "A")}}


@app.route("/api/teacher/gvcn/student/<int:student_id>/attendance")
@teacher_required
def api_gvcn_student_attendance(student_id):
    if not _att_id_ok(student_id):
        return jsonify(ok=False, error="Chỉ xem được học sinh lớp chủ nhiệm."), 403
    with engine.connect() as conn:
        t = conn.execute(select(teachers).where(teachers.c.id == session["user_id"])).fetchone()
        hroom = conn.execute(select(homeroom_classes).where(homeroom_classes.c.gvcn_name == t.full_name)).fetchone() if t else None
        st = conn.execute(select(students).where(students.c.id == student_id)).fetchone()
        if not hroom or not st or st.class_name != hroom.class_name:
            return jsonify(ok=False, error="Chỉ xem được học sinh lớp chủ nhiệm."), 403
        rep = _att_student_report(conn, student_id)
    return jsonify(ok=True, student={"full_name": _name_fmt(st.full_name), "class_name": st.class_name}, **rep)


# ── Học sinh: xem điểm danh của mình ───────────────────────────────────────
@app.route("/student/attendance")
@student_required
def student_attendance():
    with engine.connect() as conn:
        rep = _att_student_report(conn, session["user_id"])
    return jsonify(ok=True, **rep)


# ── Học sinh: "Chuyên cần" theo tuần ────────────────────────────────────────
def _week_start(d):
    return d - timedelta(days=d.weekday())            # Monday


def _att_student_sched(conn, student_id):
    """The student's registered classes (unconfirmed proposals are not registrations)."""
    return conn.execute(
        select(classes.c.id, classes.c.subject, classes.c.chuyen_de, classes.c.grade, classes.c.day_of_week, classes.c.session_type,
               classes.c.start_session, classes.c.duration, classes.c.location, enrollments.c.attend_periods,
               teachers.c.full_name.label("teacher_name"))
        .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id).outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
        .where(and_(enrollments.c.student_id == student_id, _registered_clause()))
        .order_by(classes.c.day_of_week, classes.c.session_type, classes.c.start_session)).fetchall()


def _att_week_lookup(conn, student_id, class_ids, d_from, d_to):
    """rows[(class_id, date)] = (status, note); taken = {(class_id, date)} of sessions that were marked."""
    rows, taken = {}, set()
    if not class_ids:
        return rows, taken
    for r in conn.execute(select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, attendance.c.note)
                          .where(and_(attendance.c.student_id == student_id, attendance.c.class_id.in_(class_ids),
                                      attendance.c.session_date >= d_from.isoformat(), attendance.c.session_date <= d_to.isoformat()))).fetchall():
        rows[(r.class_id, r.session_date)] = (r.status, r.note or "")
    for r in conn.execute(select(attendance_sessions.c.class_id, attendance_sessions.c.session_date)
                          .where(and_(attendance_sessions.c.class_id.in_(class_ids), attendance_sessions.c.session_date >= d_from.isoformat(),
                                      attendance_sessions.c.session_date <= d_to.isoformat()))).fetchall():
        taken.add((r.class_id, r.session_date))
    return rows, taken


def _att_cell_state(rows, taken, class_id, d, today):
    """future | pending (not marked yet) | none (session marked but the student was not on the roster) | P/L/E/A"""
    ds = d.isoformat()
    if d > today:
        return "future", ""
    if (class_id, ds) in rows:
        return rows[(class_id, ds)]
    return ("none", "") if (class_id, ds) in taken else ("pending", "")


def _att_rate(c):
    """Attendance rate = (present + late) / marked sessions; None when nothing was marked."""
    den = c["P"] + c["L"] + c["E"] + c["A"]
    return round(100 * (c["P"] + c["L"]) / den) if den else None


def _att_week_payload(student_id, start):
    """One week (Monday..Saturday) of a student's timetable with the attendance status of every class in it."""
    today = _today_vn()
    cur_ws = _week_start(today)
    ws = max(min(_week_start(_att_parse_date(start) or today), cur_ws), cur_ws - timedelta(weeks=52))     # no future weeks
    we = ws + timedelta(days=6)
    with engine.connect() as conn:
        sched = _att_student_sched(conn, student_id)
        rows, taken = _att_week_lookup(conn, student_id, [c.id for c in sched], ws, we)
    cells, cnt = [], {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
    for c in sched:
        d = ws + timedelta(days=c.day_of_week - 2)
        st, note = _att_cell_state(rows, taken, c.id, d, today)
        if st in cnt:
            cnt[st] += 1
        eff = sorted(_periods(c.start_session, c.duration, c.attend_periods))
        cells.append({"class_id": c.id, "subject": c.subject or "—", "chuyen_de": c.chuyen_de or "", "teacher": _name_fmt(c.teacher_name) if c.teacher_name else "—",
                      "location": c.location or "", "day": c.day_of_week, "session": c.session_type, "periods": eff,
                      "date": d.isoformat(), "status": st, "status_label": ATT_STATUS.get(st, ""), "note": note})
    cnt["rate"] = _att_rate(cnt)
    return dict(ok=True, week_start=ws.isoformat(), week_end=(ws + timedelta(days=5)).isoformat(), is_current=ws == cur_ws, has_prev=ws > cur_ws - timedelta(weeks=52),
                days=[{"dow": i + 2, "date": (ws + timedelta(days=i)).isoformat(), "today": (ws + timedelta(days=i)) == today} for i in range(6)],
                cells=cells, summary=cnt, today=today.isoformat())


def _att_weeks_payload(student_id, n=12):
    """Weekly roll-up of the last N weeks: counts per status and the attendance rate."""
    today = _today_vn()
    n = max(1, min(int(n or 12), 52))
    cur_ws = _week_start(today)
    with engine.connect() as conn:
        sched = _att_student_sched(conn, student_id)
        rows, taken = _att_week_lookup(conn, student_id, [c.id for c in sched], cur_ws - timedelta(weeks=n - 1), cur_ws + timedelta(days=6))
    weeks = []
    for k in range(n - 1, -1, -1):
        ws = cur_ws - timedelta(weeks=k)
        cnt = {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
        for c in sched:
            st, _ = _att_cell_state(rows, taken, c.id, ws + timedelta(days=c.day_of_week - 2), today)
            if st in cnt:
                cnt[st] += 1
        weeks.append({"week_start": ws.isoformat(), "week_end": (ws + timedelta(days=5)).isoformat(), "current": k == 0,
                      "P": cnt["P"], "L": cnt["L"], "E": cnt["E"], "A": cnt["A"], "pending": cnt["pending"], "rate": _att_rate(cnt)})
    return dict(ok=True, weeks=weeks)


@app.route("/student/attendance/week")
@student_required
def student_attendance_week():
    return jsonify(_att_week_payload(session["user_id"], request.args.get("start")))


@app.route("/student/attendance/weeks")
@student_required
def student_attendance_weeks():
    return jsonify(_att_weeks_payload(session["user_id"], min(max(request.args.get("n", 12, type=int), 1), 52)))


def _gvcn_homeroom(conn):
    """(teacher, homeroom class row) of the logged-in GVCN, or (None, None)."""
    t = conn.execute(select(teachers).where(teachers.c.id == session["user_id"])).fetchone()
    h = conn.execute(select(homeroom_classes).where(homeroom_classes.c.gvcn_name == t.full_name)).fetchone() if t else None
    return t, h


def _gvcn_can_view_student(student_id):
    if not _att_id_ok(student_id):
        return False
    with engine.connect() as conn:
        _, h = _gvcn_homeroom(conn)
        st = conn.execute(select(students.c.class_name).where(students.c.id == student_id)).fetchone()
        return bool(h and st and st.class_name == h.class_name)


@app.route("/api/teacher/gvcn/student/<int:student_id>/attendance/week")
@teacher_required
def api_gvcn_student_attendance_week(student_id):
    if not _gvcn_can_view_student(student_id):
        return jsonify(ok=False, error="Chỉ xem được học sinh lớp chủ nhiệm."), 403
    return jsonify(_att_week_payload(student_id, request.args.get("start")))


@app.route("/api/teacher/gvcn/student/<int:student_id>/attendance/weeks")
@teacher_required
def api_gvcn_student_attendance_weeks(student_id):
    if not _gvcn_can_view_student(student_id):
        return jsonify(ok=False, error="Chỉ xem được học sinh lớp chủ nhiệm."), 403
    return jsonify(_att_weeks_payload(student_id, min(max(request.args.get("n", 12, type=int), 1), 52)))


@app.route("/api/teacher/gvcn/attendance/dashboard")
@teacher_required
def api_gvcn_attendance_dashboard():
    """Weekly dashboard of the homeroom class: class-wide numbers, who was absent / late (with subject), per-student and
    per-class (môn) participation, and a short trend of the last weeks. Each student follows their own registered classes."""
    today = _today_vn()
    cur_ws = _week_start(today)
    ws = max(min(_week_start(_att_parse_date(request.args.get("start")) or today), cur_ws), cur_ws - timedelta(weeks=52))
    we = ws + timedelta(days=6)
    trend_n = 8
    first = cur_ws - timedelta(weeks=trend_n - 1)
    with engine.connect() as conn:
        _, h = _gvcn_homeroom(conn)
        if not h:
            return jsonify(ok=False, error="Không phải GVCN."), 403
        studs = conn.execute(select(students.c.id, students.c.full_name).where(students.c.class_name == h.class_name)
                             .order_by(students.c.full_name)).fetchall()
        ids = [x.id for x in studs] or [0]
        sched = conn.execute(
            select(enrollments.c.student_id, classes.c.id.label("cid"), classes.c.subject, classes.c.chuyen_de, classes.c.grade, classes.c.day_of_week,
                   classes.c.session_type, classes.c.start_session, classes.c.duration, teachers.c.full_name.label("teacher_name"))
            .select_from(enrollments.join(classes, classes.c.id == enrollments.c.class_id).outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
            .where(and_(enrollments.c.student_id.in_(ids), _registered_clause()))).fetchall()
        cids = list({r.cid for r in sched}) or [0]
        att = {(r.class_id, r.student_id, r.session_date): (r.status, r.note or "") for r in conn.execute(
            select(attendance.c.class_id, attendance.c.student_id, attendance.c.session_date, attendance.c.status, attendance.c.note)
            .where(and_(attendance.c.student_id.in_(ids), attendance.c.class_id.in_(cids),
                        attendance.c.session_date >= first.isoformat(), attendance.c.session_date <= we.isoformat()))).fetchall()}
        taken = {(r.class_id, r.session_date) for r in conn.execute(
            select(attendance_sessions.c.class_id, attendance_sessions.c.session_date)
            .where(and_(attendance_sessions.c.class_id.in_(cids), attendance_sessions.c.session_date >= first.isoformat(),
                        attendance_sessions.c.session_date <= we.isoformat()))).fetchall()}

    def state(cid, sid, d):
        ds = d.isoformat()
        if d > today: return "future", ""
        if (cid, sid, ds) in att: return att[(cid, sid, ds)]
        return ("none", "") if (cid, ds) in taken else ("pending", "")

    name = {x.id: _name_fmt(x.full_name) for x in studs}
    tot = {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
    per_stu = {x.id: {"student_id": x.id, "full_name": name[x.id], "P": 0, "L": 0, "E": 0, "A": 0, "pending": 0, "classes": 0} for x in studs}
    per_cls, detail = {}, []
    for r in sched:
        d = ws + timedelta(days=r.day_of_week - 2)
        st, note = state(r.cid, r.student_id, d)
        ps = per_stu[r.student_id]; ps["classes"] += 1
        pc = per_cls.setdefault(r.cid, {"class_id": r.cid, "label": _att_class_label(r), "slot": _att_slot_text(r), "teacher": _name_fmt(r.teacher_name) if r.teacher_name else "—",
                                        "students": 0, "P": 0, "L": 0, "E": 0, "A": 0, "pending": 0})
        pc["students"] += 1
        if st in tot:
            tot[st] += 1; ps[st] += 1; pc[st] += 1
        if st in ("L", "E", "A"):
            detail.append({"date": d.isoformat(), "student_id": r.student_id, "full_name": name[r.student_id], "class_label": _att_class_label(r),
                           "slot": _att_slot_text(r), "status": st, "status_label": ATT_STATUS[st], "note": note})
    for x in list(per_stu.values()) + list(per_cls.values()):
        x["rate"] = _att_rate(x)
    # trend: class-wide attendance rate of the last weeks
    trend = []
    for k in range(trend_n - 1, -1, -1):
        w0 = cur_ws - timedelta(weeks=k)
        c = {"P": 0, "L": 0, "E": 0, "A": 0, "pending": 0}
        for r in sched:
            st, _ = state(r.cid, r.student_id, w0 + timedelta(days=r.day_of_week - 2))
            if st in c: c[st] += 1
        trend.append({"week_start": w0.isoformat(), "week_end": (w0 + timedelta(days=5)).isoformat(), "rate": _att_rate(c), "absent": c["E"] + c["A"], "late": c["L"], "current": k == 0})
    marked = tot["P"] + tot["L"] + tot["E"] + tot["A"]
    due = marked + tot["pending"]
    stats = {"students": len(studs), "students_with_absence": sum(1 for x in per_stu.values() if x["E"] + x["A"] > 0),
             "students_late": sum(1 for x in per_stu.values() if x["L"] > 0), "scheduled": due, "marked": marked,
             "coverage": round(100 * marked / due) if due else None, "rate": _att_rate(tot), **tot,
             "classes": len(per_cls)}
    detail.sort(key=lambda x: (x["date"], _fold(x["full_name"])))
    return jsonify(ok=True, class_name=h.class_name, week_start=ws.isoformat(), week_end=(ws + timedelta(days=5)).isoformat(), is_current=ws == cur_ws,
                   has_prev=ws > cur_ws - timedelta(weeks=52), stats=stats, detail=detail,
                   students=sorted(per_stu.values(), key=lambda x: (-(x["E"] + x["A"]), -x["L"], _fold(x["full_name"]))),
                   classes=sorted(per_cls.values(), key=lambda x: x["label"]), trend=trend)


# ── Quản trị viên (và quản trị lớp học – chỉ xem) ──────────────────────────
def _att_admin_filters(args):
    grade = args.get("grade", type=int)
    subject = (args.get("subject") or "").strip()
    teacher_q = _fold((args.get("teacher") or "").strip())
    class_id = args.get("class_id", type=int)
    d_to = _att_parse_date(args.get("to")) or _today_vn()
    d_from = _att_parse_date(args.get("from")) or (d_to - timedelta(days=30))
    return grade, subject, teacher_q, class_id, d_from, d_to


def _att_admin_sessions(args, limit=600):
    grade, subject, teacher_q, class_id, d_from, d_to = _att_admin_filters(args)
    with engine.connect() as conn:
        q = (select(attendance_sessions.c.class_id, attendance_sessions.c.session_date, attendance_sessions.c.marked_by,
                    attendance_sessions.c.marked_at, attendance_sessions.c.updated_at,
                    classes.c.grade, classes.c.subject, classes.c.chuyen_de, classes.c.day_of_week, classes.c.session_type,
                    classes.c.start_session, classes.c.duration, classes.c.location, teachers.c.full_name.label("teacher_name"))
             .select_from(attendance_sessions.join(classes, classes.c.id == attendance_sessions.c.class_id)
                          .outerjoin(teachers, teachers.c.id == classes.c.teacher_id))
             .where(and_(attendance_sessions.c.session_date >= d_from.isoformat(), attendance_sessions.c.session_date <= d_to.isoformat()))
             .order_by(attendance_sessions.c.session_date.desc(), classes.c.grade, classes.c.subject))
        if grade: q = q.where(classes.c.grade == grade)
        if subject: q = q.where(classes.c.subject == subject)
        if class_id: q = q.where(classes.c.id == class_id)
        rows = [r for r in conn.execute(q).fetchall() if not teacher_q or teacher_q in _fold(r.teacher_name or "")][:limit]
        counts = {}
        if rows:
            ids = list({r.class_id for r in rows})
            for r in conn.execute(select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, func.count().label("n"))
                                  .where(and_(attendance.c.class_id.in_(ids), attendance.c.session_date >= d_from.isoformat(),
                                              attendance.c.session_date <= d_to.isoformat()))
                                  .group_by(attendance.c.class_id, attendance.c.session_date, attendance.c.status)).fetchall():
                counts.setdefault((r.class_id, r.session_date), {})[r.status] = r.n
        subjects_all = sorted({x.subject for x in conn.execute(select(classes.c.subject).distinct()).fetchall() if x.subject}, key=_fold)
        topics_all = sorted({x.chuyen_de.strip() for x in conn.execute(select(classes.c.chuyen_de).distinct()).fetchall() if x.chuyen_de and x.chuyen_de.strip()}, key=_fold)
    out = []
    for r in rows:
        c = counts.get((r.class_id, r.session_date), {})
        out.append({"class_id": r.class_id, "date": r.session_date, "label": _att_class_label(r), "slot": _att_slot_text(r),
                    "location": r.location or "", "teacher": _name_fmt(r.teacher_name) if r.teacher_name else "—",
                    "grade": r.grade, "subject": r.subject or "", "chuyen_de": (r.chuyen_de or "").strip(),
                    "P": c.get("P", 0), "L": c.get("L", 0), "E": c.get("E", 0), "A": c.get("A", 0),
                    "total": sum(c.values()), "marked_by": _att_actor_label(r.marked_by), "updated_at": (r.updated_at or "")[:16]})
    return out, subjects_all, topics_all, (d_from, d_to)


@app.route("/admin/attendance/summary/data")
@admin_required
def admin_attendance_summary_data():
    """Aggregated (period) dashboard data — admin only; it lives in Quản lý lớp học / Quản lý học sinh next to the weekly dashboards."""
    return jsonify(_att_admin_summary(request.args))


_VIETSCHOOL_SYNC_ACTOR = "sync:vietschool"   # phải khớp SYNC_ACTOR trong sync/apply_nghiphep.py


@app.route("/admin/attendance/vietschool-sync-status")
@admin_required
def admin_vietschool_sync_status():
    """Tóm tắt lần đồng bộ nghỉ phép Vietschool gần nhất — cho widget ở trang điểm danh.
    Luôn đọc từ vietschool_sync_runs (ghi ở mọi lần chạy, kể cả lỗi) nên admin biết chắc
    lần gần nhất có thật sự chạy và thành công hay không, không chỉ suy ra từ dữ liệu đã đổi."""
    with engine.connect() as conn:
        last_run = conn.execute(
            select(vietschool_sync_runs).order_by(vietschool_sync_runs.c.id.desc())
        ).fetchone()
    if not last_run:
        return jsonify(ok=True, has_run=False)
    return jsonify(
        ok=True, has_run=True, ts=last_run.ts, success=bool(last_run.ok), error=last_run.error,
        rows_read=last_run.rows_read, matched=last_run.matched, unmatched=last_run.unmatched,
        inserted=last_run.inserted, upgraded=last_run.upgraded, skipped_existing=last_run.skipped_existing,
    )


@app.route("/admin/attendance/vietschool-sync-detail")
@admin_required
def admin_vietschool_sync_detail():
    """Danh sách chi tiết từng buổi đã được tự động bổ sung/nâng phép từ Vietschool."""
    d_to = _att_parse_date(request.args.get("to")) or _today_vn()
    d_from = _att_parse_date(request.args.get("from")) or (d_to - timedelta(days=30))
    with engine.connect() as conn:
        rows = conn.execute(
            select(attendance_log, students.c.full_name.label("student_name"),
                   students.c.class_name, students.c.grade,
                   classes.c.subject, classes.c.chuyen_de,
                   teachers.c.full_name.label("teacher_name"),
                   homeroom_classes.c.gvcn_name)
            .select_from(
                attendance_log
                .join(students, students.c.id == attendance_log.c.student_id)
                .join(classes, classes.c.id == attendance_log.c.class_id)
                .outerjoin(teachers, teachers.c.id == classes.c.teacher_id)
                .outerjoin(homeroom_classes, homeroom_classes.c.class_name == students.c.class_name)
            )
            .where(and_(
                attendance_log.c.actor == _VIETSCHOOL_SYNC_ACTOR,
                attendance_log.c.session_date >= d_from.isoformat(),
                attendance_log.c.session_date <= d_to.isoformat(),
            ))
            .order_by(attendance_log.c.ts.desc())
        ).fetchall()
    items = [{
        "student_name": _name_fmt(r.student_name), "class_name": r.class_name, "grade": r.grade,
        "gvcn_name": r.gvcn_name or "—", "subject": r.subject or "", "chuyen_de": r.chuyen_de or "",
        "teacher_name": _name_fmt(r.teacher_name) if r.teacher_name else "—",
        "session_date": r.session_date, "kind": "insert" if r.old_status is None else "upgrade",
        "old_status": r.old_status or "", "ts": r.ts, "note": r.new_note or "",
    } for r in rows]
    subjects_all = sorted({it["subject"] for it in items if it["subject"]})
    topics_all = sorted({it["chuyen_de"] for it in items if it["chuyen_de"]})
    return render_template("admin/vietschool_sync_detail.html", items=items,
                           subjects=subjects_all, topics=topics_all,
                           d_from=d_from.isoformat(), d_to=d_to.isoformat())


@app.route("/admin/attendance")
@admin_required
def admin_attendance():
    sessions_, subjects_all, topics_all, (d_from, d_to) = _att_admin_sessions(request.args)
    return render_template("admin/attendance.html", sessions=sessions_, subjects=subjects_all, topics=topics_all,
                           d_from=d_from.isoformat(), d_to=d_to.isoformat(),
                           grade=request.args.get("grade", type=int), subject=request.args.get("subject", ""),
                           teacher=request.args.get("teacher", ""), readonly=False, base="/admin/attendance",
                           statuses=ATT_STATUS)


@app.route("/admin/attendance/session")
@admin_required
def admin_attendance_session():
    """One session with its roster (admin may open and edit any date of the class's weekday)."""
    class_id, d = request.args.get("class_id", type=int), _att_parse_date(request.args.get("date"))
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone() if class_id else None
        if not cls or d is None:
            return jsonify(ok=False, error="Thiếu lớp hoặc ngày."), 400
        payload = _att_session_payload(conn, cls, d)
    payload.update(ok=True, class_info={"id": cls.id, "label": _att_class_label(cls), "slot": _att_slot_text(cls)},
                   marked_by_label=_att_actor_label(payload["marked_by"]) if payload["marked_by"] else None)
    return jsonify(payload)


@app.route("/admin/attendance/session", methods=["POST"])
@admin_required
def admin_attendance_session_save():
    data, bad = _att_json_body()
    if bad: return bad
    d = _att_parse_date(data.get("date"))
    with engine.begin() as conn:
        try:
            cid_ = int(data.get("class_id"))
        except (TypeError, ValueError):
            cid_ = 0
        cls = conn.execute(select(classes).where(classes.c.id == cid_)).fetchone() if cid_ else None
        if not cls or d is None:
            return jsonify(ok=False, error="Thiếu lớp hoặc ngày."), 400
        if d.weekday() + 2 != cls.day_of_week:
            return jsonify(ok=False, error="Ngày phải trùng thứ học của lớp."), 400
        if d > _today_vn():
            return jsonify(ok=False, error="Không điểm danh trước ngày học."), 400
        records = data.get("records")
        if not isinstance(records, list) or not records:
            return jsonify(ok=False, error="Chưa có dữ liệu điểm danh.")
        if len(records) > 600 or not all(isinstance(x, dict) for x in records):
            return jsonify(ok=False, error="Dữ liệu điểm danh không hợp lệ."), 400
        saved, changed = _att_save(conn, cls, d, records, "admin")
        if changed:
            _log_admin_action(conn, "attendance_edit", f"Sửa điểm danh {_att_class_label(cls)} ngày {d.isoformat()}: {changed} thay đổi", class_id=cls.id)
    return jsonify(ok=True, saved=saved, changed=changed)


@app.route("/admin/attendance/export")
@admin_required
def admin_attendance_export():
    """Excel: 'Tổng hợp theo buổi' + 'Chi tiết học sinh' for the filtered sessions."""
    sessions_, _, _, (d_from, d_to) = _att_admin_sessions(request.args, limit=2000)
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    headers = ["STT", "Ngày", "Khối", "Lớp", "Chuyên đề", "Giờ học", "Phòng", "Giáo viên", "Sĩ số", "C (Có đi học đúng giờ)", "T (Trễ)", "P (Vắng có phép)", "V (Vắng không phép)", "Người điểm danh", "Cập nhật"]
    rows = [[i, x["date"], x["grade"], x["subject"], x["chuyen_de"] or "Cơ bản", x["slot"], x["location"], x["teacher"], x["total"],
             x["P"], x["L"], x["E"], x["A"], x["marked_by"], x["updated_at"]]
            for i, x in enumerate(sessions_, 1)]
    _write_table_sheet(wb.create_sheet("Tổng hợp theo buổi"), f"Điểm danh từ {d_from.isoformat()} đến {d_to.isoformat()} ({len(sessions_)} buổi)",
                       headers, rows, [6, 12, 8, 20, 20, 24, 20, 24, 8, 9, 9, 13, 15, 22, 17])
    det_rows = []
    if sessions_:
        keys = {(x["class_id"], x["date"]): x for x in sessions_}
        with engine.connect() as conn:
            ids = list({k[0] for k in keys})
            for r in conn.execute(select(attendance.c.class_id, attendance.c.session_date, attendance.c.status, attendance.c.note,
                                         students.c.full_name, students.c.class_name)
                                  .select_from(attendance.join(students, students.c.id == attendance.c.student_id))
                                  .where(and_(attendance.c.class_id.in_(ids), attendance.c.session_date >= d_from.isoformat(),
                                              attendance.c.session_date <= d_to.isoformat()))
                                  .order_by(attendance.c.session_date, attendance.c.class_id, students.c.class_name, students.c.full_name)).fetchall():
                x = keys.get((r.class_id, r.session_date))
                if x:
                    det_rows.append([r.session_date, x["label"], x["slot"], x["teacher"], _name_fmt(r.full_name), r.class_name or "",
                                     ATT_STATUS.get(r.status, r.status), r.note or ""])
    _write_table_sheet(wb.create_sheet("Chi tiết học sinh"), f"Chi tiết điểm danh ({len(det_rows)} dòng)",
                       ["Ngày", "Lớp học", "Giờ học", "Giáo viên", "Học sinh", "Lớp", "Trạng thái", "Ghi chú"],
                       [[i] + r for i, r in enumerate(det_rows, 1)] if False else det_rows, [12, 36, 24, 24, 26, 10, 16, 30])
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"diem_danh_{d_from.isoformat()}_{d_to.isoformat()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/student-logs")
@admin_required
def admin_student_logs():
    """Lịch sử hoạt động của học sinh (đăng ký, huỷ, xác nhận...) – mới nhất trước."""
    page     = request.args.get("page", 1, type=int)
    per_page = 50
    action_filter = request.args.get("action", "")
    grade_filter  = request.args.get("grade", type=int)
    q_text        = (request.args.get("q", "") or "").strip()
    actor_filter  = request.args.get("actor", "")
    L = student_enroll_log
    with engine.connect() as conn:
        base = (select(L.c.id, L.c.action, L.c.ts, L.c.note,
                       students.c.full_name.label("student_name"),
                       students.c.grade.label("student_grade"),
                       students.c.class_name.label("student_class"),
                       classes.c.subject, classes.c.chuyen_de,
                       classes.c.day_of_week, classes.c.session_type,
                       classes.c.start_session, classes.c.duration,
                       teachers.c.full_name.label("teacher_name"),
                       teachers.c.subject_group)
                .select_from(L.join(students, L.c.student_id == students.c.id)
                              .outerjoin(classes, L.c.class_id == classes.c.id)
                              .outerjoin(teachers, classes.c.teacher_id == teachers.c.id)))
        if action_filter in _ENROLL_LABEL:
            base = base.where(L.c.action == action_filter)
        if actor_filter in _ACTOR_LABEL:
            base = base.where(_log_actor_sql(L) == actor_filter)
        if grade_filter in (10, 11, 12):
            base = base.where(students.c.grade == grade_filter)
        if q_text:
            like = f"%{q_text}%"
            base = base.where(or_(students.c.full_name.ilike(like), students.c.class_name.ilike(like)))
        total = conn.execute(select(func.count()).select_from(base.subquery())).scalar() or 0
        page = max(1, min(page, (total + per_page - 1) // per_page or 1))
        rows = conn.execute(base.order_by(L.c.ts.desc(), L.c.id.desc())
                                .offset((page - 1) * per_page).limit(per_page)).fetchall()
    items = []
    for r in rows:
        has_cls = bool(r.day_of_week)
        items.append({
            "student": _name_fmt(r.student_name), "grade": r.student_grade, "sclass": r.student_class,
            "action": r.action, "action_label": _ENROLL_LABEL.get(r.action, r.action),
            "actor": _log_actor(r.action, r.note),
            "detail": (r.note or "").split(":", 1)[-1].strip() if r.action in ("T", "S") else "",
            "subject": (r.subject or r.subject_group or "—") if (r.subject or r.subject_group or has_cls) else "(lớp đã xoá)",
            "chuyen_de": r.chuyen_de,
            "teacher": _name_fmt(r.teacher_name) if r.teacher_name else "",
            "day": day_name(r.day_of_week) if has_cls else "—",
            "period": (("Sáng" if r.session_type == "morning" else "Chiều") +
                       (f", tiết {r.start_session}" if int(r.duration or 1) == 1 else
                        f", tiết {r.start_session}-{int(r.start_session) + int(r.duration) - 1}")) if has_cls else "—",
            "duration": f"{r.duration} tiết" if has_cls else "—",
            "ts": r.ts,
        })
    total_pages = max(1, (total + per_page - 1) // per_page)
    return render_template("admin/student_logs.html", items=items, page=page, total_pages=total_pages,
                           total=total, action_filter=action_filter, grade_filter=grade_filter,
                           q=q_text, labels=_ENROLL_LABEL, actor_filter=actor_filter, actors=_ACTOR_LABEL,
                           pages=_page_list(page, total_pages))


@app.route("/api/admin/logs/clear", methods=["POST"])
@admin_required
def admin_logs_clear():
    with engine.begin() as conn:
        conn.execute(delete(admin_action_log))
    return jsonify(ok=True)


# ---------------------------------------------------------------------------
# Manage Classes
# ---------------------------------------------------------------------------

@app.route("/admin/classes/<int:class_id>/toggle-active", methods=["POST"])
@admin_required
def admin_class_toggle_active(class_id):
    with engine.connect() as conn:
        cls = conn.execute(select(classes.c.is_active).where(classes.c.id == class_id)).fetchone()
    if not cls:
        return jsonify(ok=False, error="Không tìm thấy lớp"), 404
    new_val = 0 if cls.is_active else 1
    with engine.begin() as conn:
        conn.execute(update(classes).where(classes.c.id == class_id).values(is_active=new_val))
    return jsonify(ok=True, is_active=bool(new_val))


@app.route("/admin/students/<int:student_id>/toggle-reg-lock", methods=["POST"])
@admin_required
def admin_student_toggle_reg_lock(student_id):
    with engine.connect() as conn:
        st = conn.execute(select(students.c.reg_locked).where(students.c.id == student_id)).fetchone()
    if not st:
        return jsonify(ok=False, error="Không tìm thấy học sinh"), 404
    new_val = 0 if (st.reg_locked or 0) else 1
    with engine.begin() as conn:
        conn.execute(update(students).where(students.c.id == student_id).values(reg_locked=new_val))
    return jsonify(ok=True, reg_locked=bool(new_val))


@app.route("/admin/manage-classes")
@admin_required
def admin_manage_classes():
    return render_template("admin/manage_classes.html")


@app.route("/admin/manage-classes/data")
@admin_required
def admin_manage_classes_data():
    with engine.connect() as conn:
        rows = conn.execute(
            select(
                classes.c.id,
                classes.c.grade,
                classes.c.subject,
                classes.c.chuyen_de,
                classes.c.day_of_week,
                classes.c.session_type,
                classes.c.start_session,
                classes.c.duration,
                classes.c.max_capacity,
                classes.c.location,
                classes.c.is_published,
                teachers.c.full_name.label("teacher_name"),
                teachers.c.subject_group,
                teachers.c.cccd.label("teacher_cccd"),
            )
            .select_from(classes.outerjoin(teachers, classes.c.teacher_id == teachers.c.id))
            .order_by(classes.c.grade, classes.c.subject, classes.c.day_of_week, classes.c.start_session)
        ).fetchall()
        enroll_counts = {
            r.class_id: r.cnt
            for r in conn.execute(
                select(enrollments.c.class_id, func.count().label("cnt")).group_by(enrollments.c.class_id)
            ).fetchall()
        }
    result = [
        {
            "id": r.id,
            "grade": r.grade,
            "subject": r.subject or "",
            "chuyen_de": r.chuyen_de or "",
            "subject_group": r.subject_group or "",
            "teacher": r.teacher_name or "",
            "day_of_week": r.day_of_week,
            "session_type": r.session_type,
            "start_session": r.start_session,
            "duration": r.duration,
            "max_capacity": r.max_capacity or 0,
            "enrolled": enroll_counts.get(r.id, 0),
            "location": r.location or "",
            "is_published": bool(r.is_published),
            "is_active": bool(r.location and r.teacher_cccd and r.teacher_cccd != _UNASSIGNED_CCCD),
        }
        for r in rows
    ]
    return jsonify(ok=True, classes=result)


@app.route("/admin/classes/<int:class_id>/export-students")
@admin_required
def admin_class_export_students(class_id):
    with engine.connect() as conn:
        cls = conn.execute(select(classes).where(classes.c.id == class_id)).fetchone()
        if not cls:
            return "Không tìm thấy lớp", 404
        teacher_row = conn.execute(select(teachers).where(teachers.c.id == cls.teacher_id)).fetchone()
        enrolled = conn.execute(
            select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at, enrollments.c.id.label("enrollment_id"))
            .join(enrollments, students.c.id == enrollments.c.student_id)
            .where(enrollments.c.class_id == class_id)
            .order_by(students.c.class_name, students.c.full_name)
        ).fetchall()
    return _build_attendance_excel(cls, teacher_row, enrolled,
                                   f"DiemDanh_lop{class_id}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")


@app.route("/admin/manage-classes/export-all")
@admin_required
def admin_manage_classes_export_all():
    """Export all classes into one Excel: summary sheet + one sheet per class."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    with engine.connect() as conn:
        rows = conn.execute(
            select(
                classes,
                teachers.c.full_name.label("teacher_name"),
                teachers.c.subject_group,
                teachers.c.cccd.label("teacher_cccd"),
            )
            .select_from(classes.outerjoin(teachers, classes.c.teacher_id == teachers.c.id))
            .order_by(classes.c.grade, classes.c.subject, classes.c.day_of_week, classes.c.start_session)
        ).fetchall()
        enrolled_map = {}
        for r in rows:
            enrolled_map[r.id] = conn.execute(
                select(students, enrollments.c.attend_periods, enrollments.c.enrolled_at, enrollments.c.id.label("enrollment_id"))
                .join(enrollments, students.c.id == enrollments.c.student_id)
                .where(enrollments.c.class_id == r.id)
                .order_by(students.c.class_name, students.c.full_name)
            ).fetchall()
        teacher_map = {
            r.id: conn.execute(select(teachers).where(teachers.c.id == r.teacher_id)).fetchone()
            for r in rows if r.teacher_id
        }

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Tổng hợp"

    # ── Summary sheet
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    center   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left     = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin     = Side(style="thin", color="CBD5E1")
    border   = Border(left=thin, right=thin, top=thin, bottom=thin)

    title_fill = PatternFill("solid", fgColor="DBEAFE")
    ws_sum.append(["TỔNG HỢP DANH SÁCH LỚP ĐĂNG KÝ TỰ CHỌN"])
    ws_sum.merge_cells("A1:J1")
    ws_sum["A1"].font = Font(bold=True, size=13)
    ws_sum["A1"].alignment = center
    ws_sum["A1"].fill = title_fill
    ws_sum.row_dimensions[1].height = 22

    sum_headers = ["STT", "Môn", "Chuyên đề", "Khối", "Giáo viên", "Tổ bộ môn", "Lịch", "Địa điểm", "Sĩ số ĐK", "Sĩ số tối đa"]
    ws_sum.append(sum_headers)
    hr = ws_sum.max_row
    for col in range(1, len(sum_headers) + 1):
        c = ws_sum.cell(hr, col)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
        c.border = border
    ws_sum.row_dimensions[hr].height = 18

    used_sheet_names: set[str] = {"Tổng hợp"}

    for idx, r in enumerate(rows, 1):
        enrolled = enrolled_map.get(r.id, [])
        teacher_row = teacher_map.get(r.id)
        ses = "Sáng" if r.session_type == "morning" else "Chiều"
        tiet_end = r.start_session + r.duration - 1
        tiet_str = f"T{r.start_session}" if r.duration == 1 else f"T{r.start_session}–{tiet_end}"
        slot = f"{day_name(r.day_of_week)}, {ses}, {tiet_str}"
        alt = PatternFill("solid", fgColor="F8FAFC") if idx % 2 == 0 else None
        row_data = [
            idx,
            r.subject or "",
            r.chuyen_de or "",
            r.grade,
            _name_fmt(teacher_row.full_name) if teacher_row else "",
            r.subject_group or r.subject or "",
            slot,
            r.location or "(chưa xếp)",
            len(enrolled),
            r.max_capacity or "",
        ]
        ws_sum.append(row_data)
        data_r = ws_sum.max_row
        for col in range(1, len(sum_headers) + 1):
            c = ws_sum.cell(data_r, col)
            c.border = border
            c.alignment = center if col in (1, 4, 9, 10) else left
            if alt:
                c.fill = alt

        # ── Per-class sheet
        raw_name = f"K{r.grade}_{r.subject or 'Lop'}_{r.id}"
        sheet_name = raw_name[:31]
        suffix = 1
        while sheet_name in used_sheet_names:
            base = raw_name[:28]
            sheet_name = f"{base}_{suffix}"
            suffix += 1
        used_sheet_names.add(sheet_name)
        ws_cls = wb.create_sheet(title=sheet_name)
        _fill_attendance_sheet(ws_cls, r, teacher_row, enrolled)

    # summary column widths
    for col_letter, w in zip("ABCDEFGHIJ", [5, 16, 22, 7, 22, 14, 22, 14, 9, 10]):
        ws_sum.column_dimensions[col_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"TongHop_TatCaLop_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

@app.route("/health-check")
def health_check():
    return "", 200


if __name__ == "__main__":
    app.run(debug=True, port=5051, threaded=True)
