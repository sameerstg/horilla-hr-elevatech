"""
Time Card import helpers.

Algorithm ported from attendance-system/my-app/lib/pairSessions.ts:
  - Collect all daily swipes, convert to epoch timestamps.
  - Sort globally by epoch.
  - Split into sessions whenever the gap between consecutive swipes > 8 hours.
  - First swipe = check-in, last swipe = check-out per session.
  - Session is attributed to the date of its first swipe.
"""

import io
import re
import threading
import traceback
import uuid
from calendar import timegm
from collections import defaultdict
from datetime import date, datetime, time

import openpyxl
from django.contrib.auth.models import User
from django.db import connection, transaction
from django.utils import timezone as djtz

from attendance.models import (
    Attendance,
    AttendanceActivity,
    AttendanceLateComeEarlyOut,
    AttendanceOverTime,
    WorkRecords,
)
from base.models import Company, Department, JobPosition
from employee.models import Employee, EmployeeWorkInformation


# ---------------------------------------------------------------------------
# Async progress tracker (in-memory; dev server is single-process)
# ---------------------------------------------------------------------------

_progress_lock = threading.Lock()
_progress_state = {}  # op_id -> dict


def _make_op(kind):
    op_id = uuid.uuid4().hex
    with _progress_lock:
        _progress_state[op_id] = {
            "kind": kind,        # "import" | "delete"
            "status": "running",  # "running" | "done" | "failed"
            "message": "Starting…",
            "progress": 0,        # 0-100
            "result": None,
            "error": None,
        }
    return op_id


def _update(op_id, **kwargs):
    with _progress_lock:
        if op_id in _progress_state:
            _progress_state[op_id].update(kwargs)


def get_progress(op_id):
    with _progress_lock:
        return dict(_progress_state.get(op_id, {}))


def clear_progress(op_id):
    with _progress_lock:
        _progress_state.pop(op_id, None)

SESSION_GAP_SEC = 8 * 60 * 60  # 8 hours
MIN_HOURS = "08:00"
COMPANY_NAME = "Elevatechsol"
DEFAULT_DEPT = "General"
APPVERT_DEPT = "APPVERTICES"
DEFAULT_JOB = "Employee"


# ---------------------------------------------------------------------------
# Session pairing
# ---------------------------------------------------------------------------


def _seconds_from_time(t: str) -> int:
    parts = t.split(":")
    h, m = int(parts[0]), int(parts[1])
    s = int(parts[2]) if len(parts) > 2 else 0
    return h * 3600 + m * 60 + s


def _date_to_epoch(d: date) -> int:
    return timegm(d.timetuple())


def pair_user_sessions(raw_days):
    """
    raw_days: list of (date_obj, [time_strings_HH:MM:SS])

    Returns list of session dicts with keys:
        attendance_date, check_in_date, check_in (time),
        check_out_date, check_out (time|None),
        duration_sec, incomplete
    """
    all_swipes = []
    for d, swipes in raw_days:
        base = _date_to_epoch(d)
        seen = set()
        for t in swipes:
            t = t.strip()
            if not t or t in seen:
                continue
            seen.add(t)
            epoch = base + _seconds_from_time(t)
            all_swipes.append((epoch, d, t))

    all_swipes.sort(key=lambda x: x[0])

    sessions = []
    group_start = 0
    for i in range(1, len(all_swipes) + 1):
        is_end = i == len(all_swipes)
        split_here = (
            not is_end
            and i > group_start
            and all_swipes[i][0] - all_swipes[i - 1][0] > SESSION_GAP_SEC
        )
        if not is_end and not split_here:
            continue

        group = all_swipes[group_start:i]
        if group:
            fe, fd, ft = group[0]
            le, ld, lt = group[-1]
            incomplete = len(group) == 1
            sessions.append(
                {
                    "attendance_date": fd,
                    "check_in_date": fd,
                    "check_in": datetime.strptime(ft, "%H:%M:%S").time(),
                    "check_out_date": ld if not incomplete else None,
                    "check_out": datetime.strptime(lt, "%H:%M:%S").time()
                    if not incomplete
                    else None,
                    "duration_sec": 0 if incomplete else int(le - fe),
                    "incomplete": incomplete,
                }
            )
        group_start = i

    return sessions


def _sec_to_hhmm(seconds: int) -> str:
    h = seconds // 3600
    m = (seconds % 3600) // 60
    return f"{h:02d}:{m:02d}"


# ---------------------------------------------------------------------------
# Workbook parser
# ---------------------------------------------------------------------------

_HEADER_RE = re.compile(r"First Name:(.*?) Last Name:(.*?) ID:(\S+) Department:(.*)")


def parse_timecard_workbook(file_obj):
    """
    Parse a ZKTeco Time Card Excel file.
    file_obj: a file-like object (Django InMemoryUploadedFile or path string).
    Returns list of user dicts: {first, last, badge, dept_raw, records: [(date, [time_str])]}
    """
    wb = openpyxl.load_workbook(file_obj, data_only=True, read_only=True)
    ws = wb.active

    users = []
    current = None
    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        first = row[0]
        if isinstance(first, str) and "First Name:" in first:
            m = _HEADER_RE.match(first)
            if not m:
                continue
            current = {
                "first": m.group(1).strip(),
                "last": m.group(2).strip(),
                "badge": m.group(3).strip(),
                "dept_raw": m.group(4).strip(),
                "records": [],
            }
            users.append(current)
            continue

        if current is None or first in (None, "Attendance Group"):
            continue

        date_val, record = row[1], row[4]
        if date_val is None or record is None:
            continue

        if isinstance(date_val, datetime):
            dt = date_val.date()
        elif isinstance(date_val, date):
            dt = date_val
        else:
            try:
                dt = datetime.strptime(str(date_val), "%d-%m-%Y").date()
            except ValueError:
                continue

        swipes = [s.strip() for s in str(record).split(";") if s.strip()]
        if swipes:
            current["records"].append((dt, swipes))

    wb.close()
    return users


# ---------------------------------------------------------------------------
# Base setup
# ---------------------------------------------------------------------------


def ensure_base():
    company, _ = Company.objects.get_or_create(
        company=COMPANY_NAME,
        address="HQ",
        defaults=dict(
            country="Pakistan", state="Sindh", city="Karachi", zip="74000", hq=True
        ),
    )
    if not company.hq:
        company.hq = True
        company.save()

    depts = {}
    for name in (DEFAULT_DEPT, APPVERT_DEPT):
        d = Department.objects.filter(department=name).first()
        if d is None:
            d = Department(department=name)
            super(Department, d).save()
        d.company_id.add(company)
        depts[name] = d

    jobs = {}
    for name, dept in depts.items():
        j = JobPosition.objects.filter(
            job_position=DEFAULT_JOB, department_id=dept
        ).first()
        if j is None:
            j = JobPosition(job_position=DEFAULT_JOB, department_id=dept)
            j.save()
        j.company_id.add(company)
        jobs[name] = j

    return company, depts, jobs


def _map_dept(dept_raw, depts):
    return depts[APPVERT_DEPT] if "APPVERTICES" in dept_raw else depts[DEFAULT_DEPT]


def _map_job(dept_raw, jobs):
    return jobs[APPVERT_DEPT] if "APPVERTICES" in dept_raw else jobs[DEFAULT_DEPT]


# ---------------------------------------------------------------------------
# Employee import
# ---------------------------------------------------------------------------


def import_employees(users, company, depts, jobs):
    existing_emails = set(Employee.objects.values_list("email", flat=True))
    existing_phones = set(Employee.objects.values_list("phone", flat=True))
    existing_badges = dict(
        Employee.objects.exclude(badge_id__isnull=True).values_list("badge_id", "id")
    )
    existing_usernames = set(User.objects.values_list("username", flat=True))
    existing_employees = Employee.objects.in_bulk(existing_badges.values())

    created = reused = 0
    badge_to_emp = {}

    for u in users:
        badge = u["badge"]
        if badge in existing_badges:
            badge_to_emp[badge] = existing_employees[existing_badges[badge]]
            reused += 1
            continue

        email = _unique_email(badge, existing_emails)
        phone = _unique_phone(badge, existing_phones)

        username = f"emp{badge}"
        n = 1
        while username in existing_usernames:
            n += 1
            username = f"emp{badge}_{n}"
        existing_usernames.add(username)

        user = User.objects.create_user(
            username=username, email=email, password=f"Horilla@{badge}"
        )
        emp = Employee.objects.create(
            employee_user_id=user,
            badge_id=badge,
            employee_first_name=u["first"] or badge,
            employee_last_name=u["last"] or "",
            email=email,
            phone=phone,
        )

        work_info, _ = EmployeeWorkInformation.objects.get_or_create(employee_id=emp)
        work_info.department_id = _map_dept(u["dept_raw"], depts)
        work_info.job_position_id = _map_job(u["dept_raw"], jobs)
        work_info.company_id = company
        work_info.email = email
        work_info.mobile = phone
        work_info.date_joining = date(2025, 11, 1)
        work_info.save()

        badge_to_emp[badge] = emp
        created += 1

    return badge_to_emp, created, reused


def _unique_email(badge, existing):
    email = f"emp{badge}@elevatechsol.local"
    n = 1
    while email in existing:
        email = f"emp{badge}.{n}@elevatechsol.local"
        n += 1
    existing.add(email)
    return email


def _unique_phone(badge, existing):
    phone = f"03000{badge[-6:].rjust(6, '0')}"
    n = 1
    while phone in existing:
        phone = f"03000{badge[-5:].rjust(5, '0')}{n}"
        n += 1
    existing.add(phone)
    return phone


# ---------------------------------------------------------------------------
# Attendance import
# ---------------------------------------------------------------------------


def import_attendance(users, badge_to_emp):
    return _bulk_import_attendance(users, badge_to_emp)


def _bulk_import_attendance(users, badge_to_emp, progress_cb=None):
    attendance_buf = []
    activity_buf = []
    planned_keys = set()

    emp_ids = [emp.id for emp in badge_to_emp.values()]
    existing_keys = set(
        Attendance.objects.filter(employee_id_id__in=emp_ids).values_list(
            "employee_id_id", "attendance_date"
        )
    )

    total = len(users)
    for idx, u in enumerate(users, 1):
        emp = badge_to_emp.get(u["badge"])
        if emp is None:
            continue

        sessions = pair_user_sessions(u["records"])

        by_date = defaultdict(list)
        for s in sessions:
            by_date[s["attendance_date"]].append(s)

        for att_date, day_sessions in by_date.items():
            key = (emp.id, att_date)
            if key in existing_keys or key in planned_keys:
                continue
            planned_keys.add(key)

            day_sessions.sort(key=lambda s: s["check_in"])
            first_sess = day_sessions[0]
            last_complete = next(
                (s for s in reversed(day_sessions) if not s["incomplete"]), None
            )
            total_sec = sum(s["duration_sec"] for s in day_sessions)

            activities_buf = [
                AttendanceActivity(
                    employee_id=emp,
                    attendance_date=att_date,
                    clock_in_date=s["check_in_date"],
                    clock_in=s["check_in"],
                    clock_out_date=s["check_out_date"],
                    clock_out=s["check_out"],
                    in_datetime=djtz.make_aware(
                        datetime.combine(s["check_in_date"], s["check_in"])
                    ),
                    out_datetime=(
                        djtz.make_aware(
                            datetime.combine(s["check_out_date"], s["check_out"])
                        )
                        if s["check_out"]
                        else None
                    ),
                )
                for s in day_sessions
            ]
            activity_buf.extend(activities_buf)

            attendance_buf.append(
                Attendance(
                    employee_id=emp,
                    attendance_date=att_date,
                    attendance_clock_in_date=first_sess["check_in_date"],
                    attendance_clock_in=first_sess["check_in"],
                    attendance_clock_out_date=last_complete["check_out_date"]
                    if last_complete
                    else None,
                    attendance_clock_out=last_complete["check_out"]
                    if last_complete
                    else None,
                    attendance_worked_hour=_sec_to_hhmm(total_sec),
                    minimum_hour=MIN_HOURS,
                    at_work_second=total_sec,
                    attendance_validated=True,
                )
            )

        if progress_cb:
            progress_cb(idx, total, emp, len(attendance_buf), len(activity_buf))

    AttendanceActivity.objects.bulk_create(activity_buf, batch_size=1000)
    Attendance.objects.bulk_create(attendance_buf, batch_size=1000)
    _bulk_upsert_work_records(attendance_buf)
    return len(attendance_buf), len(activity_buf)


def _bulk_upsert_work_records(attendances):
    if not attendances:
        return 0

    attendance_by_key = {
        (attendance.employee_id_id, attendance.attendance_date): attendance
        for attendance in attendances
    }
    employee_ids = {key[0] for key in attendance_by_key}
    dates = {key[1] for key in attendance_by_key}
    existing_records = WorkRecords.objects.filter(
        employee_id_id__in=employee_ids, date__in=dates
    ).order_by("id")

    record_by_key = {}
    duplicate_ids = []
    for record in existing_records:
        key = (record.employee_id_id, record.date)
        if key in record_by_key:
            duplicate_ids.append(record.id)
        else:
            record_by_key[key] = record

    if duplicate_ids:
        WorkRecords.objects.filter(id__in=duplicate_ids).delete()

    to_create = []
    to_update = []
    for key, attendance in attendance_by_key.items():
        min_hour_second = _seconds_from_hhmm(attendance.minimum_hour)
        at_work_second = attendance.at_work_second or 0
        status, message = _work_record_status(
            at_work_second, min_hour_second, attendance.attendance_clock_out
        )
        day_percentage = 0
        if attendance.attendance_validated:
            day_percentage = 1.0 if at_work_second > min_hour_second / 2 else 0.5

        record = record_by_key.get(key)
        if record is None:
            record = WorkRecords(
                employee_id=attendance.employee_id, date=attendance.attendance_date
            )
            to_create.append(record)
        else:
            to_update.append(record)

        record.at_work = attendance.attendance_worked_hour
        record.min_hour = attendance.minimum_hour
        record.min_hour_second = min_hour_second
        record.at_work_second = at_work_second
        record.work_record_type = status
        record.message = message
        record.note = record.note or ""
        record.is_attendance_record = True
        record.attendance_id = attendance
        record.shift_id = attendance.shift_id
        record.day_percentage = day_percentage

    if to_create:
        WorkRecords.objects.bulk_create(to_create, batch_size=1000)
    if to_update:
        WorkRecords.objects.bulk_update(
            to_update,
            [
                "at_work",
                "min_hour",
                "min_hour_second",
                "at_work_second",
                "work_record_type",
                "message",
                "note",
                "is_attendance_record",
                "attendance_id",
                "shift_id",
                "day_percentage",
            ],
            batch_size=1000,
        )
    return len(to_create) + len(to_update)


def _seconds_from_hhmm(value):
    hours, minutes = str(value or "00:00").split(":")[:2]
    return int(hours) * 3600 + int(minutes) * 60


def _work_record_status(at_work_second, min_hour_second, clock_out):
    if not clock_out:
        return "FDP", "Currently working"
    if at_work_second >= min_hour_second:
        return "FDP", "Present"
    if at_work_second >= min_hour_second / 2:
        return "HDP", "Incomplete minimum hour"
    return "ABS", "Incomplete half minimum hour"


# ---------------------------------------------------------------------------
# Delete all non-superadmin data
# ---------------------------------------------------------------------------


def delete_all_data(progress_cb=None):
    """
    Delete all attendance records and non-superadmin employees.
    Uses raw SQL for speed (bypasses signals / audit log rewrites).
    Returns dict with counts deleted.
    """

    def step(msg, pct):
        if progress_cb:
            progress_cb(message=msg, progress=pct)

    # Snapshot counts first so we can report accurately
    step("Counting records…", 5)
    att_count = Attendance.objects.count()
    act_count = AttendanceActivity.objects.count()
    late_count = AttendanceLateComeEarlyOut.objects.count()

    non_super_emp_qs = Employee.objects.exclude(
        employee_user_id__is_superuser=True
    ).exclude(employee_user_id__isnull=True)
    emp_count = non_super_emp_qs.count()
    user_ids = list(non_super_emp_qs.values_list("employee_user_id_id", flat=True))
    emp_ids = list(non_super_emp_qs.values_list("id", flat=True))

    with connection.cursor() as cur:
        existing_tables = set(connection.introspection.table_names(cursor=cur))
        step("Clearing attendance audit history…", 15)
        # History/audit rows (created by django-simple-history / HorillaAuditLog).
        _sql_delete_if_exists(cur, existing_tables, "attendance_historicalattendance")
        _sql_delete_if_exists(
            cur, existing_tables, "attendance_attendanceactivity_history_set"
        )
        _sql_delete_if_exists(cur, existing_tables, "attendance_attendance_history_set")
        _clear_attendance_dependencies(cur, existing_tables)

        step("Deleting late/early records…", 25)
        cur.execute("DELETE FROM attendance_attendancelatecomeearlyout")
        cur.execute("DELETE FROM attendance_attendanceovertime")

        step("Deleting attendance activities…", 40)
        cur.execute("DELETE FROM attendance_attendanceactivity")

        step("Deleting attendance records…", 55)
        # Null out FK pointers that could block delete
        cur.execute(
            "UPDATE attendance_attendance SET approved_by_id = NULL WHERE approved_by_id IS NOT NULL"
        )
        cur.execute("DELETE FROM attendance_attendance")

        if emp_ids:
            step("Deleting employee relations…", 70)
            placeholders = ",".join(["%s"] * len(emp_ids))
            _clear_employee_dependencies(cur, existing_tables, emp_ids)

            step("Deleting employees…", 85)
            cur.execute(
                f"DELETE FROM employee_employeeworkinformation "
                f"WHERE employee_id_id IN ({placeholders})",
                emp_ids,
            )
            cur.execute(
                f"DELETE FROM employee_employee WHERE id IN ({placeholders})",
                emp_ids,
            )

        if user_ids:
            step("Deleting user accounts…", 95)
            placeholders = ",".join(["%s"] * len(user_ids))
            cur.execute(
                f"DELETE FROM auth_user WHERE id IN ({placeholders}) AND is_superuser = FALSE",
                user_ids,
            )

    step("Done.", 100)
    return {
        "employees_deleted": emp_count,
        "attendance_deleted": att_count,
        "activities_deleted": act_count,
        "late_come_early_out_deleted": late_count,
    }


def clear_attendance_data(progress_cb=None):
    """Fast attendance-only clear used before import."""
    if progress_cb:
        progress_cb(message="Clearing existing attendance...", progress=15)
    with connection.cursor() as cur:
        existing_tables = set(connection.introspection.table_names(cursor=cur))
        _sql_delete_if_exists(cur, existing_tables, "attendance_historicalattendance")
        _sql_delete_if_exists(
            cur, existing_tables, "attendance_attendanceactivity_history_set"
        )
        _sql_delete_if_exists(cur, existing_tables, "attendance_attendance_history_set")
        _clear_attendance_dependencies(cur, existing_tables)
        cur.execute("DELETE FROM attendance_attendancelatecomeearlyout")
        cur.execute("DELETE FROM attendance_attendanceovertime")
        cur.execute("DELETE FROM attendance_attendanceactivity")
        cur.execute(
            "UPDATE attendance_attendance SET approved_by_id = NULL WHERE approved_by_id IS NOT NULL"
        )
        cur.execute("DELETE FROM attendance_attendance")


def _sql_delete_if_exists(cursor, existing_tables, table):
    """DELETE from a table if it exists."""
    if table in existing_tables:
        cursor.execute(f"DELETE FROM {table}")


def _clear_attendance_dependencies(cursor, existing_tables):
    """Clear tables that point at attendance rows before raw attendance delete."""
    _sql_delete_if_exists(
        cursor, existing_tables, "attendance_attendancerequestcomment_files"
    )
    _sql_delete_if_exists(cursor, existing_tables, "attendance_attendancerequestcomment")
    _sql_delete_if_exists(
        cursor, existing_tables, "leave_compensatoryleaverequest_attendance_id"
    )
    if "attendance_workrecords" in existing_tables:
        cursor.execute(
            "DELETE FROM attendance_workrecords "
            "WHERE is_attendance_record = TRUE OR attendance_id_id IS NOT NULL"
        )


def _clear_employee_dependencies(cursor, existing_tables, emp_ids):
    """Clear FK references to employees before raw employee delete."""
    if not emp_ids:
        return

    placeholders = ",".join(["%s"] * len(emp_ids))

    if "employee_employeeworkinformation" in existing_tables:
        cursor.execute(
            "UPDATE employee_employeeworkinformation "
            "SET reporting_manager_id_id = NULL "
            f"WHERE reporting_manager_id_id IN ({placeholders})",
            emp_ids,
        )

    for table in sorted(existing_tables):
        if table == "employee_employee":
            continue

        constraints = connection.introspection.get_constraints(cursor, table)
        employee_fk_columns = [
            details["columns"][0]
            for details in constraints.values()
            if details.get("foreign_key") == ("employee_employee", "id")
            and len(details.get("columns", [])) == 1
        ]
        if not employee_fk_columns:
            continue

        nullable_columns = _nullable_columns(cursor, table)
        quoted_table = connection.ops.quote_name(table)
        for column in employee_fk_columns:
            quoted_column = connection.ops.quote_name(column)
            if column in nullable_columns:
                cursor.execute(
                    f"UPDATE {quoted_table} SET {quoted_column} = NULL "
                    f"WHERE {quoted_column} IN ({placeholders})",
                    emp_ids,
                )
            else:
                cursor.execute(
                    f"DELETE FROM {quoted_table} "
                    f"WHERE {quoted_column} IN ({placeholders})",
                    emp_ids,
                )


def _nullable_columns(cursor, table):
    if connection.vendor == "postgresql":
        cursor.execute(
            """
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema = current_schema()
              AND table_name = %s
              AND is_nullable = 'YES'
            """,
            [table],
        )
        return {row[0] for row in cursor.fetchall()}

    description = connection.introspection.get_table_description(cursor, table)
    return {column.name for column in description if column.null_ok}


# ---------------------------------------------------------------------------
# Async entry points (used by the view)
# ---------------------------------------------------------------------------


def start_delete_async():
    op_id = _make_op("delete")

    def _worker():
        try:
            def cb(**kw):
                _update(op_id, **kw)
            with transaction.atomic():
                counts = delete_all_data(progress_cb=cb)
            _update(
                op_id,
                status="done",
                result=counts,
                message="Deletion complete.",
                progress=100,
            )
        except Exception as exc:
            _update(
                op_id,
                status="failed",
                error=f"{exc}\n{traceback.format_exc()}",
                message="Deletion failed.",
            )

    t = threading.Thread(target=_worker, daemon=True)
    t.start()
    return op_id


def start_import_async(file_bytes, filename="upload.xlsx"):
    op_id = _make_op("import")

    def _worker():
        try:
            _update(op_id, message="Parsing Excel file…", progress=5)
            users = parse_timecard_workbook(io.BytesIO(file_bytes))
            total_users = len(users)
            _update(
                op_id,
                message=f"Parsed {total_users} users. Preparing base data…",
                progress=10,
            )

            with transaction.atomic():
                company, depts, jobs = ensure_base()

                # Clear existing attendance before import
                _update(op_id, message="Clearing existing attendance…", progress=15)
                clear_attendance_data(progress_cb=lambda **kw: _update(op_id, **kw))

                _update(op_id, message="Creating employees…", progress=25)
                badge_to_emp, emp_created, emp_reused = import_employees(
                    users, company, depts, jobs
                )

                _update(
                    op_id,
                    message=f"Employees ready ({emp_created} new, {emp_reused} existing). Importing attendance…",
                    progress=35,
                )

                att_created, act_created = import_attendance_with_progress(
                    users, badge_to_emp, op_id
                )

            _update(
                op_id,
                status="done",
                progress=100,
                message="Import complete.",
                result={
                    "users": total_users,
                    "emp_created": emp_created,
                    "emp_reused": emp_reused,
                    "att_created": att_created,
                    "act_created": act_created,
                },
            )
        except Exception as exc:
            _update(
                op_id,
                status="failed",
                error=f"{exc}\n{traceback.format_exc()}",
                message="Import failed.",
            )

    t = threading.Thread(target=_worker, daemon=True)
    t.start()
    return op_id


def import_attendance_with_progress(users, badge_to_emp, op_id):
    """Like import_attendance but emits progress updates to the op."""

    def cb(idx, total, emp, att_created, act_created):
        # Progress: scale from 35% to 95% across users
        pct = 35 + int(60 * idx / max(total, 1))
        _update(
            op_id,
            progress=pct,
            message=f"Importing attendance {idx}/{total}: {emp.get_full_name()} (att={att_created}, act={act_created})",
        )

    return _bulk_import_attendance(users, badge_to_emp, progress_cb=cb)
