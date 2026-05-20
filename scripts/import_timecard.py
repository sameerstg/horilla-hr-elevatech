"""
One-shot importer: loads users + attendance from a ZKTeco-style
"Time Card" Excel export into Horilla.

Excel layout (per user block):
    Row:  "First Name:<F> Last Name:<L> ID:<badge> Department:<d>"
    Row:  "Attendance Group", "Date", "Week", "Card Swiping Times", "Record"
    Rows: <group>, <DD-MM-YYYY>, <Weekday>, <count>, "HH:MM:SS;HH:MM:SS;..."

Session algorithm (ported from attendance-system/my-app/lib/pairSessions.ts):
    - Collect all swipes across all days, convert to epoch timestamps.
    - Sort globally by epoch.
    - Split into sessions whenever the gap between consecutive swipes > 8 hours.
    - First swipe = check-in, last swipe = check-out for each session.
    - Session is attributed to the date of its first swipe.
"""

import os
import re
import sys
from datetime import datetime, date, timedelta
from calendar import timegm

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

import django
os.environ.setdefault("DJANGO_SETTINGS_MODULE", "horilla.settings")
django.setup()

import warnings
warnings.filterwarnings("ignore", category=RuntimeWarning)

import openpyxl
from django.contrib.auth.models import User
from django.db import transaction
from django.utils import timezone as djtz

from base.models import Company, Department, JobPosition
from employee.models import Employee, EmployeeWorkInformation
from attendance.models import Attendance, AttendanceActivity, AttendanceLateComeEarlyOut, AttendanceOverTime


XLSX_PATH = (
    r"c:\Users\sameer.ahmed\Documents\attendance-system\my-app"
    r"\Time Card_2025-11-01_2026-04-30.xlsx"
)

COMPANY_NAME = "Elevatechsol"
DEFAULT_DEPT = "General"
APPVERT_DEPT = "APPVERTICES"
DEFAULT_JOB = "Employee"
MIN_HOURS = "08:00"
SESSION_GAP_SEC = 8 * 60 * 60  # 8 hours — same as pairSessions.ts


# ---------------------------------------------------------------------------
# Session pairing algorithm (mirrors pairSessions.ts : pairUserSessions)
# ---------------------------------------------------------------------------

def seconds_from_time(t):
    """HH:MM:SS -> total seconds."""
    parts = t.split(":")
    h, m, s = int(parts[0]), int(parts[1]), int(parts[2]) if len(parts) > 2 else 0
    return h * 3600 + m * 60 + s


def date_to_epoch(d):
    """date -> Unix timestamp at midnight UTC."""
    return timegm(d.timetuple())


def pair_user_sessions(raw_days):
    """
    raw_days: list of (date_obj, [time_strings]) sorted by date.

    Returns list of sessions: {
        'check_in_date': date, 'check_in': time,
        'check_out_date': date | None, 'check_out': time | None,
        'duration_sec': int, 'incomplete': bool,
        'attendance_date': date,   # always = check-in date
    }
    """
    # Build global sorted swipe list
    all_swipes = []  # (epoch, date_obj, time_str)
    for d, swipes in raw_days:
        base = date_to_epoch(d)
        seen = set()
        for t in swipes:
            t = t.strip()
            if not t or t in seen:
                continue
            seen.add(t)
            epoch = base + seconds_from_time(t)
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
            first_epoch, first_date, first_time = group[0]
            last_epoch, last_date, last_time = group[-1]
            incomplete = len(group) == 1
            sessions.append({
                "attendance_date": first_date,
                "check_in_date": first_date,
                "check_in": datetime.strptime(first_time, "%H:%M:%S").time(),
                "check_out_date": last_date if not incomplete else None,
                "check_out": datetime.strptime(last_time, "%H:%M:%S").time() if not incomplete else None,
                "duration_sec": 0 if incomplete else int(last_epoch - first_epoch),
                "incomplete": incomplete,
            })
        group_start = i

    return sessions


def sec_to_hhmm(seconds):
    h = seconds // 3600
    m = (seconds % 3600) // 60
    return f"{h:02d}:{m:02d}"


# ---------------------------------------------------------------------------
# Horilla base setup
# ---------------------------------------------------------------------------

def ensure_base():
    company, _ = Company.objects.get_or_create(
        company=COMPANY_NAME,
        address="HQ",
        defaults=dict(country="Pakistan", state="Sindh", city="Karachi", zip="74000", hq=True),
    )
    if not company.hq:
        company.hq = True
        company.save()

    depts = {}
    for name in (DEFAULT_DEPT, APPVERT_DEPT):
        d = Department.objects.filter(department=name).first()
        if d is None:
            d = Department(department=name)
            # Horilla's Department.save() passes kwargs to clean() — bypass it.
            super(Department, d).save()
        d.company_id.add(company)
        depts[name] = d

    jobs = {}
    for name, dept in depts.items():
        j = JobPosition.objects.filter(job_position=DEFAULT_JOB, department_id=dept).first()
        if j is None:
            j = JobPosition(job_position=DEFAULT_JOB, department_id=dept)
            j.save()
        j.company_id.add(company)
        jobs[name] = j

    return company, depts, jobs


# ---------------------------------------------------------------------------
# Excel parser
# ---------------------------------------------------------------------------

def parse_workbook():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True, read_only=True)
    ws = wb.active

    header_re = re.compile(
        r"First Name:(.*?) Last Name:(.*?) ID:(\S+) Department:(.*)"
    )

    users = []
    current = None
    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        first = row[0]
        if isinstance(first, str) and "First Name:" in first:
            m = header_re.match(first)
            if not m:
                continue
            current = {
                "first": m.group(1).strip(),
                "last": m.group(2).strip(),
                "badge": m.group(3).strip(),
                "dept_raw": m.group(4).strip(),
                "records": [],  # list of (date, [time_str])
            }
            users.append(current)
            continue

        if current is None:
            continue
        if first in (None, "Attendance Group"):
            continue

        date_val = row[1]
        record = row[4]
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

        swipe_strs = [s.strip() for s in str(record).split(";") if s.strip()]
        if swipe_strs:
            current["records"].append((dt, swipe_strs))

    return users


def map_dept(dept_raw, depts):
    return depts[APPVERT_DEPT] if "APPVERTICES" in dept_raw else depts[DEFAULT_DEPT]


def map_job(dept_raw, jobs):
    return jobs[APPVERT_DEPT] if "APPVERTICES" in dept_raw else jobs[DEFAULT_DEPT]


def make_contact(badge, existing_emails, existing_phones):
    email = f"emp{badge}@elevatechsol.local"
    i = 1
    while email in existing_emails:
        email = f"emp{badge}.{i}@elevatechsol.local"
        i += 1
    existing_emails.add(email)

    phone = f"03000{badge[-6:].rjust(6, '0')}"
    i = 1
    while phone in existing_phones:
        phone = f"03000{badge[-5:].rjust(5, '0')}{i}"
        i += 1
    existing_phones.add(phone)
    return email, phone


# ---------------------------------------------------------------------------
# Employee import
# ---------------------------------------------------------------------------

def import_employees(users, company, depts, jobs):
    existing_emails = set(Employee.objects.values_list("email", flat=True))
    existing_phones = set(Employee.objects.values_list("phone", flat=True))
    existing_badges = dict(
        Employee.objects.exclude(badge_id__isnull=True).values_list("badge_id", "id")
    )

    created = 0
    reused = 0
    badge_to_emp = {}
    for u in users:
        badge = u["badge"]
        if badge in existing_badges:
            emp = Employee.objects.get(id=existing_badges[badge])
            badge_to_emp[badge] = emp
            reused += 1
            continue

        email, phone = make_contact(badge, existing_emails, existing_phones)
        username = f"emp{badge}"
        suffix = 1
        while User.objects.filter(username=username).exists():
            suffix += 1
            username = f"emp{badge}_{suffix}"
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

        # Horilla auto-creates a blank EmployeeWorkInformation via signal; update it.
        work_info, _ = EmployeeWorkInformation.objects.get_or_create(employee_id=emp)
        work_info.department_id = map_dept(u["dept_raw"], depts)
        work_info.job_position_id = map_job(u["dept_raw"], jobs)
        work_info.company_id = company
        work_info.email = email
        work_info.mobile = phone
        work_info.date_joining = date(2025, 11, 1)
        work_info.save()
        badge_to_emp[badge] = emp
        created += 1

    return badge_to_emp, created, reused


# ---------------------------------------------------------------------------
# Attendance import (gap-based session algorithm)
# ---------------------------------------------------------------------------

def import_attendance(users, badge_to_emp):
    att_created = 0
    act_created = 0

    total = len(users)
    for idx, u in enumerate(users, 1):
        emp = badge_to_emp.get(u["badge"])
        if emp is None:
            continue
        if idx % 10 == 0:
            print(
                f"  [{idx}/{total}] {emp.get_full_name()} "
                f"— att={att_created} act={act_created}",
                flush=True,
            )

        sessions = pair_user_sessions(u["records"])

        # Group sessions by attendance_date
        from collections import defaultdict
        by_date = defaultdict(list)
        for s in sessions:
            by_date[s["attendance_date"]].append(s)

        for att_date, day_sessions in by_date.items():
            if Attendance.objects.filter(employee_id=emp, attendance_date=att_date).exists():
                continue

            # Overall check-in = first session's check-in
            # Overall check-out = last session's check-out
            day_sessions.sort(key=lambda s: s["check_in"])
            first_sess = day_sessions[0]
            last_complete = next(
                (s for s in reversed(day_sessions) if not s["incomplete"]), None
            )

            total_sec = sum(s["duration_sec"] for s in day_sessions)
            worked_str = sec_to_hhmm(total_sec)

            # AttendanceActivity — one row per session
            activities_buf = []
            for s in day_sessions:
                activities_buf.append(AttendanceActivity(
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
                ))
            AttendanceActivity.objects.bulk_create(activities_buf)
            act_created += len(activities_buf)

            Attendance.objects.create(
                employee_id=emp,
                attendance_date=att_date,
                attendance_clock_in_date=first_sess["check_in_date"],
                attendance_clock_in=first_sess["check_in"],
                attendance_clock_out_date=last_complete["check_out_date"] if last_complete else None,
                attendance_clock_out=last_complete["check_out"] if last_complete else None,
                attendance_worked_hour=worked_str,
                minimum_hour=MIN_HOURS,
                at_work_second=total_sec,
                attendance_validated=True,
            )
            att_created += 1

    return att_created, act_created


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    print(f"Loading {XLSX_PATH}", flush=True)
    with transaction.atomic():
        company, depts, jobs = ensure_base()
        print(f"Company: {company} | Depts: {list(depts)} | Jobs: {list(jobs)}", flush=True)

        users = parse_workbook()
        print(f"Parsed users: {len(users)}", flush=True)
        total_records = sum(len(u["records"]) for u in users)
        print(f"Parsed attendance day-rows: {total_records}", flush=True)

        # Clear previous attendance data so we can re-import cleanly
        att_count = Attendance.objects.count()
        act_count = AttendanceActivity.objects.count()
        if att_count or act_count:
            print(f"Clearing {att_count} attendance + {act_count} activity rows …", flush=True)
            AttendanceActivity.objects.all().delete()
            AttendanceLateComeEarlyOut.objects.all().delete()
            AttendanceOverTime.objects.all().delete()
            Attendance.objects.all().delete()

        badge_to_emp, created, reused = import_employees(users, company, depts, jobs)
        print(f"Employees created: {created}, reused: {reused}", flush=True)

        att_created, act_created = import_attendance(users, badge_to_emp)
        print(f"Attendance rows created: {att_created}", flush=True)
        print(f"AttendanceActivity rows created: {act_created}", flush=True)


if __name__ == "__main__":
    main()
