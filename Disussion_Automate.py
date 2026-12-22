"""
=============================================================================
EDGEWOOD COLLEGE - DISCUSSION BOARD AUDIT TOOL (BUSINESS TRACKER)
Enhanced Canvas API Automation with Dynamic TA Mapping, 24-Hour SLA Validation,
Nested Threaded Replies Support, Multi-Tab Output, and Google Sheets Sync.
=============================================================================
"""

import os
import sys
import re
import time
import requests
from requests.adapters import HTTPAdapter
from datetime import datetime, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed
import sheets_helper

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ──────────────────────────────────────────────────────────────────
#  CONFIG & CONSTANTS
# ──────────────────────────────────────────────────────────────────

API_URL      = os.getenv("CANVAS_API_URL", "https://edgewood.instructure.com/api/v1")
ACCESS_TOKEN = os.getenv("CANVAS_ACCESS_TOKEN")

HEADERS = {
    "Authorization": f"Bearer {ACCESS_TOKEN}",
    "Accept"       : "application/json"
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)
_ADAPTER = HTTPAdapter(pool_connections=20, pool_maxsize=20)
SESSION.mount("https://", _ADAPTER)
SESSION.mount("http://", _ADAPTER)
SCRIPT_DIR   = os.path.dirname(os.path.abspath(__file__))


def _canvas_get(url, params=None, timeout=25, retries=2):
    """Execute a Canvas GET request with retry handling for transient 429/5xx/network errors."""
    last_err = None
    for attempt in range(retries + 1):
        try:
            r = SESSION.get(url, params=params, timeout=timeout)
            if r.status_code == 429 and attempt < retries:
                retry_after = float(r.headers.get("Retry-After", 1.5) or 1.5)
                time.sleep(min(retry_after, 5.0))
                continue
            if r.status_code >= 500 and attempt < retries:
                time.sleep(0.8 * (attempt + 1))
                continue
            return r
        except requests.exceptions.RequestException as e:
            last_err = e
            if attempt < retries:
                time.sleep(0.8 * (attempt + 1))
                continue
            raise
    if last_err:
        raise last_err
    return None


def extract_all_replies(replies_list):
    """Recursively extracts all replies including nested threaded replies."""
    flat = []
    if not replies_list:
        return flat
    for r in replies_list:
        flat.append(r)
        if r.get("replies"):
            flat.extend(extract_all_replies(r.get("replies")))
    return flat


def normalize_exclusion_text(text):
    """Normalize module/topic text for resilient case-insensitive matching."""
    if not text:
        return ""
    s = str(text)
    s = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', s)
    s = s.replace('\u00a0', ' ')
    s = s.replace('\u2018', "'").replace('\u2019', "'")
    s = s.replace('\u201c', '"').replace('\u201d', '"')
    s = s.replace('\u2013', '-').replace('\u2014', '-')
    return re.sub(r'\s+', ' ', s).strip().lower()


def parse_excluded_modules(raw_input):
    """Parse list or comma/newline-separated module/topic names, trimming & deduplicating."""
    if not raw_input:
        return []
    if isinstance(raw_input, (list, tuple, set)):
        candidates = []
        for item in raw_input:
            if item is None:
                continue
            candidates.extend(re.split(r'[,\r\n]+', str(item)))
    else:
        candidates = re.split(r'[,\r\n]+', str(raw_input))

    cleaned = []
    seen = set()
    for c in candidates:
        display = re.sub(r'[\u200b\u200c\u200d\ufeff]', '', c).replace('\u00a0', ' ')
        display = re.sub(r'\s+', ' ', display).strip()
        if len(display) >= 2 and display[0] == display[-1] and display[0] in ('"', "'") and display[0] not in display[1:-1]:
            display = display[1:-1].strip()
        if not display:
            continue
        norm = normalize_exclusion_text(display)
        if not norm or norm in seen:
            continue
        seen.add(norm)
        cleaned.append(display)
    return cleaned


def match_excluded_module(topic_title, module_names, excluded_map):
    """Return the matched excluded label if topic title or any parent module name matches, else None."""
    if not excluded_map:
        return None
    for candidate in list(module_names or []) + [topic_title]:
        norm = normalize_exclusion_text(candidate)
        if norm and norm in excluded_map:
            return excluded_map[norm]
    return None


# ──────────────────────────────────────────────────────────────────
#  CANVAS API HELPERS
# ──────────────────────────────────────────────────────────────────

def check_connection():
    """Verify Canvas API credentials."""
    if not ACCESS_TOKEN:
        print("\n  [!] ERROR: CANVAS_ACCESS_TOKEN is missing from .env")
        return False
    try:
        r = SESSION.get(f"{API_URL}/users/self", timeout=10)
        if r.status_code == 200:
            user = r.json()
            print(f"  Connected to Canvas as: {user.get('name', 'Unknown')} (ID: {user.get('id')})")
            return True
        elif r.status_code == 401:
            print("\n  [!] ERROR: Invalid or expired access token (401 Unauthorized).")
            return False
        else:
            print(f"\n  [!] Connection failed with HTTP {r.status_code}: {r.text[:200]}")
            return False
    except requests.exceptions.RequestException as e:
        print(f"\n  [!] Network error connecting to Canvas: {e}")
        return False


def find_course(sis_id):
    """Find course by SIS ID using targeted API search and dash/space variations."""
    target_clean = str(sis_id).strip()
    variations = [target_clean]
    if " " in target_clean:
        variations.append(target_clean.replace(" ", "-"))
    if "--" in target_clean:
        variations.append(target_clean.replace("--", "-"))

    # 1. Direct sis_course_id lookup
    for var in variations:
        url = f"{API_URL}/courses/sis_course_id:{var}"
        try:
            r = _canvas_get(url, timeout=15)
            if r is not None and r.status_code == 200:
                return r.json()
        except requests.exceptions.RequestException:
            pass

    # 2. Search query fallback
    url = f"{API_URL}/accounts/self/courses"
    params = {"search_term": target_clean, "per_page": 50}
    try:
        r = _canvas_get(url, params=params, timeout=15)
        if r is not None and r.status_code == 200:
            for c in r.json():
                if (c.get("sis_course_id") or "").strip().lower() == target_clean.lower():
                    return c
                if target_clean.lower() in (c.get("course_code") or "").strip().lower():
                    return c
    except requests.exceptions.RequestException:
        pass

    return None


def get_course_directory(course_id):
    """
    Single paginated API pass extracting:
      1. user_map        : {user_id: {"name", "email", "student_id"}}
      2. staff_ids       : set of user_ids with Teacher/TA/Designer enrollment
      3. active_students : {user_id: {"name", "email", "student_id"}} for active StudentEnrollment only
      4. canvas_ta_names : sorted list of unique active TaEnrollment display names
    """
    user_map = {}
    staff_ids = set()
    active_students = {}
    canvas_ta_set = set()
    staff_types = {"TaEnrollment", "TeacherEnrollment", "DesignerEnrollment"}

    url = f"{API_URL}/courses/{course_id}/users"
    params = {
        "per_page": 100,
        "include[]": ["email", "sis_user_id", "enrollments"],
        "enrollment_state[]": ["active", "invited", "completed", "inactive", "concluded"]
    }

    while url:
        try:
            r = _canvas_get(url, params=params, timeout=25)
            if r is None or r.status_code != 200:
                break
            for u in r.json():
                uid = u["id"]
                name = u.get("name") or u.get("sortable_name") or f"User#{uid}"
                email = (u.get("email") or u.get("login_id") or "").strip().lower()
                student_id = u.get("sis_user_id") or "N/A"
                user_map[uid] = {
                    "name": name,
                    "email": email,
                    "student_id": student_id
                }

                is_staff = False
                is_active_student = False
                is_active_ta = False

                for e in u.get("enrollments", []):
                    e_role = e.get("role")
                    e_type = e.get("type")
                    e_state = (e.get("enrollment_state") or "").lower()
                    if e_role in staff_types or e_type in staff_types:
                        is_staff = True
                        if (e_type == "TaEnrollment" or e_role == "TaEnrollment") and e_state == "active":
                            is_active_ta = True
                    if (e_type == "StudentEnrollment" or e_role == "StudentEnrollment") and e_state == "active":
                        is_active_student = True

                if is_staff:
                    staff_ids.add(uid)
                if is_active_ta and name.strip().lower() != "test student":
                    canvas_ta_set.add(name.strip())
                if is_active_student and not is_staff and name.strip().lower() != "test student":
                    active_students[uid] = {
                        "name": name,
                        "email": email,
                        "student_id": student_id
                    }

            url = None
            params = {}
            if "next" in r.links:
                url = r.links["next"]["url"]
        except requests.exceptions.RequestException:
            break

    return user_map, staff_ids, active_students, sorted(canvas_ta_set)


def get_course_users_with_emails(course_id):
    """Backward-compatible wrapper returning (user_map, staff_ids)."""
    user_map, staff_ids, _, _ = get_course_directory(course_id)
    return user_map, staff_ids


def get_discussion_topics(course_id):
    """Get all discussion topics for a course."""
    topics = []
    url    = f"{API_URL}/courses/{course_id}/discussion_topics"
    params = {"per_page": 50, "order_by": "recent_activity"}

    while url:
        try:
            r = _canvas_get(url, params=params, timeout=25)
            if r is None or r.status_code != 200:
                break
            topics.extend(r.json())
            url = r.links.get("next", {}).get("url")
            params = {}
        except requests.exceptions.RequestException:
            break

    return topics


def get_full_view(course_id, topic_id):
    """Get full topic view including nested replies."""
    url = f"{API_URL}/courses/{course_id}/discussion_topics/{topic_id}/view"
    try:
        r = _canvas_get(url, timeout=30)
        if r is not None and r.status_code == 200:
            data = r.json()
            participants = {p["id"]: p for p in data.get("participants", [])}
            view = data.get("view", [])
            return participants, view
    except requests.exceptions.RequestException:
        pass
    return {}, []


def get_group_topics(course_id, topic_id):
    """Get group sub-topic IDs for a group discussion topic."""
    group_topics = []
    url = f"{API_URL}/courses/{course_id}/discussion_topics/{topic_id}/group_topics"
    params = {"per_page": 50}
    while url:
        try:
            r = _canvas_get(url, params=params, timeout=25)
            if r is None or r.status_code != 200:
                break
            group_topics.extend(r.json())
            url = r.links.get("next", {}).get("url")
            params = {}
        except requests.exceptions.RequestException:
            break
    return group_topics


def get_course_modules(course_id):
    """Get all modules for a course."""
    modules = []
    url = f"{API_URL}/courses/{course_id}/modules"
    params = {"per_page": 50}

    while url:
        try:
            r = _canvas_get(url, params=params, timeout=25)
            if r is None or r.status_code != 200:
                break
            modules.extend(r.json())
            url = r.links.get("next", {}).get("url")
            params = {}
        except requests.exceptions.RequestException:
            break

    return modules


def get_module_items(course_id, module_id):
    """Get items in a module."""
    items = []
    url = f"{API_URL}/courses/{course_id}/modules/{module_id}/items"
    params = {"per_page": 50}

    while url:
        try:
            r = _canvas_get(url, params=params, timeout=25)
            if r is None or r.status_code != 200:
                break
            items.extend(r.json())
            url = r.links.get("next", {}).get("url")
            params = {}
        except requests.exceptions.RequestException:
            break

    return items


def find_module_for_discussion(course_id, topic_id):
    """Search modules to see which one contains this discussion topic."""
    modules = get_course_modules(course_id)
    for m in modules:
        items = get_module_items(course_id, m["id"])
        for item in items:
            if item.get("type") == "Discussion" and item.get("content_id") == topic_id:
                return m.get("name", "Unknown Module")
    return None


# ──────────────────────────────────────────────────────────────────
#  DATE & FORMATTING HELPERS
# ──────────────────────────────────────────────────────────────────

def parse_iso(iso_str):
    """Parse ISO datetime string to naive UTC datetime."""
    if not iso_str:
        return None
    try:
        s = iso_str.replace("Z", "+00:00")
        dt = datetime.fromisoformat(s)
        return dt.replace(tzinfo=None)
    except Exception:
        return None


def calculate_duration_hours(start_iso, end_iso):
    """Calculate duration between two timestamps in hours (1 decimal place)."""
    start = parse_iso(start_iso)
    end   = parse_iso(end_iso)
    if start and end and end >= start:
        return round((end - start).total_seconds() / 3600.0, 1)
    return None


def format_created_on(iso_str):
    """Format: '4/8/25, 10:54 PM'"""
    dt = parse_iso(iso_str)
    if not dt:
        return ""
    hour = dt.hour % 12 or 12
    am_pm = "AM" if dt.hour < 12 else "PM"
    year_short = str(dt.year)[-2:]
    return f"{dt.month}/{dt.day}/{year_short}, {hour}:{dt.minute:02d} {am_pm}"


def format_replied_on(iso_str):
    """Format: 'Apr 24, 2025 10:32 PM'"""
    dt = parse_iso(iso_str)
    if not dt:
        return ""
    months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
    month_str = months[dt.month - 1]
    hour = dt.hour % 12 or 12
    am_pm = "AM" if dt.hour < 12 else "PM"
    return f"{month_str} {dt.day}, {dt.year} {hour}:{dt.minute:02d} {am_pm}"


# ──────────────────────────────────────────────────────────────────
#  DATA PROCESSING
# ──────────────────────────────────────────────────────────────────

def get_cohort_and_course(sis_id, course_name_api):
    """Extract Cohort (e.g. UC5, UC6, UB1, UED5) and Course (e.g. BUS 940, BUS 501) from SIS ID or Course Name."""
    s_clean = str(sis_id).strip()

    # Cohort Extraction (Supports UC5, UC6, UB1, UED10, Cohort 6, etc.)
    cohort_match = re.search(r"(UC|UB|UED|COHORT|C)\s*(\d+)", s_clean, re.IGNORECASE)
    if not cohort_match and course_name_api:
        cohort_match = re.search(r"(UC|UB|UED|COHORT|C)\s*(\d+)", str(course_name_api), re.IGNORECASE)
    if cohort_match:
        prefix = cohort_match.group(1).upper()
        if prefix in ("COHORT", "C"):
            prefix = "UC"
        cohort = f"{prefix}{cohort_match.group(2)}"
    else:
        cohort = "N/A"

    # Course Code Extraction (e.g. BUS 940, BUS 501)
    course_match = re.search(r"([a-zA-Z]{3})[- _]?([0-9]{3})", s_clean)
    if course_match:
        course_code = f"{course_match.group(1).upper()} {course_match.group(2)}"
    else:
        clean_match = re.search(r"([a-zA-Z]{3})\s*([0-9]{3})", course_name_api)
        if clean_match:
            course_code = f"{clean_match.group(1).upper()} {clean_match.group(2)}"
        else:
            course_code = course_name_api

    return cohort, course_code


def collect_course_audit(course_id, sis_id, course_name_api, excluded_modules=None):
    """Collect discussion rows, active learner count, and mapped TAs for a single course shell."""
    cohort, course_code = get_cohort_and_course(sis_id, course_name_api)

    excluded_list = parse_excluded_modules(excluded_modules)
    excluded_map = {normalize_exclusion_text(m): m for m in excluded_list}
    excluded_topic_count = 0
    excluded_modules_matched = []
    excluded_matched_seen = set()

    # [PERF] Single paginated API call extracts user_map, staff_ids, active_students, and Canvas TAs
    user_map, staff_ids, active_students, canvas_ta_names = get_course_directory(course_id)
    active_learner_count = len(active_students)

    # Discover all TAs and their learner counts from Google Sheet ImportData_TA for this course
    ta_learner_counts = sheets_helper.get_course_ta_learner_counts(course_code)
    mapped_tas = sorted(ta_learner_counts.keys())

    print("  Fetching modules...")
    modules = get_course_modules(course_id)
    topic_modules_map = {}

    def fetch_items(m):
        items = get_module_items(course_id, m["id"])
        return m.get("name", "Unknown Module"), items

    if modules:
        with ThreadPoolExecutor(max_workers=5) as executor:
            futures = [executor.submit(fetch_items, m) for m in modules]
            for f in futures:
                mod_name, items = f.result()
                for item in items:
                    if item.get("type") == "Discussion":
                        cid = item.get("content_id")
                        if cid is not None:
                            mod_list = topic_modules_map.setdefault(cid, [])
                            if mod_name not in mod_list:
                                mod_list.append(mod_name)

    print("  Fetching discussion topics...")
    topics = get_discussion_topics(course_id)

    topics_to_audit = []
    for topic in topics:
        tid = topic["id"]
        t_title = topic.get("title", "Untitled Topic")
        t_mods = topic_modules_map.get(tid, [])
        matched_ex = match_excluded_module(t_title, t_mods, excluded_map)
        if matched_ex:
            excluded_topic_count += 1
            if matched_ex not in excluded_matched_seen:
                excluded_matched_seen.add(matched_ex)
                excluded_modules_matched.append(matched_ex)
            print(f"  [i] Excluding module/topic (matched '{matched_ex}'): {t_title}")
            continue
        topics_to_audit.append(topic)

    # Fetch full topic views (and group sub-topics if applicable) in parallel
    def _fetch_topic_view(topic):
        tid = topic["id"]
        participants, view = get_full_view(course_id, tid)
        if topic.get("group_category_id"):
            for gt in get_group_topics(course_id, tid):
                g_participants, g_view = get_full_view(course_id, gt["id"])
                if g_participants:
                    participants.update(g_participants)
                if g_view:
                    view.extend(g_view)
        return tid, participants, view

    topic_views = {}
    if topics_to_audit:
        with ThreadPoolExecutor(max_workers=8) as executor:
            futures = {executor.submit(_fetch_topic_view, t): t["id"] for t in topics_to_audit}
            for fut in as_completed(futures):
                tid, participants, view = fut.result()
                topic_views[tid] = (participants, view)

    all_ta_emails = sheets_helper.get_all_ta_emails()
    flat_rows = []
    seen_query_keys = set()

    for topic in topics_to_audit:
        topic_id = topic["id"]
        topic_title = topic.get("title", "Untitled Topic")
        topic_mods = topic_modules_map.get(topic_id, [])
        topic_module_name = topic_mods[0] if topic_mods else None

        # Check if topic was created by a student/learner
        topic_author = topic.get("user_name") or (topic.get("author") or {}).get("display_name")
        topic_author_id = (topic.get("author") or {}).get("id") or topic.get("user_id")

        topic_author_info = user_map.get(topic_author_id, {})
        topic_author_name = topic_author_info.get("name") or topic_author or f"User#{topic_author_id}"
        topic_author_email = (topic_author_info.get("email") or "").strip().lower()

        is_student_created = False
        if topic_author_id and topic_author_id not in staff_ids:
            is_student_created = True

        participants, view = topic_views.get(topic_id, ({}, []))

        if is_student_created:
            # ────────────────────────────────────────────────────────
            # MODE A: Student-created Discussion Topic
            # ────────────────────────────────────────────────────────
            if not topic_author_name or topic_author_name.strip() in ("", "N/A", "Unknown", "User#None", "(No student posts yet)"):
                continue

            q_key = ("topic", topic_id)
            if q_key in seen_query_keys:
                continue
            seen_query_keys.add(q_key)

            created_on = format_created_on(topic.get("created_at"))

            # Evaluate replies for Mode A
            assigned_info = sheets_helper.get_assigned_ta(course_code, topic_author_email, topic_author_info.get("student_id"))
            assigned_ta_email = assigned_info["ta_email"].lower().strip() if (assigned_info and assigned_info.get("ta_email")) else None
            assigned_ta_name = assigned_info["ta_name"].strip() if (assigned_info and assigned_info.get("ta_name")) else None

            assigned_ta_replies = []
            other_ta_replies = []

            for r in extract_all_replies(view):
                rid      = r.get("user_id")
                r_p_info = participants.get(rid, {})
                r_u_info = user_map.get(rid, {})
                r_name   = r_u_info.get("name") or r_p_info.get("display_name") or f"User#{rid}"
                r_email  = (r_u_info.get("email") or r_p_info.get("email") or "").strip().lower()
                r_time   = r.get("created_at", "")

                reply_details = {
                    "name": r_name,
                    "email": r_email,
                    "time": r_time
                }

                if assigned_ta_email and r_email == assigned_ta_email:
                    assigned_ta_replies.append(reply_details)
                elif r_email in all_ta_emails:
                    other_ta_replies.append(reply_details)
                elif rid in staff_ids:
                    other_ta_replies.append(reply_details)

            raw_created_on = topic.get("created_at")

            # Business Tracker SLA threshold is 24 hours
            if assigned_info:
                if assigned_ta_replies:
                    sorted_rep = sorted(assigned_ta_replies, key=lambda x: x["time"])
                    raw_replied_on = sorted_rep[0]["time"]
                    first_responder = assigned_ta_name or sorted_rep[0]["name"]
                    replied_on = format_replied_on(raw_replied_on)
                    replied = "Yes"
                    duration = calculate_duration_hours(raw_created_on, raw_replied_on)
                    sla_status = "Delayed Response" if (duration is not None and duration > 24) else "On Time Response"
                elif other_ta_replies:
                    sorted_rep = sorted(other_ta_replies, key=lambda x: x["time"])
                    raw_replied_on = sorted_rep[0]["time"]
                    other_name = sorted_rep[0]["name"]
                    first_responder = f"{other_name} (Other TA)"
                    replied_on = format_replied_on(raw_replied_on)
                    replied = "Yes (Replied by another TA)"
                    duration = calculate_duration_hours(raw_created_on, raw_replied_on)
                    sla_status = "Delayed Response (Other TA)" if (duration is not None and duration > 24) else "On Time Response (Other TA)"
                else:
                    replied = "No"
                    replied_on = ""
                    duration = ""
                    sla_status = "Pending Response"
                    first_responder = ""
            else:
                # No TA assigned to learner in ImportData_TA
                if assigned_ta_replies or other_ta_replies:
                    sorted_rep = sorted(assigned_ta_replies or other_ta_replies, key=lambda x: x["time"])
                    raw_replied_on = sorted_rep[0]["time"]
                    first_responder = f"{sorted_rep[0]['name']} (Unassigned)"
                    replied_on = format_replied_on(raw_replied_on)
                    replied = "Yes (No TA Assigned)"
                    duration = calculate_duration_hours(raw_created_on, raw_replied_on)
                    sla_status = "Delayed Response" if (duration is not None and duration > 24) else "On Time Response"
                else:
                    replied = "No (No TA Assigned)"
                    replied_on = ""
                    duration = ""
                    sla_status = "Pending (No TA Assigned)"
                    first_responder = "Unassigned"

            flat_rows.append({
                "Cohort"            : cohort,
                "Course Name"       : course_code,
                "Topic"             : topic_title,
                "Learner Name"      : topic_author_name,
                "Student ID"        : topic_author_info.get("student_id", "N/A"),
                "Learner Email"     : topic_author_email,
                "Created On"        : created_on,
                "Replied"           : replied,
                "Replied On"        : replied_on,
                "Duration (Hours)"  : duration if duration is not None else "",
                "SLA Status"        : sla_status,
                "First Responder"   : first_responder,
                "Assigned TA (Needs to Reply)" : assigned_ta_name or "Unassigned",
                "Assigned TA Email": assigned_ta_email or ""
            })

        else:
            # ────────────────────────────────────────────────────────
            # MODE B: Instructor/Staff-created Discussion Topic
            # ────────────────────────────────────────────────────────
            if not view:
                continue

            for entry in view:
                if entry.get("deleted") or (entry.get("message") is None and not entry.get("replies")):
                    continue

                uid = entry.get("user_id")

                # Filter out instructor/staff top-level posts
                if not uid or uid in staff_ids:
                    continue

                u_info = user_map.get(uid, {})
                p_info = participants.get(uid, {})
                l_name = u_info.get("name") or p_info.get("display_name") or f"User#{uid}"
                l_email = (u_info.get("email") or p_info.get("email") or "").strip().lower()
                l_sid = u_info.get("student_id", "N/A")

                if not l_name or l_name.strip() in ("", "N/A", "Unknown", "User#None", "(No student posts yet)"):
                    continue

                entry_id = entry.get("id")
                q_key = ("entry", entry_id) if entry_id else ("entry_fallback", topic_id, uid, entry.get("created_at"))
                if q_key in seen_query_keys:
                    continue
                seen_query_keys.add(q_key)

                raw_created = entry.get("created_at")
                created_on = format_created_on(raw_created)

                # Recursive extraction captures all nested threaded replies
                raw_replies = extract_all_replies(entry.get("replies", []))

                assigned_info = sheets_helper.get_assigned_ta(course_code, l_email, l_sid)
                assigned_ta_email = assigned_info["ta_email"].lower().strip() if (assigned_info and assigned_info.get("ta_email")) else None
                assigned_ta_name = assigned_info["ta_name"].strip() if (assigned_info and assigned_info.get("ta_name")) else None

                assigned_ta_replies = []
                other_ta_replies = []

                for rp in raw_replies:
                    rid = rp.get("user_id")
                    ru_info = user_map.get(rid, {})
                    rp_p_info = participants.get(rid, {})
                    rp_name = ru_info.get("name") or rp_p_info.get("display_name") or f"User#{rid}"
                    rp_email = (ru_info.get("email") or rp_p_info.get("email") or "").strip().lower()

                    rep_det = {"name": rp_name, "email": rp_email, "time": rp.get("created_at")}
                    if assigned_ta_email and rp_email == assigned_ta_email:
                        assigned_ta_replies.append(rep_det)
                    elif rp_email in all_ta_emails:
                        other_ta_replies.append(rep_det)
                    elif rid in staff_ids:
                        other_ta_replies.append(rep_det)

                # Business Tracker SLA threshold is 24 hours
                if assigned_info:
                    if assigned_ta_replies:
                        sorted_rep = sorted(assigned_ta_replies, key=lambda x: x["time"])
                        raw_replied = sorted_rep[0]["time"]
                        first_responder = assigned_ta_name or sorted_rep[0]["name"]
                        replied_on = format_replied_on(raw_replied)
                        replied = "Yes"
                        duration = calculate_duration_hours(raw_created, raw_replied)
                        sla_status = "Delayed Response" if (duration is not None and duration > 24) else "On Time Response"
                    elif other_ta_replies:
                        sorted_rep = sorted(other_ta_replies, key=lambda x: x["time"])
                        raw_replied = sorted_rep[0]["time"]
                        other_name = sorted_rep[0]["name"]
                        first_responder = f"{other_name} (Other TA)"
                        replied_on = format_replied_on(raw_replied)
                        replied = "Yes (Replied by another TA)"
                        duration = calculate_duration_hours(raw_created, raw_replied)
                        sla_status = "Delayed Response (Other TA)" if (duration is not None and duration > 24) else "On Time Response (Other TA)"
                    else:
                        replied = "No"
                        replied_on = ""
                        duration = ""
                        sla_status = "Pending Response"
                        first_responder = ""
                else:
                    if assigned_ta_replies or other_ta_replies:
                        sorted_rep = sorted(assigned_ta_replies or other_ta_replies, key=lambda x: x["time"])
                        raw_replied = sorted_rep[0]["time"]
                        first_responder = f"{sorted_rep[0]['name']} (Unassigned)"
                        replied_on = format_replied_on(raw_replied)
                        replied = "Yes (No TA Assigned)"
                        duration = calculate_duration_hours(raw_created, raw_replied)
                        sla_status = "Delayed Response" if (duration is not None and duration > 24) else "On Time Response"
                    else:
                        replied = "No (No TA Assigned)"
                        replied_on = ""
                        duration = ""
                        sla_status = "Pending (No TA Assigned)"
                        first_responder = "Unassigned"

                flat_rows.append({
                    "Cohort"            : cohort,
                    "Course Name"       : course_code,
                    "Topic"             : topic_title,
                    "Learner Name"      : l_name,
                    "Student ID"        : l_sid,
                    "Learner Email"     : l_email,
                    "Created On"        : created_on,
                    "Replied"           : replied,
                    "Replied On"        : replied_on,
                    "Duration (Hours)"  : duration if duration is not None else "",
                    "SLA Status"        : sla_status,
                    "First Responder"   : first_responder,
                    "Assigned TA (Needs to Reply)" : assigned_ta_name or "Unassigned",
                    "Assigned TA Email": assigned_ta_email or ""
                })

    return {
        "flat_rows": flat_rows,
        "active_learner_count": active_learner_count,
        "mapped_tas": mapped_tas,
        "ta_learner_counts": ta_learner_counts,
        "canvas_ta_names": canvas_ta_names,
        "excluded_topic_count": excluded_topic_count,
        "excluded_modules_matched": excluded_modules_matched
    }


def collect_consolidated_rows(course_id, sis_id, course_name_api, excluded_modules=None):
    """Backward-compatible wrapper returning only flat_rows."""
    return collect_course_audit(course_id, sis_id, course_name_api, excluded_modules=excluded_modules)["flat_rows"]



# ──────────────────────────────────────────────────────────────────
#  EXCEL SHEET BUILDER
# ──────────────────────────────────────────────────────────────────

C_HDR_BG   = "1F3864"   # dark navy
C_HDR_FG   = "FFFFFF"   # white
C_TITLE_BG = "2E75B6"   # slate blue
C_YES_BG   = "E2EFDA"   # soft green
C_YES_FG   = "375623"
C_NO_BG    = "FCE4D6"   # soft pink
C_NO_FG    = "C00000"
C_ALT_BG   = "F9FBFD"   # very light blue alternate
C_BORDER   = "D9D9D9"

_SIDE           = Side(border_style="thin", color=C_BORDER)
CACHED_BORDER   = Border(left=_SIDE, right=_SIDE, top=_SIDE, bottom=_SIDE)
CACHED_HDR_FONT = Font(bold=True, color=C_HDR_FG, size=10)
CACHED_HDR_FILL = PatternFill("solid", fgColor=C_HDR_BG)
CACHED_HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

_FILL_CACHE = {}
_FONT_CACHE = {}
_ALIGN_CACHE = {}

def _get_fill(color):
    if color not in _FILL_CACHE:
        _FILL_CACHE[color] = PatternFill("solid", fgColor=color)
    return _FILL_CACHE[color]

def _get_font(bold, color, size=10):
    key = (bold, color, size)
    if key not in _FONT_CACHE:
        _FONT_CACHE[key] = Font(bold=bold, color=color, size=size)
    return _FONT_CACHE[key]

def _get_align(horizontal, vertical="center", wrap=True):
    key = (horizontal, vertical, wrap)
    if key not in _ALIGN_CACHE:
        _ALIGN_CACHE[key] = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap)
    return _ALIGN_CACHE[key]

def thin_border():
    return CACHED_BORDER


def _unique_sheet_title(wb, sis_id):
    """Sanitize and deduplicate worksheet title within Excel's 31-char limit."""
    clean_title = re.sub(r'[:\\\/\?\*\[\]]', '_', str(sis_id))
    safe_title = clean_title[:31] or "Course"
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1 and wb.active.title == "Sheet":
        return safe_title
    candidate = safe_title
    idx = 2
    while candidate in wb.sheetnames:
        suffix = f"_{idx}"
        candidate = f"{clean_title[:31 - len(suffix)]}{suffix}"
        idx += 1
    return candidate


def build_excel_sheet(wb, flat_rows, sis_id, course_name):
    safe_title = _unique_sheet_title(wb, sis_id)

    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1 and wb.active.title == "Sheet":
        ws = wb.active
        ws.title = safe_title
    else:
        ws = wb.create_sheet(title=safe_title)

    # ── Title Block ────────────────────────────────────────────────
    ws.merge_cells("A1:N1")
    t = ws["A1"]
    t.value     = f"EDGEWOOD DISCUSSION BOARD AUDIT  |  {course_name} ({sis_id})"
    t.font      = Font(bold=True, size=12, color=C_HDR_FG)
    t.fill      = PatternFill("solid", fgColor=C_TITLE_BG)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ── Summary Analysis Table (ABOVE LEARNER DETAILS TABLE) ─────────
    valid_rows = [r for r in flat_rows if r.get("Learner Name") and r["Learner Name"] not in ("(No student posts yet)", "N/A", "Unknown", "User#None")]
    unique_learners = len(set(r["Learner Name"] for r in valid_rows))
    total_queries   = len(valid_rows)
    total_replied   = len([r for r in valid_rows if str(r.get("Replied", "")).startswith("Yes") or "replied" in str(r.get("Replied", "")).lower()])
    pending_queries = len([r for r in valid_rows if str(r.get("Replied", "")).startswith("No")])
    durations       = [r["Duration (Hours)"] for r in valid_rows if isinstance(r.get("Duration (Hours)"), (int, float))]
    avg_course_time = round(sum(durations)/len(durations), 2) if durations else 0

    within_sla  = len([r for r in valid_rows if "On Time" in str(r.get("SLA Status", ""))])
    outside_sla = len([r for r in valid_rows if "Delayed" in str(r.get("SLA Status", ""))])

    # Pending queries average elapsed duration (hours) - Business Created On is UTC
    now_dt = datetime.now(timezone.utc).replace(tzinfo=None)
    pending_durs = []
    for r in valid_rows:
        if str(r.get("Replied", "")).startswith("No"):
            created_dt = sheets_helper.parse_date_string(r.get("Created On"))
            if created_dt:
                p_hrs = max(0.0, round((now_dt - created_dt).total_seconds() / 3600.0, 1))
                pending_durs.append(p_hrs)
    avg_pending_time = round(sum(pending_durs)/len(pending_durs), 2) if pending_durs else 0

    # TA Breakdown Calculation
    ta_stats = {}
    for r in valid_rows:
        assigned_ta = (r.get("Assigned TA (Needs to Reply)") or "").strip()
        first_resp  = (r.get("First Responder") or "").strip()
        sla_st      = str(r.get("SLA Status", "")).strip()
        rep_val     = str(r.get("Replied", "")).strip()
        dur_val     = r.get("Duration (Hours)")

        primary_ta = assigned_ta if (assigned_ta and assigned_ta != "Unassigned") else (first_resp or "Unassigned")
        if primary_ta not in ta_stats:
            ta_stats[primary_ta] = {"pending": 0, "replies": 0, "ontime": 0, "delayed": 0, "durs": []}

        if rep_val.startswith("No") or "Pending" in sla_st:
            ta_stats[primary_ta]["pending"] += 1
        else:
            resp_key = first_resp if first_resp else primary_ta
            if resp_key not in ta_stats:
                ta_stats[resp_key] = {"pending": 0, "replies": 0, "ontime": 0, "delayed": 0, "durs": []}
            ta_stats[resp_key]["replies"] += 1
            if "On Time" in sla_st:
                ta_stats[resp_key]["ontime"] += 1
            if "Delayed" in sla_st:
                ta_stats[resp_key]["delayed"] += 1
            if isinstance(dur_val, (int, float)):
                ta_stats[resp_key]["durs"].append(dur_val)

    # Table 1: Course Overview (Rows 3 to 6)
    sum_start = 3
    ws.merge_cells(f"A{sum_start}:F{sum_start}")
    sh1 = ws[f"A{sum_start}"]; sh1.value = "COURSE OVERVIEW"; sh1.font = Font(bold=True, color="FFFFFF"); sh1.fill = PatternFill("solid", fgColor="4472C4"); sh1.alignment = Alignment(horizontal="center")
    for col in range(1, 7): ws.cell(row=sum_start, column=col).border = thin_border()

    # Category Headers
    c_tp = ws.cell(row=sum_start+1, column=1, value="Total Post"); c_tp.font = Font(bold=True, color="FFFFFF"); c_tp.fill = PatternFill("solid", fgColor="1F3864"); c_tp.alignment = Alignment(horizontal="center"); c_tp.border = thin_border()
    ws.merge_cells(f"B{sum_start+1}:D{sum_start+1}")
    c_tr = ws.cell(row=sum_start+1, column=2, value="Total Response"); c_tr.font = Font(bold=True, color="375623"); c_tr.fill = PatternFill("solid", fgColor="E2EFDA"); c_tr.alignment = Alignment(horizontal="center")
    for col in range(2, 5): ws.cell(row=sum_start+1, column=col).border = thin_border()
    ws.merge_cells(f"E{sum_start+1}:F{sum_start+1}")
    c_pr = ws.cell(row=sum_start+1, column=5, value="Pending Response"); c_pr.font = Font(bold=True, color="C00000"); c_pr.fill = PatternFill("solid", fgColor="FCE4D6"); c_pr.alignment = Alignment(horizontal="center")
    for col in range(5, 7): ws.cell(row=sum_start+1, column=col).border = thin_border()

    # Sub-Headers
    sub_hdrs = ["Total Queries", "Within SLA", "Outside SLA", "Avg. Response HR", "Pending Count", "Avg"]
    for ci, h in enumerate(sub_hdrs, start=1):
        sc = ws.cell(row=sum_start+2, column=ci, value=h)
        sc.font = Font(bold=True, size=9); sc.fill = PatternFill("solid", fgColor="F2F2F2"); sc.alignment = Alignment(horizontal="center"); sc.border = thin_border()

    # Data Values
    data_vals = [total_queries, within_sla, outside_sla, avg_course_time, pending_queries, avg_pending_time]
    for ci, val in enumerate(data_vals, start=1):
        dc = ws.cell(row=sum_start+3, column=ci, value=val)
        dc.font = Font(bold=(ci==1 or ci==5)); dc.alignment = Alignment(horizontal="center"); dc.border = thin_border()

    # Row 7 is a spacer row
    ws.row_dimensions[7].height = 12

    # ── Column Headers for Learner Details Table (Row 8) ───────────
    hdr_row = 8
    headers = [
        "Cohort", "Course Name", "Topic", "Learner Name", "Student ID", "Learner Email", 
        "Created On", "Replied", "Replied On", "Duration (Hours)", "SLA Status", 
        "First Responder", "Assigned TA (Needs to Reply)", "Assigned TA Email"
    ]
    col_widths = [10, 15, 30, 20, 15, 25, 18, 10, 20, 15, 18, 20, 28, 30]

    for ci, (h, w) in enumerate(zip(headers, col_widths), start=1):
        cell           = ws.cell(row=hdr_row, column=ci, value=h)
        cell.font      = CACHED_HDR_FONT
        cell.fill      = CACHED_HDR_FILL
        cell.alignment = CACHED_HDR_ALIGN
        cell.border    = CACHED_BORDER
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.row_dimensions[hdr_row].height = 24

    # ── Data Row Injection (Row 9+) ────────────────────────────────
    if not flat_rows:
        ws.merge_cells("A9:N9")
        empty = ws["A9"]
        empty.value     = "No discussion boards or learner posts found in this course."
        empty.font      = Font(italic=True, color="808080")
        empty.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[9].height = 24
        last_row = 9
    else:
        for ri, r in enumerate(flat_rows, start=9):
            val_replied = str(r.get("Replied", "")).strip()
            val_sla     = str(r.get("SLA Status", "")).strip()
            is_yes      = val_replied == "Yes"
            is_no       = val_replied.startswith("No")
            is_other    = "Other TA" in val_replied or "Replied by another TA" in val_replied
            is_delayed  = "Delayed" in val_sla
            is_ontime   = "On Time" in val_sla
            alt_bg      = C_ALT_BG if ri % 2 == 0 else "FFFFFF"

            if is_other:
                replied_bg = "FFF2CC"
                replied_fg = "7F6000"
            elif is_yes:
                replied_bg = C_YES_BG
                replied_fg = C_YES_FG
            elif is_no:
                replied_bg = C_NO_BG
                replied_fg = C_NO_FG
            else:
                replied_bg = alt_bg
                replied_fg = "7F8C8D"

            sla_bg = alt_bg
            sla_fg = "000000"
            if is_delayed:
                sla_bg = "FFC7CE"; sla_fg = "9C0006"
            elif is_ontime:
                sla_bg = "C6EFCE"; sla_fg = "006100"

            row_cells = [
                (r["Cohort"],             "center", alt_bg, "000000", False),
                (r["Course Name"],        "center", alt_bg, "000000", False),
                (r["Topic"],              "left",   alt_bg, "000000", False),
                (r["Learner Name"],       "left",   alt_bg, "000000", False),
                (r["Student ID"],         "center", alt_bg, "000000", False),
                (r["Learner Email"],      "left",   alt_bg, "000000", False),
                (r["Created On"],         "center", alt_bg, "000000", False),
                (r["Replied"],            "center", replied_bg, replied_fg, True),
                (r["Replied On"],         "center", alt_bg, "000000", False),
                (r["Duration (Hours)"],   "center", alt_bg, "000000", False),
                (r["SLA Status"],         "center", sla_bg, sla_fg, True),
                (r["First Responder"],    "left",   alt_bg, "000000", True),
                (r.get("Assigned TA (Needs to Reply)", r.get("Replied By (Name)", "")),  "left",   alt_bg, "000000", False),
                (r.get("Assigned TA Email", r.get("Replied By (Email)", "")), "left",   alt_bg, "000000", False)
            ]

            for ci, (val, align, bg, fg, bold) in enumerate(row_cells, start=1):
                cell           = ws.cell(row=ri, column=ci, value=val)
                cell.font      = _get_font(bold, fg)
                cell.fill      = _get_fill(bg)
                cell.alignment = _get_align(align)
                cell.border    = CACHED_BORDER

            ws.row_dimensions[ri].height = 20
            last_row = ri

    # ── Table 2: TA Performance Breakdown (below learner rows) ─────
    ta_start = last_row + 2
    ws.merge_cells(f"A{ta_start}:G{ta_start}")
    sh2 = ws[f"A{ta_start}"]; sh2.value = "TA PERFORMANCE BREAKDOWN (TREND ANALYSIS)"; sh2.font = Font(bold=True, color="FFFFFF"); sh2.fill = PatternFill("solid", fgColor="C00000"); sh2.alignment = Alignment(horizontal="center")
    for col in range(1, 8): ws.cell(row=ta_start, column=col).border = thin_border()
    
    ta_hdrs = ["TA Name", "Pending Response", "Replies", "On-Time", "Delayed", "Avg Time (Hrs)", "SLA Violation %"]
    for ci, h in enumerate(ta_hdrs, start=1):
        c = ws.cell(row=ta_start+1, column=ci, value=h)
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9"); c.alignment = Alignment(horizontal="center"); c.border = thin_border()

    for i, (name, s) in enumerate(ta_stats.items(), start=2):
        avg_t = round(sum(s["durs"])/len(s["durs"]), 2) if s["durs"] else 0
        sla_v = round((s["delayed"]/s["replies"])*100, 1) if s["replies"] > 0 else 0
        
        cells = [
            (name, "left"),
            (s["pending"], "center"),
            (s["replies"], "center"),
            (s["ontime"], "center"),
            (s["delayed"], "center"),
            (avg_t, "center"),
            (f"{sla_v}%", "center")
        ]
        for ci, (v, a) in enumerate(cells, start=1):
            c = ws.cell(row=ta_start+i, column=ci, value=v)
            c.alignment = Alignment(horizontal=a); c.border = thin_border()

    ws.freeze_panes = "A9"


def build_summary_sheet(wb, course_summaries):
    """
    Build the consolidated 'Summary' tab at index 0 of the Excel workbook.
    Groups all queries strictly by the learner's Assigned TA per course shell.
    Includes searched courses even when Total Queries is 0.
    """
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws = wb.create_sheet(title="Summary", index=0)

    # Row 1: Title Block
    ws.merge_cells("A1:I1")
    t = ws["A1"]
    t.value     = "EDGEWOOD DISCUSSION BOARD AUDIT  |  CONSOLIDATED SUMMARY"
    t.font      = Font(bold=True, size=12, color=C_HDR_FG)
    t.fill      = PatternFill("solid", fgColor=C_TITLE_BG)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Row 2: Spacer
    ws.row_dimensions[2].height = 8

    # Row 3: Category / Group Headers
    ws.merge_cells("A3:B3")
    g_info = ws["A3"]
    g_info.value     = "Course & TA"
    g_info.font      = Font(bold=True, size=10, color="1F3864")
    g_info.fill      = PatternFill("solid", fgColor="D9E1F2")
    g_info.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("C3:D3")
    g_alloc = ws["C3"]
    g_alloc.value     = "Allocation List"
    g_alloc.font      = Font(bold=True, size=10, color="1F3864")
    g_alloc.fill      = PatternFill("solid", fgColor="D9E1F2")
    g_alloc.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("E3:G3")
    g_resp = ws["E3"]
    g_resp.value     = "Response"
    g_resp.font      = Font(bold=True, size=10, color="375623")
    g_resp.fill      = PatternFill("solid", fgColor="E2EFDA")
    g_resp.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("H3:I3")
    g_pend = ws["H3"]
    g_pend.value     = "Pending"
    g_pend.font      = Font(bold=True, size=10, color="C00000")
    g_pend.fill      = PatternFill("solid", fgColor="FCE4D6")
    g_pend.alignment = Alignment(horizontal="center", vertical="center")

    for col in range(1, 10):
        ws.cell(row=3, column=col).border = CACHED_BORDER
    ws.row_dimensions[3].height = 22

    # Row 4: Column Headers
    headers = [
        "Course", "TA", "Learner Count", "Total Queries",
        "Within SLA", "Outside SLA", "Avg Response Hr.",
        "Pending Count", "Avg Pending response Hr."
    ]
    col_widths = [30, 26, 15, 15, 13, 13, 18, 15, 24]
    for ci, (h, w) in enumerate(zip(headers, col_widths), start=1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font      = CACHED_HDR_FONT
        c.fill      = CACHED_HDR_FILL
        c.alignment = CACHED_HDR_ALIGN
        c.border    = CACHED_BORDER
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[4].height = 26

    now_dt = datetime.now(timezone.utc).replace(tzinfo=None)
    row_idx = 5

    grand_learners = 0
    grand_queries = 0
    grand_within = 0
    grand_outside = 0
    grand_pending = 0
    grand_resp_durs = []
    grand_pend_durs = []

    for c_idx, c_info in enumerate(course_summaries):
        sis_id = c_info.get("sis_id", "")
        flat_rows = c_info.get("flat_rows") or []
        mapped_tas = c_info.get("mapped_tas") or []
        canvas_tas = c_info.get("canvas_ta_names") or []
        ta_learner_counts = c_info.get("ta_learner_counts") or {}
        ta_counts_ci = {k.strip().lower(): int(v) for k, v in ta_learner_counts.items() if k and k.strip()}

        valid_rows = [
            r for r in flat_rows
            if r.get("Learner Name") and r["Learner Name"] not in ("(No student posts yet)", "N/A", "Unknown", "User#None", "")
        ]

        ta_buckets = {}
        for ta in list(ta_learner_counts.keys()) + list(mapped_tas):
            ta_clean = ta.strip()
            if ta_clean and ta_clean not in ta_buckets:
                ta_buckets[ta_clean] = {"within": 0, "outside": 0, "resp_durs": [], "pending": 0, "pend_durs": []}

        for r in valid_rows:
            assigned_ta = (r.get("Assigned TA (Needs to Reply)") or "").strip() or "Unassigned"
            if assigned_ta not in ta_buckets:
                ta_buckets[assigned_ta] = {"within": 0, "outside": 0, "resp_durs": [], "pending": 0, "pend_durs": []}

            b = ta_buckets[assigned_ta]
            rep_val = str(r.get("Replied", "")).strip()
            sla_st  = str(r.get("SLA Status", "")).strip()

            if rep_val.startswith("No") or "Pending" in sla_st:
                b["pending"] += 1
                created_dt = sheets_helper.parse_date_string(r.get("Created On"))
                if created_dt:
                    p_hrs = max(0.0, round((now_dt - created_dt).total_seconds() / 3600.0, 1))
                    b["pend_durs"].append(p_hrs)
                    grand_pend_durs.append(p_hrs)
            else:
                if "On Time" in sla_st:
                    b["within"] += 1
                elif "Delayed" in sla_st:
                    b["outside"] += 1
                dur_val = r.get("Duration (Hours)")
                if isinstance(dur_val, (int, float)):
                    b["resp_durs"].append(dur_val)
                    grand_resp_durs.append(dur_val)

        if not ta_buckets:
            fallback_tas = [t.strip() for t in canvas_tas if t.strip()] or ["Unassigned"]
            for ft in fallback_tas:
                ta_buckets[ft] = {"within": 0, "outside": 0, "resp_durs": [], "pending": 0, "pend_durs": []}

        course_bg = C_ALT_BG if c_idx % 2 == 1 else "FFFFFF"

        # Sort TAs alphabetically, keeping "Unassigned" last
        sorted_tas = sorted(ta_buckets.keys(), key=lambda x: (x == "Unassigned", x.lower()))

        for ta_name in sorted_tas:
            b = ta_buckets[ta_name]
            learner_count = ta_counts_ci.get(ta_name.strip().lower(), 0)
            total_q = b["within"] + b["outside"] + b["pending"]
            avg_resp = round(sum(b["resp_durs"]) / len(b["resp_durs"]), 2) if b["resp_durs"] else 0
            avg_pend = round(sum(b["pend_durs"]) / len(b["pend_durs"]), 2) if b["pend_durs"] else 0

            grand_learners += learner_count
            grand_queries  += total_q
            grand_within   += b["within"]
            grand_outside  += b["outside"]
            grand_pending  += b["pending"]

            out_bg = "FFC7CE" if b["outside"] > 0 else course_bg
            out_fg = "9C0006" if b["outside"] > 0 else "000000"
            pend_bg = C_NO_BG if b["pending"] > 0 else (C_YES_BG if total_q > 0 else course_bg)
            pend_fg = C_NO_FG if b["pending"] > 0 else (C_YES_FG if total_q > 0 else "000000")

            row_vals = [
                (sis_id,         "left",   course_bg, "000000", True),
                (ta_name,        "left",   course_bg, "000000", False),
                (learner_count,  "center", course_bg, "000000", False),
                (total_q,        "center", course_bg, "000000", True),
                (b["within"],    "center", course_bg, "375623" if b["within"] > 0 else "000000", b["within"] > 0),
                (b["outside"],   "center", out_bg,    out_fg,   b["outside"] > 0),
                (avg_resp,       "center", course_bg, "000000", False),
                (b["pending"],   "center", pend_bg,   pend_fg,  b["pending"] > 0),
                (avg_pend,       "center", course_bg, "000000", False),
            ]
            for ci, (val, align, bg, fg, bold) in enumerate(row_vals, start=1):
                cell = ws.cell(row=row_idx, column=ci, value=val)
                cell.font = _get_font(bold, fg)
                cell.fill = _get_fill(bg)
                cell.alignment = _get_align(align)
                cell.border = CACHED_BORDER
            ws.row_dimensions[row_idx].height = 20
            row_idx += 1

    # Grand Total Row
    grand_avg_resp = round(sum(grand_resp_durs) / len(grand_resp_durs), 2) if grand_resp_durs else 0
    grand_avg_pend = round(sum(grand_pend_durs) / len(grand_pend_durs), 2) if grand_pend_durs else 0
    total_vals = [
        ("TOTAL", "left"),
        (f"{len(course_summaries)} Course(s)", "left"),
        (grand_learners, "center"),
        (grand_queries, "center"),
        (grand_within, "center"),
        (grand_outside, "center"),
        (grand_avg_resp, "center"),
        (grand_pending, "center"),
        (grand_avg_pend, "center"),
    ]
    for ci, (val, align) in enumerate(total_vals, start=1):
        cell = ws.cell(row=row_idx, column=ci, value=val)
        cell.font = _get_font(True, "1F3864")
        cell.fill = _get_fill("D9E1F2")
        cell.alignment = _get_align(align)
        cell.border = CACHED_BORDER
    ws.row_dimensions[row_idx].height = 22

    ws.freeze_panes = "A5"
    return ws


# ──────────────────────────────────────────────────────────────────
#  MAIN RUNNER
# ──────────────────────────────────────────────────────────────────

def main():
    print("\n" + "="*65)
    print("  EDGEWOOD CANVAS -- ENHANCED DISCUSSION AUDIT (SLA + MULTI-TAB)")
    print("="*65)

    if not check_connection():
        sys.exit(1)

    if len(sys.argv) > 1:
        raw_input = " ".join(sys.argv[1:])
    else:
        print("\n  Enter Course SIS IDs (separated by space or comma):")
        print("  Example: BUS-940-UC6--Fall-2026, BUS-902-UC7--Fall-2026")
        raw_input = input("\n  > ").strip()

    if not raw_input:
        print("  [!] No SIS ID entered. Exiting.")
        sys.exit(1)

    if "," in raw_input:
        sis_ids = [s.strip() for s in raw_input.split(",") if s.strip()]
    else:
        sis_ids = [s.strip() for s in raw_input.split() if s.strip()]
    
    if not sis_ids:
        print("  [!] No valid SIS IDs found.")
        sys.exit(1)

    wb = openpyxl.Workbook()
    course_summaries = []

    for sis_id in sis_ids:
        print(f"\n" + "-"*50)
        print(f"  Processing Course: {sis_id} ...")
        
        course = find_course(sis_id)
        if not course:
            print(f"  [!] Course not found for: '{sis_id}'. Skipping.")
            continue

        course_id   = course["id"]
        course_name = course.get("name", "Unknown Course")
        print(f"  Found --> [{course_id}] {course_name}")

        audit_res = collect_course_audit(course_id, sis_id, course_name)
        flat_rows = audit_res["flat_rows"]

        build_excel_sheet(wb, flat_rows, sis_id, course_name)
        course_summaries.append({
            "sis_id": sis_id,
            "course_name": course_name,
            "active_learner_count": audit_res["active_learner_count"],
            "mapped_tas": audit_res["mapped_tas"],
            "ta_learner_counts": audit_res["ta_learner_counts"],
            "canvas_ta_names": audit_res["canvas_ta_names"],
            "flat_rows": flat_rows,
        })

    if not course_summaries:
        print("\n  [!] No courses were successfully processed. Excel not saved.")
        sys.exit(1)

    build_summary_sheet(wb, course_summaries)

    timestamp = datetime.now().strftime('%Y%m%d_%H%M')
    fname = os.path.join(SCRIPT_DIR, f"MultiCourse_Discussion_Audit_{timestamp}.xlsx")
    
    wb.save(fname)
    print(f"\n" + "="*65)
    print(f"  Excel saved --> {fname}")
    print(f"  Total Courses Processed: {len(course_summaries)}")
    print("  Done!\n")

    try:
        os.startfile(fname)
    except Exception:
        pass


if __name__ == "__main__":
    main()