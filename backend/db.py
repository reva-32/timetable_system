import os
from pymongo import MongoClient
from dotenv import load_dotenv
from datetime import datetime
import certifi
from werkzeug.security import generate_password_hash, check_password_hash
from eligibility import (
    effective_teaching_years,
    normalize_role,
    normalize_year,
    department_allowed_years,
    department_matches,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))

MONGODB_URI = os.getenv("MONGODB_URI")
DB_NAME     = os.getenv("DB_NAME", "TimeTable")
try:
    MAX_DUTIES = max(1, int(os.getenv("MAX_DUTIES", "5")))
except (TypeError, ValueError):
    MAX_DUTIES = 5



client = None
db     = None


def format_date_to_standard(raw_date):
    """
    Format any date string, datetime object, or raw value to '%d-%b-%Y' (e.g., '26-Nov-2026').
    Returns 'TBD' if the date is invalid or empty.
    """
    if raw_date is None:
        return "TBD"
    
    if hasattr(raw_date, "strftime"):
        return raw_date.strftime("%d-%b-%Y")
        
    raw_str = str(raw_date).strip()
    if not raw_str or raw_str.upper() in ("NAN", "NONE", "TBD", ""):
        return "TBD"
        
    # If it's already in the correct format, return it
    try:
        datetime.strptime(raw_str, "%d-%b-%Y")
        return raw_str
    except ValueError:
        pass
        
    # Try parsing via pandas to_datetime
    try:
        import pandas as pd
        parsed = pd.to_datetime(raw_str, errors='coerce')
        if not pd.isna(parsed):
            return parsed.strftime("%d-%b-%Y")
    except Exception:
        pass
        
    return raw_str


def migrate_db_schema():
    """Migrate legacy flat 'duty_count' to structured 'duty_counts', and ensure other schema defaults exist."""
    try:
        database = get_db()
        faculty_col = database["teachers"]
        for f in faculty_col.find():
            update_fields = {}
            unset_fields = {}

            if "duty_counts" not in f:
                flat_count = f.get("duty_count", 0)
                role = f.get("role", "Junior")
                role_key = role.lower() if role.lower() in ["junior", "senior", "squad"] else "junior"
                update_fields["duty_counts"] = {
                    "squad": flat_count if role_key == "squad" else 0,
                    "junior": flat_count if role_key == "junior" else 0,
                    "senior": flat_count if role_key == "senior" else 0
                }
                if "duty_count" in f:
                    unset_fields["duty_count"] = ""

            if "has_served_high_role" not in f:
                update_fields["has_served_high_role"] = False

            if "last_role" not in f:
                update_fields["last_role"] = "N/A"

            # Normalize history dates to %d-%b-%Y
            history = f.get("history", [])
            history_changed = False
            new_history = []
            for h in history:
                exam_date = h.get("exam_date")
                if exam_date:
                    normalized = format_date_to_standard(exam_date)
                    if normalized != exam_date:
                        h["exam_date"] = normalized
                        history_changed = True
                new_history.append(h)
                
            if "history" not in f:
                update_fields["history"] = new_history
            elif history_changed:
                update_fields["history"] = new_history

            if "teacher_id" not in f and f.get("email"):
                update_fields["teacher_id"] = str(f["email"]).split("@")[0]
            if "email" not in f and f.get("teacher_id"):
                update_fields["email"] = f"{f['teacher_id']}@pict.edu"
            if "department" not in f:
                update_fields["department"] = "General"
            if "role" in f:
                normalized_role = normalize_role(f.get("role"))
                if normalized_role != f.get("role"):
                    update_fields["role"] = normalized_role
            # Department policy is authoritative.  Empty teaching_years must
            # never mean "no invigilation".  Legacy stringified year lists are
            # normalized back to real arrays so they keep narrowing the policy.
            raw_years = f.get("teaching_years")
            if not raw_years:
                update_fields["teaching_years"] = sorted(
                    department_allowed_years(update_fields.get("department", f.get("department")))
                )
            elif not isinstance(raw_years, list):
                normalized_years = sorted(effective_teaching_years({
                    "department": update_fields.get("department", f.get("department")),
                    "teaching_years": raw_years,
                }))
                update_fields["teaching_years"] = normalized_years or sorted(
                    department_allowed_years(update_fields.get("department", f.get("department")))
                )
            if "max_duties" not in f:
                update_fields["max_duties"] = MAX_DUTIES
            if "pinned_duties" not in f or not isinstance(f.get("pinned_duties"), list):
                update_fields["pinned_duties"] = []

            if update_fields or unset_fields:
                update_op = {}
                if update_fields:
                    update_op["$set"] = update_fields
                if unset_fields:
                    update_op["$unset"] = unset_fields
                faculty_col.update_one({"_id": f["_id"]}, update_op)

        # Normalize adjustments dates to %d-%b-%Y
        adjustments_col = database["adjustments"]
        for adj in adjustments_col.find():
            adj_changed = False
            adj_updates = {}
            for field in ["current_date", "new_date"]:
                val = adj.get(field)
                if val:
                    normalized = format_date_to_standard(val)
                    if normalized != val:
                        adj_updates[field] = normalized
                        adj_changed = True
            if adj_changed:
                adjustments_col.update_one({"_id": adj["_id"]}, {"$set": adj_updates})

        print("Schema migration complete: all legacy fields migrated and defaults set.")
    except Exception as e:
        print(f"Error during schema migration: {e}")

def get_db():
    global client, db

    if db is None:
        if not MONGODB_URI:
            raise RuntimeError(
                "MONGODB_URI is not set. "
                "Add it to your .env file: MONGODB_URI=mongodb+srv://..."
            )
        try:
            client = MongoClient(
    MONGODB_URI,
    tls=True,
    tlsCAFile=certifi.where(),
    serverSelectionTimeoutMS=10000
)
            new_db = client[DB_NAME]
            new_db.command("ping")
            db = new_db
            migrate_db_schema()
            new_db["teachers"].create_index("teacher_id", unique=True, sparse=True)
            new_db["teachers"].create_index("email", unique=True, sparse=True)
            new_db["adjustments"].create_index([("status", 1), ("created_at", -1)])
            new_db["timetables"].create_index([("department", 1), ("version", -1)])
            new_db["timetables"].create_index([("confirmed_at", -1)])
            new_db["assignments"].create_index([("timetable_id", 1), ("duty_id", 1)], unique=True, sparse=True)
            new_db["assignments"].create_index([("department", 1), ("active", 1)])
            new_db["assignments"].create_index([("teacher_id", 1), ("date", 1)])
            new_db["assignments"].create_index([("timetable_id", 1), ("role", 1)])
            new_db["swap_log"].create_index([("created_at", -1)])
            new_db["roster_snapshots"].create_index([("timetable_id", 1), ("roster_type", 1)], unique=True)
        except Exception:
            client = None
            db = None
            raise

    return db

def init_faculty(teachers_data):
    """
    Initialize or update faculty records in MongoDB.
    Called once per /generate request so new teachers from the Excel
    are always upserted before duty assignment.

    teachers_data: dict { teacher_id -> {name, role, preferred_slots, ...} }

    FIX: The original code used teacher_id as 'email' (a misnomer —
    the Teachers sheet uses IDs like T1, T2, not emails). We now store
    and look up by 'teacher_id' consistently. The 'email' field is kept
    for backward-compatibility with any existing documents.
    """
    database      = get_db()
    faculty_col   = database["teachers"]

    for t_id, t_info in teachers_data.items():
        existing = faculty_col.find_one({"teacher_id": t_id})
        if not existing:
            # Also check legacy documents keyed by email == t_id
            existing = faculty_col.find_one({"email": t_id})

        if not existing:
            teacher_email = f"{t_id}@pict.edu".lower()  # canonical email format
            department = t_info.get("department", "IT")
            faculty_col.insert_one({
                "teacher_id"          : t_id,
                "email"               : teacher_email,
                "name"                : t_info["name"],
                "role"                : normalize_role(t_info.get("role", "Junior")),
                "department"          : department,
                "teaching_years"      : sorted(department_allowed_years(department)),
                "max_duties"          : MAX_DUTIES,
                "pinned_duties"       : [],
                "has_served_high_role": False,
                "duty_counts"         : { "squad": 0, "junior": 0, "senior": 0 },
                "last_role"           : "N/A",
                "history"             : [],
                "password_hash"       : generate_password_hash(str(t_id).strip().lower()),
                "password_changed"    : False,
            })
        else:
            # Keep name/role in sync with Excel in case it was updated
            update_fields = {
                "teacher_id": t_id,
                "email"     : str(existing.get("email") or f"{t_id}@pict.edu").strip().lower(),
                "name"      : t_info["name"],
                "role"      : normalize_role(t_info.get("role", existing.get("role", "Junior"))),
            }
            if not existing.get("password_hash"):
                update_fields["password_hash"] = generate_password_hash(str(t_id).strip().lower())
            if not existing.get("teaching_years"):
                update_fields["teaching_years"] = sorted(
                    department_allowed_years(t_info.get("department", existing.get("department")))
                )
            if "max_duties" not in existing:
                update_fields["max_duties"] = MAX_DUTIES
            if "pinned_duties" not in existing or not isinstance(existing.get("pinned_duties"), list):
                update_fields["pinned_duties"] = []
            if "duty_counts" not in existing:
                flat_count = existing.get("duty_count", 0)
                role_val = str(update_fields.get("role") or "junior").strip().lower()
                role_key = role_val if role_val in ["junior", "senior", "squad"] else "junior"
                update_fields["duty_counts"] = {
                    "squad": flat_count if role_key == "squad" else 0,
                    "junior": flat_count if role_key == "junior" else 0,
                    "senior": flat_count if role_key == "senior" else 0
                }
            if "has_served_high_role" not in existing:
                update_fields["has_served_high_role"] = False
            faculty_col.update_one(
                {"_id": existing["_id"]},
                {"$set": update_fields}
            )


def _clean_pinned_duties(raw):
    cleaned = []
    if not isinstance(raw, list):
        return cleaned
    for item in raw:
        if not isinstance(item, dict) or not item.get("date") or item.get("slot") is None:
            continue
        cleaned.append({
            "date": format_date_to_standard(item.get("date")),
            "slot": str(item.get("slot")).strip(),
            "role": normalize_role(item.get("role") or "Junior"),
            "course_id": str(item.get("course_id") or "ALL"),
        })
    return cleaned


def set_teacher_eligibility(teacher_id, teaching_years, department=None,
                            max_duties=None, pinned_duties=None):
    """Coordinator-only update for MongoDB teacher eligibility and duty limits.

    An empty ``teaching_years`` list resets the teacher to the department
    policy instead of disabling invigilation.
    """
    database = get_db()
    teacher = database["teachers"].find_one({"teacher_id": teacher_id})
    if not teacher:
        return False

    effective_department = department if department is not None and str(department).strip() else teacher.get("department")
    normalized = []
    for value in teaching_years or []:
        v = normalize_year(value)
        if v in {"FY", "SY", "TY", "BTECH", "ALL"} and v not in normalized:
            normalized.append(v)
    if not normalized:
        normalized = sorted(department_allowed_years(effective_department))

    fields = {
        "teaching_years": normalized,
        "department": str(effective_department).strip() or teacher.get("department", "General"),
    }
    if max_duties is not None:
        try:
            value = int(max_duties)
        except (TypeError, ValueError):
            raise ValueError("max_duties must be an integer")
        if value < 1 or value > 60:
            raise ValueError("max_duties must be between 1 and 60")
        fields["max_duties"] = value
    if pinned_duties is not None:
        if not isinstance(pinned_duties, list):
            raise ValueError("pinned_duties must be a list")
        fields["pinned_duties"] = _clean_pinned_duties(pinned_duties)

    result = database["teachers"].update_one({"teacher_id": teacher_id}, {"$set": fields})
    return result.matched_count > 0


def get_priority_faculty():
    """Fetch faculty where has_served_high_role == False."""
    database = get_db()
    return list(database["teachers"].find({"has_served_high_role": False}))


def update_faculty_duty(teacher_id, role, date, slot_id, is_high_role=False, course_id=None, room_assigned=None, session=None, year=None, department=None):
    """
    Update faculty duty status after confirmation.

    FIX: Query by teacher_id OR email to handle both old and new documents.
    """
    database    = get_db()
    date = format_date_to_standard(date)
    role_val = str(role or "junior").strip().lower()
    role_key = role_val if role_val in ["junior", "senior", "squad"] else "junior"
    
    # Sensible defaults for room based on role if not provided
    if not room_assigned:
        if role == "Senior":
            room_assigned = "Control"
        elif role == "Squad":
            room_assigned = "Roaming"
        else:
            room_assigned = "TBD"

    update_data = {
        "$inc" : {f"duty_counts.{role_key}": 1},
        "$set" : {"last_role": role},
        "$push": {
            "history": {
                "slot_id": str(slot_id),
                "exam_date": date,
                "role_assigned": role,
                "course_id": course_id or "ALL",
                "year": year or "ALL",
                "department": department or "General",
                "room_assigned": room_assigned,
                "session": session or "TBD",
                "assigned_at": datetime.utcnow().isoformat() + "Z"
            }
        }
    }
    if is_high_role:
        update_data["$set"]["has_served_high_role"] = True

    # Query by teacher_id, numeric formats, and email
    query_filters = [
        {"teacher_id": str(teacher_id)},
        {"teacher_id": str(teacher_id).upper()},
        {"email": str(teacher_id).lower()},
        {"email": f"{teacher_id}@pict.edu".lower()}
    ]
    if str(teacher_id).isdigit():
        query_filters.append({"teacher_id": f"{int(teacher_id):03d}"})
        query_filters.append({"teacher_id": str(int(teacher_id))})

    database["teachers"].update_one({"$or": query_filters}, update_data)


def check_reset_fairness(department="IT"):
    """Restart the high-role fairness cycle when every eligible supervisor served.

    Only non-admin Senior/Squad teachers can ever receive a high-role duty, so
    they are the only teachers that may block (or trigger) a reset.  Counting
    Junior staff here would make the cycle impossible to finish.  A department
    with no matching supervisors never triggers a reset (``ALL`` selects all
    departments, it is not an empty department).
    """
    database = get_db()

    scope_all = str(department or "").strip().upper() in {"", "ALL", "*"}
    supervisors = []
    for doc in database["teachers"].find({"is_admin": {"$ne": True}}):
        if normalize_role(doc.get("role")) not in {"Senior", "Squad"}:
            continue
        if scope_all or department_matches(doc.get("department"), department):
            supervisors.append(doc)

    if not supervisors:
        return False
    if any(not doc.get("has_served_high_role", False) for doc in supervisors):
        return False

    database["teachers"].update_many(
        {"_id": {"$in": [doc["_id"] for doc in supervisors]}},
        {"$set": {
            "has_served_high_role": False,
            # Rebuilt history will only count high-role duties confirmed after
            # this boundary, so the reset survives the next publication.
            "fairness_cycle_started_at": datetime.utcnow().isoformat() + "Z",
        }},
    )
    return True


def get_all_faculty_status():
    """
    Fetch all faculty records as a dict keyed by teacher_id.
    Falls back to 'email' for documents that predate the teacher_id field.

    FIX: The original code always keyed by f["email"]. Since teacher IDs
    in the Teachers sheet are like T1/T2 (not emails), the lookup in
    app.py — faculty_status.get(a["teacher_id"], {}) — would always miss,
    causing every teacher to show last_role='N/A' and is_priority=False.
    We now key by teacher_id so the lookup works correctly.
    """
    database = get_db()
    result   = {}
    for f in database["teachers"].find():
        key          = f.get("teacher_id") or f.get("email", "")
        result[key]  = f
    return result


def update_password(email: str, new_password: str) -> bool:
    """
    Hash and store a new password for the teacher identified by email.
    Returns True if a matching document was found and updated, False otherwise.
    """
    database = get_db()
    new_hash = generate_password_hash(new_password)
    result = database["teachers"].update_one(
        {"email": email.strip().lower()},
        {"$set": {"password_hash": new_hash}}
    )
    return result.matched_count > 0


def ensure_coordinator():
    """
    Create the coordinator account from environment variables if it does not
    already exist. Existing coordinator passwords are not overwritten on every
    server restart.
    """
    coordinator_email = (os.getenv("COORDINATOR_EMAIL") or "").strip().lower()
    coordinator_password = os.getenv("COORDINATOR_PASSWORD") or ""

    if not coordinator_email or not coordinator_password:
        return False

    database = get_db()
    teachers = database["teachers"]
    existing = teachers.find_one({"email": coordinator_email})

    if existing:
        update = {"is_admin": True}
        if not existing.get("role"):
            update["role"] = "Coordinator"
        teachers.update_one({"_id": existing["_id"]}, {"$set": update})
        return True

    teacher_id = coordinator_email.split("@")[0].upper()
    teachers.insert_one({
        "teacher_id": teacher_id,
        "email": coordinator_email,
        "name": os.getenv("COORDINATOR_NAME", "Examination Coordinator"),
        "role": "Coordinator",
        "department": os.getenv("COORDINATOR_DEPARTMENT", "IT"),
        "is_admin": True,
        "has_served_high_role": True,
        "duty_counts": {"squad": 0, "junior": 0, "senior": 0},
        "last_role": "N/A",
        "history": [],
        "password_hash": generate_password_hash(coordinator_password),
        "password_changed": True,
    })
    return True


def get_all_teachers_from_db():
    """
    Fetch all active faculty records from MongoDB formatted for the scheduling pipeline.
    """
    database = get_db()
    teachers = {}
    for doc in database["teachers"].find({"is_admin": {"$ne": True}}):
        t_id = doc.get("teacher_id") or doc.get("email", "").split("@")[0].upper()
        raw_prefs = doc.get("preferred_slots") or []
        preferred_slots = set()
        if isinstance(raw_prefs, (list, set)):
            for p in raw_prefs:
                try:
                    preferred_slots.add(int(p))
                except (ValueError, TypeError):
                    preferred_slots.add(str(p))
        elif isinstance(raw_prefs, str):
            for p in raw_prefs.split(","):
                p_str = p.strip()
                if p_str:
                    try:
                        preferred_slots.add(int(p_str))
                    except ValueError:
                        preferred_slots.add(p_str)

        teachers[t_id] = {
            "id": t_id,
            "name": doc.get("name", f"Prof. {t_id}"),
            "role": normalize_role(doc.get("role", "Junior")),
            "department": doc.get("department", "General"),
            "teaching_years": effective_teaching_years(doc),
            "max_duties": int(doc.get("max_duties") or MAX_DUTIES),
            "pinned_duties": doc.get("pinned_duties") or [],
            "preferred_slots": preferred_slots
        }
    return teachers


def update_confirmed_timetable_swap(action_type, requester_id, current_date, current_slot, new_date, new_slot, swap_teacher_id=None, target_course="ALL", target_room="TBD", target_session="TBD"):
    """
    Atomically update the published/confirmed timetable document in MongoDB
    so that duty swaps/moves immediately reflect in both Coordinator view and downloads.
    """
    database = get_db()
    timetable_doc = database["timetables"].find_one({"cleared": {"$ne": True}}, sort=[("confirmed_at", -1)])
    if not timetable_doc:
        return False

    teacher_duties = timetable_doc.get("teacher_duties", [])
    req_doc = database["teachers"].find_one({"$or": [{"teacher_id": requester_id}, {"email": requester_id}]})
    req_id_str = req_doc.get("teacher_id", requester_id) if req_doc else requester_id
    req_name = req_doc.get("name", "Unknown") if req_doc else "Unknown"

    cur_date_norm = format_date_to_standard(current_date)
    new_date_norm = format_date_to_standard(new_date)
    cur_slot_str = str(current_slot)
    new_slot_str = str(new_slot)

    updated = False

    if action_type == "swap" and swap_teacher_id:
        partner_doc = database["teachers"].find_one({"$or": [{"teacher_id": swap_teacher_id}, {"email": swap_teacher_id}]})
        partner_id_str = partner_doc.get("teacher_id", swap_teacher_id) if partner_doc else swap_teacher_id
        partner_name = partner_doc.get("name", "Unknown") if partner_doc else "Unknown"

        idx1 = None
        idx2 = None

        for idx, d in enumerate(teacher_duties):
            d_id = str(d.get("teacher_id"))
            d_date = format_date_to_standard(d.get("date"))
            d_slot = str(d.get("slot"))

            if (d_id == req_id_str or d_id == requester_id) and d_date == cur_date_norm and d_slot == cur_slot_str:
                if idx1 is None:
                    idx1 = idx

            if (d_id == partner_id_str or d_id == swap_teacher_id) and d_date == new_date_norm and d_slot == new_slot_str:
                if idx2 is None:
                    idx2 = idx

        if idx1 is not None and idx2 is not None:
            # Swap faculty details in the active duties list
            teacher_duties[idx1]["teacher_id"] = partner_id_str
            teacher_duties[idx1]["teacher_name"] = partner_name
            teacher_duties[idx1]["last_role"] = partner_doc.get("last_role", "N/A") if partner_doc else "N/A"

            teacher_duties[idx2]["teacher_id"] = req_id_str
            teacher_duties[idx2]["teacher_name"] = req_name
            teacher_duties[idx2]["last_role"] = req_doc.get("last_role", "N/A") if req_doc else "N/A"
            updated = True
        elif idx1 is not None:
            # If partner's slot wasn't found in duties, update requester's slot with partner
            teacher_duties[idx1]["teacher_id"] = partner_id_str
            teacher_duties[idx1]["teacher_name"] = partner_name
            updated = True

    elif action_type == "move":
        for idx, d in enumerate(teacher_duties):
            d_id = str(d.get("teacher_id"))
            d_date = format_date_to_standard(d.get("date"))
            d_slot = str(d.get("slot"))

            if (d_id == req_id_str or d_id == requester_id) and d_date == cur_date_norm and d_slot == cur_slot_str:
                teacher_duties[idx]["date"] = new_date_norm
                teacher_duties[idx]["slot"] = int(new_slot) if str(new_slot).isdigit() else new_slot
                if target_session and target_session != "TBD":
                    teacher_duties[idx]["session"] = target_session
                if target_course and target_course != "ALL":
                    teacher_duties[idx]["course_id"] = target_course
                if target_room and target_room != "TBD":
                    teacher_duties[idx]["room_assigned"] = target_room
                updated = True
                break

    if updated:
        database["timetables"].update_one(
            {"_id": timetable_doc["_id"]},
            {"$set": {
                "teacher_duties": teacher_duties,
                "last_modified_at": datetime.utcnow().isoformat() + "Z"
            }}
        )

    return updated



if __name__ == "__main__":
    print("Testing get_db()...")

    try:
        database = get_db()
        print("Connected successfully!")
        print("Collections:", database.list_collection_names())
    except Exception as e:
        import traceback
        traceback.print_exc()   