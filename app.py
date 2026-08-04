import shutil
import sqlite3
import os
import csv
import calendar
import hmac
import json
import re
import secrets
import tempfile
import time
import uuid
from collections import OrderedDict
from datetime import datetime, timedelta, timezone
from flask import Flask, render_template, request, redirect, url_for, flash, session, make_response, send_file, jsonify, abort, g, has_request_context
from werkzeug.security import generate_password_hash
from sqlalchemy import or_, create_engine, func
import io
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from werkzeug.utils import secure_filename
from models import (
    db, BarangayID, Clearance, Indigency, GoodMoral, FirstJobSeeker,
    User, UserPermission, ActivityLog, CertificateTemplate, BarangayIDTemplate,
    Household, Resident
)
from auth import bp as auth_bp
from config import Config
from werkzeug.security import check_password_hash
from werkzeug.security import generate_password_hash



BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_DIR = os.path.join(BASE_DIR, "database")
DB_PATH = os.path.join(DB_DIR, "brgy.db")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
TEMPLATE_DB = os.path.join(BASE_DIR, "empty_template.db")
ID_PHOTO_DIR = os.path.join(BASE_DIR, "static", "uploads", "barangay_id")

os.makedirs(DB_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(ID_PHOTO_DIR, exist_ok=True)

ALLOWED_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
ALLOWED_IMAGE_MIMETYPES = {"image/png", "image/jpeg", "image/webp"}
MAX_IMAGE_BYTES = 5 * 1024 * 1024

DEFAULT_CERTIFICATE_CONTENT = {
    "clearance": {
        "title": "BARANGAY CLEARANCE",
        "body": (
            "TO WHOM IT MAY CONCERN:\n\n"
            "This is to certify that [RESIDENT_NAME], residing at [ADDRESS], is a bona fide resident "
            "of Barangay 632, Sta. Mesa, City of Manila.\n\n"
            "This clearance is issued upon the resident's request for [PURPOSE]."
        ),
    },
    "indigency": {
        "title": "CERTIFICATE OF INDIGENCY",
        "body": (
            "TO WHOM IT MAY CONCERN:\n\n"
            "This is to certify that [RESIDENT_NAME], residing at [ADDRESS], belongs to an indigent "
            "family in this barangay based on the available barangay records.\n\n"
            "This certification is issued upon request for [PURPOSE]."
        ),
    },
    "goodmoral": {
        "title": "CERTIFICATE OF GOOD MORAL CHARACTER",
        "body": (
            "TO WHOM IT MAY CONCERN:\n\n"
            "This is to certify that [RESIDENT_NAME], residing at [ADDRESS], is known in this barangay "
            "to be a person of good moral character and has no derogatory record on file.\n\n"
            "This certification is issued upon request for [PURPOSE]."
        ),
    },
    "firstjob": {
        "title": "FIRST TIME JOB SEEKER CERTIFICATION",
        "body": (
            "TO WHOM IT MAY CONCERN:\n\n"
            "This is to certify that [RESIDENT_NAME], residing at [ADDRESS], is a qualified first-time "
            "job seeker and a resident of this barangay.\n\n"
            "This certification is issued for [PURPOSE]."
        ),
    },
}

DEFAULT_ID_TEMPLATE = {
    "name": "Barangay 632 Resident ID",
    "municipality_logo": "images/manila_logo.png",
    "header_line": "Republic of the Philippines",
    "city_line": "City of Manila",
    "barangay_line": "BARANGAY 632",
    "id_title": "RESIDENT IDENTIFICATION CARD",
    "back_heading": "BARANGAY RESIDENT IDENTIFICATION",
    "back_text": (
        "This card certifies that the person whose name and photograph appear on the front is a "
        "registered resident of Barangay 632, Sta. Mesa, City of Manila. This card is non-transferable "
        "and must be presented upon request for barangay transactions."
    ),
    "emergency_text": "Barangay 632, Sta. Mesa, City of Manila",
    "footer_text": "If found, please return this card to Barangay 632. Alteration or unauthorized reproduction is prohibited.",
    "captain_name": "Punong Barangay",
}

# ---------------------------
# Utility helpers
# ---------------------------
INTERNAL_FORM_COLUMNS = {
    "id", "resident_id", "household_id", "created_at", "name",
    "receipt_number", "valid_until", "archived_at", "archived_by", "photo_path"
}

MODULES = OrderedDict([
    ("dashboard", "Dashboard"),
    ("residents", "Residents"),
    ("households", "Household"),
    ("barangay_clearance", "Barangay Clearance"),
    ("barangay_id", "Barangay ID"),
    ("certificate_indigency", "Certificate of Indigency"),
    ("good_moral", "Good Moral Character"),
    ("first_job_seeker", "First Time Job Seeker"),
    ("reports", "Reports"),
    ("activity_logs", "Activity Logs"),
    ("archive", "Archive"),
    ("backup_restore", "Backup & Restore"),
    ("user_management", "User Management"),
    ("certificate_templates", "Certificate Templates"),
    ("settings", "Settings"),
])

ADMIN_ONLY_MODULES = {
    "archive", "backup_restore", "user_management", "certificate_templates"
}

DEFAULT_STAFF_PERMISSIONS = {
    "dashboard", "residents", "households", "barangay_clearance",
    "barangay_id", "certificate_indigency", "good_moral",
    "first_job_seeker", "reports", "activity_logs", "settings"
}

DOCUMENT_MODEL_MAP = {
    "barangay_id": BarangayID,
    "clearance": Clearance,
    "indigency": Indigency,
    "goodmoral": GoodMoral,
    "firstjob": FirstJobSeeker,
}

DOCUMENT_MODULE_MAP = {
    "barangay_id": "barangay_id",
    "clearance": "barangay_clearance",
    "indigency": "certificate_indigency",
    "goodmoral": "good_moral",
    "firstjob": "first_job_seeker",
}

DOCUMENT_LABELS = {
    "barangay_id": "Barangay ID",
    "clearance": "Barangay Clearance",
    "indigency": "Certificate of Indigency",
    "goodmoral": "Good Moral Character",
    "firstjob": "First Time Job Seeker",
}

# Fields that must be supplied before a document can be saved.  Keep this
# server-side list as the source of truth; the HTML ``required`` attributes are
# only a convenience and can be bypassed by a direct request.
DOCUMENT_REQUIRED_FIELDS = {
    "barangay_id": (
        "first_name", "last_name", "gender", "address", "registered_voter",
        "birthday", "relationship_to_head", "date_issued", "purpose",
    ),
    "clearance": (
        "first_name", "last_name", "gender", "address", "birthday",
        "birthplace", "civil_status", "relationship_to_head", "date_issued",
        "purpose",
    ),
    "indigency": (
        "first_name", "last_name", "gender", "address",
        "relationship_to_head", "date_issued", "purpose",
    ),
    "goodmoral": (
        "first_name", "last_name", "address", "date_of_birth", "gender",
        "civil_status", "length_of_residency", "relationship_to_head",
        "date_issued", "purpose",
    ),
    "firstjob": (
        "first_name", "last_name", "gender", "address", "date_of_birth",
        "length_of_residency", "relationship_to_head", "date_issued",
    ),
}

FIELD_LABELS = {
    "first_name": "First Name",
    "middle_name": "Middle Name",
    "last_name": "Last Name",
    "suffix": "Suffix",
    "phone_number": "Phone Number",
    "address": "Address",
    "gender": "Gender",
    "registered_voter": "Registered Voter",
    "nonreg_proof": "Proof of Residency",
    "birthday": "Birthday",
    "date_of_birth": "Date of Birth",
    "birthplace": "Birthplace",
    "civil_status": "Civil Status",
    "length_of_residency": "Length of Residency",
    "relationship_to_head": "Relationship to Head",
    "date_issued": "Date Issued",
    "purpose": "Purpose",
}

MODEL_RTYPE_MAP = {
    BarangayID: "barangay_id",
    Clearance: "clearance",
    Indigency: "indigency",
    GoodMoral: "goodmoral",
    FirstJobSeeker: "firstjob",
}


def column_is_date(col):
    return "DATE" in str(col.type).upper() or col.type.__class__.__name__.lower().startswith("date")


def column_is_numeric(col):
    return col.type.__class__.__name__.lower() in ("integer", "bigint", "smallint", "numeric", "float", "decimal")


def selected_id_photo(files):
    """Prefer a camera capture, then an uploaded photo, while keeping photo optional."""
    for field_name in ("photo_camera", "photo_upload", "photo_file"):
        uploaded = files.get(field_name)
        if uploaded and uploaded.filename:
            return uploaded
    return None


def save_validated_image(uploaded, target_dir, static_subdirectory, label="Image"):
    if not uploaded or not uploaded.filename:
        return None

    safe_name = secure_filename(uploaded.filename)
    extension = os.path.splitext(safe_name)[1].lower()
    if extension not in ALLOWED_IMAGE_EXTENSIONS:
        raise ValueError(f"{label} must be PNG, JPG, JPEG, or WEBP.")
    if uploaded.mimetype and uploaded.mimetype.lower() not in ALLOWED_IMAGE_MIMETYPES:
        raise ValueError(f"{label} is not a supported image file.")

    uploaded.stream.seek(0, os.SEEK_END)
    file_size = uploaded.stream.tell()
    uploaded.stream.seek(0)
    if file_size <= 0:
        raise ValueError(f"{label} is empty.")
    if file_size > MAX_IMAGE_BYTES:
        raise ValueError(f"{label} must not exceed 5 MB.")

    header = uploaded.stream.read(16)
    uploaded.stream.seek(0)
    detected_extension = None
    if header.startswith(b"\x89PNG\r\n\x1a\n"):
        detected_extension = ".png"
    elif header.startswith(b"\xff\xd8\xff"):
        detected_extension = ".jpg"
    elif header.startswith(b"RIFF") and header[8:12] == b"WEBP":
        detected_extension = ".webp"
    expected_extensions = {
        ".png": {".png"},
        ".jpg": {".jpg", ".jpeg"},
        ".webp": {".webp"},
    }
    if detected_extension is None or extension not in expected_extensions[detected_extension]:
        raise ValueError(f"{label} content does not match a supported image format.")

    os.makedirs(target_dir, exist_ok=True)
    stored_name = f"{uuid.uuid4().hex}{extension}"
    uploaded.save(os.path.join(target_dir, stored_name))
    return f"{static_subdirectory}/{stored_name}"


def delete_static_upload(relative_path, allowed_subdirectory):
    if not relative_path or not relative_path.startswith(f"{allowed_subdirectory}/"):
        return
    static_root = os.path.realpath(os.path.join(BASE_DIR, "static"))
    absolute_path = os.path.realpath(os.path.join(static_root, relative_path))
    allowed_root = os.path.realpath(os.path.join(static_root, allowed_subdirectory))
    if os.path.commonpath([absolute_path, allowed_root]) == allowed_root and os.path.isfile(absolute_path):
        os.remove(absolute_path)


def safe_hex_color(value, default):
    value = (value or "").strip()
    return value.lower() if re.fullmatch(r"#[0-9a-fA-F]{6}", value) else default


def active_certificate_template():
    template = CertificateTemplate.query.filter_by(is_active=True).order_by(CertificateTemplate.id.desc()).first()
    if template is None:
        template = CertificateTemplate(
            name="Barangay 632 Default",
            municipality_logo="images/manila_logo.png",
            header_text="Republic of the Philippines\nCity of Manila\nBarangay 632, Sta. Mesa",
            footer_text="This document is issued upon the request of the named resident.",
            captain_name="Barangay Captain",
            watermark_text="BARANGAY 632",
            is_active=True,
        )
        db.session.add(template)
        db.session.flush()

    defaults = {
        "primary_color": "#0e2f8a",
        "accent_color": "#d3aa4f",
        "border_style": "double",
        "document_layout": "portrait",
    }
    for field_name, default_value in defaults.items():
        if getattr(template, field_name, None) is None:
            setattr(template, field_name, default_value)
    for rtype, content in DEFAULT_CERTIFICATE_CONTENT.items():
        title_field = f"{rtype if rtype != 'goodmoral' else 'good_moral'}_title"
        body_field = f"{rtype if rtype != 'goodmoral' else 'good_moral'}_body"
        if rtype == "firstjob":
            title_field, body_field = "first_job_title", "first_job_body"
        if not getattr(template, title_field, None):
            setattr(template, title_field, content["title"])
        if not getattr(template, body_field, None):
            setattr(template, body_field, content["body"])
    return template


def active_barangay_id_template():
    template = BarangayIDTemplate.query.filter_by(is_active=True).order_by(BarangayIDTemplate.id.desc()).first()
    if template is None:
        template = BarangayIDTemplate(is_active=True, **DEFAULT_ID_TEMPLATE)
        db.session.add(template)
        db.session.flush()
    for field_name, default_value in DEFAULT_ID_TEMPLATE.items():
        if getattr(template, field_name, None) is None:
            setattr(template, field_name, default_value)
    return template


def certificate_content(template, rtype, record):
    field_prefix = {"clearance": "clearance", "indigency": "indigency", "goodmoral": "good_moral", "firstjob": "first_job"}[rtype]
    fallback = DEFAULT_CERTIFICATE_CONTENT[rtype]
    title = getattr(template, f"{field_prefix}_title", None) or fallback["title"]
    body = getattr(template, f"{field_prefix}_body", None) or fallback["body"]

    def formatted_date(value):
        return value.strftime("%B %d, %Y") if value else "Not provided"

    replacements = {
        "[RESIDENT_NAME]": getattr(record, "full_name", None) or getattr(record, "name", None) or "Resident",
        "[ADDRESS]": getattr(record, "address", None) or "Barangay 632, Sta. Mesa, Manila",
        "[PURPOSE]": getattr(record, "purpose", None) or "lawful purposes",
        "[DATE_ISSUED]": formatted_date(getattr(record, "date_issued", None)),
        "[VALID_UNTIL]": formatted_date(getattr(record, "valid_until", None)),
        "[RECEIPT_NUMBER]": getattr(record, "receipt_number", None) or "Not provided",
        "[CAPTAIN_NAME]": getattr(template, "captain_name", None) or "Barangay Captain",
        "[DOCUMENT_TITLE]": title,
        "[RECORD_ID]": str(getattr(record, "id", "")),
    }
    for placeholder, value in replacements.items():
        body = body.replace(placeholder, str(value))
    paragraphs = [part.strip() for part in re.split(r"\n\s*\n", body) if part.strip()]
    return title, paragraphs


def model_columns(Model):
    return [c for c in Model.__table__.columns]


def model_headers(Model):
    return [c.name for c in model_columns(Model)]


def make_fields_from_model(Model, rtype=None):
    rtype = rtype or MODEL_RTYPE_MAP.get(Model)
    required_fields = set(DOCUMENT_REQUIRED_FIELDS.get(rtype, ()))
    fields = []
    for c in model_columns(Model):
        if c.name in INTERNAL_FORM_COLUMNS:
            continue

        if column_is_date(c):
            itype = "date"
            default = datetime.now(timezone.utc).date().isoformat()
        elif column_is_numeric(c):
            itype = "number"
            default = ""
        else:
            itype = "text"
            default = ""

        options = None
        if c.name == "gender":
            itype = "select"
            options = ["Male", "Female", "Other"]
        elif c.name == "civil_status":
            itype = "select"
            options = ["Single", "Married", "Widowed", "Divorced", "Separated"]
        elif c.name in ("years_of_residency", "length_of_residency"):
            itype = "select"
            options = [str(i) for i in range(1, 51)]
        elif c.name == "registered_voter":
            itype = "select"
            options = ["Yes", "No"]
        elif c.name == "relationship_to_head":
            itype = "select"
            options = ["Head", "Spouse", "Son", "Daughter", "Father", "Mother", "Brother", "Sister", "Relative", "Other"]

        fields.append({
            "name": c.name,
            "type": itype,
            "placeholder": c.name.replace("_", " ").title(),
            "required": c.name in required_fields,
            "col": "col-md-4",
            "options": options,
            "default": default
        })
    return fields


def row_to_dict(row, Model):
    out = {}
    for c in model_columns(Model):
        val = getattr(row, c.name)
        if isinstance(val, datetime):
            out[c.name] = val.date().isoformat()
        elif hasattr(val, "isoformat") and column_is_date(c) and val is not None:
            try:
                out[c.name] = val.isoformat()
            except Exception:
                out[c.name] = str(val)
        else:
            out[c.name] = val
    if hasattr(row, "full_name"):
        out["full_name"] = row.full_name
    if getattr(row, "household", None):
        out["household_no"] = row.household.household_no
    return out


def compose_name(first_name, middle_name, last_name, suffix=None):
    return " ".join([x.strip() for x in [first_name or "", middle_name or "", last_name or "", suffix or ""] if x and x.strip()]).strip()


def best_display(obj):
    for attr in ("full_name", "name", "username", "first_name", "resident_name", "title"):
        if hasattr(obj, attr) and getattr(obj, attr):
            value = getattr(obj, attr)
            if callable(value):
                value = value()
            return f"{getattr(obj, 'id', None)} - {value}"
    if hasattr(obj, "id"):
        return str(obj.id)
    return str(obj)


def json_value(value):
    if isinstance(value, (datetime,)):
        return value.isoformat(sep=" ", timespec="seconds")
    if hasattr(value, "isoformat") and value is not None:
        try:
            return value.isoformat()
        except Exception:
            pass
    return value


def snapshot_record(obj, include_internal=False):
    if obj is None:
        return {}
    excluded = {"password"}
    if not include_internal:
        excluded.update({"created_at"})
    values = {}
    for column in obj.__table__.columns:
        if column.name in excluded:
            continue
        values[column.name] = json_value(getattr(obj, column.name, None))
    return values


def changed_value_map(previous_values, new_values):
    previous_values = previous_values or {}
    new_values = new_values or {}
    changes = {}
    for key in sorted(set(previous_values) | set(new_values)):
        old = previous_values.get(key)
        new = new_values.get(key)
        if old != new:
            changes[key] = {"old": old, "new": new}
    return changes


def pretty_module_name(table_name):
    normalized = (table_name or "").lower().strip()
    table_to_module = {
        "barangay_id": "Barangay ID",
        "clearance": "Barangay Clearance",
        "indigency": "Certificate of Indigency",
        "good_moral": "Good Moral Character",
        "first_job_seeker": "First Time Job Seeker",
        "user": "User Management",
        "users": "User Management",
        "certificate_templates": "Certificate Templates",
        "database": "Backup & Restore",
    }
    return table_to_module.get(normalized, normalized.replace("_", " ").title() or "System")


def log_activity(user, action, table_name, record_id=None, previous_values=None,
                 new_values=None, record_label=None, user_role=None, module=None):
    in_request = has_request_context()
    who = user or (session.get("username") if in_request else None) or "system"
    role = user_role or (session.get("role") if in_request else None) or "system"
    tbl = (table_name or "").lower()
    rec = record_id if record_id is None else str(record_id)
    changes = changed_value_map(previous_values, new_values)
    log = ActivityLog(
        user=who,
        user_role=role,
        action=(action or "").upper(),
        table_name=tbl,
        module=module or pretty_module_name(tbl),
        record_id=rec,
        record_label=record_label,
        previous_values=json.dumps(previous_values or {}, ensure_ascii=False),
        new_values=json.dumps(new_values or {}, ensure_ascii=False),
        changed_fields=json.dumps(changes, ensure_ascii=False),
        ip_address=request.remote_addr if in_request else None,
    )
    db.session.add(log)
    db.session.commit()


def add_calendar_months(value, months):
    if value is None:
        return None
    target_month = value.month - 1 + months
    year = value.year + target_month // 12
    month = target_month % 12 + 1
    day = min(value.day, calendar.monthrange(year, month)[1])
    return value.replace(year=year, month=month, day=day)


def apply_record_validity(record, today=None):
    if not getattr(record, "date_issued", None):
        return
    today = today or datetime.now(timezone.utc).date()
    if isinstance(record, Clearance):
        record.valid_until = add_calendar_months(record.date_issued, 6)
        record.status = "Expired" if today > record.valid_until else "Valid"
        return
    if hasattr(record, "status"):
        months = 12 if "business" in (getattr(record, "purpose", "") or "").lower() else 6
        expiry = record.date_issued + timedelta(days=30 * months)
        record.status = "Expired" if today > expiry else "Valid"


def is_strong_password(password):
    password = password or ""
    return (
        len(password) >= 8
        and bool(re.search(r"[A-Z]", password))
        and bool(re.search(r"[a-z]", password))
        and bool(re.search(r"\d", password))
        and bool(re.search(r"[^A-Za-z0-9]", password))
    )


def temporary_password(length=14):
    # Guarantee every required character class, then fill with a CSPRNG token.
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%"
    required = ["A", "a", "7", "!"]
    remaining = [secrets.choice(alphabet) for _ in range(max(4, length - len(required)))]
    chars = required + remaining
    secrets.SystemRandom().shuffle(chars)
    return "".join(chars)


def permission_map_for_user(user):
    if not user:
        return {key: False for key in MODULES}
    if user.role == "admin":
        return {key: True for key in MODULES}
    stored = {p.module: bool(p.allowed) for p in user.permissions}
    return {
        key: (False if key in ADMIN_ONLY_MODULES else stored.get(key, key in DEFAULT_STAFF_PERMISSIONS))
        for key in MODULES
    }


def user_can_access(user, module):
    if not user or user.archived_at is not None:
        return False
    if user.role == "admin":
        return True
    if module in ADMIN_ONLY_MODULES:
        return False
    return permission_map_for_user(user).get(module, False)


def generate_household_no():
    last_household = Household.query.order_by(Household.id.desc()).first()
    if not last_household or not last_household.household_no:
        return "HH-0001"
    try:
        last_number = int(str(last_household.household_no).replace("HH-", ""))
    except Exception:
        last_number = last_household.id
    return f"HH-{last_number + 1:04d}"



def get_or_create_resident_and_household(form, current_resident=None, current_household=None):
    first_name = (form.get("first_name") or "").strip()
    middle_name = (form.get("middle_name") or "").strip()
    last_name = (form.get("last_name") or "").strip()
    suffix = (form.get("suffix") or "").strip()
    address = (form.get("address") or "").strip()
    relationship_to_head = (form.get("relationship_to_head") or "").strip() or None
    gender = (form.get("gender") or "").strip() or None
    phone_number = (form.get("phone_number") or "").strip() or None
    registered_voter = (form.get("registered_voter") or "").strip() or None
    household_decision = (form.get("household_decision") or "").strip()
    selected_household_id = (form.get("selected_household_id") or form.get("existing_household_id") or "").strip()

    if not first_name or not last_name or not address:
        return None, None

    resident = None
    household = None

    existing_resident_id = (form.get("resident_id") or "").strip()
    if existing_resident_id:
        try:
            candidate = Resident.query.get(int(existing_resident_id))
            if candidate is not None and person_matches_form(candidate, form):
                resident = candidate
        except Exception:
            resident = None

    if resident is None and current_resident is not None:
        resident = current_resident

    if resident is None:
        resident = find_existing_resident_for_form(form)

    if current_household is None and resident is not None and getattr(resident, "household_id", None):
        current_household = Household.query.get(resident.household_id)

    if household_decision == "existing" and selected_household_id:
        try:
            household = Household.query.get(int(selected_household_id))
        except Exception:
            household = None

    if household is None and current_household is not None and household_decision != "new":
        household = current_household

    if household is None and household_decision != "new":
        surname_households = Household.query.filter(
            db.func.lower(Household.household_name) == last_name.lower()
        ).order_by(Household.id.asc()).all()
        # A single surname match is safe to reuse automatically.  When several
        # households share the surname, the UI lets the user choose one; if no
        # choice was submitted, create a separate household instead of silently
        # assigning the first match.
        if len(surname_households) == 1:
            household = surname_households[0]

    # Reuse the current household during edit when this resident is the only member.
    if household is None and current_household is not None:
        existing_members = Resident.query.filter_by(household_id=current_household.id).count()
        if existing_members <= 1:
            household = current_household
            household.household_name = last_name
            household.address = address

    if household is None:
        household = Household(
            household_no=generate_household_no(),
            household_name=last_name,
            address=address
        )
        db.session.add(household)
        db.session.flush()

    birthdate = form_birthdate(form)
    birthplace = (form.get("birthplace") or "").strip() or None
    civil_status = (form.get("civil_status") or "").strip() or None
    length_value = (form.get("length_of_residency") or "").strip()
    try:
        length_of_residency = int(length_value) if length_value else None
    except (TypeError, ValueError):
        length_of_residency = None

    if resident is None:
        resolved_relationship = relationship_to_head
        is_head = False
        existing_members = Resident.query.filter_by(household_id=household.id).count()
        if existing_members == 0:
            resolved_relationship = resolved_relationship or "Head"
            is_head = True
        resident = Resident(
            first_name=first_name,
            middle_name=middle_name or None,
            last_name=last_name,
            suffix=suffix or None,
            name=compose_name(first_name, middle_name, last_name, suffix),
            gender=gender,
            birthday=birthdate,
            birthplace=birthplace,
            civil_status=civil_status,
            phone_number=phone_number,
            address=address,
            registered_voter=registered_voter,
            length_of_residency=length_of_residency,
            relationship_to_head=resolved_relationship,
            is_household_head=is_head,
            household_id=household.id
        )
        db.session.add(resident)
        db.session.flush()
    else:
        old_household_id = resident.household_id

        resident.first_name = first_name
        resident.middle_name = middle_name or None
        resident.last_name = last_name
        resident.suffix = suffix or None
        if gender:
            resident.gender = gender
        if birthdate:
            resident.birthday = birthdate
        if birthplace:
            resident.birthplace = birthplace
        if civil_status:
            resident.civil_status = civil_status
        if phone_number:
            resident.phone_number = phone_number
        resident.address = address
        if registered_voter:
            resident.registered_voter = registered_voter
        if length_of_residency is not None:
            resident.length_of_residency = length_of_residency
        resident.household_id = household.id
        resident.name = compose_name(first_name, middle_name, last_name, suffix)

        target_member_count = Resident.query.filter_by(household_id=household.id).count()
        if relationship_to_head:
            resident.relationship_to_head = relationship_to_head
        elif target_member_count == 0:
            resident.relationship_to_head = "Head"
        elif old_household_id != household.id and (resident.relationship_to_head or "").strip().lower() == "head":
            resident.relationship_to_head = "Member"

        resident.is_household_head = target_member_count == 0
        db.session.flush()

    backfill_document_links_for_resident(resident, household)
    return resident, household


def cleanup_household_references(old_household_id, moved_resident_id=None):
    if not old_household_id:
        return

    remaining_residents = Resident.query.filter_by(household_id=old_household_id).order_by(
        Resident.is_household_head.desc(), Resident.id.asc()
    ).all()

    if not remaining_residents:
        old_household = Household.query.get(old_household_id)
        if old_household:
            db.session.delete(old_household)
            db.session.flush()
        return

    current_head = next((r for r in remaining_residents if r.is_household_head), None)
    if current_head is None:
        new_head = remaining_residents[0]
        new_head.is_household_head = True
        if not (new_head.relationship_to_head or "").strip():
            new_head.relationship_to_head = "Head"

    for resident in remaining_residents[1:]:
        if resident.is_household_head:
            resident.is_household_head = False
        if (resident.relationship_to_head or "").strip().lower() == "head":
            resident.relationship_to_head = "Member"



def sync_document_identity(obj, form):
    current_resident = None
    current_household = None

    if getattr(obj, "resident_id", None):
        current_resident = Resident.query.get(obj.resident_id)

    if getattr(obj, "household_id", None):
        current_household = Household.query.get(obj.household_id)

    resident, household = get_or_create_resident_and_household(
        form,
        current_resident=current_resident,
        current_household=current_household
    )

    first_name = (form.get("first_name") or "").strip()
    middle_name = (form.get("middle_name") or "").strip()
    last_name = (form.get("last_name") or "").strip()
    suffix = (form.get("suffix") or "").strip()

    obj.first_name = first_name or None
    obj.middle_name = middle_name or None
    obj.last_name = last_name or None
    obj.suffix = suffix or None
    obj.name = compose_name(first_name, middle_name, last_name, suffix) or getattr(obj, "name", None)

    if hasattr(obj, "relationship_to_head"):
        obj.relationship_to_head = (form.get("relationship_to_head") or None)

    if resident is not None:
        obj.resident_id = resident.id
    if household is not None and hasattr(obj, "household_id"):
        obj.household_id = household.id
    return resident, household


ALL_DOCUMENT_MODELS = (BarangayID, Clearance, Indigency, GoodMoral, FirstJobSeeker)


def normalize_text(value):
    return " ".join(str(value or "").strip().lower().split())


def form_birthdate(form):
    raw_value = (form.get("birthday") or form.get("date_of_birth") or "").strip()
    if not raw_value:
        return None
    try:
        return datetime.strptime(raw_value, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return None


def person_matches_form(person, form):
    """Match a person by name only, as required by the record checker."""
    if normalize_text(getattr(person, "first_name", None)) != normalize_text(form.get("first_name")):
        return False
    if normalize_text(getattr(person, "last_name", None)) != normalize_text(form.get("last_name")):
        return False
    existing_suffix = normalize_text(getattr(person, "suffix", None))
    submitted_suffix = normalize_text(form.get("suffix"))
    if existing_suffix or submitted_suffix:
        if existing_suffix != submitted_suffix:
            return False

    existing_middle = normalize_text(getattr(person, "middle_name", None))
    submitted_middle = normalize_text(form.get("middle_name"))
    if existing_middle and submitted_middle and existing_middle != submitted_middle:
        return False

    return True


def find_existing_resident_for_form(form):
    first_name = normalize_text(form.get("first_name"))
    last_name = normalize_text(form.get("last_name"))
    if not first_name or not last_name:
        return None

    candidates = Resident.query.filter(
        db.func.lower(db.func.trim(Resident.first_name)) == first_name,
        db.func.lower(db.func.trim(Resident.last_name)) == last_name,
    ).order_by(Resident.id.asc()).all()
    return next((resident for resident in candidates if person_matches_form(resident, form)), None)


def find_duplicate_document(Model, form, exclude_id=None):
    """Return an existing non-archived record for the same person and module."""
    first_name = normalize_text(form.get("first_name"))
    last_name = normalize_text(form.get("last_name"))
    if not first_name or not last_name:
        return None

    query = Model.query.filter(
        Model.archived_at.is_(None),
        db.func.lower(db.func.trim(Model.first_name)) == first_name,
        db.func.lower(db.func.trim(Model.last_name)) == last_name,
    )
    if exclude_id is not None:
        query = query.filter(Model.id != exclude_id)
    return next((record for record in query.order_by(Model.id.asc()).all() if person_matches_form(record, form)), None)


def validate_document_form(rtype, form):
    errors = []
    for field_name in DOCUMENT_REQUIRED_FIELDS.get(rtype, ()):
        value = (form.get(field_name) or "").strip()
        if not value or value.lower() in {"select", "none", "null"}:
            errors.append(f"{FIELD_LABELS.get(field_name, field_name.replace('_', ' ').title())} is required.")

    date_fields = {"birthday", "date_of_birth", "date_issued"}
    for field_name in date_fields:
        value = (form.get(field_name) or "").strip()
        if not value:
            continue
        try:
            datetime.strptime(value, "%Y-%m-%d")
        except (TypeError, ValueError):
            errors.append(f"{FIELD_LABELS.get(field_name, field_name.replace('_', ' ').title())} must be a valid date.")

    length_value = (form.get("length_of_residency") or "").strip()
    if length_value:
        try:
            if int(length_value) < 1:
                raise ValueError
        except (TypeError, ValueError):
            errors.append("Length of Residency must be at least 1 year.")

    if rtype == "barangay_id":
        registered_voter = (form.get("registered_voter") or "").strip()
        if registered_voter and registered_voter not in {"Yes", "No"}:
            errors.append("Registered Voter must be Yes or No.")
        if registered_voter == "No" and not (form.get("nonreg_proof") or "").strip():
            errors.append("Proof of Residency is required when the resident is not a registered voter.")

    # Avoid showing the same validation message twice.
    return list(dict.fromkeys(errors))


def document_matches_resident(document, resident):
    doc_first = normalize_text(getattr(document, "first_name", None))
    doc_last = normalize_text(getattr(document, "last_name", None))
    resident_first = normalize_text(getattr(resident, "first_name", None))
    resident_last = normalize_text(getattr(resident, "last_name", None))

    if doc_first and doc_last and resident_first and resident_last:
        if doc_first == resident_first and doc_last == resident_last:
            doc_suffix = normalize_text(getattr(document, "suffix", None))
            resident_suffix = normalize_text(getattr(resident, "suffix", None))
            if (doc_suffix or resident_suffix) and doc_suffix != resident_suffix:
                return False

            doc_middle = normalize_text(getattr(document, "middle_name", None))
            resident_middle = normalize_text(getattr(resident, "middle_name", None))
            if doc_middle and resident_middle and doc_middle != resident_middle:
                return False
            return True

    doc_name = normalize_text(getattr(document, "name", None))
    resident_name = normalize_text(getattr(resident, "full_name", None) or getattr(resident, "name", None))
    return bool(doc_name and resident_name and doc_name == resident_name)


def backfill_document_links_for_resident(resident, household=None):
    if resident is None:
        return 0

    household = household or getattr(resident, "household", None)
    updated = 0

    for Model in ALL_DOCUMENT_MODELS:
        records = Model.query.all()
        for rec in records:
            if getattr(rec, "resident_id", None) == resident.id and getattr(rec, "household_id", None) == getattr(household, "id", None):
                continue
            if document_matches_resident(rec, resident):
                rec.resident_id = resident.id
                if hasattr(rec, "household_id") and household is not None:
                    rec.household_id = household.id
                updated += 1

    return updated


def collect_household_transactions(household, residents=None, persist=False):
    residents = residents or Resident.query.filter_by(household_id=household.id).order_by(
        Resident.is_household_head.desc(), Resident.last_name.asc(), Resident.first_name.asc()
    ).all()

    resident_ids = [r.id for r in residents]

    if persist:
        for resident in residents:
            backfill_document_links_for_resident(resident, household)
        db.session.commit()

    transactions = []
    seen = set()

    for Model, label in [
        (BarangayID, "Barangay ID"),
        (Clearance, "Barangay Clearance"),
        (Indigency, "Barangay Indigency"),
        (GoodMoral, "Good Moral Character"),
        (FirstJobSeeker, "First Time Job Seeker"),
    ]:
        records = Model.query.filter(Model.archived_at.is_(None)).order_by(Model.id.desc()).all()
        for rec in records:
            matched_resident = None

            if getattr(rec, "household_id", None) == household.id:
                matched_resident = next((r for r in residents if getattr(rec, "resident_id", None) == r.id), None)
            elif getattr(rec, "resident_id", None) in resident_ids:
                matched_resident = next((r for r in residents if r.id == getattr(rec, "resident_id", None)), None)
            else:
                matched_resident = next((r for r in residents if document_matches_resident(rec, r)), None)

            if not matched_resident:
                continue

            key = (Model.__name__, getattr(rec, "id", None))
            if key in seen:
                continue
            seen.add(key)

            if persist and ((getattr(rec, "resident_id", None) != matched_resident.id) or (hasattr(rec, "household_id") and getattr(rec, "household_id", None) != household.id)):
                rec.resident_id = matched_resident.id
                if hasattr(rec, "household_id"):
                    rec.household_id = household.id

            resident_name = getattr(rec, "full_name", None) or getattr(rec, "name", None) or matched_resident.full_name
            tx_date = getattr(rec, "date_issued", None) or getattr(rec, "created_at", None)

            transactions.append({
                "resident_name": resident_name or matched_resident.full_name,
                "doc_type": label,
                "date": tx_date.strftime("%Y-%m-%d") if tx_date else "",
                "status": getattr(rec, "status", None) or "Issued"
            })

    if persist:
        db.session.commit()

    transactions.sort(key=lambda x: (x["date"] or "", x["doc_type"]), reverse=True)
    return transactions


def migrate_existing_database():
    if not os.path.exists(DB_PATH):
        return
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    def table_exists(name):
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (name,))
        return cur.fetchone() is not None

    def existing_columns(name):
        if not table_exists(name):
            return set()
        cur.execute(f"PRAGMA table_info({name})")
        return {row[1] for row in cur.fetchall()}

    if not table_exists("households"):
        cur.execute("CREATE TABLE households (id INTEGER PRIMARY KEY AUTOINCREMENT, household_no VARCHAR(50) UNIQUE NOT NULL, household_name VARCHAR(120) NOT NULL, address VARCHAR(300), created_at DATETIME)")
    if not table_exists("residents"):
        cur.execute("CREATE TABLE residents (id INTEGER PRIMARY KEY AUTOINCREMENT, first_name VARCHAR(100) NOT NULL, middle_name VARCHAR(100), last_name VARCHAR(100) NOT NULL, suffix VARCHAR(20), name VARCHAR(200), gender VARCHAR(20), birthday DATE, birthplace VARCHAR(200), civil_status VARCHAR(50), phone_number VARCHAR(50), address VARCHAR(300), registered_voter VARCHAR(10), length_of_residency INTEGER, relationship_to_head VARCHAR(50), is_household_head BOOLEAN, household_id INTEGER NOT NULL, created_at DATETIME)")

    document_columns = {
        "resident_id": "INTEGER",
        "household_id": "INTEGER",
        "first_name": "VARCHAR(100)",
        "middle_name": "VARCHAR(100)",
        "last_name": "VARCHAR(100)",
        "suffix": "VARCHAR(20)",
        "relationship_to_head": "VARCHAR(50)",
        "created_at": "DATETIME",
        "receipt_number": "VARCHAR(100)",
        "archived_at": "DATETIME",
        "archived_by": "VARCHAR(200)"
    }

    for table in ["barangay_id", "clearance", "indigency", "good_moral", "first_job_seeker"]:
        if not table_exists(table):
            continue
        cols = existing_columns(table)
        for col, ctype in document_columns.items():
            if col not in cols:
                cur.execute(f"ALTER TABLE {table} ADD COLUMN {col} {ctype}")

    if table_exists("barangay_id") and "photo_path" not in existing_columns("barangay_id"):
        cur.execute("ALTER TABLE barangay_id ADD COLUMN photo_path VARCHAR(255)")

    if table_exists("clearance"):
        clearance_cols = existing_columns("clearance")
        if "valid_until" not in clearance_cols:
            cur.execute("ALTER TABLE clearance ADD COLUMN valid_until DATE")

    if table_exists("user"):
        user_cols = existing_columns("user")
        if "must_change_password" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN must_change_password BOOLEAN NOT NULL DEFAULT 0")
        if "archived_at" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN archived_at DATETIME")
        if "archived_by" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN archived_by VARCHAR(200)")

    if table_exists("activity_log"):
        activity_cols = existing_columns("activity_log")
        activity_additions = {
            "record_label": "VARCHAR(255)",
            "user_role": "VARCHAR(50)",
            "module": "VARCHAR(100)",
            "previous_values": "TEXT",
            "new_values": "TEXT",
            "changed_fields": "TEXT",
            "ip_address": "VARCHAR(64)",
        }
        for col, ctype in activity_additions.items():
            if col not in activity_cols:
                cur.execute(f"ALTER TABLE activity_log ADD COLUMN {col} {ctype}")

    if table_exists("certificate_templates"):
        certificate_additions = {
            "watermark_image": "VARCHAR(255)",
            "document_layout": "VARCHAR(20) NOT NULL DEFAULT 'portrait'",
            "primary_color": "VARCHAR(20) NOT NULL DEFAULT '#0e2f8a'",
            "accent_color": "VARCHAR(20) NOT NULL DEFAULT '#d3aa4f'",
            "border_style": "VARCHAR(20) NOT NULL DEFAULT 'double'",
            "clearance_title": "VARCHAR(200)",
            "indigency_title": "VARCHAR(200)",
            "good_moral_title": "VARCHAR(200)",
            "first_job_title": "VARCHAR(200)",
            "clearance_body": "TEXT",
            "indigency_body": "TEXT",
            "good_moral_body": "TEXT",
            "first_job_body": "TEXT",
        }
        certificate_cols = existing_columns("certificate_templates")
        for col, ctype in certificate_additions.items():
            if col not in certificate_cols:
                cur.execute(f"ALTER TABLE certificate_templates ADD COLUMN {col} {ctype}")

    for table in ["barangay_id", "clearance", "indigency", "good_moral", "first_job_seeker"]:
        if table_exists(table) and "archived_at" in existing_columns(table):
            cur.execute(f"CREATE INDEX IF NOT EXISTS idx_{table}_archived_at ON {table}(archived_at)")
    if table_exists("user") and "archived_at" in existing_columns("user"):
        cur.execute("CREATE INDEX IF NOT EXISTS idx_user_archived_at ON user(archived_at)")
    if table_exists("activity_log"):
        cur.execute("CREATE INDEX IF NOT EXISTS idx_activity_log_timestamp ON activity_log(timestamp)")

    conn.commit()
    conn.close()

# ---------------------------
# Template DB generator
# ---------------------------
def generate_empty_template():
    """
    Create empty_template.db (SQLite) with tables from models.db.metadata
    if it doesn't already exist.
    """
    if os.path.exists(TEMPLATE_DB):
        connection = sqlite3.connect(TEMPLATE_DB)
        try:
            user_columns = {row[1] for row in connection.execute("PRAGMA table_info(user)")}
            activity_columns = {row[1] for row in connection.execute("PRAGMA table_info(activity_log)")}
            template_table = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='certificate_templates'"
            ).fetchone()
            id_template_table = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='barangay_id_templates'"
            ).fetchone()
            certificate_columns = {
                row[1] for row in connection.execute("PRAGMA table_info(certificate_templates)")
            } if template_table else set()
            permission_table = connection.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='user_permissions'"
            ).fetchone()
            indexes = {
                row[0] for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='index'"
                ).fetchall()
            }
            current = (
                "must_change_password" in user_columns
                and "changed_fields" in activity_columns
                and template_table is not None
                and id_template_table is not None
                and {"clearance_body", "watermark_image", "document_layout"}.issubset(certificate_columns)
                and permission_table is not None
                and "ix_activity_log_timestamp" in indexes
            )
        finally:
            connection.close()
        if current:
            return
        # This file is intentionally data-free. Rebuilding an outdated empty
        # template is safe and avoids carrying an obsolete schema into resets.
        os.remove(TEMPLATE_DB)

    print("No empty_template.db found — creating one automatically...")


    eng = create_engine(f"sqlite:///{TEMPLATE_DB}")
    db.metadata.create_all(bind=eng)

    print("empty_template.db created successfully at:", TEMPLATE_DB)

# ---------------------------
# Initialize DB defaults 
# ---------------------------
def init_db(app):
    with app.app_context():
        migrate_existing_database()
        db.create_all()

        # create default users if not exist
        if not User.query.filter_by(username="captain").first():
            db.session.add(User(
                username="captain",
                password=generate_password_hash("captain123"),
                role="admin"
            ))

        if not User.query.filter_by(username="secretary").first():
            db.session.add(User(
                username="secretary",
                password=generate_password_hash("secretary123"),
                role="staff"
            ))

        db.session.commit()

        for staff_user in User.query.filter_by(role="staff").all():
            existing = {p.module for p in staff_user.permissions}
            for module_key in MODULES:
                if module_key not in existing:
                    db.session.add(UserPermission(
                        user_id=staff_user.id,
                        module=module_key,
                        allowed=module_key in DEFAULT_STAFF_PERMISSIONS and module_key not in ADMIN_ONLY_MODULES,
                    ))

        active_certificate_template()
        active_barangay_id_template()

        today = datetime.now(timezone.utc).date()
        for clearance in Clearance.query.all():
            if clearance.date_issued:
                clearance.valid_until = add_calendar_months(clearance.date_issued, 6)
                clearance.status = "Expired" if today > clearance.valid_until else "Valid"

        db.session.commit()

# ---------------------------
# Create app
# ---------------------------
def create_app():
    app = Flask(__name__, static_folder="static", template_folder="templates")

    app.config.from_object(Config)

    if not app.config.get("SQLALCHEMY_DATABASE_URI"):
        app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///" + DB_PATH
    app.config.setdefault("SQLALCHEMY_TRACK_MODIFICATIONS", False)

    db.init_app(app)

    generate_empty_template()

    init_db(app)

    try:
        app.register_blueprint(auth_bp)
    except Exception:
        pass

    app.jinja_env.globals["getattr"] = getattr

    def csrf_token():
        if "_csrf_token" not in session:
            session["_csrf_token"] = secrets.token_urlsafe(32)
        return session["_csrf_token"]

    app.jinja_env.globals["csrf_token"] = csrf_token

    endpoint_permissions = {
        "staff_dashboard": "dashboard",
        "households_dashboard": "households",
        "household_details": "residents",
        "view_barangay_id": "barangay_id",
        "view_clearance": "barangay_clearance",
        "view_indigency": "certificate_indigency",
        "view_goodmoral": "good_moral",
        "view_firstjob": "first_job_seeker",
        "print_view": "reports",
        "activity_log_view": "activity_logs",
        "export_logs_excel": "activity_logs",
        "system_settings": "settings",
        "account_settings": "user_management",
        "add_user": "user_management",
        "update_password": "user_management",
        "reset_user_password": "user_management",
        "delete_user": "user_management",
        "update_user_permissions": "user_management",
        "backup_recovery": "backup_restore",
        "backup_database": "backup_restore",
        "restore_database": "backup_restore",
        "reset_database": "backup_restore",
        "archive_dashboard": "archive",
        "restore_archived_record": "archive",
        "permanently_delete_archived_record": "archive",
        "certificate_templates": "certificate_templates",
        "barangay_id_templates": "certificate_templates",
    }

    @app.before_request
    def security_gate():
        endpoint = request.endpoint or ""
        csrf_token()

        # Public authentication entry points must not get trapped in a stale
        # session-token loop. All protected records and administrative actions
        # below still require a valid CSRF token.
        public_auth_endpoints = {"auth.login", "reset_password"}

        if request.method == "POST" and endpoint not in public_auth_endpoints:
            supplied = request.form.get("_csrf_token") or request.headers.get("X-CSRF-Token")
            if not supplied or not hmac.compare_digest(str(supplied), str(session.get("_csrf_token", ""))):
                abort(400, description="Invalid or missing CSRF token.")

        if endpoint == "static" or endpoint in public_auth_endpoints:
            return None

        user_id = session.get("user_id")
        user = db.session.get(User, user_id) if user_id else None
        if not user or user.archived_at is not None:
            session.clear()
            return redirect(url_for("auth.login"))

        g.current_user = user

        if user.must_change_password and endpoint not in {"change_password", "auth.logout"}:
            flash("You must change your temporary password before continuing.", "warning")
            return redirect(url_for("change_password"))

        if endpoint == "admin_dashboard" and user.role != "admin":
            abort(403)

        required_module = endpoint_permissions.get(endpoint)
        if endpoint in {"edit_record", "delete_record", "receipt_number", "certificate_print"}:
            rtype = (request.view_args or {}).get("rtype")
            required_module = DOCUMENT_MODULE_MAP.get(rtype)
        elif endpoint == "print_view":
            rtype = request.args.get("rtype")
            document_module = DOCUMENT_MODULE_MAP.get(rtype)
            if document_module and not user_can_access(user, document_module):
                abort(403)
        elif endpoint in {"household_suggestions", "resident_check"}:
            operational_modules = set(DOCUMENT_MODULE_MAP.values()) | {"residents", "households"}
            if not any(user_can_access(user, module) for module in operational_modules):
                abort(403)
            required_module = None

        if required_module and not user_can_access(user, required_module):
            abort(403)

        return None

    @app.after_request
    def add_security_headers_and_csrf(response):
        response.headers.setdefault("X-Content-Type-Options", "nosniff")
        response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
        response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        response.headers.setdefault(
            "Content-Security-Policy",
            "default-src 'self' https:; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline' https:; "
            "script-src 'self' 'unsafe-inline' https:; font-src 'self' data: https:; frame-ancestors 'self'"
        )

        if response.mimetype == "text/html" and response.status_code < 400:
            html = response.get_data(as_text=True)
            token_input = f'<input type="hidden" name="_csrf_token" value="{csrf_token()}">'

            def inject_token(match):
                opening_tag = match.group(1)
                form_body = match.group(2)
                complete_form = opening_tag + form_body
                if re.search(
                    r'\bname\s*=\s*["\']_csrf_token["\']',
                    complete_form,
                    flags=re.IGNORECASE,
                ):
                    return complete_form
                return opening_tag + token_input + form_body

            html = re.sub(
                r'(<form\b(?=[^>]*\bmethod\s*=\s*["\']?post\b)[^>]*>)(.*?</form>)',
                inject_token,
                html,
                flags=re.IGNORECASE | re.DOTALL,
            )
            response.set_data(html)
            response.headers["Content-Length"] = str(len(response.get_data()))
        return response

    @app.context_processor
    def security_template_context():
        def can_access(module):
            user = getattr(g, "current_user", None)
            return user_can_access(user, module)

        return {
            "can_access": can_access,
            "current_permissions": permission_map_for_user(getattr(g, "current_user", None)),
        }

    @app.errorhandler(400)
    def bad_request(error):
        return render_template("error.html", code=400, message=getattr(error, "description", "Bad request.")), 400

    @app.errorhandler(403)
    def forbidden(error):
        return render_template("error.html", code=403, message="You do not have permission to access this module."), 403

    def verify_current_admin_password(password):
        user = getattr(g, "current_user", None)
        return bool(
            user
            and user.role == "admin"
            and user.archived_at is None
            and check_password_hash(user.password, password or "")
        )

    def sensitive_access_is_valid(module):
        verified_at = session.get(f"sensitive_{module}_verified_at", 0)
        try:
            return time.time() - float(verified_at) <= 300
        except (TypeError, ValueError):
            return False

    def verify_sensitive_entry(module, title, description):
        if request.method == "POST" and request.form.get("verify_sensitive_access") == "1":
            if verify_current_admin_password(request.form.get("admin_password")):
                session[f"sensitive_{module}_verified_at"] = time.time()
                return redirect(request.path)
            flash("Incorrect administrator password. Access denied.", "danger")
        return render_template(
            "sensitive_access.html",
            module=module,
            module_title=title,
            module_description=description,
        )

    # ---------------------------
    # Reset Password 
    # ---------------------------
    @app.route("/reset_password", methods=["GET", "POST"])
    def reset_password():

        users = User.query.filter_by(role="staff", archived_at=None).order_by(User.username.asc()).all()

        if request.method == "POST":
            username = request.form.get("username")
            admin_password = request.form.get("admin_password")

            # Verify admin password
            admin = User.query.filter_by(role="admin").first()
            if not admin or not check_password_hash(admin.password, admin_password):
                flash("Incorrect administrator password.", "danger")
                return redirect(url_for("reset_password"))

            user = User.query.filter_by(username=username, archived_at=None).first()
            if not user:
                flash("User not found.", "danger")
                return redirect(url_for("reset_password"))

            if user.role == "admin":
                flash("Admin accounts cannot be reset here.", "warning")
                return redirect(url_for("reset_password"))

            previous = {"must_change_password": bool(user.must_change_password)}
            new_password = temporary_password()
            user.password = generate_password_hash(new_password)
            user.must_change_password = True
            db.session.commit()

            log_activity(
                admin.username,
                "PASSWORD CHANGE",
                "users",
                user.id,
                previous_values=previous,
                new_values={"must_change_password": True, "temporary_password_assigned": True},
                record_label=user.username,
                user_role=admin.role,
            )

            flash(f"Temporary password for '{user.username}': {new_password}", "success")
            return redirect(url_for("reset_password"))

        return render_template("reset_password.html", users=users)

    @app.route("/change_password", methods=["GET", "POST"])
    def change_password():
        user = db.session.get(User, session.get("user_id"))
        if not user or user.archived_at is not None:
            session.clear()
            return redirect(url_for("auth.login"))

        if request.method == "POST":
            current_password = request.form.get("current_password") or ""
            new_password = request.form.get("new_password") or ""
            confirm_password = request.form.get("confirm_password") or ""

            if not check_password_hash(user.password, current_password):
                flash("Current password is incorrect.", "danger")
                return redirect(url_for("change_password"))
            if new_password != confirm_password:
                flash("Passwords do not match.", "danger")
                return redirect(url_for("change_password"))
            if not is_strong_password(new_password):
                flash("Use at least 8 characters with uppercase, lowercase, number, and special character.", "danger")
                return redirect(url_for("change_password"))
            if check_password_hash(user.password, new_password):
                flash("The new password must be different from the current password.", "danger")
                return redirect(url_for("change_password"))

            previous = {"must_change_password": bool(user.must_change_password)}
            user.password = generate_password_hash(new_password)
            user.must_change_password = False
            db.session.commit()
            session["must_change_password"] = False

            log_activity(
                user.username,
                "PASSWORD CHANGE",
                "users",
                user.id,
                previous_values=previous,
                new_values={"must_change_password": False},
                record_label=user.username,
                user_role=user.role,
            )
            flash("Password changed successfully.", "success")
            return redirect(url_for("index"))

        return render_template("change_password.html", force_change=bool(user.must_change_password))
    
    # ---------------------------
    # Routes (dashboard)
    # ---------------------------
    @app.route("/")
    def index():
        role = session.get("role")
        if role == "admin":
            return redirect(url_for("admin_dashboard"))
        if role == "staff":
            user = db.session.get(User, session.get("user_id"))
            permission_targets = [
                ("dashboard", "staff_dashboard"),
                ("households", "households_dashboard"),
                ("barangay_id", "view_barangay_id"),
                ("barangay_clearance", "view_clearance"),
                ("certificate_indigency", "view_indigency"),
                ("good_moral", "view_goodmoral"),
                ("first_job_seeker", "view_firstjob"),
                ("activity_logs", "activity_log_view"),
                ("settings", "system_settings"),
            ]
            for module, endpoint in permission_targets:
                if user_can_access(user, module):
                    return redirect(url_for(endpoint))
            abort(403, description="No modules are assigned to this staff account.")
        return redirect(url_for("auth.login"))

    @app.route("/admin")
    def admin_dashboard():
        if session.get("role") != "admin":
            return redirect(url_for("auth.login"))

        counts = {
            "barangay_id": BarangayID.query.filter(BarangayID.archived_at.is_(None)).count(),
            "clearance": Clearance.query.filter(Clearance.archived_at.is_(None)).count(),
            "indigency": Indigency.query.filter(Indigency.archived_at.is_(None)).count(),
            "goodmoral": GoodMoral.query.filter(GoodMoral.archived_at.is_(None)).count(),
            "firstjob": FirstJobSeeker.query.filter(FirstJobSeeker.archived_at.is_(None)).count(),
            "households": Household.query.count()
        }

        return render_template("dashboard_admin.html", counts=counts)

    @app.route("/staff")
    def staff_dashboard():
        if session.get("role") != "staff":
            return redirect(url_for("auth.login"))
        return render_template("dashboard_secretary.html")

    @app.route("/households")
    def households_dashboard():
        if session.get("role") not in ("admin", "staff"):
            return redirect(url_for("auth.login"))

        q = (request.args.get("q") or "").strip()
        query = Household.query

        if q:
            like = f"%{q}%"
            query = query.filter(
                or_(
                    Household.household_no.ilike(like),
                    Household.household_name.ilike(like),
                    Household.address.ilike(like)
                )
            )

        households = query.order_by(Household.id.desc()).all()
        household_rows = []

        for hh in households:
            residents = Resident.query.filter_by(household_id=hh.id).order_by(
                Resident.is_household_head.desc(), Resident.last_name.asc(), Resident.first_name.asc()
            ).all()
            head = next((r for r in residents if r.is_household_head), None)
            household_rows.append({
                "id": hh.id,
                "household_no": hh.household_no,
                "household_name": hh.household_name or "—",
                "head_name": head.full_name if head else (hh.household_name or "—"),
                "address": hh.address or "—",
                "member_count": len(residents),
                "transaction_count": len(collect_household_transactions(hh, residents=residents, persist=False)),
                "created_at": hh.created_at.strftime("%Y-%m-%d") if hh.created_at else ""
            })

        return render_template(
            "households_dashboard.html",
            title="Household Dashboard",
            households=household_rows,
            total_households=Household.query.count(),
            total_members=Resident.query.count(),
            q=q
        )

    @app.route("/households/<int:household_id>")
    def household_details(household_id):
        if session.get("role") not in ("admin", "staff"):
            return redirect(url_for("auth.login"))

        household = Household.query.get_or_404(household_id)
        residents = Resident.query.filter_by(household_id=household.id).order_by(
            Resident.is_household_head.desc(), Resident.last_name.asc(), Resident.first_name.asc()
        ).all()
        transactions = collect_household_transactions(household, residents=residents, persist=True)

        return render_template(
            "household_details.html",
            title=f"Household {household.household_no}",
            household=household,
            residents=residents,
            transactions=transactions
        )

    # -------------------------------------------------------
    # Generic register_routes for modules
    # -------------------------------------------------------
    def register_routes(prefix, Model, template, title):
        endpoint_name = f"view_{prefix}"

        def view_func():
            if request.method == "POST":
                validation_errors = validate_document_form(prefix, request.form)
                if validation_errors:
                    flash("Record was not saved. " + " ".join(validation_errors), "danger")
                    return redirect(request.url)

                duplicate = find_duplicate_document(Model, request.form)
                if duplicate is not None:
                    resident_name = compose_name(
                        request.form.get("first_name"), request.form.get("middle_name"),
                        request.form.get("last_name"), request.form.get("suffix"),
                    )
                    flash(
                        f"Record was not saved. {resident_name} already has an existing "
                        f"{title} record (Record #{duplicate.id}). Please edit the existing record instead.",
                        "danger",
                    )
                    return redirect(request.url)

                obj = Model()
                data = request.form.to_dict()

                for col in Model.__table__.columns:
                    colname = col.name
                    if colname in INTERNAL_FORM_COLUMNS:
                        continue
                    val = data.get(colname)
                    if val and column_is_date(col):
                        try:
                            val = datetime.strptime(val, "%Y-%m-%d").date()
                        except Exception:
                            val = None
                    if val and column_is_numeric(col):
                        try:
                            if col.type.__class__.__name__.lower() in ("integer", "bigint", "smallint"):
                                val = int(val)
                            else:
                                val = float(val)
                        except Exception:
                            pass
                    setattr(obj, colname, val)

                receipt_number = (data.get("receipt_number") or "").strip()
                if len(receipt_number) > 100:
                    flash("Receipt number must be 100 characters or fewer.", "danger")
                    return redirect(request.url)
                obj.receipt_number = receipt_number or None

                if prefix == "barangay_id":
                    try:
                        uploaded_photo = selected_id_photo(request.files)
                        if uploaded_photo:
                            obj.photo_path = save_validated_image(
                                uploaded_photo,
                                ID_PHOTO_DIR,
                                "uploads/barangay_id",
                                "Barangay ID photo",
                            )
                    except ValueError as error:
                        flash(str(error), "danger")
                        return redirect(request.url)

                sync_document_identity(obj, request.form)

                if hasattr(obj, "status") and not obj.status:
                    obj.status = "Valid"
                apply_record_validity(obj)

                db.session.add(obj)
                db.session.commit()

                log_activity(
                    session.get("username"), "CREATE", Model.__tablename__ or prefix, obj.id,
                    new_values=snapshot_record(obj), record_label=getattr(obj, "full_name", None) or best_display(obj)
                )
                flash(f"{title} created successfully!", "success")
                return redirect(request.url)

            q = request.args.get("q", "").strip()
            month = request.args.get("month", "")
            year = request.args.get("year", "")

            qry = Model.query.filter(Model.archived_at.is_(None))
            if q:
                like = f"%{q}%"
                text_cols = [
                    getattr(Model, c.name)
                    for c in Model.__table__.columns
                    if hasattr(c.type, "length") or c.type.__class__.__name__.lower() in ("text", "varchar", "string")
                ]
                if text_cols:
                    qry = qry.filter(or_(*[col.ilike(like) for col in text_cols]))

            if month and year and "date_issued" in Model.__table__.columns.keys():
                qry = qry.filter(
                    db.func.strftime("%m", Model.date_issued) == f"{int(month):02d}",
                    db.func.strftime("%Y", Model.date_issued) == year
                )

            records_orm = qry.order_by(Model.id.desc()).all()
            today = datetime.now(timezone.utc).date()
            for r in records_orm:
                apply_record_validity(r, today=today)
            db.session.commit()

            records = [row_to_dict(r, Model) for r in records_orm]
            headers = model_headers(Model)
            fields = make_fields_from_model(Model, prefix)

            page = request.args.get("page", 1, type=int)
            per_page = 10
            total = len(records)
            start = (page - 1) * per_page
            end = start + per_page
            page_records = records[start:end]

            class PageObj:
                def __init__(self, page, per_page, total):
                    self.page = page
                    self.per_page = per_page
                    self.total = total
                    self.pages = (total + per_page - 1) // per_page

            page_obj = PageObj(page, per_page, total)
            return render_template(
                template,
                title=title,
                records=page_records,
                page_obj=page_obj,
                q=q,
                month=month,
                year=year,
                route_name=prefix,
                headers=headers,
                fields=fields,
                households=Household.query.order_by(Household.household_name.asc()).all()
            )

        app.add_url_rule(f"/{prefix}", endpoint=endpoint_name, view_func=view_func, methods=["GET", "POST"])

    # register module routes
    register_routes("barangay_id", BarangayID, "barangay_id.html", "Barangay ID")
    register_routes("clearance", Clearance, "clearance.html", "Clearance")
    register_routes("indigency", Indigency, "indigency.html", "Indigency")
    register_routes("goodmoral", GoodMoral, "good_moral.html", "Good Moral")
    register_routes("firstjob", FirstJobSeeker, "job_seeker.html", "First Job Seeker")

    @app.route("/api/household_suggestions")
    def household_suggestions():
        last_name = (request.args.get("last_name") or "").strip()
        if not last_name:
            return jsonify({"matches": []})

        matches = Household.query.filter(
            db.func.lower(Household.household_name) == last_name.lower()
        ).order_by(Household.id.asc()).all()

        payload = []
        for hh in matches:
            members = Resident.query.filter_by(household_id=hh.id).order_by(Resident.id.asc()).all()
            payload.append({
                "id": hh.id,
                "household_no": hh.household_no,
                "household_name": hh.household_name,
                "address": hh.address,
                "members": [
                    {"id": m.id, "name": m.full_name, "relationship": m.relationship_to_head or "Member"}
                    for m in members
                ]
            })
        return jsonify({"matches": payload})

    @app.route("/api/resident_check")
    def resident_check():
        rtype = (request.args.get("rtype") or "").strip()
        Model = DOCUMENT_MODEL_MAP.get(rtype)
        if Model is None:
            return jsonify({"resident": None, "documents": [], "duplicate": None})

        resident = find_existing_resident_for_form(request.args)
        duplicate = find_duplicate_document(Model, request.args)
        if resident is None and duplicate is None:
            return jsonify({"resident": None, "documents": [], "duplicate": None})

        documents = []
        for document_rtype, DocumentModel in DOCUMENT_MODEL_MAP.items():
            query = DocumentModel.query.filter(DocumentModel.archived_at.is_(None))
            records = query.order_by(DocumentModel.id.asc()).all()
            for record in records:
                if resident is not None and getattr(record, "resident_id", None) == resident.id:
                    matched = True
                else:
                    matched = person_matches_form(record, request.args)
                if matched:
                    documents.append({
                        "rtype": document_rtype,
                        "label": DOCUMENT_LABELS[document_rtype],
                        "record_id": record.id,
                    })

        resident_payload = None
        if resident is not None:
            resident_payload = {
                "id": resident.id,
                "name": resident.full_name,
                "household_no": resident.household.household_no if resident.household else None,
            }
        return jsonify({
            "resident": resident_payload,
            "documents": documents,
            "duplicate": ({
                "record_id": duplicate.id,
                "label": DOCUMENT_LABELS[rtype],
            } if duplicate is not None else None),
        })

    # ---------------------------
    # Edit / Delete / Print
    # ---------------------------
    @app.route("/<rtype>/edit/<int:id>", methods=["GET","POST"])
    def edit_record(rtype,id):
        Model = DOCUMENT_MODEL_MAP.get(rtype)
        if not Model:
            flash("Invalid type","danger")
            return redirect(url_for("index"))
        record = Model.query.filter(Model.id == id, Model.archived_at.is_(None)).first_or_404()
        if request.method=="POST":
            validation_errors = validate_document_form(rtype, request.form)
            if validation_errors:
                flash("Changes were not saved. " + " ".join(validation_errors), "danger")
                return redirect(request.url)

            duplicate = find_duplicate_document(Model, request.form, exclude_id=record.id)
            if duplicate is not None:
                flash(
                    f"Changes were not saved because this person already has another "
                    f"{DOCUMENT_LABELS[rtype]} record (Record #{duplicate.id}).",
                    "danger",
                )
                return redirect(request.url)

            previous_values = snapshot_record(record)
            for col in Model.__table__.columns:
                if col.name in INTERNAL_FORM_COLUMNS:
                    continue
                val = request.form.get(col.name)
                if val and column_is_date(col):
                    try:
                        val=datetime.strptime(val,"%Y-%m-%d").date()
                    except Exception:
                        val=None
                if val and column_is_numeric(col):
                    try:
                        if col.type.__class__.__name__.lower() in ("integer","bigint","smallint"):
                            val=int(val)
                        else:
                            val=float(val)
                    except Exception:
                        pass
                setattr(record,col.name,val)
            old_photo_path = getattr(record, "photo_path", None)
            new_photo_path = None
            if rtype == "barangay_id":
                try:
                    uploaded_photo = selected_id_photo(request.files)
                    if uploaded_photo:
                        new_photo_path = save_validated_image(
                            uploaded_photo,
                            ID_PHOTO_DIR,
                            "uploads/barangay_id",
                            "Barangay ID photo",
                        )
                        record.photo_path = new_photo_path
                    elif request.form.get("remove_photo") == "1":
                        record.photo_path = None
                except ValueError as error:
                    flash(str(error), "danger")
                    return redirect(request.url)
            old_household_id = getattr(record, "household_id", None)
            old_resident_id = getattr(record, "resident_id", None)

            sync_document_identity(record, request.form)
            db.session.flush()

            if old_household_id and old_household_id != getattr(record, "household_id", None):
                cleanup_household_references(old_household_id, moved_resident_id=old_resident_id)

            apply_record_validity(record)
            db.session.commit()

            if rtype == "barangay_id" and old_photo_path and old_photo_path != record.photo_path:
                delete_static_upload(old_photo_path, "uploads/barangay_id")

            log_activity(
                session.get("username"), "UPDATE", Model.__tablename__ or rtype, record.id,
                previous_values=previous_values, new_values=snapshot_record(record),
                record_label=getattr(record, "full_name", None) or best_display(record)
            )
            flash("Updated successfully!","success")
            return redirect(url_for(f"view_{rtype}"))
        record_dict=row_to_dict(record,Model)
        columns=model_columns(Model)
        headers=model_headers(Model)
        fields=make_fields_from_model(Model, rtype)
        return render_template("edit_generic.html",record=record_dict,columns=columns,rtype=rtype,headers=headers,fields=fields, households=Household.query.order_by(Household.household_name.asc()).all())

    @app.route("/<rtype>/delete/<int:id>", methods=["POST"])
    def delete_record(rtype, id):
        Model = DOCUMENT_MODEL_MAP.get(rtype)
        if not Model:
            flash("Invalid type", "danger")
            return redirect(url_for("index"))

        record = Model.query.filter(Model.id == id, Model.archived_at.is_(None)).first_or_404()
        previous_values = snapshot_record(record)
        record_display = getattr(record, "full_name", None) or best_display(record)

        record.archived_at = datetime.now(timezone.utc)
        record.archived_by = session.get("username")
        db.session.commit()

        log_activity(
            session.get("username"), "ARCHIVE", Model.__tablename__ or rtype, record.id,
            previous_values=previous_values, new_values=snapshot_record(record),
            record_label=record_display
        )

        flash("Record archived successfully!", "success")
        return redirect(url_for(f"view_{rtype}"))

    @app.route("/<rtype>/receipt/<int:id>", methods=["GET", "POST"])
    def receipt_number(rtype, id):
        Model = DOCUMENT_MODEL_MAP.get(rtype)
        if not Model:
            abort(404)
        record = Model.query.filter(Model.id == id, Model.archived_at.is_(None)).first_or_404()

        if request.method == "POST":
            previous_values = {"receipt_number": record.receipt_number}
            receipt = (request.form.get("receipt_number") or "").strip()
            if len(receipt) > 100:
                flash("Receipt number must be 100 characters or fewer.", "danger")
                return redirect(url_for("receipt_number", rtype=rtype, id=id))
            record.receipt_number = receipt or None
            db.session.commit()
            log_activity(
                session.get("username"), "UPDATE", Model.__tablename__, record.id,
                previous_values=previous_values,
                new_values={"receipt_number": record.receipt_number},
                record_label=getattr(record, "full_name", None) or best_display(record),
                module=DOCUMENT_LABELS[rtype],
            )
            flash("Receipt number updated.", "success")
            return redirect(url_for(f"view_{rtype}"))

        return render_template(
            "receipt_number.html",
            record=record,
            rtype=rtype,
            document_title=DOCUMENT_LABELS[rtype],
        )

    @app.route("/certificate/<rtype>/<int:id>")
    def certificate_print(rtype, id):
        Model = DOCUMENT_MODEL_MAP.get(rtype)
        if not Model:
            abort(404)
        record = Model.query.filter(Model.id == id, Model.archived_at.is_(None)).first_or_404()
        apply_record_validity(record)
        if rtype == "barangay_id":
            template = active_barangay_id_template()
            db.session.commit()
            issued_date = record.date_issued or (
                record.created_at.date() if getattr(record, "created_at", None) else datetime.now(timezone.utc).date()
            )
            log_activity(
                session.get("username"), "CERTIFICATE ISSUANCE", Model.__tablename__, record.id,
                new_values={"template_id": template.id, "template_name": template.name, "document": "Barangay ID"},
                record_label=getattr(record, "full_name", None) or best_display(record),
                module=DOCUMENT_LABELS[rtype],
            )
            return render_template(
                "barangay_id_print.html",
                record=record,
                id_template=template,
                id_number=f"B632-{record.id:05d}",
                issued_date=issued_date,
                rtype=rtype,
                auto_print=request.args.get("autoprint") == "1",
            )

        template = active_certificate_template()
        document_title, body_paragraphs = certificate_content(template, rtype, record)
        db.session.commit()

        log_activity(
            session.get("username"), "CERTIFICATE ISSUANCE", Model.__tablename__, record.id,
            new_values={"template_id": template.id, "template_name": template.name},
            record_label=getattr(record, "full_name", None) or best_display(record),
            module=DOCUMENT_LABELS[rtype],
        )
        return render_template(
            "certificate_print.html",
            record=record,
            record_data=row_to_dict(record, Model),
            certificate_template=template,
            document_title=document_title,
            body_paragraphs=body_paragraphs,
            rtype=rtype,
            auto_print=request.args.get("autoprint") == "1",
        )

    @app.route("/print")
    def print_view():
        rtype = request.args.get("rtype")
        month = request.args.get("month")
        year = request.args.get("year")
        mapping = {key: (Model, DOCUMENT_LABELS[key]) for key, Model in DOCUMENT_MODEL_MAP.items()}
        if rtype not in mapping:
            flash("Invalid print type","danger")
            return redirect(url_for("index"))
        Model,title = mapping[rtype]
        qry = Model.query.filter(Model.archived_at.is_(None))
        if month and year and "date_issued" in Model.__table__.columns.keys():
            qry = qry.filter(db.func.strftime("%m",Model.date_issued)==f"{int(month):02d}",db.func.strftime("%Y",Model.date_issued)==year)
        records_orm = qry.order_by(Model.id.asc()).all()
        today=datetime.now(timezone.utc).date()
        for r in records_orm:
            apply_record_validity(r, today=today)
        db.session.commit()
        records=[row_to_dict(r,Model) for r in records_orm]

        if request.args.get("export")=="csv":
            import io
            si=io.StringIO()
            writer=csv.writer(si)
            cols=[c.name for c in Model.__table__.columns if c.name not in {"archived_at", "archived_by"}]
            writer.writerow(cols)
            for r in records:
                row_vals=[]
                for c in cols:
                    v=r.get(c)
                    if isinstance(v,(datetime,)):
                        row_vals.append(v.date().isoformat())
                    else:
                        row_vals.append("" if v is None else str(v))
                writer.writerow(row_vals)
            resp=make_response(si.getvalue())
            resp.headers["Content-Disposition"]=f"attachment; filename={rtype}_{month or 'all'}_{year or 'all'}.csv"
            resp.headers["Content-Type"]="text/csv"
            return resp

        return render_template("printable.html",records=records,title=title,month=month,year=year)

    # ---------------------------
    # Activity Log
    # ---------------------------
    @app.route("/activity_log")
    def activity_log_view():
        if session.get("role") not in ("admin", "staff"):
            return redirect(url_for("auth.login"))

        from sqlalchemy import or_

        q = request.args.get("q", "").strip()
        base_query = ActivityLog.query


        if q:
            base_query = base_query.filter(
                or_(
                    ActivityLog.user.ilike(f"%{q}%"),
                    ActivityLog.action.ilike(f"%{q}%"),
                    ActivityLog.table_name.ilike(f"%{q}%"),
                    ActivityLog.record_id.ilike(f"%{q}%"),
                    ActivityLog.module.ilike(f"%{q}%"),
                    ActivityLog.user_role.ilike(f"%{q}%")
                )
            )


        page = int(request.args.get("page", 1))
        per_page = 10
        total_logs = base_query.count()

        logs = (
            base_query.order_by(ActivityLog.timestamp.desc())
            .offset((page - 1) * per_page)
            .limit(per_page)
            .all()
        )

        gmt8 = timezone(timedelta(hours=8))

        table_map = {
            "barangay_id": BarangayID,
            "clearance": Clearance,
            "indigency": Indigency,
            "goodmoral": GoodMoral,
            "good_moral": GoodMoral,
            "firstjob": FirstJobSeeker,
            "first_job_seeker": FirstJobSeeker,
            "first_job": FirstJobSeeker,
            "users": User,
            "user": User
        }

        def resolve_model(table_name):
            """Match table_name to model even with s/plurals."""
            if not table_name:
                return None
            t = table_name.lower().strip()
            if t in table_map:
                return table_map[t]
            t2 = t.rstrip("s")
            for key, M in table_map.items():
                if key.rstrip("s") == t2:
                    return M
            return None

        def get_record_display_name(record):
            """Get readable record name."""
            if not record:
                return None
            for attr in ("name", "full_name", "username", "first_name", "resident_name", "title"):
                if hasattr(record, attr) and getattr(record, attr):
                    return getattr(record, attr)
            if hasattr(record, "id"):
                return f"ID {record.id}"
            return None


        for log in logs:

            # Timestamp → GMT+8
            if log.timestamp:
                if log.timestamp.tzinfo is None:
                    log.timestamp = log.timestamp.replace(tzinfo=timezone.utc)
                log.timestamp = log.timestamp.astimezone(gmt8)

            log.module_display = log.module or pretty_module_name(log.table_name)
            if not log.user_role:
                historical_user = User.query.filter_by(username=log.user).first()
                log.user_role = historical_user.role if historical_user else "Legacy"

            try:
                parsed_changes = json.loads(log.changed_fields or "{}")
            except (TypeError, ValueError):
                parsed_changes = {}
            log.change_rows = [
                {
                    "field": key.replace("_", " ").title(),
                    "old": values.get("old"),
                    "new": values.get("new"),
                }
                for key, values in parsed_changes.items()
            ]

            Model = resolve_model(log.table_name)

            if log.record_label:
                log.record_name = log.record_label
                continue


            if log.record_id and not str(log.record_id).isdigit():
                log.record_name = log.record_id
                continue


            if log.table_name and log.table_name.lower().rstrip("s") == "user":

                if log.record_id:
                    try:
                        uid = int(str(log.record_id).split(" ")[0])
                        user_obj = db.session.get(User, uid)
                    except:
                        user_obj = None

                    if user_obj:
                        log.record_name = f"{user_obj.id} - {user_obj.username}"
                    else:
                        # user deleted – still show ID
                        log.record_name = str(log.record_id)
                else:
                    # fallback: show who performed the action (very rare)
                    log.record_name = log.user

                continue


            if Model and log.record_id:
                try:
                    clean_id = int(str(log.record_id).split(" ")[0])
                    record = db.session.get(Model, clean_id)
                except:
                    record = None

                if record:
                    rn = get_record_display_name(record)
                    log.record_name = rn if rn else str(log.record_id)
                else:
                    # record deleted – still show ID
                    log.record_name = str(log.record_id)
            else:
                # fallback
                log.record_name = str(log.record_id)


        class PageObj:
            def __init__(self, page, per_page, total):
                self.page = page
                self.per_page = per_page
                self.total = total

            @property
            def has_previous(self):
                return self.page > 1

            @property
            def has_next(self):
                return self.page * self.per_page < self.total

            @property
            def previous_page_number(self):
                return self.page - 1

            @property
            def next_page_number(self):
                return self.page + 1

            @property
            def num_pages(self):
                from math import ceil
                return ceil(self.total / self.per_page)

        page_obj = PageObj(page, per_page, total_logs)

        return render_template(
            "activity_log.html",
            logs=logs,
            page_obj=page_obj
        )

    # ---------------------------
    # Export logs to Excel
    # ---------------------------
    @app.route("/export-logs-excel")
    def export_logs_excel():
        logs = ActivityLog.query.order_by(ActivityLog.timestamp.desc()).all()

        wb = Workbook()
        ws = wb.active
        ws.title = "Activity Logs"

        ws.append([
            "ID", "User", "User Role", "Module", "Action", "Record ID",
            "Record", "Previous Values", "New Values", "Changed Fields", "Timestamp"
        ])

        # same robust mapping used above
        table_map_candidates = {
            "barangay_id": BarangayID,
            "clearance": Clearance,
            "indigency": Indigency,
            "goodmoral": GoodMoral,
            "good_moral": GoodMoral,
            "firstjob": FirstJobSeeker,
            "first_job_seeker": FirstJobSeeker,
            "user": User,
            "users": User
        }

        def resolve_model(table_name):
            if not table_name:
                return None
            t = table_name.lower()
            if t in table_map_candidates:
                return table_map_candidates[t]
            t_stripped = t.rstrip("s")
            for key, M in table_map_candidates.items():
                if key in t or t in key or key.rstrip("s") == t_stripped:
                    return M
            return None

        def get_record_display_name_for_export(record):
            if not record:
                return ""
            for attr in ("name", "full_name", "username", "first_name", "title"):
                if hasattr(record, attr) and getattr(record, attr):
                    return getattr(record, attr)
            if hasattr(record, "id"):
                return str(getattr(record, "id"))
            return ""

        for log in logs:
            ts = ""
            if log.timestamp:
                if log.timestamp.tzinfo is None:
                    log.timestamp = log.timestamp.replace(tzinfo=timezone.utc)
                ts = log.timestamp.astimezone(
                    timezone(timedelta(hours=8))
                ).strftime("%Y-%m-%d %H:%M:%S")

            Model = resolve_model(log.table_name)
            if log.record_label:
                record_name = log.record_label
            elif Model and log.record_id:
                try:
                    record = db.session.get(Model, int(str(log.record_id).split(" ")[0]))
                except Exception:
                    record = None
                record_name = get_record_display_name_for_export(record)
            else:
                record_name = ""

            ws.append([
                log.id,
                log.user,
                log.user_role or "Legacy",
                log.module or pretty_module_name(log.table_name),
                log.action,
                log.record_id,
                record_name,
                log.previous_values or "{}",
                log.new_values or "{}",
                log.changed_fields or "{}",
                ts
            ])

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        filename = f"activity_logs_{datetime.now().strftime('%Y-%m-%d')}.xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    @app.route("/system_settings")
    def system_settings():
        return render_template("system_settings.html")

    # ---------------------------
    # Account Settings 
    # ---------------------------
    @app.route("/account_settings")
    def account_settings():
        if session.get("role") != "admin":
            flash("Admins only!", "danger")
            return redirect(url_for("index"))

        users = User.query.filter(User.archived_at.is_(None)).order_by(User.id.asc()).all()
        permissions = {user.id: permission_map_for_user(user) for user in users}
        return render_template(
            "account_settings.html",
            users=users,
            permissions=permissions,
            modules=MODULES,
            admin_only_modules=ADMIN_ONLY_MODULES,
        )

    @app.route("/account/add", methods=["POST"])
    def add_user():
        if session.get("role") != "admin":
            return redirect(url_for("index"))

        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        role = (request.form.get("role") or "staff").strip().lower()

        if not re.fullmatch(r"[A-Za-z0-9_.-]{3,80}", username):
            flash("Username must be 3-80 characters and use only letters, numbers, dot, dash, or underscore.", "danger")
            return redirect(url_for("account_settings"))
        if role not in {"admin", "staff"}:
            flash("Invalid user role.", "danger")
            return redirect(url_for("account_settings"))
        if len(password) < 8:
            flash("Temporary password must contain at least 8 characters.", "danger")
            return redirect(url_for("account_settings"))

        if User.query.filter_by(username=username).first():
            flash("Username already exists!", "danger")
            return redirect(url_for("account_settings"))

        new_user = User(
            username=username,
            password=generate_password_hash(password),
            role=role,
            must_change_password=(role == "staff"),
        )
        db.session.add(new_user)
        db.session.flush()

        if role == "staff":
            selected_permissions = set(request.form.getlist("permissions")) or DEFAULT_STAFF_PERMISSIONS
            for module_key in MODULES:
                db.session.add(UserPermission(
                    user_id=new_user.id,
                    module=module_key,
                    allowed=(module_key in selected_permissions and module_key not in ADMIN_ONLY_MODULES),
                ))
        db.session.commit()

        log_activity(
            session.get("username"), "USER CREATION", "users", new_user.id,
            new_values={
                "username": new_user.username,
                "role": new_user.role,
                "must_change_password": bool(new_user.must_change_password),
                "permissions": permission_map_for_user(new_user),
            },
            record_label=new_user.username,
        )
        flash("User created. Staff must change the temporary password during first login.", "success")
        return redirect(url_for("account_settings"))

    @app.route("/account/update_password", methods=["POST"])
    def update_password():
        if session.get("role") != "admin":
            abort(403)
        username = request.form.get("username")
        new_password = request.form.get("new_password")
        confirm_password = request.form.get("confirm_password")

        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password.", "danger")
            return redirect(url_for("account_settings"))

        if new_password != confirm_password:
            flash("Passwords do not match!", "danger")
            return redirect(url_for("account_settings"))

        if not is_strong_password(new_password):
            flash("Use at least 8 characters with uppercase, lowercase, number, and special character.", "danger")
            return redirect(url_for("account_settings"))

        user = User.query.filter_by(username=username, archived_at=None).first()
        if not user:
            flash("User not found!", "danger")
            return redirect(url_for("account_settings"))

        previous = {"must_change_password": bool(user.must_change_password)}
        user.password = generate_password_hash(new_password)
        user.must_change_password = user.role == "staff"
        db.session.commit()

        log_activity(
            session.get("username"), "PASSWORD CHANGE", "users", user.id,
            previous_values=previous,
            new_values={"must_change_password": bool(user.must_change_password), "temporary_password_assigned": True},
            record_label=user.username,
        )
        if user.role == "staff":
            flash("Temporary password updated. Staff must change it at next login.", "success")
        else:
            flash("Administrator password updated.", "success")
        return redirect(url_for("account_settings"))

    @app.route("/account/reset/<int:user_id>", methods=["POST"])
    def reset_user_password(user_id):
        if session.get("role") != "admin":
            return redirect(url_for("index"))
        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password.", "danger")
            return redirect(url_for("account_settings"))

        user = User.query.get_or_404(user_id)
        generated_password = temporary_password()
        previous = {"must_change_password": bool(user.must_change_password)}
        user.password = generate_password_hash(generated_password)
        user.must_change_password = user.role == "staff"
        db.session.commit()

        log_activity(
            session.get("username"), "PASSWORD CHANGE", "users", user.id,
            previous_values=previous,
            new_values={"must_change_password": bool(user.must_change_password), "temporary_password_assigned": True},
            record_label=user.username,
        )
        flash(f"Temporary password for {user.username}: {generated_password}", "warning")
        return redirect(url_for("account_settings"))

    @app.route("/account/delete/<int:user_id>", methods=["POST"])
    def delete_user(user_id):
        if session.get("role") != "admin":
            return redirect(url_for("index"))

        user = User.query.filter(User.id == user_id, User.archived_at.is_(None)).first_or_404()
        if user.id == session.get("user_id"):
            flash("You cannot archive your own account.", "danger")
            return redirect(url_for("account_settings"))

        previous = snapshot_record(user)
        user.archived_at = datetime.now(timezone.utc)
        user.archived_by = session.get("username")
        db.session.commit()

        log_activity(
            session.get("username"), "ARCHIVE", "users", user.id,
            previous_values=previous, new_values=snapshot_record(user),
            record_label=user.username,
        )
        flash("User archived.", "success")
        return redirect(url_for("account_settings"))

    @app.route("/account/permissions/<int:user_id>", methods=["POST"])
    def update_user_permissions(user_id):
        if session.get("role") != "admin":
            abort(403)
        user = User.query.filter(User.id == user_id, User.archived_at.is_(None)).first_or_404()
        if user.role != "staff":
            flash("Custom module permissions apply to Staff accounts only.", "warning")
            return redirect(url_for("account_settings"))

        previous = permission_map_for_user(user)
        selected = set(request.form.getlist("permissions"))
        for module_key in MODULES:
            permission = UserPermission.query.filter_by(user_id=user.id, module=module_key).first()
            if permission is None:
                permission = UserPermission(user_id=user.id, module=module_key)
                db.session.add(permission)
            permission.allowed = module_key in selected and module_key not in ADMIN_ONLY_MODULES
        db.session.commit()

        updated = permission_map_for_user(user)
        log_activity(
            session.get("username"), "UPDATE", "users", user.id,
            previous_values={"permissions": previous},
            new_values={"permissions": updated},
            record_label=user.username,
            module="User Management",
        )
        flash(f"Permissions updated for {user.username}.", "success")
        return redirect(url_for("account_settings"))

    # ---------------------------
    # Backup / Restore / Reset
    # ---------------------------

    def get_db_path():
        uri = app.config["SQLALCHEMY_DATABASE_URI"]
        if uri.startswith("sqlite:///"):
            return os.path.abspath(uri.replace("sqlite:///", ""))
        return None

    @app.route("/backup_recovery", methods=["GET", "POST"])
    def backup_recovery():
        if session.get("role") != "admin":
            abort(403)
        if not sensitive_access_is_valid("backup"):
            return verify_sensitive_entry(
                "backup",
                "Backup & Recovery",
                "Enter your administrator password before opening this sensitive module.",
            )
        return render_template("backup_recovery.html")

    @app.route("/backup_database", methods=["GET", "POST"])
    def backup_database():
        if request.method != "POST":
            return redirect(url_for("backup_recovery"))
        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password. Backup cancelled.", "danger")
            return redirect(url_for("backup_recovery"))
        try:
            db_path = get_db_path()

            if not os.path.exists(db_path):
                raise FileNotFoundError("Database file not found!")

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = os.path.join(BACKUP_DIR, f"brgy_backup_{timestamp}.db")

            source = sqlite3.connect(db_path)
            destination = sqlite3.connect(backup_file)
            try:
                source.backup(destination)
            finally:
                destination.close()
                source.close()

            log_activity(
                session.get("username"), "BACKUP", "database", "brgy.db",
                new_values={"backup_file": os.path.basename(backup_file)},
                record_label=os.path.basename(backup_file),
                module="Backup & Restore",
            )
            return send_file(
                backup_file,
                as_attachment=True,
                download_name=os.path.basename(backup_file),
                mimetype="application/x-sqlite3",
            )

        except Exception as e:
            flash(f"Backup failed: {e}", "danger")
            return redirect(url_for("backup_recovery"))

    @app.route("/restore_database", methods=["POST"])
    def restore_database():
        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password. Restore cancelled.", "danger")
            return redirect(url_for("backup_recovery"))

        temp_path = None
        backup_conn = None
        try:
            file = request.files.get("db_file")
            if not file or not (file.filename or "").lower().endswith(".db"):
                flash("Invalid file!", "danger")
                return redirect(url_for("backup_recovery"))

            fd, temp_path = tempfile.mkstemp(prefix="brgy_restore_", suffix=".db")
            os.close(fd)
            file.save(temp_path)

            backup_conn = sqlite3.connect(temp_path)
            integrity = backup_conn.execute("PRAGMA integrity_check").fetchone()
            if not integrity or str(integrity[0]).lower() != "ok":
                raise ValueError("Uploaded database failed the integrity check.")

            live_db_path = get_db_path()
            pre_restore = os.path.join(BACKUP_DIR, f"pre_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db")
            source = sqlite3.connect(live_db_path)
            destination = sqlite3.connect(pre_restore)
            try:
                source.backup(destination)
            finally:
                destination.close()
                source.close()

            db.session.remove()
            live_conn = sqlite3.connect(live_db_path)
            try:
                protected_tables = {"user", "user_permissions"}
                backup_tables = {
                    row[0] for row in backup_conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
                    ).fetchall()
                }
                live_tables = {
                    row[0] for row in live_conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
                    ).fetchall()
                }

                for table_name in sorted(backup_tables & live_tables):
                    if table_name.lower() in protected_tables:
                        continue
                    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", table_name):
                        raise ValueError("Unsafe table name detected in backup.")

                    quoted_table = f'"{table_name}"'
                    backup_columns = [row[1] for row in backup_conn.execute(f"PRAGMA table_info({quoted_table})")]
                    live_columns = [row[1] for row in live_conn.execute(f"PRAGMA table_info({quoted_table})")]
                    common_columns = [col for col in live_columns if col in backup_columns]
                    if not common_columns:
                        continue
                    for col in common_columns:
                        if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", col):
                            raise ValueError("Unsafe column name detected in backup.")

                    quoted_columns = ", ".join(f'"{col}"' for col in common_columns)
                    live_conn.execute(f"DELETE FROM {quoted_table}")
                    rows = backup_conn.execute(
                        f"SELECT {quoted_columns} FROM {quoted_table}"
                    ).fetchall()
                    if rows:
                        placeholders = ",".join("?" for _ in common_columns)
                        live_conn.executemany(
                            f"INSERT INTO {quoted_table} ({quoted_columns}) VALUES ({placeholders})",
                            rows,
                        )
                live_conn.commit()
            finally:
                live_conn.close()
                backup_conn.close()
                backup_conn = None

            db.engine.dispose()
            init_db(app)
            log_activity(
                session.get("username"), "RESTORE DATABASE", "database", "brgy.db",
                previous_values={"automatic_backup": os.path.basename(pre_restore)},
                new_values={"uploaded_file": secure_filename(file.filename)},
                record_label="brgy.db",
                module="Backup & Restore",
            )
            flash("Database restored successfully! Users and staff permissions were preserved.", "success")
            return redirect(url_for("backup_recovery"))

        except Exception as e:
            db.session.rollback()
            flash(f"Restore failed: {e}", "danger")
            return redirect(url_for("backup_recovery"))
        finally:
            if backup_conn is not None:
                backup_conn.close()
            if temp_path and os.path.exists(temp_path):
                os.remove(temp_path)

    @app.route("/reset_database", methods=["POST"])
    def reset_database():
        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password. Reset cancelled.", "danger")
            return redirect(url_for("backup_recovery"))
        try:
            db.session.rollback()
            protected_tables = ["user", "user_permissions", "certificate_templates", "barangay_id_templates"]

            meta = db.metadata

            for table in reversed(meta.sorted_tables):
                if table.name.lower() not in protected_tables:
                    db.session.execute(table.delete())

            db.session.commit()

            log_activity(
                session.get("username"), "RESET DATABASE", "database", "brgy.db",
                previous_values={"system_data": "Existing records"},
                new_values={"system_data": "Clean state", "users_preserved": True},
                record_label="System reset",
                module="Backup & Restore",
            )
            flash("System reset successfully! (Users preserved)", "warning")
            return redirect(url_for("backup_recovery"))

        except Exception as e:
            db.session.rollback()
            flash(f"Reset failed: {e}", "danger")
            return redirect(url_for("backup_recovery"))

    # ---------------------------
    # Archive dashboard
    # ---------------------------
    archive_models = {
        "barangay_id": (BarangayID, "Barangay ID"),
        "clearance": (Clearance, "Barangay Clearance"),
        "indigency": (Indigency, "Certificate of Indigency"),
        "goodmoral": (GoodMoral, "Good Moral Character"),
        "firstjob": (FirstJobSeeker, "First Time Job Seeker"),
        "user": (User, "User Management"),
    }

    @app.route("/archive", methods=["GET", "POST"])
    def archive_dashboard():
        if session.get("role") != "admin":
            abort(403)
        if not sensitive_access_is_valid("archive"):
            return verify_sensitive_entry(
                "archive",
                "Archive Dashboard",
                "Enter your administrator password before viewing archived records.",
            )

        q = (request.args.get("q") or "").strip().lower()
        module_filter = (request.args.get("module") or "").strip()
        archived_records = []
        for key, (Model, label) in archive_models.items():
            if module_filter and module_filter != key:
                continue
            records = Model.query.filter(Model.archived_at.isnot(None)).all()
            for record in records:
                display = getattr(record, "full_name", None) or getattr(record, "username", None) or best_display(record)
                haystack = f"{label} {display} {record.id} {getattr(record, 'archived_by', '')}".lower()
                if q and q not in haystack:
                    continue
                archived_records.append({
                    "rtype": key,
                    "module": label,
                    "id": record.id,
                    "record_name": display,
                    "archived_by": record.archived_by or "—",
                    "archived_at": record.archived_at,
                })

        archived_records.sort(
            key=lambda row: row["archived_at"] or datetime.min,
            reverse=True,
        )
        return render_template(
            "archive_dashboard.html",
            archived_records=archived_records,
            archive_modules=archive_models,
            q=request.args.get("q", ""),
            module_filter=module_filter,
        )

    @app.route("/archive/restore/<rtype>/<int:id>", methods=["POST"])
    def restore_archived_record(rtype, id):
        if not sensitive_access_is_valid("archive"):
            flash("Verify your administrator password before using the Archive Dashboard.", "warning")
            return redirect(url_for("archive_dashboard"))
        item = archive_models.get(rtype)
        if not item:
            abort(404)
        Model, label = item
        record = Model.query.filter(Model.id == id, Model.archived_at.isnot(None)).first_or_404()
        previous = snapshot_record(record)
        record.archived_at = None
        record.archived_by = None
        db.session.commit()
        log_activity(
            session.get("username"), "RESTORE", Model.__tablename__, record.id,
            previous_values=previous, new_values=snapshot_record(record),
            record_label=getattr(record, "full_name", None) or getattr(record, "username", None) or best_display(record),
            module=label,
        )
        flash("Archived record restored successfully.", "success")
        return redirect(url_for("archive_dashboard"))

    @app.route("/archive/permanent-delete/<rtype>/<int:id>", methods=["POST"])
    def permanently_delete_archived_record(rtype, id):
        if not sensitive_access_is_valid("archive"):
            flash("Verify your administrator password before using the Archive Dashboard.", "warning")
            return redirect(url_for("archive_dashboard"))
        if not verify_current_admin_password(request.form.get("admin_password")):
            flash("Incorrect administrator password. Permanent delete cancelled.", "danger")
            return redirect(url_for("archive_dashboard"))
        item = archive_models.get(rtype)
        if not item:
            abort(404)
        Model, label = item
        record = Model.query.filter(Model.id == id, Model.archived_at.isnot(None)).first_or_404()
        previous = snapshot_record(record)
        record_label = getattr(record, "full_name", None) or getattr(record, "username", None) or best_display(record)
        db.session.delete(record)
        db.session.commit()
        log_activity(
            session.get("username"), "PERMANENT DELETE", Model.__tablename__, id,
            previous_values=previous,
            new_values={"permanently_deleted": True},
            record_label=record_label,
            module=label,
        )
        flash("Archived record permanently deleted.", "warning")
        return redirect(url_for("archive_dashboard"))

    # ---------------------------
    # Certificate template management
    # ---------------------------
    def save_template_image(field_name, current_path, subdirectory="certificate_templates"):
        uploaded = request.files.get(field_name)
        if not uploaded or not uploaded.filename:
            return current_path
        upload_dir = os.path.join(app.static_folder, "uploads", subdirectory)
        return save_validated_image(
            uploaded,
            upload_dir,
            f"uploads/{subdirectory}",
            field_name.replace("_", " ").title(),
        )

    def numeric_setting(name, default, minimum, maximum, cast=float):
        try:
            value = cast(request.form.get(name, default))
        except (TypeError, ValueError):
            value = default
        return max(minimum, min(maximum, value))

    @app.route("/certificate_templates", methods=["GET", "POST"])
    def certificate_templates():
        template = active_certificate_template()
        db.session.commit()

        if request.method == "POST":
            previous = snapshot_record(template)
            try:
                template.barangay_logo = save_template_image("barangay_logo", template.barangay_logo)
                template.municipality_logo = save_template_image("municipality_logo", template.municipality_logo)
                template.signature_image = save_template_image("signature_image", template.signature_image)
                template.watermark_image = save_template_image("watermark_image", template.watermark_image)
            except ValueError as error:
                flash(str(error), "danger")
                return redirect(url_for("certificate_templates"))

            template.name = (request.form.get("name") or "Default Template").strip()[:120]
            template.header_text = (request.form.get("header_text") or "").strip()[:2000]
            template.footer_text = (request.form.get("footer_text") or "").strip()[:2000]
            template.captain_name = (request.form.get("captain_name") or "").strip()[:200]
            template.officials_text = (request.form.get("officials_text") or "").strip()[:4000]
            template.watermark_text = (request.form.get("watermark_text") or "").strip()[:200]
            allowed_fonts = {"Arial", "Georgia", "Times New Roman", "Verdana", "Tahoma"}
            requested_font = (request.form.get("font_family") or "Arial").strip()
            template.font_family = requested_font if requested_font in allowed_fonts else "Arial"
            template.font_size = numeric_setting("font_size", 14, 9, 24, int)
            template.margin_top = numeric_setting("margin_top", 20, 5, 50)
            template.margin_right = numeric_setting("margin_right", 20, 5, 50)
            template.margin_bottom = numeric_setting("margin_bottom", 20, 5, 50)
            template.margin_left = numeric_setting("margin_left", 20, 5, 50)
            template.line_spacing = numeric_setting("line_spacing", 1.5, 1.0, 3.0)
            template.document_layout = (
                request.form.get("document_layout")
                if request.form.get("document_layout") in {"portrait", "landscape"}
                else "portrait"
            )
            template.primary_color = safe_hex_color(request.form.get("primary_color"), "#0e2f8a")
            template.accent_color = safe_hex_color(request.form.get("accent_color"), "#d3aa4f")
            template.border_style = (
                request.form.get("border_style")
                if request.form.get("border_style") in {"double", "solid", "none"}
                else "double"
            )
            content_fields = {
                "clearance": ("clearance_title", "clearance_body"),
                "indigency": ("indigency_title", "indigency_body"),
                "goodmoral": ("good_moral_title", "good_moral_body"),
                "firstjob": ("first_job_title", "first_job_body"),
            }
            for key, (title_field, body_field) in content_fields.items():
                title_value = (request.form.get(title_field) or DEFAULT_CERTIFICATE_CONTENT[key]["title"]).strip()[:200]
                body_value = (request.form.get(body_field) or DEFAULT_CERTIFICATE_CONTENT[key]["body"]).strip()[:8000]
                setattr(template, title_field, title_value)
                setattr(template, body_field, body_value)
            template.updated_at = datetime.now(timezone.utc)
            db.session.commit()

            log_activity(
                session.get("username"), "UPDATE", "certificate_templates", template.id,
                previous_values=previous, new_values=snapshot_record(template),
                record_label=template.name,
                module="Certificate Templates",
            )
            flash("Certificate template saved.", "success")
            return redirect(url_for("certificate_templates"))

        return render_template("certificate_templates.html", certificate_template=template)

    @app.route("/barangay_id_templates", methods=["GET", "POST"])
    def barangay_id_templates():
        template = active_barangay_id_template()
        db.session.commit()

        if request.method == "POST":
            previous = snapshot_record(template)
            try:
                template.barangay_logo = save_template_image(
                    "barangay_logo", template.barangay_logo, "barangay_id_templates"
                )
                template.municipality_logo = save_template_image(
                    "municipality_logo", template.municipality_logo, "barangay_id_templates"
                )
                template.signature_image = save_template_image(
                    "signature_image", template.signature_image, "barangay_id_templates"
                )
            except ValueError as error:
                flash(str(error), "danger")
                return redirect(url_for("barangay_id_templates"))

            text_limits = {
                "name": 120,
                "header_line": 200,
                "city_line": 200,
                "barangay_line": 200,
                "id_title": 200,
                "back_heading": 200,
                "back_text": 3000,
                "emergency_text": 1000,
                "footer_text": 1000,
                "captain_name": 200,
            }
            for field_name, limit in text_limits.items():
                default_value = DEFAULT_ID_TEMPLATE.get(field_name, "")
                value = (request.form.get(field_name) or default_value).strip()[:limit]
                setattr(template, field_name, value)

            template.primary_color = safe_hex_color(request.form.get("primary_color"), "#0e2f8a")
            template.secondary_color = safe_hex_color(request.form.get("secondary_color"), "#1a4fd6")
            template.accent_color = safe_hex_color(request.form.get("accent_color"), "#d3aa4f")
            template.front_background = safe_hex_color(request.form.get("front_background"), "#f5f8ff")
            template.back_background = safe_hex_color(request.form.get("back_background"), "#f8faff")
            allowed_fonts = {"Arial", "Georgia", "Times New Roman", "Verdana", "Tahoma"}
            requested_font = (request.form.get("font_family") or "Arial").strip()
            template.font_family = requested_font if requested_font in allowed_fonts else "Arial"
            template.updated_at = datetime.now(timezone.utc)
            db.session.commit()

            log_activity(
                session.get("username"), "UPDATE", "barangay_id_templates", template.id,
                previous_values=previous, new_values=snapshot_record(template),
                record_label=template.name,
                module="Barangay ID Template",
            )
            flash("Barangay ID design saved.", "success")
            return redirect(url_for("barangay_id_templates"))

        return render_template("barangay_id_templates.html", id_template=template)

    return app

# ---------------------------
# Run the app
# ---------------------------
if __name__ == "__main__":
    app = create_app()
    app.run(
        host=os.environ.get("BRGY_HOST", "127.0.0.1"),
        port=int(os.environ.get("BRGY_PORT", "5000")),
        debug=os.environ.get("FLASK_DEBUG", "0") == "1",
    )
