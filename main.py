import base64
import hashlib
import os
import random
import re
import shutil
import smtplib
import subprocess
import threading
import time
import urllib.parse
import urllib.request
import warnings
import webbrowser
from datetime import datetime
from email.message import EmailMessage
from math import atan2, cos, radians, sin, sqrt

try:
    import cv2
except Exception:
    cv2 = None

try:
    from PIL import Image, ImageDraw
except Exception:
    Image = None
    ImageDraw = None

import flet as ft
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from supabase import Client, create_client

warnings.filterwarnings("ignore")

# ============================================================
#  NEW FLET COMPATIBILITY HELPERS (PC + ANDROID)
# ============================================================
ICONS = getattr(ft, "Icons", None) or getattr(ft, "icons", None)


def now_24h():
    return datetime.now().strftime("%Y-%m-%d %H.%M")


def format_time_24h(ts_str):
    if not ts_str or str(ts_str).strip() in ("", "-"):
        return "-"
    s = str(ts_str).strip().replace("T", " ")
    if "." in s and " " in s:
        date_part, time_part = s.split(" ", 1)
        time_part = time_part.split(".", 1)[0]
        parts = time_part.split(":")
        if len(parts) >= 2:
            return f"{date_part} {parts[0].zfill(2)}.{parts[1].zfill(2)}"
    if " " in s:
        date_part, time_part = s.split(" ", 1)
        time_part = time_part.replace(":", ".")
        seg = time_part.split(".")
        if len(seg) >= 2:
            return f"{date_part} {seg[0].zfill(2)}.{seg[1].zfill(2)}"
    return s


def short_time_24h(ts_str):
    formatted = format_time_24h(ts_str)
    if formatted == "-":
        return ""
    if " " in formatted:
        return formatted.split(" ", 1)[1][:5]
    return formatted[:5]


def room_sort_key(room_id):
    s = str(room_id or "").strip().upper()
    m = re.search(r"(\d+)$", s)
    num = int(m.group(1)) if m else 10**9
    prefix = re.sub(r"\d+$", "", s)
    return (prefix, num, s)


def fit_mode(mode="COVER"):
    box_fit = getattr(ft, "BoxFit", None)
    if box_fit is not None and hasattr(box_fit, mode):
        return getattr(box_fit, mode)
    img_fit = getattr(ft, "ImageFit", None)
    if img_fit is not None and hasattr(img_fit, mode):
        return getattr(img_fit, mode)
    return None


def align_center():
    al_cls = getattr(ft, "Alignment", None)
    if al_cls is not None and hasattr(al_cls, "CENTER"):
        return al_cls.CENTER
    al_mod = getattr(ft, "alignment", None)
    if al_mod is not None and hasattr(al_mod, "center"):
        return al_mod.center
    return None


def pad_sym(horizontal=0, vertical=0):
    p_cls = getattr(ft, "Padding", None)
    if p_cls is not None and hasattr(p_cls, "symmetric"):
        return p_cls.symmetric(horizontal=horizontal, vertical=vertical)
    return ft.padding.symmetric(horizontal=horizontal, vertical=vertical)


def pad_all(val=0):
    p_cls = getattr(ft, "Padding", None)
    if p_cls is not None and hasattr(p_cls, "all"):
        return p_cls.all(val)
    return ft.padding.all(val)


def pad_only(left=0, top=0, right=0, bottom=0):
    p_cls = getattr(ft, "Padding", None)
    if p_cls is not None and hasattr(p_cls, "only"):
        return p_cls.only(left=left, top=top, right=right, bottom=bottom)
    return ft.padding.only(left=left, top=top, right=right, bottom=bottom)


def margin_only(bottom=0, top=0, left=0, right=0):
    m_cls = getattr(ft, "Margin", None)
    if m_cls is not None and hasattr(m_cls, "only"):
        return m_cls.only(bottom=bottom, top=top, left=left, right=right)
    return ft.margin.only(bottom=bottom, top=top, left=left, right=right)


def border_all(width=1, color="#2A3444"):
    b_cls = getattr(ft, "Border", None)
    if b_cls is not None and hasattr(b_cls, "all"):
        return b_cls.all(width, color)
    return ft.border.all(width, color)


def is_android_runtime():
    if os.environ.get("ANDROID_ARGUMENT") or os.environ.get("ANDROID_ROOT"):
        return True
    try:
        import sys
        if hasattr(sys, "getandroidapilevel"):
            return True
    except Exception:
        pass
    return False


def is_url_path(path):
    if not path:
        return False
    s = str(path).strip().lower()
    return s.startswith("http://") or s.startswith("https://")


def get_app_data_dir():
    for env_key in ("FLET_APP_STORAGE_DATA", "FLET_APP_STORAGE_TEMP"):
        val = os.environ.get(env_key)
        if val:
            os.makedirs(val, exist_ok=True)
            return val
    return os.getcwd()


def resolve_data_path(relative_path):
    if not relative_path:
        return relative_path
    s = str(relative_path).strip()
    if is_url_path(s):
        return s
    if os.path.isabs(s):
        return s
    if os.path.exists(s):
        return s
    base_dir = get_app_data_dir()
    return os.path.join(base_dir, s)


def build_google_maps_url(lat=None, lon=None, address="", village="", taluka="", district=""):
    lat_s = str(lat or "").strip()
    lon_s = str(lon or "").strip()
    if lat_s and lon_s:
        query = f"{lat_s},{lon_s}"
    else:
        parts = [str(p or "").strip() for p in (address, village, taluka, district) if str(p or "").strip()]
        query = ", ".join(parts) if parts else "Khamgaon, Maharashtra"
    encoded = urllib.parse.quote_plus(query)
    return f"https://www.google.com/maps/search/?api=1&query={encoded}"


def get_stayfinder_logo_path():
    for p in (
        os.path.join(os.getcwd(), "assets", "StayFinder_Khamgaon_Logo.png"),
        "assets/StayFinder_Khamgaon_Logo.png",
        "StayFinder_Khamgaon_Logo.png",
        os.path.join(os.getcwd(), "assets", "stayfinder_app_icon.png"),
        "assets/stayfinder_app_icon.png",
        "stayfinder_app_icon.png",
    ):
        if os.path.exists(p):
            return p
    return None


def is_valid_captured_image(photo_path):
    if not photo_path:
        return False
    resolved = resolve_data_path(photo_path)
    if is_url_path(resolved):
        return True
    if not resolved or not os.path.exists(resolved):
        return False
    try:
        if os.path.getsize(resolved) < 1024:
            return False
        if Image is not None:
            with Image.open(resolved) as im:
                w, h = im.size
                if w < 64 or h < 64:
                    return False
                rgb = im.convert("RGB")
                extrema = rgb.getextrema()
                if all(lo == hi for lo, hi in extrema):
                    return False
        return True
    except Exception:
        return False


def stamp_logo_on_image(src_photo_path, dest_photo_path):
    resolved_src = resolve_data_path(src_photo_path)
    if is_url_path(resolved_src):
        return True
    if not is_valid_captured_image(resolved_src):
        return False
    os.makedirs(os.path.dirname(dest_photo_path), exist_ok=True)
    logo_path = get_stayfinder_logo_path()
    if Image is None:
        try:
            shutil.copyfile(resolved_src, dest_photo_path)
            return is_valid_captured_image(dest_photo_path)
        except Exception:
            return False
    try:
        base = Image.open(resolved_src).convert("RGBA")
        w, h = base.size
        if logo_path and os.path.exists(logo_path):
            logo = Image.open(logo_path).convert("RGBA")
            badge_size = max(56, min(w, h) // 6)
            logo = logo.resize((badge_size, badge_size), Image.Resampling.LANCZOS)
            pad = max(12, badge_size // 6)
            if ImageDraw is not None:
                bg_layer = Image.new("RGBA", base.size, (0, 0, 0, 0))
                draw = ImageDraw.Draw(bg_layer)
                draw.rounded_rectangle(
                    [w - badge_size - pad * 2, h - badge_size - pad * 2, w - pad, h - pad],
                    radius=16,
                    fill=(19, 25, 36, 215),
                )
                base = Image.alpha_composite(base, bg_layer)
            base.paste(logo, (w - badge_size - int(pad * 1.5), h - badge_size - int(pad * 1.5)), logo)
        if dest_photo_path.lower().endswith((".jpg", ".jpeg")):
            base.convert("RGB").save(dest_photo_path, quality=92)
        else:
            base.save(dest_photo_path)
        return is_valid_captured_image(dest_photo_path)
    except Exception as e:
        print(f"Logo stamp error: {e}")
        return False


# ============================================================
#  CONFIGURATION & SUPABASE CLOUD SETUP
# ============================================================
SENDER_EMAIL = "stayfinder2026@gmail.com"
APP_PASSWORD = "rjpc poka cxnw jfsv"
SUPPORT_EMAIL = "sandhyamali2008@gmail.com"

SUPABASE_URL = "https://megjgldtssuedjtkfzwx.supabase.co"
SUPABASE_KEY = "sb_publishable_1ySYwcAkAKUjYZbRsZ4HVA_noflt-gs"

STORAGE_BUCKET_ROOMS = "room-images"
STORAGE_BUCKET_PROFILES = "profiles"

supabase = None
_db_lock = threading.Lock()

_CACHE_TTL = 8.0
_cache = {
    "rooms": (0.0, None),
    "bookings": (0.0, None),
    "users": (0.0, None),
    "owners": (0.0, None),
    "feedback": (0.0, None),
}
_img_b64_cache = {}
_img_local_cache = {}


def invalidate_cache(*keys):
    targets = keys if keys else tuple(_cache.keys())
    for k in targets:
        if k in _cache:
            _cache[k] = (0.0, None)


def _reset_supabase_client():
    global supabase
    try:
        supabase = create_client(SUPABASE_URL, SUPABASE_KEY)
    except Exception as e:
        print(f"Supabase Connection Warning: {e}")
        supabase = None


_reset_supabase_client()


def _extract_public_url(resp):
    if isinstance(resp, str):
        return resp
    if isinstance(resp, dict):
        return resp.get("publicUrl") or resp.get("public_url") or (resp.get("data") or {}).get("publicUrl") or ""
    data = getattr(resp, "data", None)
    if isinstance(data, dict):
        return data.get("publicUrl") or data.get("public_url") or ""
    return getattr(resp, "public_url", None) or getattr(resp, "publicUrl", None) or ""


def upload_photo_to_supabase(local_path: str, bucket_name: str, object_name: str):
    if not supabase or not local_path:
        return None
    resolved = resolve_data_path(local_path)
    if is_url_path(resolved):
        return resolved
    if not resolved or not os.path.exists(resolved):
        return None
    try:
        with open(resolved, "rb") as f:
            file_bytes = f.read()
        content_type = "image/png" if resolved.lower().endswith(".png") else "image/jpeg"

        def _do_upload():
            storage_bucket = supabase.storage.from_(bucket_name)
            try:
                storage_bucket.upload(
                    path=object_name,
                    file=file_bytes,
                    file_options={"content-type": content_type, "upsert": "true"},
                )
            except TypeError:
                storage_bucket.upload(object_name, file_bytes, {"content-type": content_type, "upsert": "true"})
            url_resp = storage_bucket.get_public_url(object_name)
            return _extract_public_url(url_resp)

        public_url = _db_call(_do_upload)
        if public_url and is_url_path(public_url):
            return public_url.strip()
        return f"{SUPABASE_URL.rstrip('/')}/storage/v1/object/public/{bucket_name}/{object_name}"
    except Exception as e:
        print(f"Supabase Storage Upload Error ({bucket_name}/{object_name}): {e}")
        return None


DATA_DIR = get_app_data_dir()
PROFILES_DIR = os.path.join(DATA_DIR, "profiles")
ROOM_IMAGES_DIR = os.path.join(DATA_DIR, "room_images")
TEMP_DIR = os.path.join(DATA_DIR, "temp_media")
CACHE_IMAGES_DIR = os.path.join(DATA_DIR, "cache_images")
EXCEL_FILE_PATH = os.path.join(DATA_DIR, "StayFinder_Rooms.xlsx")

os.makedirs(PROFILES_DIR, exist_ok=True)
os.makedirs(ROOM_IMAGES_DIR, exist_ok=True)
os.makedirs(TEMP_DIR, exist_ok=True)
os.makedirs(CACHE_IMAGES_DIR, exist_ok=True)


def cache_image_locally(path_or_url: str):
    if not path_or_url:
        return None
    resolved = resolve_data_path(path_or_url)
    if os.path.exists(resolved):
        return resolved
    if resolved in _img_local_cache and os.path.exists(_img_local_cache[resolved]):
        return _img_local_cache[resolved]
    if not is_url_path(resolved):
        return None
    try:
        digest = hashlib.sha256(resolved.encode("utf-8")).hexdigest()[:16]
        ext = ".png" if resolved.lower().endswith(".png") else ".jpg"
        dest = os.path.join(CACHE_IMAGES_DIR, f"{digest}{ext}")
        req = urllib.request.Request(resolved, headers={"User-Agent": "StayFinderApp/1.0"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            data = resp.read()
        if data and len(data) > 256:
            with open(dest, "wb") as f:
                f.write(data)
            _img_local_cache[resolved] = dest
            _img_b64_cache[resolved] = base64.b64encode(data).decode("ascii")
            return dest
    except Exception as e:
        print(f"Cache image download error ({resolved}): {e}")
    return None


def fetch_image_base64(path_or_url: str):
    if not path_or_url:
        return None
    resolved = resolve_data_path(path_or_url)
    if resolved in _img_b64_cache:
        return _img_b64_cache[resolved]
    local_file = cache_image_locally(resolved)
    if local_file and os.path.exists(local_file):
        try:
            with open(local_file, "rb") as f:
                data = f.read()
            if data and len(data) > 256:
                b64 = base64.b64encode(data).decode("ascii")
                _img_b64_cache[resolved] = b64
                return b64
        except Exception:
            pass
    return None


# ============================================================
#  THEME
# ============================================================
BG = "#0A0E14"
SURFACE = "#131924"
SURFACE_2 = "#1B2330"
BORDER = "#2A3444"
PRIMARY = "#7C5CFC"
PRIMARY_DARK = "#5B3FD6"
ACCENT = "#22D3EE"
SUCCESS = "#34D399"
DANGER = "#F87171"
WARNING = "#FBBF24"
TEXT = "#F1F5F9"
MUTED = "#94A3B8"
DIM = "#475569"


# ============================================================
#  BACKEND LOGIC & CLOUD HELPERS
# ============================================================
def generate_otp():
    return str(random.randint(1000, 9999))


def validate_strong_password(password):
    if not password or len(password) < 8:
        return False, "Password must be at least 8 characters long."
    if not re.search(r"[A-Za-z]", password):
        return False, "Password must contain at least one letter."
    if not re.search(r"\d", password):
        return False, "Password must contain at least one number."
    if not re.search(r"[!@#$%^&*(),.?\":{}|<>]", password):
        return False, "Password must contain at least one special character (!@#$%^&*)."
    return True, ""


def _load_face_cascade():
    if cv2 is None or not hasattr(cv2, "data"):
        return None
    try:
        cascade_path = os.path.join(cv2.data.haarcascades, "haarcascade_frontalface_default.xml")
        if os.path.exists(cascade_path):
            fc = cv2.CascadeClassifier(cascade_path)
            if not fc.empty():
                return fc
    except Exception:
        pass
    return None


def _open_pc_camera_with_fallback():
    if cv2 is None:
        return None
    backends = []
    if os.name == "nt":
        for name in ("CAP_DSHOW", "CAP_MSMF", "CAP_ANY"):
            if hasattr(cv2, name):
                backends.append(getattr(cv2, name))
    else:
        backends.append(getattr(cv2, "CAP_ANY", 0))

    for cam_idx in (0, 1, 2):
        for backend in backends:
            cap = None
            try:
                cap = cv2.VideoCapture(cam_idx, backend) if backend else cv2.VideoCapture(cam_idx)
                if cap and cap.isOpened():
                    try:
                        cap.set(cv2.CAP_PROP_BUFFERSIZE, 1)
                        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
                        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
                    except Exception:
                        pass
                    for _ in range(8):
                        ret, frame = cap.read()
                        if ret and frame is not None and frame.size > 0:
                            return cap
                        time.sleep(0.06)
            except Exception:
                pass
            if cap is not None:
                try:
                    cap.release()
                except Exception:
                    pass
    return None


def send_email(to_email, subject, body):
    clean_password = APP_PASSWORD.replace(" ", "")
    msg = EmailMessage()
    msg["From"] = SENDER_EMAIL
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)
    try:
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=8) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(SENDER_EMAIL, clean_password)
            server.send_message(msg)
        return True
    except Exception as e1:
        print(f"SMTP 587 Error: {e1}")
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=8) as server:
            server.login(SENDER_EMAIL, clean_password)
            server.send_message(msg)
        return True
    except Exception as e2:
        print(f"SMTP 465 Error: {e2}")
        return False


def send_welcome_email(user_email, user_mobile):
    send_email(
        user_email,
        "Welcome to StayFinder - Account Created Successfully! 🎉",
        f"Hello,\n\nThank you for registering on StayFinder Khamgaon!\n\nLogin ID (Email): {user_email}\nRegistered Mobile: {user_mobile}\nTime (24h): {now_24h()}\n\nTeam StayFinder",
    )


def notify_owner_on_registration(user_email, user_mobile, user_gender):
    send_email(
        SENDER_EMAIL,
        "Alert: New User Registered on StayFinder",
        f"New User Registered:\nEmail: {user_email}\nMobile: {user_mobile}\nGender: {user_gender}\nTime (24h): {now_24h()}",
    )


def send_booking_email(user_email, name, room_id, status="Confirmed", reason=""):
    current_time = now_24h()
    if status == "Confirmed":
        send_email(user_email, f"StayFinder - Booking Confirmation: Room {room_id} Approved! 🎉", f"Dear {name},\n\nBooking for Room ID {room_id} Approved at {current_time}.\n\nTeam StayFinder")
    else:
        send_email(user_email, f"Update: StayFinder Booking Request for Room {room_id}", f"Dear {name},\n\nBooking for Room ID {room_id} Rejected ({reason}) at {current_time}.\n\nTeam StayFinder")


def send_approval_request_to_owner(owner_email, user_email, name, room_id):
    target_email = (owner_email or "").strip() or SENDER_EMAIL
    send_email(target_email, f"StayFinder Action Required: New Booking Request for Room {room_id}", f"Room ID: {room_id}\nUser: {name} ({user_email})\nTime (24h): {now_24h()}")


def _db_call(fn, retries=2):
    with _db_lock:
        last_err = None
        for _ in range(retries):
            try:
                return fn()
            except Exception as e:
                last_err = e
                msg = str(e)
                if "10035" in msg or "non-blocking socket" in msg.lower():
                    _reset_supabase_client()
                time.sleep(0.15)
        raise last_err


def fetch_table_cached(table_name, ttl=_CACHE_TTL, force=False):
    now = time.monotonic()
    ts, data = _cache.get(table_name, (0.0, None))
    if not force and data is not None and (now - ts) < ttl:
        return data
    if not supabase:
        return data or []
    try:
        res = _db_call(lambda: supabase.table(table_name).select("*").execute())
        rows = res.data if res and hasattr(res, "data") else []
        _cache[table_name] = (now, rows)
        return rows
    except Exception as e:
        print(f"Cache Fetch Error ({table_name}): {e}")
        return data or []


def get_approved_booking_counts(force=False):
    bookings = fetch_table_cached("bookings", force=force)
    counts = {}
    for b in bookings:
        if b.get("status") == "Approved":
            rid = (b.get("room_id") or "").upper()
            if rid:
                counts[rid] = counts.get(rid, 0) + 1
    return counts


def notify_users_on_room_update(room_id, owner_email, changes_list):
    if not supabase:
        return
    try:
        rid_upper = str(room_id or "").strip().upper()
        res = _db_call(lambda: supabase.table("bookings").select("user_email,user_name,status").eq("room_id", rid_upper).execute())
        rows = res.data if res and hasattr(res, "data") else []
        notified = set()
        changes_text = "\n".join(f"  - {c}" for c in changes_list) if changes_list else "  - Room details / photo updated by owner."
        update_time = now_24h()
        for b in rows:
            status = (b.get("status") or "").strip()
            if status not in ("Pending", "Approved"):
                continue
            u_email = (b.get("user_email") or "").strip()
            u_name = (b.get("user_name") or "User").strip()
            if u_email and u_email.lower() not in notified:
                notified.add(u_email.lower())
                subject = f"StayFinder Update: Room {rid_upper} Details Changed"
                body = (
                    f"Dear {u_name},\n\n"
                    f"The owner ({owner_email}) has updated details for Room {rid_upper}, which you have booked ({status}).\n\n"
                    f"Updated Information:\n{changes_text}\n\n"
                    f"Updated Time (24h): {update_time}\n"
                    f"Please open the StayFinder app to review the latest details.\n\n"
                    f"Team StayFinder"
                )
                threading.Thread(target=send_email, args=(u_email, subject, body), daemon=True).start()
    except Exception as e:
        print(f"Room Update Notification Error: {e}")


def notify_users_on_room_deletion(room_id):
    if not supabase:
        return
    try:
        res = _db_call(lambda: supabase.table("bookings").select("user_email").eq("room_id", room_id.upper()).execute())
        for b in (res.data if res and hasattr(res, "data") else []):
            u_email = b.get("user_email")
            if u_email:
                threading.Thread(target=send_email, args=(u_email, f"StayFinder Update: Room {room_id} Removed", f"Room {room_id} removed at {now_24h()}."), daemon=True).start()
    except Exception as e:
        print(f"Room Deletion Notification Error: {e}")


def notify_users_on_owner_deletion(owner_email):
    if not supabase:
        return
    try:
        rooms_res = _db_call(lambda: supabase.table("rooms").select("room_id").eq("owner_email", owner_email.lower()).execute())
        for r in (rooms_res.data if rooms_res and hasattr(rooms_res, "data") else []):
            rid = r.get("room_id")
            if rid:
                b_res = _db_call(lambda rid=rid: supabase.table("bookings").select("user_email").eq("room_id", rid.upper()).execute())
                for b in (b_res.data if b_res and hasattr(b_res, "data") else []):
                    u_email = b.get("user_email")
                    if u_email:
                        threading.Thread(target=send_email, args=(u_email, "StayFinder Update: Owner Account Removed", f"Owner removed at {now_24h()}."), daemon=True).start()
    except Exception as e:
        print(f"Owner Deletion Notification Error: {e}")


def calculate_distance(lat1, lon1, lat2, lon2):
    try:
        R = 6371.0
        lat1_rad, lon1_rad = radians(float(lat1)), radians(float(lon1))
        lat2_rad, lon2_rad = radians(float(lat2)), radians(float(lon2))
        dlon = lon2_rad - lon1_rad
        dlat = lat2_rad - lon1_rad
        a = sin(dlat / 2) ** 2 + cos(lat1_rad) * cos(lat2_rad) * sin(dlon / 2) ** 2
        c = 2 * atan2(sqrt(a), sqrt(1 - a))
        return round(R * c, 2)
    except Exception:
        return 0.0


def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()


def get_next_room_id():
    counter = 0
    for r in fetch_table_cached("rooms"):
        rid = r.get("room_id", "")
        if rid and rid.startswith("SF"):
            try:
                num = int(rid.replace("SF", ""))
                if num > counter:
                    counter = num
            except ValueError:
                pass
    return f"SF{counter + 1:04d}"


def is_user_email_exists(email):
    return any((r.get("email") or "").lower() == email.lower() for r in fetch_table_cached("users"))


def is_owner_email_exists(email):
    return any((r.get("email") or "").lower() == email.lower() for r in fetch_table_cached("owners"))


def get_owner_details_by_email(owner_email):
    if not owner_email:
        return owner_email, ""
    for r in fetch_table_cached("owners"):
        if (r.get("email") or "").lower() == owner_email.lower():
            return r.get("email", owner_email), r.get("mobile", "")
    return owner_email, ""


def get_owner_phone_by_email(owner_email):
    _, mobile = get_owner_details_by_email(owner_email)
    return mobile


def read_rooms_from_db(force=False):
    result = []
    raw_rooms = fetch_table_cached("rooms", force=force)
    for r in raw_rooms:
        result.append([
            r.get("room_id", ""), r.get("owner_email", ""), r.get("address", ""),
            r.get("village", ""), r.get("taluka", ""), r.get("district", ""),
            r.get("latitude", ""), r.get("longitude", ""), r.get("rent", ""),
            r.get("safe_deposit", ""), r.get("cctv", ""), r.get("parking", ""),
            r.get("medical", ""), r.get("size", ""), str(r.get("capacity", 0)),
            r.get("electricity", ""), r.get("wifi", ""), r.get("water", ""),
            r.get("mess", ""), r.get("geyser", ""), r.get("cleaning", ""),
            r.get("cleaning_cost", ""), r.get("allowed_for", ""), r.get("photo_path", ""),
            r.get("owner_living", "Yes"), r.get("updated_at") or r.get("created_at") or "",
        ])

    excel_path = resolve_data_path("StayFinder_Rooms.xlsx")
    if not result and excel_path and os.path.exists(excel_path):
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active
            for row in ws.iter_rows(min_row=5, values_only=True):
                if row and row[0] and str(row[0]).startswith("SF"):
                    result.append([
                        str(row[0]), str(row[1] or ""), str(row[2] or ""), str(row[3] or ""),
                        str(row[4] or ""), str(row[5] or ""), str(row[6] or ""), str(row[7] or ""),
                        str(row[8] or ""), str(row[9] or ""), str(row[10] or ""), str(row[11] or ""),
                        str(row[12] or ""), str(row[13] or ""), str(row[14] or "0"), str(row[15] or ""),
                        str(row[16] or ""), str(row[17] or ""), str(row[18] or ""), str(row[19] or ""),
                        str(row[20] or ""), str(row[21] or ""), str(row[22] or ""),
                        str(row[23] or ""),
                        str(row[27] if len(row) > 27 else "Yes"), "",
                    ])
        except Exception as ex:
            print(f"Excel Fallback Error: {ex}")

    result.sort(key=lambda row: room_sort_key(row[0]))
    return result


def auto_export_to_excel():
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Rooms Report"
        ws.views.sheetView[0].showGridLines = True
        excel_headers = [
            "Room ID", "Owner Email", "Address", "Village", "Taluka", "District",
            "Latitude", "Longitude", "Rent", "Safe Deposit", "CCTV", "Parking",
            "Medical", "Size", "Total Capacity", "Electricity", "WiFi", "Water",
            "Mess", "Geyser", "Cleaning", "Cleaning Cost", "Allowed For",
            "Room Photo Path", "Total Seats", "Reserved", "Vacancies",
            "Is Owner Stay at the Location",
        ]
        for i, text in enumerate(["STAYFINDER KHAMGAON", "Academic Year: 2026-2027"], 1):
            ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=len(excel_headers))
            cell = ws.cell(row=i, column=1, value=text)
            cell.font = Font(name="Calibri", size=14 if i == 1 else 10, bold=(i == 1), color="1F497D")
            cell.alignment = Alignment(horizontal="center")
        for col_idx, text in enumerate(excel_headers, 1):
            cell = ws.cell(row=4, column=col_idx, value=text)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1F497D", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")

        booked_map = get_approved_booking_counts()
        current_row = 5
        for r_parts in read_rooms_from_db():
            if len(r_parts) >= 23:
                room_data = r_parts[:23]
                room_id = room_data[0]
                room_img_path = r_parts[23] if len(r_parts) >= 24 else ""
                owner_living = r_parts[24] if len(r_parts) >= 25 else "Yes"
                room_data.append(room_img_path)
                total_cap = int(room_data[14]) if str(room_data[14]).isdigit() else 0
                booked_st = booked_map.get(room_id.upper(), 0)
                vac_count = max(0, total_cap - booked_st)
                room_data.extend([total_cap, booked_st, vac_count, owner_living])
                for col_idx, value in enumerate(room_data, 1):
                    ws.cell(row=current_row, column=col_idx, value=str(value))
                current_row += 1

        wb.save(EXCEL_FILE_PATH)
        return True
    except Exception:
        return False


def safe_image(path=None, width=340, height=220, radius=14, fit="COVER"):
    resolved = resolve_data_path(path) if path else None
    if resolved and os.path.exists(resolved):
        try:
            return ft.Image(src=resolved, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
        except Exception:
            pass
    if resolved and is_url_path(resolved):
        cached = _img_local_cache.get(resolved)
        if cached and os.path.exists(cached):
            try:
                return ft.Image(src=cached, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
            except Exception:
                pass
        b64 = _img_b64_cache.get(resolved)
        if b64 and hasattr(ft.Image, "src_base64"):
            try:
                return ft.Image(src_base64=b64, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
            except Exception:
                pass
        try:
            return ft.Image(src=resolved, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
        except Exception:
            pass
    return ft.Container(
        width=width, height=height, bgcolor=SURFACE_2, border_radius=radius,
        alignment=align_center(),
        content=ft.Column([
            ft.Icon(ICONS.NO_PHOTOGRAPHY_ROUNDED if hasattr(ICONS, "NO_PHOTOGRAPHY_ROUNDED") else ICONS.CAMERA_ALT_ROUNDED, size=36, color=MUTED),
            ft.Text("No Live Photo", size=12, color=MUTED),
        ], horizontal_alignment=ft.CrossAxisAlignment.CENTER, spacing=4),
    )


def styled_field(label, password=False, hint=None, keyboard=None, width=None, max_length=None, value=None, on_submit=None):
    return ft.TextField(
        label=label, value=value, password=password, can_reveal_password=password,
        hint_text=hint, keyboard_type=keyboard, max_length=max_length, width=width,
        on_submit=on_submit,
        border_color=BORDER, focused_border_color=PRIMARY, filled=True, bgcolor=SURFACE_2,
        color=TEXT, label_style=ft.TextStyle(color=MUTED, size=14),
        text_style=ft.TextStyle(color=TEXT, size=15), border_radius=10, cursor_color=PRIMARY,
    )


def styled_dropdown(label, options, value=None, width=None):
    return ft.Dropdown(
        label=label, value=value, width=width,
        options=[ft.dropdown.Option(o) for o in options],
        border_color=BORDER, focused_border_color=PRIMARY, filled=True, bgcolor=SURFACE_2,
        color=TEXT, label_style=ft.TextStyle(color=MUTED, size=14),
        text_style=ft.TextStyle(color=TEXT, size=15), border_radius=10,
    )


def primary_button(text, on_click=None, icon=None, width=None, disabled=False):
    btn_cls = getattr(ft, "Button", None) or getattr(ft, "ElevatedButton", None)
    return btn_cls(
        text, icon=icon, on_click=on_click, width=width, disabled=disabled,
        bgcolor=PRIMARY, color="#FFFFFF",
        style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), padding=14),
    )


def outline_button(text, on_click=None, icon=None, color=TEXT):
    out_cls = getattr(ft, "OutlinedButton", None) or getattr(ft, "Button", None)
    return out_cls(
        text, icon=icon, on_click=on_click,
        style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), side=ft.BorderSide(1, BORDER), color=color, padding=12),
    )


def card(content, width=None, padding=20):
    return ft.Container(content=content, width=width, padding=padding, bgcolor=SURFACE, border_radius=18, border=border_all(1, BORDER))


def chip(text, color, icon=None):
    row_controls = []
    if icon:
        row_controls.append(ft.Icon(icon, size=14, color=color))
    row_controls.append(ft.Text(text, size=13, color=color, weight=ft.FontWeight.W_600))
    return ft.Container(content=ft.Row(row_controls, spacing=4, tight=True), padding=pad_sym(horizontal=10, vertical=5), bgcolor=f"#24{color.lstrip('#')}", border_radius=20)


def amenity_icon(icon, label, active):
    color = ACCENT if active else DIM
    return ft.Column([ft.Icon(icon, size=20, color=color), ft.Text(label, size=12, color=color)], horizontal_alignment=ft.CrossAxisAlignment.CENTER, spacing=2, width=60)


def section_title(text, icon=None):
    controls = []
    if icon:
        controls.append(ft.Icon(icon, color=PRIMARY, size=20))
    controls.append(ft.Text(text, size=17 if is_android_runtime() else 20, weight=ft.FontWeight.BOLD, color=TEXT, expand=True))
    return ft.Row(controls, spacing=8, vertical_alignment=ft.CrossAxisAlignment.CENTER)


def build_tabs_section(items, initial_index=0):
    current_idx = {"val": initial_index}
    body_holder = ft.Container(content=items[initial_index][2], expand=True)
    btn_row = ft.Row(wrap=True, spacing=8, run_spacing=8)

    def select_tab(idx):
        current_idx["val"] = idx
        body_holder.content = items[idx][2]
        refresh_buttons()
        try:
            body_holder.update()
            btn_row.update()
        except Exception:
            pass

    def refresh_buttons():
        ctrls = []
        for idx, (lbl, ico, _) in enumerate(items):
            active = idx == current_idx["val"]
            btn_cls = getattr(ft, "Button", None) or getattr(ft, "ElevatedButton", None)
            ctrls.append(
                btn_cls(
                    lbl, icon=ico, on_click=lambda e, i=idx: select_tab(i),
                    bgcolor=PRIMARY if active else SURFACE_2,
                    color="#FFFFFF" if active else TEXT,
                    style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), padding=11),
                )
            )
        btn_row.controls = ctrls

    refresh_buttons()
    return ft.Column([btn_row, ft.Divider(height=1, color=BORDER), body_holder], expand=True, spacing=12)


class AndroidCameraRoomHelper:
    """In-app live camera preview helper for PC (OpenCV -> ft.Image) and Android (ft.Camera)."""

    def __init__(self, app):
        self.app = app
        self.page = app.page

    def open_capture_dialog(self, save_path, on_saved, title="Live Camera Capture"):
        if not is_android_runtime() and cv2 is not None:
            self._open_pc_inapp_capture_dialog(save_path, on_saved, title)
            return

        camera_cls = getattr(ft, "Camera", None)
        if camera_cls is None:
            self.app.snack("Live camera widget not available on this device.", DANGER)
            return

        cam_ctrl = None
        status_txt = ft.Text("Camera ready. Capture a real photo to continue.", color=ACCENT, size=12)

        async def snap_live_camera(e):
            if cam_ctrl is None:
                self.app.snack("Camera could not start.", DANGER)
                return
            try:
                raw_out = os.path.join(os.path.dirname(save_path), f"raw_{int(time.time())}.jpg")
                take_fn = getattr(cam_ctrl, "take_picture", None) or getattr(cam_ctrl, "capture", None)
                if not callable(take_fn):
                    status_txt.value = "Camera capture API unsupported."
                    status_txt.color = DANGER
                    self.page.update()
                    return
                res = take_fn(raw_out) if "save_path" in take_fn.__code__.co_varnames else take_fn()
                if hasattr(res, "__await__"):
                    res = await res
                src_file = res if isinstance(res, str) and os.path.exists(res) else raw_out
                if not is_valid_captured_image(src_file):
                    status_txt.value = "Capture failed or blank frame. Try again."
                    status_txt.color = DANGER
                    self.page.update()
                    return
                if not stamp_logo_on_image(src_file, save_path):
                    status_txt.value = "Could not process captured photo."
                    status_txt.color = DANGER
                    self.page.update()
                    return
                try:
                    if src_file != save_path and os.path.exists(src_file):
                        os.remove(src_file)
                except Exception:
                    pass
                self.app.close_dialog()
                on_saved(save_path)
            except Exception as ex:
                status_txt.value = f"Camera error: {ex}"
                status_txt.color = DANGER
                self.page.update()

        try:
            cam_ctrl = camera_cls(expand=True)
        except Exception as ex:
            self.app.snack(f"Failed to open camera: {ex}", DANGER)
            return

        body_items = [
            ft.Container(content=cam_ctrl, width=320, height=260, border_radius=12, bgcolor=SURFACE_2),
            status_txt,
        ]
        actions = [
            primary_button(
                "Capture Photo",
                icon=ICONS.CAMERA_ALT_ROUNDED,
                on_click=lambda e: self.page.run_task(snap_live_camera, e) if hasattr(self.page, "run_task") else None,
            ),
            ft.TextButton("Cancel", on_click=lambda e: self.app.close_dialog()),
        ]
        self.app.open_dialog(
            ft.AlertDialog(
                modal=True,
                bgcolor=SURFACE,
                title=ft.Text(title, color=TEXT),
                content=ft.Column(body_items, tight=True, spacing=12, width=330),
                actions=actions,
            )
        )

    def _open_pc_inapp_capture_dialog(self, save_path, on_saved, title):
        stop_event = threading.Event()
        latest_clean = {"frame": None}
        face_cascade = _load_face_cascade()
        live_preview_file = os.path.join(TEMP_DIR, f"pc_preview_{int(time.time() * 1000)}.jpg")

        preview_img = ft.Image(width=420, height=300, fit=fit_mode("CONTAIN"), border_radius=12)
        status_txt = ft.Text("Starting PC camera preview...", color=ACCENT, size=12)

        def _cleanup_temp():
            try:
                if os.path.exists(live_preview_file):
                    os.remove(live_preview_file)
            except Exception:
                pass

        def _cleanup_and_close():
            stop_event.set()
            _cleanup_temp()
            self.app.close_dialog()

        def _on_capture_click(e):
            frame = latest_clean.get("frame")
            if frame is None:
                status_txt.value = "No frame ready yet. Wait a second and tap Capture Photo."
                status_txt.color = WARNING
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            stop_event.set()
            raw_tmp = save_path + ".raw.jpg"
            cv2.imwrite(raw_tmp, frame)
            _cleanup_temp()
            if not is_valid_captured_image(raw_tmp):
                status_txt.value = "Captured frame invalid. Try again."
                status_txt.color = DANGER
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            ok = stamp_logo_on_image(raw_tmp, save_path)
            try:
                os.remove(raw_tmp)
            except Exception:
                pass
            self.app.close_dialog()
            if ok:
                on_saved(save_path)
            else:
                self.app.snack("Could not save captured photo.", DANGER)

        dlg = ft.AlertDialog(
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text(title, color=TEXT),
            content=ft.Column(
                [
                    ft.Container(content=preview_img, width=420, height=300, border_radius=12, bgcolor=SURFACE_2, alignment=align_center()),
                    status_txt,
                ],
                tight=True,
                spacing=10,
                width=440,
            ),
            actions=[
                primary_button("Capture Photo", icon=ICONS.CAMERA_ALT_ROUNDED, on_click=_on_capture_click),
                ft.TextButton("Cancel", on_click=lambda e: _cleanup_and_close()),
            ],
        )
        self.app.open_dialog(dlg)

        def _cam_loop():
            cap = _open_pc_camera_with_fallback()
            if cap is None:
                def _no_cam():
                    status_txt.value = "PC camera could not boot. Check Windows Camera Privacy / close other apps."
                    status_txt.color = DANGER
                    try:
                        self.page.update()
                    except Exception:
                        pass
                self.app._ui_call(_no_cam)
                return

            try:
                while not stop_event.is_set():
                    ret, frame = cap.read()
                    if not ret or frame is None or frame.size == 0:
                        time.sleep(0.06)
                        continue
                    clean = frame.copy()
                    latest_clean["frame"] = clean
                    disp = frame.copy()
                    faces_n = 0
                    if face_cascade is not None:
                        try:
                            gray = cv2.cvtColor(disp, cv2.COLOR_BGR2GRAY)
                            faces = face_cascade.detectMultiScale(gray, 1.2, 5, minSize=(65, 65))
                            faces_n = len(faces)
                            for (x, y, w, h) in faces:
                                cv2.rectangle(disp, (x, y), (x + w, y + h), (52, 211, 153), 2)
                                cv2.putText(disp, "Face Detected", (x, max(20, y - 8)), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (52, 211, 153), 2)
                        except Exception:
                            pass
                    ok_enc, buf = cv2.imencode(".jpg", disp, [int(cv2.IMWRITE_JPEG_QUALITY), 75])
                    if not ok_enc:
                        continue
                    jpg_bytes = buf.tobytes()
                    b64 = base64.b64encode(jpg_bytes).decode("ascii")

                    def _paint(encoded=b64, fn=faces_n):
                        if stop_event.is_set():
                            return
                        if hasattr(preview_img, "src_base64"):
                            preview_img.src_base64 = encoded
                        else:
                            preview_img.src = f"data:image/jpeg;base64,{encoded}"
                        status_txt.value = f"Live Preview (Faces: {fn}) | Click Capture Photo" if face_cascade else "Live Preview | Click Capture Photo"
                        status_txt.color = SUCCESS
                        try:
                            self.page.update()
                        except Exception:
                            pass

                    self.app._ui_call(_paint)
                    time.sleep(0.06)
            finally:
                try:
                    cap.release()
                except Exception:
                    pass
                _cleanup_temp()

        threading.Thread(target=_cam_loop, daemon=True).start()

    def open_room_photos_viewer(self, photo_paths, room_id="Room"):
        valid_paths = []
        for p in (photo_paths or []):
            if not p:
                continue
            resolved = resolve_data_path(p)
            if is_url_path(resolved) or os.path.exists(resolved):
                valid_paths.append(resolved)
        if not valid_paths:
            self.app.snack("No photo found.", WARNING)
            return

        idx_state = {"i": 0}
        counter_txt = ft.Text(f"Photo 1 / {len(valid_paths)}", color=MUTED, size=13)
        img_holder = ft.Container(
            width=330,
            height=260,
            bgcolor=SURFACE_2,
            border_radius=12,
            alignment=align_center(),
            content=ft.ProgressRing(width=32, height=32, color=ACCENT),
        )

        def _load_into_holder(target_src):
            img_holder.content = ft.ProgressRing(width=32, height=32, color=ACCENT)
            try:
                self.page.update()
            except Exception:
                pass

            def _worker():
                widget = None
                if os.path.exists(target_src):
                    widget = ft.Image(src=target_src, width=330, height=260, fit=fit_mode("CONTAIN"), border_radius=12)
                else:
                    local_file = cache_image_locally(target_src)
                    if local_file and os.path.exists(local_file):
                        widget = ft.Image(src=local_file, width=330, height=260, fit=fit_mode("CONTAIN"), border_radius=12)
                    else:
                        b64 = fetch_image_base64(target_src)
                        if b64 and hasattr(ft.Image, "src_base64"):
                            widget = ft.Image(src_base64=b64, width=330, height=260, fit=fit_mode("CONTAIN"), border_radius=12)

                def _apply():
                    if widget is not None:
                        img_holder.content = widget
                    else:
                        img_holder.content = ft.Icon(
                            ICONS.BROKEN_IMAGE_ROUNDED if hasattr(ICONS, "BROKEN_IMAGE_ROUNDED") else ICONS.CAMERA_ALT_ROUNDED,
                            size=48,
                            color=MUTED,
                        )
                    try:
                        self.page.update()
                    except Exception:
                        pass

                self.app._ui_call(_apply)

            threading.Thread(target=_worker, daemon=True).start()

        def _move(delta):
            idx_state["i"] = (idx_state["i"] + delta) % len(valid_paths)
            counter_txt.value = f"Photo {idx_state['i'] + 1} / {len(valid_paths)}"
            _load_into_holder(valid_paths[idx_state["i"]])

        nav_row = ft.Row(
            [outline_button("Prev", on_click=lambda e: _move(-1)), counter_txt, outline_button("Next", on_click=lambda e: _move(1))],
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
        )
        self.app.open_dialog(
            ft.AlertDialog(
                modal=True,
                bgcolor=SURFACE,
                title=ft.Text(f"{room_id} Photos", color=TEXT),
                content=ft.Column([img_holder, nav_row if len(valid_paths) > 1 else counter_txt], tight=True, spacing=12, width=340),
                actions=[ft.TextButton("Close", on_click=lambda e: self.app.close_dialog())],
            )
        )
        _load_into_holder(valid_paths[0])


class StayFinderApp:
    def __init__(self, page: ft.Page):
        self.page = page
        self.pending_otp = None
        self.current_dialog = None
        self.session_role = None
        self.session_email = None
        self.session_gender = None
        self.reg = {}
        self.reg_entity = None
        self.reg_step = 1
        self._room_photo_temp = {"path": None}
        self.editing_room_id = None
        self.editing_room_data = None
        self.nav_history = []
        self._current_route = ("home", None)
        self._last_back_notice = 0.0
        self._login_busy = False
        self.cam_helper = AndroidCameraRoomHelper(self)

        self.permission_handler = None
        ph_cls = getattr(ft, "PermissionHandler", None)
        if ph_cls is not None:
            try:
                self.permission_handler = ph_cls()
                if hasattr(page, "services"):
                    page.services.append(self.permission_handler)
                else:
                    page.overlay.append(self.permission_handler)
            except Exception as e:
                print(f"PermissionHandler init warning: {e}")

        page.title = "StayFinder Khamgaon"
        page.bgcolor = BG
        page.padding = 0
        page.theme_mode = ft.ThemeMode.DARK
        page.theme = ft.Theme(color_scheme_seed=PRIMARY)
        try:
            page.window.width = 1180
            page.window.height = 820
        except Exception:
            pass

        self.header_title = ft.Text("StayFinder Khamgaon", size=22 if is_android_runtime() else 24, weight=ft.FontWeight.BOLD, color=TEXT)
        self.header_action = ft.Row(spacing=6, tight=True)
        top_pad = 38 if is_android_runtime() else 13
        logo_badge = ft.Container(
            content=ft.Image(src="StayFinder_Khamgaon_Logo.png", width=30, height=30, fit=fit_mode("CONTAIN")),
            width=34,
            height=34,
            bgcolor=SURFACE,
            border_radius=9,
            alignment=align_center(),
        )
        self.header = ft.Container(
            content=ft.Row([
                ft.Row([logo_badge, self.header_title], spacing=8, expand=True),
                self.header_action,
            ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            padding=pad_only(left=16, right=16, top=top_pad, bottom=12),
            bgcolor=SURFACE,
        )

        self.body = ft.Column(expand=True, spacing=0, scroll=None)
        root_col = ft.Column([self.header, ft.Divider(height=1, color=BORDER, thickness=1), self.body], expand=True, spacing=0)
        safe_area_cls = getattr(ft, "SafeArea", None)
        page.add(safe_area_cls(content=root_col, expand=True) if safe_area_cls else root_col)

        try:
            page.on_view_pop = self.handle_back_navigation
            page.on_keyboard_event = self.handle_keyboard
        except Exception:
            pass

        self.show_home(record_history=False)
        threading.Thread(target=self._prefetch_background, daemon=True).start()

    def _prefetch_background(self):
        for t in ("rooms", "bookings", "users", "owners", "feedback"):
            fetch_table_cached(t)

    def _ui_call(self, fn):
        if hasattr(self.page, "run_thread"):
            try:
                self.page.run_thread(fn)
                return
            except Exception:
                pass
        try:
            fn()
        except Exception:
            pass

    def handle_keyboard(self, e):
        if getattr(e, "key", None) in ("Escape", "BrowserBack", "GoBack"):
            self.handle_back_navigation(e)

    def handle_back_navigation(self, e=None):
        if self.current_dialog is not None:
            self.close_dialog()
            return
        if self.nav_history:
            prev_route, prev_arg = self.nav_history.pop()
            self._navigate_to_route(prev_route, prev_arg, record_history=False)
            return
        if self._current_route[0] != "home":
            self.show_home(record_history=False)
            return
        now = time.time()
        if now - self._last_back_notice < 2.5:
            try:
                if hasattr(self.page, "window") and hasattr(self.page.window, "close"):
                    self.page.window.close()
            except Exception:
                pass
        else:
            self._last_back_notice = now
            self.snack("Press Back again to exit StayFinder.", WARNING)

    def _navigate_to_route(self, route, arg=None, record_history=False):
        if route == "home":
            self.show_home(record_history=record_history)
        elif route == "register":
            self.show_register(arg or "user", record_history=record_history)
        elif route == "login":
            self.show_login(arg or "user", record_history=record_history)
        elif route == "user_dash":
            self.show_user_dashboard(record_history=record_history)
        elif route == "owner_dash":
            self.show_owner_dashboard(active_tab=arg or 0, record_history=record_history)
        elif route == "admin_dash":
            self.show_admin_dashboard(active_tab=arg or 0, record_history=record_history)

    def _push_route(self, route, arg, record_history=True):
        if record_history and self._current_route != (route, arg):
            self.nav_history.append(self._current_route)
        self._current_route = (route, arg)

    def set_body(self, content, header_actions=None):
        self.header_action.controls = header_actions or []
        wrapped = ft.Column(
            [ft.Container(content=content, padding=pad_all(16 if is_android_runtime() else 24))],
            scroll=ft.ScrollMode.AUTO,
            expand=True,
        )
        self.body.controls = [wrapped]
        try:
            self.page.update()
        except Exception:
            pass

    def snack(self, msg, color=SUCCESS):
        sb = ft.SnackBar(content=ft.Text(msg, color="#FFFFFF", size=14, max_lines=3, overflow=ft.TextOverflow.ELLIPSIS), bgcolor=color, duration=2800)
        if hasattr(self.page, "open"):
            try:
                self.page.open(sb)
                return
            except Exception:
                pass
        self.page.snack_bar = sb
        if sb not in self.page.overlay:
            self.page.overlay.append(sb)
        sb.open = True
        try:
            self.page.update()
        except Exception:
            pass

    def home_btn(self):
        return outline_button("Home", icon=ICONS.HOME_ROUNDED, on_click=lambda e: self.show_home())

    def logout_btn(self):
        def _do(e):
            self.session_role = None
            self.session_email = None
            self.session_gender = None
            self.nav_history.clear()
            self.show_home(record_history=False)
        return outline_button("Logout", icon=ICONS.LOGOUT_ROUNDED, on_click=_do, color=DANGER)

    def open_dialog(self, dlg):
        self.current_dialog = dlg
        if hasattr(self.page, "open"):
            try:
                self.page.open(dlg)
                return
            except Exception:
                pass
        if hasattr(self.page, "show_dialog"):
            try:
                self.page.show_dialog(dlg)
                return
            except Exception:
                pass
        self.page.dialog = dlg
        if dlg not in self.page.overlay:
            self.page.overlay.append(dlg)
        dlg.open = True
        try:
            self.page.update()
        except Exception:
            pass

    def close_dialog(self):
        dlg = getattr(self, "current_dialog", None) or getattr(self.page, "dialog", None)
        self.current_dialog = None
        if dlg is not None and hasattr(self.page, "close"):
            try:
                self.page.close(dlg)
                return
            except Exception:
                pass
        if hasattr(self.page, "pop_dialog"):
            try:
                self.page.pop_dialog()
                return
            except Exception:
                pass
        if dlg is not None:
            try:
                dlg.open = False
            except Exception:
                pass
            if dlg in self.page.overlay:
                try:
                    self.page.overlay.remove(dlg)
                except Exception:
                    pass
        try:
            self.page.dialog = None
            self.page.update()
        except Exception:
            pass

    def show_photo_dialog(self, path):
        resolved = resolve_data_path(path)
        if not resolved or not (is_url_path(resolved) or os.path.exists(resolved)):
            self.snack("No photo available.", WARNING)
            return
        self.cam_helper.open_room_photos_viewer([resolved], room_id="Profile Photo")

    def _pc_open_maps(self, url):
        if os.name == "nt":
            try:
                subprocess.Popen(["cmd", "/c", "start", "", url], shell=False)
                return True
            except Exception:
                pass
            try:
                os.startfile(url)
                return True
            except Exception:
                pass
        try:
            if webbrowser.open(url, new=2):
                return True
        except Exception:
            pass
        return False

    def open_maps_in_browser(self, url):
        async def _launch_async():
            if hasattr(self.page, "launch_url"):
                try:
                    res = self.page.launch_url(url)
                    if hasattr(res, "__await__"):
                        await res
                    return
                except Exception:
                    pass
            url_launcher_cls = getattr(ft, "UrlLauncher", None)
            if url_launcher_cls is not None:
                try:
                    launcher = url_launcher_cls()
                    launch_fn = getattr(launcher, "launch_url", None) or getattr(launcher, "launch", None)
                    if callable(launch_fn):
                        out = launch_fn(url)
                        if hasattr(out, "__await__"):
                            await out
                        return
                except Exception:
                    pass
            try:
                webbrowser.open(url, new=2)
            except Exception:
                pass

        if hasattr(self.page, "run_task"):
            try:
                self.page.run_task(_launch_async)
                return True
            except Exception:
                pass
        if hasattr(self.page, "launch_url"):
            try:
                self.page.launch_url(url)
                return True
            except Exception:
                pass
        try:
            return bool(webbrowser.open(url, new=2))
        except Exception:
            return False

    def open_external_url(self, url, lat=None, lon=None):
        def _do_open():
            if is_android_runtime():
                return self.open_maps_in_browser(url)
            return self._pc_open_maps(url)

        if is_android_runtime():
            self.request_location_permission_flow(on_granted=_do_open)
            return True
        return _do_open()

    def _request_android_os_permission_silent(self, perm_type_name, label, on_granted, on_denied=None):
        if not is_android_runtime() or self.permission_handler is None:
            on_granted()
            return

        perm_enum = getattr(ft, "PermissionType", None) or getattr(ft, "Permission", None)
        if perm_enum is None:
            on_granted()
            return

        target_perm = getattr(perm_enum, perm_type_name, None)
        if target_perm is None and perm_type_name == "LOCATION_WHEN_IN_USE":
            target_perm = getattr(perm_enum, "LOCATION", None)
        if target_perm is None:
            on_granted()
            return

        status_enum = getattr(ft, "PermissionStatus", None)

        async def _ask_async():
            try:
                res = self.permission_handler.request_permission(target_perm)
                if hasattr(res, "__await__"):
                    res = await res
                status_str = str(res).lower()
                is_granted = (
                    (status_enum is not None and res == getattr(status_enum, "GRANTED", None))
                    or ("granted" in status_str)
                    or ("limited" in status_str)
                )
                if is_granted:
                    self._ui_call(on_granted)
                else:
                    def _handle_deny():
                        self.snack(f"{label} permission denied.", DANGER)
                        if "permanently" in status_str or "forever" in status_str:
                            try:
                                open_fn = getattr(self.permission_handler, "open_app_settings", None)
                                if callable(open_fn):
                                    if hasattr(self.page, "run_task"):
                                        self.page.run_task(open_fn)
                                    else:
                                        open_fn()
                            except Exception:
                                pass
                        if on_denied:
                            on_denied()
                    self._ui_call(_handle_deny)
            except Exception as ex:
                print(f"Android OS Permission Error ({label}): {ex}")
                self._ui_call(on_granted)

        if hasattr(self.page, "run_task"):
            try:
                self.page.run_task(_ask_async)
                return
            except Exception:
                pass

        on_granted()

    def request_camera_permission_flow(self, on_granted, on_denied=None):
        self._request_android_os_permission_silent("CAMERA", "Camera", on_granted, on_denied)

    def request_location_permission_flow(self, on_granted, on_denied=None):
        self._request_android_os_permission_silent("LOCATION_WHEN_IN_USE", "Location", on_granted, on_denied)

    def show_home(self, record_history=True):
        self._push_route("home", None, record_history=record_history)
        def nav_card(icon, title, subtitle, color, on_click):
            return ft.Container(
                content=ft.Column([
                    ft.Container(content=ft.Icon(icon, size=30, color=color), width=56, height=56, bgcolor=f"#24{color.lstrip('#')}", border_radius=16, alignment=align_center()),
                    ft.Text(title, size=17, weight=ft.FontWeight.BOLD, color=TEXT),
                    ft.Text(subtitle, size=13, color=MUTED),
                ], spacing=10),
                width=250, padding=20, bgcolor=SURFACE, border_radius=18, border=border_all(1, BORDER), ink=True, on_click=on_click,
            )
        cards = ft.Row([
            nav_card(ICONS.PERSON_ADD_ALT_1_ROUNDED, "User Registration", "Create a user account", PRIMARY, lambda e: self.show_register("user")),
            nav_card(ICONS.LOGIN_ROUNDED, "User Login", "Browse & book a room", ACCENT, lambda e: self.show_login("user")),
            nav_card(ICONS.ADD_BUSINESS_ROUNDED, "Owner Registration", "List your hostel/rooms", SUCCESS, lambda e: self.show_register("owner")),
            nav_card(ICONS.APARTMENT_ROUNDED, "Owner Login", "Manage rooms & bookings", WARNING, lambda e: self.show_login("owner")),
            nav_card(ICONS.ADMIN_PANEL_SETTINGS_ROUNDED, "Admin Portal", "System administration", DANGER, lambda e: self.show_login("admin")),
        ], wrap=True, spacing=18, run_spacing=18)
        self.set_body(ft.Column([
            ft.Container(height=6),
            ft.Text("Find Your Perfect Stay in Khamgaon", size=18 if is_android_runtime() else 22, weight=ft.FontWeight.W_600, color=TEXT),
            ft.Text("Verified rooms, live-verified profiles, and instant owner approvals.", size=14, color=MUTED),
            ft.Container(height=14),
            cards,
        ], spacing=6), [])

    def show_register(self, entity_type, record_history=True):
        self._push_route("register", entity_type, record_history=record_history)
        self.reg, self.reg_entity, self.reg_step = {}, entity_type, 1
        self._room_photo_temp = {"path": None}
        self.render_register_step()

    def wizard_wrapper(self, title, step, total, content):
        return ft.Column([card(ft.Column([
            ft.Row([ft.Text(title, size=20, weight=ft.FontWeight.BOLD, color=TEXT), ft.Text(f"Step {step} of {total}", size=13, color=MUTED)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.ProgressBar(value=step / total, color=PRIMARY, bgcolor=SURFACE_2, height=6),
            ft.Container(height=8), content,
        ], spacing=14), width=560)], horizontal_alignment=ft.CrossAxisAlignment.CENTER)

    def render_register_step(self):
        title = "User Registration" if self.reg_entity == "user" else "Owner Registration"
        content = [self.reg_step_email, self.reg_step_mobile, self.reg_step_credentials, self.reg_step_photo][self.reg_step - 1]()
        self.set_body(self.wizard_wrapper(title, self.reg_step, 4, content), [self.home_btn()])

    def start_otp_cooldown(self, btn_ctrl, seconds=35):
        def cooldown_timer():
            for remaining in range(seconds, 0, -1):
                if btn_ctrl:
                    def _tick(rem=remaining):
                        btn_ctrl.disabled = True
                        btn_ctrl.text = f"Resend OTP ({rem}s)"
                        try:
                            self.page.update()
                        except Exception:
                            pass
                    self._ui_call(_tick)
                time.sleep(1)
            if btn_ctrl:
                def _done():
                    btn_ctrl.disabled = False
                    btn_ctrl.text = "Resend OTP"
                    try:
                        self.page.update()
                    except Exception:
                        pass
                self._ui_call(_done)
        threading.Thread(target=cooldown_timer, daemon=True).start()

    def send_and_verify_otp(self, send_to_email, subject, body_builder, purpose_label, display_target, on_verified, btn_ctrl=None):
        self.pending_otp = generate_otp()
        status_text = ft.Text(f"Sending OTP to {send_to_email}...", color=ACCENT, size=13)

        def _send_async(otp_code):
            ok = send_email(send_to_email, subject, body_builder(otp_code))
            def _upd():
                status_text.value = "OTP sent successfully!" if ok else "Could not send OTP (check SMTP/network)."
                status_text.color = SUCCESS if ok else DANGER
                try:
                    self.page.update()
                except Exception:
                    pass
            self._ui_call(_upd)

        def _resend_from_dialog(e):
            self.pending_otp = generate_otp()
            status_text.value = f"Resending OTP to {send_to_email}..."
            status_text.color = ACCENT
            self.page.update()
            threading.Thread(target=_send_async, args=(self.pending_otp,), daemon=True).start()
            self.start_otp_cooldown(btn_ctrl, seconds=35)

        self.open_otp_dialog(display_target, purpose_label, on_verified, on_resend=_resend_from_dialog, status_ctrl=status_text)
        self.start_otp_cooldown(btn_ctrl, seconds=35)
        threading.Thread(target=_send_async, args=(self.pending_otp,), daemon=True).start()

    def open_otp_dialog(self, display_target, purpose_label, on_verified, on_resend=None, status_ctrl=None):
        self.close_dialog()
        otp_field = styled_field("4-digit OTP", keyboard=ft.KeyboardType.NUMBER, max_length=4)
        err = ft.Text("", color=DANGER, size=13)
        def verify(e):
            if otp_field.value and otp_field.value.strip() == self.pending_otp:
                self.close_dialog()
                on_verified()
            else:
                err.value = "Invalid OTP. Please try again or tap Resend OTP."
                self.page.update()
        actions = ([ft.TextButton("Resend OTP", on_click=on_resend, style=ft.ButtonStyle(color=ACCENT))] if on_resend else []) + [primary_button("Verify", on_click=verify)]
        items = [ft.Text(f"Enter OTP sent to {display_target}", color=MUTED, size=14)] + ([status_ctrl] if status_ctrl else []) + [otp_field, err]
        self.open_dialog(ft.AlertDialog(modal=True, bgcolor=SURFACE, title=ft.Text(f"Verify {purpose_label}", color=TEXT), content=ft.Column(items, tight=True, width=320, spacing=8), actions=actions))

    def reg_step_email(self):
        email_field, err, send_btn = styled_field("Email Address"), ft.Text("", color=DANGER, size=13), primary_button("Send OTP")
        def cont(e):
            email = (email_field.value or "").strip()
            if "@" not in email:
                err.value = "Invalid email."
                self.page.update()
                return
            exists = is_user_email_exists(email) if self.reg_entity == "user" else is_owner_email_exists(email)
            if exists:
                err.value = "Already registered."
                self.page.update()
                return
            self.send_and_verify_otp(email, "StayFinder - Email Verification OTP", lambda otp: f"Your StayFinder registration OTP is: {otp}", "Email", email, lambda: [self.reg.update({"email": email}), setattr(self, "reg_step", 2), self.render_register_step()], btn_ctrl=send_btn)
        send_btn.on_click = cont
        return ft.Column([ft.Text("Verify your email:", size=14, color=TEXT), email_field, err, send_btn], spacing=10)

    def reg_step_mobile(self):
        mobile_field, err, send_btn = styled_field("Mobile Number", keyboard=ft.KeyboardType.NUMBER, max_length=10), ft.Text("", color=DANGER, size=13), primary_button("Send OTP")
        def cont(e):
            mobile = (mobile_field.value or "").strip()
            if len(mobile) < 10:
                err.value = "Invalid mobile number."
                self.page.update()
                return
            self.send_and_verify_otp(self.reg["email"], "StayFinder - Mobile Number Verification OTP", lambda otp: f"Your Mobile Verification OTP for {mobile} is: {otp}", "Mobile", mobile, lambda: [self.reg.update({"mobile": mobile}), setattr(self, "reg_step", 3), self.render_register_step()], btn_ctrl=send_btn)
        send_btn.on_click = cont
        return ft.Column([ft.Text("Verify mobile number (OTP sent to email):", size=14, color=TEXT), mobile_field, err, send_btn], spacing=10)

    def reg_step_credentials(self):
        name_field = styled_field("Full Name")
        pw = styled_field("Password (Min 8 chars, Letters, Digits, Special)", password=True, hint="e.g. Stay@2026")
        pw2 = styled_field("Confirm Password", password=True)
        gender_dd = styled_dropdown("Gender", ["Male", "Female"], value="Male") if self.reg_entity == "user" else None
        err = ft.Text("", color=DANGER, size=13)
        def cont(e):
            name_val = (name_field.value or "").strip()
            if not name_val:
                err.value = "Please enter your full name."
                self.page.update()
                return
            valid_pw, pw_msg = validate_strong_password(pw.value)
            if not valid_pw:
                err.value = pw_msg
                self.page.update()
                return
            if pw.value != pw2.value:
                err.value = "Passwords do not match."
                self.page.update()
                return
            self.reg.update({"name": name_val, "password": pw.value})
            if gender_dd:
                self.reg["gender"] = gender_dd.value
            self.reg_step = 4
            self.render_register_step()
        fields = [name_field, pw, pw2] + ([gender_dd] if gender_dd else [])
        return ft.Column(fields + [err, primary_button("Continue", on_click=cont)], spacing=10)

    def reg_step_photo(self):
        entity = self.reg_entity
        captured_holder = {"path": None}
        preview_img = safe_image(path=None, width=320, height=220, radius=16, fit="COVER")
        android_mode = is_android_runtime()
        hint = ft.Text(
            "Open camera and capture your live photo to complete registration."
            if android_mode
            else "Click Open Camera Preview (in-app), tap Capture Photo, then Confirm & Save Account.",
            color=MUTED,
            size=14,
        )
        capture_btn = primary_button("Open Camera" if android_mode else "Open Camera Preview", icon=ICONS.CAMERA_ALT_ROUNDED)
        save_btn = primary_button("Confirm & Save Account", icon=ICONS.CHECK_CIRCLE_ROUNDED, disabled=True)

        def _on_confirm_save(e):
            p = captured_holder.get("path")
            if not p or not is_valid_captured_image(p):
                hint.value, hint.color = "Capture a live photo first.", DANGER
                self.page.update()
                return
            save_btn.disabled, save_btn.text = True, "Uploading & Saving..."
            self.page.update()
            self.finish_registration(p)

        save_btn.on_click = _on_confirm_save

        def _after_permission():
            dest_path = os.path.join(PROFILES_DIR, f"{self.reg['email'].split('@')[0]}_{entity}_{int(time.time())}.jpg")
            def _on_saved(saved_p):
                if not is_valid_captured_image(saved_p):
                    hint.value, hint.color = "Valid live camera photo required.", DANGER
                    self.page.update()
                    return
                captured_holder["path"] = saved_p
                preview_img.src = saved_p
                save_btn.disabled = False
                hint.value, hint.color = "Photo captured! Click Confirm & Save Account.", SUCCESS
                self.page.update()
            self.cam_helper.open_capture_dialog(dest_path, on_saved=_on_saved, title="Profile Photo Verification")

        capture_btn.on_click = lambda e: self.request_camera_permission_flow(on_granted=_after_permission)
        return ft.Column([
            ft.Text("Final Step: Profile photo verification.", size=14, color=TEXT),
            ft.Container(content=preview_img, bgcolor=SURFACE_2, border_radius=16, alignment=align_center()),
            hint,
            ft.Row([capture_btn, save_btn], alignment=ft.MainAxisAlignment.CENTER, spacing=10, wrap=True),
        ], spacing=14)

    def finish_registration(self, photo_path):
        if not is_valid_captured_image(photo_path):
            self.snack("Registration blocked: capture a real photo from camera first.", DANGER)
            return
        entity, email, name, mobile, pw_hash = self.reg_entity, self.reg["email"], self.reg.get("name", "User"), self.reg["mobile"], hash_password(self.reg["password"])
        reg_time = now_24h()

        safe_prefix = re.sub(r"[^A-Za-z0-9_-]", "_", email.split("@")[0].lower())
        obj_name = f"{entity}_{safe_prefix}_{int(time.time())}.jpg"
        cloud_url = upload_photo_to_supabase(photo_path, STORAGE_BUCKET_PROFILES, obj_name)
        if supabase and not cloud_url:
            self.snack("Profile photo cloud upload failed; check Storage policies.", DANGER)
            return
        stored_photo = cloud_url or photo_path
        if cloud_url and os.path.exists(photo_path):
            _img_local_cache[cloud_url] = photo_path

        db_saved = False
        if supabase:
            try:
                if entity == "user":
                    payload = {"email": email.lower(), "name": name, "mobile": mobile, "password": pw_hash, "gender": self.reg["gender"], "photo_path": stored_photo, "role": "user", "created_at": reg_time}
                    try:
                        _db_call(lambda: supabase.table("users").upsert(payload, on_conflict="email").execute())
                    except Exception:
                        payload.pop("created_at", None)
                        _db_call(lambda: supabase.table("users").upsert(payload, on_conflict="email").execute())
                    invalidate_cache("users")
                    fetch_table_cached("users", ttl=0.0, force=True)
                    threading.Thread(target=send_welcome_email, args=(email, mobile), daemon=True).start()
                    threading.Thread(target=notify_owner_on_registration, args=(email, mobile, self.reg["gender"]), daemon=True).start()
                else:
                    payload = {"email": email.lower(), "mobile": mobile, "password": pw_hash, "photo_path": stored_photo, "created_at": reg_time}
                    try:
                        _db_call(lambda: supabase.table("owners").upsert(payload, on_conflict="email").execute())
                    except Exception:
                        payload.pop("created_at", None)
                        _db_call(lambda: supabase.table("owners").upsert(payload, on_conflict="email").execute())
                    invalidate_cache("owners")
                    fetch_table_cached("owners", ttl=0.0, force=True)
                db_saved = True
            except Exception as e:
                print(f"Supabase Write Error: {e}")
                self.snack(f"Database save error: {e}", DANGER)
                return

        if not db_saved and supabase:
            self.snack("Could not save account to database.", DANGER)
            return

        threading.Thread(target=auto_export_to_excel, daemon=True).start()
        self.show_success_screen("Success!", "Account & photo saved to Supabase.", lambda e: self.show_login(entity), "Login Now")

    def show_success_screen(self, title, subtitle, on_continue, continue_label):
        self.set_body(ft.Column([card(ft.Column([ft.Icon(ICONS.CHECK_CIRCLE_ROUNDED, size=64, color=SUCCESS), ft.Text(title, size=22, weight=ft.FontWeight.BOLD), ft.Text(subtitle), primary_button(continue_label, on_click=on_continue)], horizontal_alignment=ft.CrossAxisAlignment.CENTER), width=440)], horizontal_alignment=ft.CrossAxisAlignment.CENTER))

    def show_login(self, entity_type, record_history=True):
        self._push_route("login", entity_type, record_history=record_history)
        self._login_busy = False
        err = ft.Text("", color=DANGER, size=13)
        login_btn = primary_button("Login", width=None)

        def do_login(e=None):
            if self._login_busy:
                return
            uid = (id_field.value or "").strip()
            pw = pw_field.value or ""
            if entity_type == "admin" and uid == "admin" and pw == "admin123":
                self.session_role = "admin"
                self.show_admin_dashboard()
                return
            if not uid:
                err.value = "Please enter your email or username."
                self.page.update()
                return
            valid_pw, pw_msg = validate_strong_password(pw)
            if not valid_pw:
                err.value = f"Invalid login password format: {pw_msg}"
                self.page.update()
                return

            self._login_busy = True
            login_btn.disabled, login_btn.text = True, "Logging in..."
            err.value = ""
            self.page.update()

            table_name = "users" if entity_type == "user" else "owners"
            pw_hash = hash_password(pw)

            def _auth_worker():
                ok = False
                try:
                    rows = fetch_table_cached(table_name, ttl=2.0, force=True)
                    for r in rows:
                        if (r.get("email") or "").lower() == uid.lower() and r.get("password") == pw_hash:
                            ok = True
                            break
                except Exception as ex:
                    print(f"Login Error: {ex}")

                def _finish():
                    self._login_busy = False
                    if ok:
                        self.session_role, self.session_email = entity_type, uid
                        if entity_type == "user":
                            self.show_user_dashboard()
                        else:
                            self.show_owner_dashboard()
                    else:
                        login_btn.disabled, login_btn.text = False, "Login"
                        err.value = "Invalid credentials. Please try again."
                        try:
                            self.page.update()
                        except Exception:
                            pass
                self._ui_call(_finish)

            threading.Thread(target=_auth_worker, daemon=True).start()

        id_field = styled_field("Username/Email", on_submit=do_login)
        pw_field = styled_field("Password", password=True, on_submit=do_login)
        login_btn.on_click = do_login

        self.set_body(
            ft.Column([
                card(ft.Column([ft.Text(f"{entity_type.upper()} LOGIN", size=20, weight=ft.FontWeight.BOLD, color=TEXT), id_field, pw_field, err, login_btn], spacing=12), width=440),
                ft.Container(height=220 if is_android_runtime() else 10),
            ], horizontal_alignment=ft.CrossAxisAlignment.CENTER),
            [self.home_btn()],
        )

    def open_detailed_room_dialog(self, row, booked_map=None):
        room_id, owner_email = row[0], row[1]
        address, village, taluka, district = row[2], row[3], row[4], row[5]
        lat, lon, rent = row[6], row[7], row[8]
        safe_deposit = row[9] if len(row) > 9 and row[9] else "1 month Rs. 0/- (Refundable)"
        cctv, parking, medical, size = row[10], row[11], row[12], row[13]
        capacity, electricity, wifi, water = row[14], row[15], row[16], row[17]
        mess, geyser, cleaning, cleaning_cost = row[18], row[19], row[20], row[21]
        allowed_for, photo = row[22], row[23]
        owner_living_status = row[24] if len(row) > 24 else "Yes"
        room_ts = row[25] if len(row) > 25 and row[25] else ""

        booked = (booked_map or get_approved_booking_counts()).get(room_id.upper(), 0)
        remaining = max(0, int(capacity) - booked) if str(capacity).isdigit() else 0
        owner_phone = get_owner_phone_by_email(owner_email)

        def open_google_maps(e):
            map_url = build_google_maps_url(lat=lat, lon=lon, address=address, village=village, taluka=taluka, district=district)
            self.open_external_url(map_url, lat=lat, lon=lon)

        header_row = [ft.Text(f"Room ID: {room_id}", size=20, weight=ft.FontWeight.BOLD, color=PRIMARY)]
        if room_ts:
            header_row.append(ft.Text(short_time_24h(room_ts), size=11, color=MUTED))

        photo_ctrl = ft.Container(
            content=safe_image(path=photo, width=310, height=195, radius=14, fit="COVER"),
            ink=True,
            on_click=lambda e, p=photo, rid=room_id: self.cam_helper.open_room_photos_viewer([p], room_id=rid),
        )

        dlg_content = ft.Column([
            photo_ctrl,
            ft.Text("Tap room photo to view full size", size=11, color=ACCENT, italic=True),
            ft.Row(header_row, alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Divider(color=BORDER),
            ft.Text(f"Rent Amount: {rent}", size=15, color=ACCENT, weight=ft.FontWeight.BOLD),
            ft.Text(f"Safe Deposit: {safe_deposit}", size=14, color=SUCCESS, weight=ft.FontWeight.BOLD),
            ft.Text(f"Address: {address}", size=14, color=TEXT),
            ft.Text(f"Village: {village} | Taluka: {taluka} | District: {district}", size=14, color=TEXT),
            ft.Text(f"Owner Stay at Location: {owner_living_status}", size=14, color=SUCCESS if "Yes" in owner_living_status else WARNING),
            ft.Text(f"Allowed For: {allowed_for}", size=14, color=TEXT),
            ft.Text(f"Total Seats: {capacity} | Reserved: {booked} | Vacancies: {remaining}", size=14, color=SUCCESS if remaining > 0 else DANGER),
            ft.Text(f"Room Size: {size}", size=14, color=TEXT),
            ft.Text(f"Electricity Bill: {electricity}", size=14, color=TEXT),
            ft.Text(f"Cleaning: {cleaning} ({cleaning_cost})", size=14, color=TEXT),
            ft.Text(f"Owner Email: {owner_email}", size=13, color=TEXT),
            ft.Text(f"Owner Mobile: {owner_phone}", size=13, color=SUCCESS, weight=ft.FontWeight.BOLD),
            ft.Row([ft.Icon(ICONS.LOCATION_ON, color=ACCENT, size=18), ft.TextButton("View Location in Google Maps", on_click=open_google_maps, style=ft.ButtonStyle(color=ACCENT))], spacing=4),
            ft.Divider(color=BORDER),
            ft.Row([
                amenity_icon(ICONS.WIFI_ROUNDED, "WiFi", wifi == "Yes"),
                amenity_icon(ICONS.LOCAL_PARKING_ROUNDED, "Parking", parking == "Yes"),
                amenity_icon(ICONS.VIDEOCAM_ROUNDED, "CCTV", cctv == "Yes"),
                amenity_icon(ICONS.MEDICAL_SERVICES_ROUNDED, "Medical", medical == "Yes"),
                amenity_icon(ICONS.RESTAURANT_ROUNDED, "Mess", mess == "Yes"),
                amenity_icon(ICONS.WATER_DROP_ROUNDED, "Water", water == "Yes"),
                amenity_icon(ICONS.HOT_TUB_ROUNDED, "Geyser", geyser == "Yes"),
            ], spacing=10, scroll=ft.ScrollMode.AUTO),
        ], tight=True, scroll=ft.ScrollMode.AUTO, width=330)

        self.open_dialog(ft.AlertDialog(modal=False, bgcolor=SURFACE, content=dlg_content, actions=[ft.TextButton("Close Window", on_click=lambda e: self.close_dialog())], actions_alignment=ft.MainAxisAlignment.END))

    def build_room_card(self, row, trailing_controls=None, booked_map=None):
        room_id = row[0]
        village, district = row[3], row[5]
        rent, allowed_for, photo = row[8], row[22], row[23]
        capacity = int(row[14]) if str(row[14]).isdigit() else 0
        booked = (booked_map or get_approved_booking_counts()).get(room_id.upper(), 0)
        remaining = max(0, capacity - booked)
        vac_color = SUCCESS if remaining > 0 else DANGER
        safe_dep_val = row[9] if len(row) > 9 and row[9] else "Deposit Info"
        room_ts = row[25] if len(row) > 25 and row[25] else ""

        bottom_meta = [ft.Text("Click card to view details & map", size=12, color=PRIMARY, italic=True)] + ([ft.Text(short_time_24h(room_ts), size=11, color=MUTED)] if room_ts else [])
        info = ft.Column([
            ft.Row([ft.Text(f"Room {room_id}", size=17, weight=ft.FontWeight.BOLD, color=TEXT), chip(f"Seats: {capacity} | Vac: {remaining}", vac_color)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Row([ft.Icon(ICONS.LOCATION_ON_ROUNDED, size=14, color=MUTED), ft.Text(f"{village}, {district}", size=14, color=TEXT)], spacing=4),
            ft.Row([ft.Text(rent, size=15, color=ACCENT, weight=ft.FontWeight.W_600), chip(allowed_for, PRIMARY)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Text(f"Safe Deposit: {safe_dep_val}", size=13, color=SUCCESS, weight=ft.FontWeight.W_600),
            ft.Row(bottom_meta, alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
        ], spacing=6)

        card_controls = [safe_image(path=photo, width=300, height=175, radius=14, fit="COVER"), info] + ([ft.Row(trailing_controls, spacing=8)] if trailing_controls else [])
        return ft.Container(content=ft.Column(card_controls, spacing=10), width=330, padding=14, bgcolor=SURFACE, border_radius=18, border=border_all(1, BORDER), ink=True, on_click=lambda e, bmap=booked_map: self.open_detailed_room_dialog(row, booked_map=bmap))

    def read_rooms(self, force=False):
        return read_rooms_from_db(force=force)

    def rooms_grid_view(self, trailing_fn=None):
        rows = self.read_rooms()
        if not rows:
            return ft.Text("No rooms listed in the system yet.", color=MUTED, size=14)
        booked_map = get_approved_booking_counts()
        return ft.Row([self.build_room_card(r, trailing_fn(r) if trailing_fn else None, booked_map=booked_map) for r in rows], wrap=True, spacing=16, run_spacing=16)

    def owner_rooms_grid_view(self, owner_email, trailing_fn=None):
        if not owner_email:
            return ft.Text("Please log in again to view your rooms.", color=WARNING, size=14)
        owner_lc = owner_email.strip().lower()
        rows = [r for r in self.read_rooms(force=True) if r[1] and r[1].strip().lower() == owner_lc]
        rows.sort(key=lambda r: room_sort_key(r[0]))
        if not rows:
            return ft.Text("You have not listed any rooms yet.", color=MUTED, size=14)
        booked_map = get_approved_booking_counts()
        return ft.Row([self.build_room_card(r, trailing_fn(r) if trailing_fn else None, booked_map=booked_map) for r in rows], wrap=True, spacing=16, run_spacing=16)

    # ---------------- USER DASHBOARD ----------------
    def show_user_dashboard(self, record_history=True):
        self._push_route("user_dash", None, record_history=record_history)
        items = [
            ("View All Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.rooms_grid_view(), padding=14)),
            ("Distance & Search", ICONS.SOCIAL_DISTANCE_ROUNDED, ft.Container(self.user_distance_view(), padding=14)),
            ("Book Room", getattr(ICONS, "BOOKMARK_ADD_ROUNDED", ICONS.BOOKMARK), ft.Container(self.user_booking_view(), padding=14)),
            ("Feedback", getattr(ICONS, "FEEDBACK_ROUNDED", ICONS.FEEDBACK), ft.Container(self.user_feedback_view(), padding=14)),
        ]
        self.set_body(ft.Column([build_tabs_section(items)], expand=True), [self.logout_btn()])

    def user_distance_view(self):
        lat_f, lon_f, rid_f = styled_field("Your Latitude"), styled_field("Your Longitude"), styled_field("Room ID")
        res = ft.Text("", size=15, color=ACCENT, weight=ft.FontWeight.BOLD)
        def calc(e):
            def _do_calc():
                for r in self.read_rooms():
                    if r[0] == rid_f.value.strip().upper():
                        res.value = f"Calculated Distance: {calculate_distance(lat_f.value, lon_f.value, r[6], r[7])} KM"
                        self.page.update()
                        return
                res.value = "Room ID not found."
                self.page.update()
            self.request_location_permission_flow(on_granted=_do_calc)
        return ft.Column([section_title("Calculate Distance from Hostel", ICONS.SOCIAL_DISTANCE_ROUNDED), lat_f, lon_f, rid_f, primary_button("Calculate", on_click=calc), res], spacing=12)

    def user_booking_view(self):
        name_f, err_msg = styled_field("Your Full Name (Required)"), ft.Text("", color=DANGER, size=13)
        all_rooms = self.read_rooms()
        booked_map = get_approved_booking_counts()
        room_owner_map = {(r[0] or "").strip().upper(): (r[1] or "").strip().lower() for r in all_rooms}
        available_room_options = [r[0] for r in all_rooms if max(0, (int(r[14]) if str(r[14]).isdigit() else 0) - booked_map.get(r[0].upper(), 0)) > 0]
        available_room_options.sort(key=room_sort_key)
        all_rooms_full = bool(all_rooms) and len(available_room_options) == 0
        room_dropdown = styled_dropdown("Select Available Room ID", available_room_options, value=available_room_options[0] if available_room_options else None)
        submit_btn = primary_button("Submit Request")

        def submit(e):
            if all_rooms_full:
                full_msg = "All rooms are booked and currently no room is available for you. As soon as a vacancy opens, we will contact you. Till then, please wait or check the app/website—we will call you later."
                err_msg.value = full_msg
                self.snack(full_msg, WARNING)
                self.page.update()
                return
            user_name, selected_rid = (name_f.value or "").strip(), room_dropdown.value
            if len(user_name) < 3:
                err_msg.value = "Please enter your valid full name (at least 3 characters)."
                self.snack("Name is required to submit booking!", DANGER)
                self.page.update()
                return
            if not selected_rid:
                err_msg.value = "Please select an available room."
                self.snack("Please select an available room.", DANGER)
                self.page.update()
                return
            rid_upper = selected_rid.upper()
            target_owner_email = room_owner_map.get(rid_upper, "")
            user_email_lc = (self.session_email or "").strip().lower()
            user_name_lc = user_name.lower()
            existing_bookings = fetch_table_cached("bookings", ttl=2.0, force=True)
            already_requested = any(
                (b.get("user_email") or "").strip().lower() == user_email_lc
                and (b.get("user_name") or "").strip().lower() == user_name_lc
                and (b.get("room_id") or "").strip().upper() == rid_upper
                and b.get("status") in ("Pending", "Approved")
                for b in existing_bookings
            )
            if already_requested:
                msg = "You have already submitted a request — Wait for approval."
                err_msg.value = msg
                self.snack(msg, WARNING)
                self.page.update()
                return
            err_msg.value, submit_btn.disabled, submit_btn.text = "", True, "Submitting..."
            self.page.update()

            def process_booking():
                ok = False
                try:
                    if supabase:
                        _db_call(lambda: supabase.table("bookings").insert({"user_name": user_name, "room_id": rid_upper, "user_type": "User", "timestamp": now_24h(), "user_email": self.session_email, "status": "Pending", "reason": ""}).execute())
                        invalidate_cache("bookings")
                    send_approval_request_to_owner(target_owner_email, self.session_email, user_name, rid_upper)
                    auto_export_to_excel()
                    ok = True
                except Exception:
                    ok = False
                def _done():
                    submit_btn.disabled, submit_btn.text = False, "Submit Request"
                    self.snack("Booking Request Sent Successfully!" if ok else "Failed to submit request.", SUCCESS if ok else DANGER)
                    try:
                        self.page.update()
                    except Exception:
                        pass
                self._ui_call(_done)
            threading.Thread(target=process_booking, daemon=True).start()

        submit_btn.on_click = submit
        controls = [section_title("Submit Booking Request", ICONS.BOOKMARK_ADD_ROUNDED)]
        if all_rooms_full:
            controls.append(
                ft.Container(
                    content=ft.Text(
                        "All rooms are booked and currently no room is available for you. As soon as a vacancy opens, we will contact you. Till then, please wait or check the app/website—we will call you later.",
                        color=WARNING, size=14,
                    ),
                    padding=14, bgcolor=SURFACE_2, border_radius=12, border=border_all(1, WARNING),
                )
            )
        controls.extend([name_f, room_dropdown, err_msg, submit_btn])
        return ft.Column(controls, spacing=12)

    def user_feedback_view(self):
        user_email_lc = (self.session_email or "").strip().lower()
        user_bookings = [d for d in fetch_table_cached("bookings", ttl=2.0, force=True) if (d.get("user_email") or "").strip().lower() == user_email_lc and d.get("room_id")]
        approved_rooms = [d.get("room_id", "").strip().upper() for d in user_bookings if d.get("status") == "Approved"]
        pending_rooms = [d.get("room_id", "").strip().upper() for d in user_bookings if d.get("status") == "Pending"]

        if not approved_rooms:
            if pending_rooms:
                return ft.Column([section_title("User Feedback", ICONS.FEEDBACK_ROUNDED), ft.Text("Your booking request is still Pending. You cannot submit feedback yet.", color=WARNING, size=15)], spacing=12)
            return ft.Column([section_title("User Feedback", ICONS.FEEDBACK_ROUNDED), ft.Text("Feedback is available after approved booking.", color=WARNING, size=15)], spacing=12)

        room_id_field, feedback_field, err, submit_btn = styled_field("Enter Room ID Manually", hint="e.g., SF0001"), styled_field("Write your feedback here..."), ft.Text("", color=DANGER, size=13), primary_button("Submit Feedback")

        def submit_feedback(e):
            text, selected_room = (feedback_field.value or "").strip(), (room_id_field.value or "").strip().upper()
            if selected_room in pending_rooms and selected_room not in approved_rooms:
                err.value = "Your booking request for this room is still Pending. You cannot submit feedback yet."
                self.page.update()
                return
            if selected_room not in approved_rooms:
                err.value = "No approved booking found for this Room ID."
                self.page.update()
                return
            if not text:
                err.value = "Feedback cannot be empty."
                self.page.update()
                return
            if supabase:
                try:
                    existing = [f for f in fetch_table_cached("feedback") if (f.get("user_email") or "").lower() == user_email_lc and (f.get("room_id") or "").upper() == selected_room]
                    if existing:
                        err.value = "Feedback already submitted."
                        self.page.update()
                        return
                    _db_call(lambda: supabase.table("feedback").insert({"user_email": self.session_email, "room_id": selected_room, "feedback_text": text, "timestamp": now_24h()}).execute())
                    invalidate_cache("feedback")
                    self.snack("Feedback submitted successfully!", SUCCESS)
                    self.show_user_dashboard()
                except Exception:
                    self.snack("Failed to submit feedback.", DANGER)

        submit_btn.on_click = submit_feedback
        return ft.Column([section_title("User Feedback", ICONS.FEEDBACK_ROUNDED), room_id_field, feedback_field, err, submit_btn], spacing=12)

    # ---------------- OWNER DASHBOARD ----------------
    def show_owner_dashboard(self, active_tab=0, record_history=True):
        self._push_route("owner_dash", active_tab, record_history=record_history)
        def trailing(row):
            return [
                ft.IconButton(ICONS.EDIT_ROUNDED, icon_color=ACCENT, tooltip="Edit Room Details", on_click=lambda e, r=row: self.start_edit_room(r)),
                ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Delete Room Listing", on_click=lambda e, rid=row[0]: self.owner_delete_room(rid)),
            ]
        items = [
            (f"Edit Room ({self.editing_room_id})" if self.editing_room_id else "Add New Room", ICONS.ADD_HOME_ROUNDED, ft.Container(self.owner_add_room_view(), padding=14)),
            ("My Listed Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.owner_rooms_grid_view(self.session_email, trailing_fn=trailing), padding=14)),
            ("Manage Bookings", ICONS.EVENT_NOTE_ROUNDED, ft.Container(self.owner_bookings_view(), padding=14)),
            ("Feedback", getattr(ICONS, "FEEDBACK_ROUNDED", ICONS.FEEDBACK), ft.Container(self.owner_feedback_view(), padding=14)),
        ]
        self.set_body(ft.Column([build_tabs_section(items, initial_index=active_tab if active_tab < len(items) else 0)], expand=True), [self.logout_btn()])

    def owner_feedback_view(self):
        owner_room_ids = {r[0].upper() for r in self.read_rooms() if r[1] and self.session_email and r[1].strip().lower() == self.session_email.strip().lower()}
        rows_ui = [
            ft.Container(
                content=ft.Column([
                    ft.Row([ft.Text(f"User: {r.get('user_email', '')} | Room: {r.get('room_id', '')}", weight=ft.FontWeight.BOLD, color=PRIMARY, size=13), ft.Text(short_time_24h(r.get("timestamp", "")), color=MUTED, size=11)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                    ft.Text(r.get("feedback_text", ""), color=TEXT, size=13),
                ], spacing=2),
                padding=12, bgcolor=SURFACE, border_radius=10, border=border_all(1, BORDER), margin=margin_only(bottom=8),
            )
            for r in fetch_table_cached("feedback") if (r.get("room_id", "")).upper() in owner_room_ids
        ]
        return ft.Column([section_title("Room Feedbacks", ICONS.FEEDBACK_ROUNDED), ft.Column(rows_ui, spacing=6) if rows_ui else ft.Text("No feedback received yet.", color=MUTED, size=14)], spacing=12)

    def start_edit_room(self, row):
        owner_lc = (self.session_email or "").strip().lower()
        if self.session_role != "owner" or (row[1] or "").strip().lower() != owner_lc:
            self.snack("Access denied: You can only edit your own rooms.", DANGER)
            return
        self.editing_room_id, self.editing_room_data = row[0], row
        self.show_owner_dashboard(active_tab=0)

    def owner_delete_room(self, rid):
        if self.session_role == "owner":
            owner_lc = (self.session_email or "").strip().lower()
            owned = any((r[0] or "").strip().upper() == str(rid).strip().upper() and (r[1] or "").strip().lower() == owner_lc for r in self.read_rooms())
            if not owned:
                self.snack("Access denied: You can only delete your own rooms.", DANGER)
                return
        notify_users_on_room_deletion(rid)
        if supabase:
            try:
                _db_call(lambda: supabase.table("rooms").delete().eq("room_id", rid).execute())
                invalidate_cache("rooms")
            except Exception:
                pass
        threading.Thread(target=auto_export_to_excel, daemon=True).start()
        self.snack(f"Room {rid} deleted.", WARNING)
        if self.session_role == "admin":
            self.show_admin_dashboard(active_tab=2)
        else:
            self.show_owner_dashboard(active_tab=1)

    def owner_add_room_view(self):
        is_edit = self.editing_room_id is not None
        edit_row = getattr(self, "editing_room_data", None) if is_edit else None

        existing_dep_period = "1 month"
        existing_dep_amt = ""
        existing_len = ""
        existing_wid = ""
        existing_clean_cost = ""
        if is_edit and edit_row:
            dep_str = str(edit_row[9] or "")
            for opt in ("1 month", "2 month", "6 month", "1 year"):
                if dep_str.lower().startswith(opt):
                    existing_dep_period = opt
                    break
            dep_nums = re.findall(r"\d+", dep_str.split("Rs.")[-1] if "Rs." in dep_str else dep_str)
            if dep_nums:
                existing_dep_amt = dep_nums[0]
            size_nums = re.findall(r"\d+", str(edit_row[13] or ""))
            if len(size_nums) >= 2:
                existing_len, existing_wid = size_nums[0], size_nums[1]
            cc_nums = re.findall(r"\d+", str(edit_row[21] or ""))
            if cc_nums:
                existing_clean_cost = cc_nums[0]

        title_f = styled_field("Room Title / Name", value=f"Room {self.editing_room_id}" if is_edit else "Hostel Room")
        address_f = styled_field("Address (Min 10 chars)", value=edit_row[2] if is_edit else "")
        village_f = styled_field("Village / Town", value=edit_row[3] if is_edit else "")
        taluka_f = styled_field("Taluka", value=edit_row[4] if is_edit else "")
        district_f = styled_field("District", value=edit_row[5] if is_edit else "")
        lat = styled_field("Map Latitude", keyboard=ft.KeyboardType.NUMBER, value=str(edit_row[6] or "") if is_edit else "")
        lon = styled_field("Map Longitude", keyboard=ft.KeyboardType.NUMBER, value=str(edit_row[7] or "") if is_edit else "")
        rent = styled_field("Monthly Rent (Rs.)", keyboard=ft.KeyboardType.NUMBER, value="".join(re.findall(r"\d+", str(edit_row[8]))) if is_edit else "")
        deposit_period_dd = styled_dropdown("Deposit Duration", ["1 month", "2 month", "6 month", "1 year"], value=existing_dep_period, width=160)
        deposit_amount_f = styled_field("Deposit Amount (Rs.)", keyboard=ft.KeyboardType.NUMBER, width=160, value=existing_dep_amt)
        length_f = styled_field("Length (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value=existing_len)
        width_f = styled_field("Width (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value=existing_wid)
        cap = styled_field("Capacity", keyboard=ft.KeyboardType.NUMBER, value=str(edit_row[14] or "") if is_edit else "")
        cleaning_cost_f = styled_field("Cleaning Cost (Rs.)", keyboard=ft.KeyboardType.NUMBER, value=existing_clean_cost)
        electricity_dd = styled_dropdown("Electricity Bill", ["Owner", "Renter"], value=edit_row[15] if is_edit else "Owner")
        cleaning_dd = styled_dropdown("Cleaning", ["Daily", "Weekly", "Monthly"], value=edit_row[20] if is_edit else "Weekly")
        allowed_dd = styled_dropdown("Allowed For", ["Male", "Female", "Any"], value=edit_row[22] if is_edit else "Any")
        owner_living_dd = styled_dropdown("Owner Stay at Location", ["Yes", "No"], value=edit_row[24] if is_edit and len(edit_row) > 24 else "Yes")

        switches = {k: ft.Switch(value=(edit_row[idx] == "Yes") if is_edit else False) for k, idx in [("cctv", 10), ("parking", 11), ("medical", 12), ("wifi", 16), ("water", 17), ("mess", 18), ("geyser", 19)]}
        existing_photo = edit_row[23] if is_edit and edit_row[23] and is_valid_captured_image(edit_row[23]) else None
        self._room_photo_temp = {"path": existing_photo}

        photo_sec = ft.Container(
            content=safe_image(path=self._room_photo_temp["path"], width=260, height=170, radius=14, fit="COVER"),
            ink=True,
            on_click=lambda e: self.cam_helper.open_room_photos_viewer([self._room_photo_temp["path"]], room_id=self.editing_room_id or "Room"),
        )
        cam_btn = primary_button("Capture New Room Photo" if is_edit else "Capture Live Room Photo", icon=ICONS.CAMERA_ALT_ROUNDED)
        view_btn = outline_button("View Room Photo", icon=ICONS.VISIBILITY_ROUNDED, color=ACCENT, on_click=lambda e: self.cam_helper.open_room_photos_viewer([self._room_photo_temp["path"]], room_id=self.editing_room_id or "Room"))

        def _after_cam():
            rid = self.editing_room_id if is_edit else get_next_room_id()
            ts_tag = int(time.time())
            dest_p = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room_{ts_tag}.jpg") if is_edit else os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg")

            def _on_saved(saved_p):
                if not is_valid_captured_image(saved_p):
                    self.snack("Capture a valid live room photo first.", DANGER)
                    return
                self._room_photo_temp["path"] = saved_p
                photo_sec.content = safe_image(path=saved_p, width=260, height=170, radius=14, fit="COVER")
                self.snack("Live room photo captured!", SUCCESS)
                self.page.update()

            self.cam_helper.open_capture_dialog(dest_p, on_saved=_on_saved, title=f"Room Photo ({rid})")

        cam_btn.on_click = lambda e: self.request_camera_permission_flow(on_granted=_after_cam)
        err_msg = ft.Text("", color=DANGER, size=13)

        def submit(e):
            title_val = (title_f.value or "").strip()
            addr_val = (address_f.value or "").strip()
            village_val = (village_f.value or "").strip()
            taluka_val = (taluka_f.value or "").strip()
            district_val = (district_f.value or "").strip()
            lat_val = (lat.value or "").strip()
            lon_val = (lon.value or "").strip()
            rent_val = (rent.value or "").strip()
            dep_amt_val = (deposit_amount_f.value or "").strip()
            len_val = (length_f.value or "").strip()
            wid_val = (width_f.value or "").strip()
            cap_val = (cap.value or "").strip()
            clean_cost_val = (cleaning_cost_f.value or "").strip()

            raw_photo_ref = self._room_photo_temp.get("path")
            src_resolved = resolve_data_path(raw_photo_ref)
            has_real_photo = is_valid_captured_image(src_resolved)

            missing = []
            if not title_val:
                missing.append("Room Title")
            if len(addr_val) < 10:
                missing.append("Address (min 10 chars)")
            if not village_val:
                missing.append("Village / Town")
            if not taluka_val:
                missing.append("Taluka")
            if not district_val:
                missing.append("District")
            if not lat_val:
                missing.append("Map Latitude")
            if not lon_val:
                missing.append("Map Longitude")
            if not rent_val:
                missing.append("Monthly Rent")
            if not dep_amt_val:
                missing.append("Deposit Amount")
            if not len_val:
                missing.append("Length (ft)")
            if not wid_val:
                missing.append("Width (ft)")
            if not cap_val or not cap_val.isdigit() or int(cap_val) < 1:
                missing.append("Capacity")
            if not clean_cost_val:
                missing.append("Cleaning Cost")
            if not has_real_photo:
                missing.append("Live Captured Room Photo")

            if missing:
                msg = "Please fill all required fields. Missing: " + ", ".join(missing) + "."
                err_msg.value = msg
                try:
                    err_msg.update()
                except Exception:
                    pass
                self.snack(msg, DANGER)
                self.page.update()
                return

            err_msg.value = ""
            try:
                err_msg.update()
            except Exception:
                pass

            rid = self.editing_room_id if is_edit else get_next_room_id()
            ts_now = now_24h()
            ts_epoch = int(time.time())

            if is_url_path(src_resolved):
                final_photo_value = src_resolved
            else:
                final_path = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg") if not is_edit else src_resolved
                if final_path != src_resolved:
                    if not stamp_logo_on_image(src_resolved, final_path):
                        self.snack("Could not save captured room photo.", DANGER)
                        return
                cloud_url = upload_photo_to_supabase(final_path, STORAGE_BUCKET_ROOMS, f"{rid}_room_{ts_epoch}.jpg")
                if cloud_url:
                    final_photo_value = cloud_url
                    if os.path.exists(final_path):
                        _img_local_cache[cloud_url] = final_path
                else:
                    if supabase:
                        msg = "Room photo upload to Supabase Storage failed. Check bucket policies and internet."
                        err_msg.value = msg
                        self.snack(msg, DANGER)
                        self.page.update()
                        return
                    final_photo_value = final_path

            owner_email_clean = (self.session_email or "").strip().lower()
            payload = {
                "room_id": rid, "title": title_val, "owner_email": owner_email_clean,
                "address": addr_val, "village": village_val, "taluka": taluka_val,
                "district": district_val, "latitude": lat_val, "longitude": lon_val,
                "rent": f"Rs. {rent_val}/-", "safe_deposit": f"{deposit_period_dd.value} Rs. {dep_amt_val}/-",
                "cctv": "Yes" if switches["cctv"].value else "No", "parking": "Yes" if switches["parking"].value else "No",
                "medical": "Yes" if switches["medical"].value else "No", "size": f"{len_val}x{wid_val} Feet",
                "capacity": int(cap_val), "electricity": electricity_dd.value,
                "wifi": "Yes" if switches["wifi"].value else "No", "water": "Yes" if switches["water"].value else "No",
                "mess": "Yes" if switches["mess"].value else "No", "geyser": "Yes" if switches["geyser"].value else "No",
                "cleaning": cleaning_dd.value, "cleaning_cost": f"Rs. {clean_cost_val}/-",
                "allowed_for": allowed_dd.value, "photo_path": final_photo_value, "owner_living": owner_living_dd.value,
                "created_at": ts_now,
                "updated_at": ts_now,
            }

            changes_list = []
            if is_edit and edit_row:
                field_map = [
                    ("Address", str(edit_row[2]), str(payload["address"])),
                    ("Village", str(edit_row[3]), str(payload["village"])),
                    ("Rent", str(edit_row[8]), str(payload["rent"])),
                    ("Safe Deposit", str(edit_row[9]), str(payload["safe_deposit"])),
                    ("CCTV", str(edit_row[10]), str(payload["cctv"])),
                    ("Parking", str(edit_row[11]), str(payload["parking"])),
                    ("Medical", str(edit_row[12]), str(payload["medical"])),
                    ("Size", str(edit_row[13]), str(payload["size"])),
                    ("Capacity", str(edit_row[14]), str(payload["capacity"])),
                    ("Electricity", str(edit_row[15]), str(payload["electricity"])),
                    ("WiFi", str(edit_row[16]), str(payload["wifi"])),
                    ("Water", str(edit_row[17]), str(payload["water"])),
                    ("Mess", str(edit_row[18]), str(payload["mess"])),
                    ("Geyser", str(edit_row[19]), str(payload["geyser"])),
                    ("Cleaning", str(edit_row[20]), str(payload["cleaning"])),
                    ("Cleaning Cost", str(edit_row[21]), str(payload["cleaning_cost"])),
                    ("Allowed For", str(edit_row[22]), str(payload["allowed_for"])),
                    ("Room Photo", str(edit_row[23]), str(payload["photo_path"])),
                ]
                for lbl, old_v, new_v in field_map:
                    if old_v.strip() != new_v.strip():
                        if lbl == "Room Photo":
                            changes_list.append("Room Photo updated")
                        else:
                            changes_list.append(f"{lbl}: {old_v} -> {new_v}")

            saved_ok = False
            if supabase:
                try:
                    if is_edit:
                        update_payload = dict(payload)
                        update_payload.pop("room_id", None)
                        update_payload.pop("created_at", None)
                        try:
                            _db_call(lambda: supabase.table("rooms").update(update_payload).eq("room_id", rid).execute())
                        except Exception:
                            update_payload.pop("updated_at", None)
                            try:
                                _db_call(lambda: supabase.table("rooms").update(update_payload).eq("room_id", rid).execute())
                            except Exception:
                                update_payload.pop("title", None)
                                _db_call(lambda: supabase.table("rooms").update(update_payload).eq("room_id", rid).execute())
                    else:
                        try:
                            _db_call(lambda: supabase.table("rooms").upsert(payload).execute())
                        except Exception:
                            p2 = dict(payload)
                            p2.pop("updated_at", None)
                            try:
                                _db_call(lambda: supabase.table("rooms").upsert(p2).execute())
                            except Exception:
                                p2.pop("created_at", None)
                                p2.pop("title", None)
                                _db_call(lambda: supabase.table("rooms").upsert(p2).execute())
                    invalidate_cache("rooms")
                    fetch_table_cached("rooms", ttl=0.0, force=True)
                    saved_ok = True
                except Exception as ex:
                    print(f"Room Write Error: {ex}")
                    err_msg.value = f"Failed to save room to database: {ex}"
                    try:
                        err_msg.update()
                    except Exception:
                        pass
                    self.snack("Failed to save room update. Please try again.", DANGER)
                    self.page.update()
                    return

            if is_edit and saved_ok:
                threading.Thread(
                    target=notify_users_on_room_update,
                    args=(rid, owner_email_clean, changes_list),
                    daemon=True,
                ).start()

            self.editing_room_id, self.editing_room_data = None, None
            threading.Thread(target=auto_export_to_excel, daemon=True).start()
            self.snack(f"Room {rid} updated & booked users notified!" if is_edit else f"Room {rid} saved!", SUCCESS)
            self.show_owner_dashboard(active_tab=1)

        return ft.Column([
            section_title("Edit Room Profile" if is_edit else "Register New Hostel Room Profile", ICONS.ADD_HOME_ROUNDED),
            title_f, address_f, village_f, taluka_f, district_f, ft.Row([lat, lon], spacing=12, wrap=True), rent,
            ft.Row([deposit_period_dd, deposit_amount_f], spacing=12, wrap=True), ft.Row([length_f, width_f], spacing=12, wrap=True),
            cap, owner_living_dd,
            ft.Row([ft.Row([sw, ft.Text(lbl.upper(), color=TEXT)]) for lbl, sw in switches.items()], wrap=True, spacing=12),
            electricity_dd, cleaning_dd, cleaning_cost_f, allowed_dd,
            ft.Row([cam_btn, view_btn], spacing=10, wrap=True),
            photo_sec, err_msg,
            primary_button("Update Room Listing" if is_edit else "Publish Room Listing", icon=ICONS.CHECK_CIRCLE_ROUNDED, on_click=submit),
        ], spacing=12)

    def owner_bookings_view(self):
        owner_lc = (self.session_email or "").strip().lower()
        owned_room_ids = {
            (r[0] or "").strip().upper()
            for r in self.read_rooms()
            if r[1] and owner_lc and r[1].strip().lower() == owner_lc
        }
        b_rows = [
            r for r in fetch_table_cached("bookings", ttl=2.0, force=True)
            if r.get("status") == "Pending" and (r.get("room_id") or "").strip().upper() in owned_room_ids
        ]
        if not b_rows:
            return ft.Text("No pending booking requests for your rooms.", color=MUTED, size=14)
        return ft.Column([
            ft.Container(
                content=ft.Row([
                    ft.Column([ft.Text(f"User: {r.get('user_name', '')} (Room ID: {r.get('room_id', '')})", color=TEXT, size=14), ft.Text(short_time_24h(r.get("timestamp", "")), color=MUTED, size=11)], spacing=2, expand=True),
                    ft.IconButton(ICONS.CHECK_CIRCLE, icon_color=SUCCESS, on_click=lambda e, bid=r.get("id"): self.process_booking_action(bid, "Approved", "")),
                    ft.IconButton(ICONS.CANCEL, icon_color=DANGER, on_click=lambda e, bid=r.get("id"): self.open_reject_reason_dialog(bid)),
                ]),
                padding=10, bgcolor=SURFACE_2, border_radius=10, margin=margin_only(bottom=5),
            )
            for r in b_rows
        ])

    def open_reject_reason_dialog(self, booking_id, return_to_admin=False):
        reason_field, err = styled_field("Reason for Rejection"), ft.Text("", color=DANGER, size=13)
        def submit_rejection(e):
            if not (reason_field.value or "").strip():
                err.value = "Please enter a reason."
                self.page.update()
                return
            self.close_dialog()
            self.process_booking_action(booking_id, "Rejected", reason_field.value.strip(), return_to_admin=return_to_admin)
        self.open_dialog(ft.AlertDialog(modal=True, bgcolor=SURFACE, title=ft.Text("Reject Request", color=TEXT), content=ft.Column([reason_field, err], tight=True, width=320), actions=[primary_button("Submit Rejection", on_click=submit_rejection)]))

    def process_booking_action(self, booking_id, status, reason, return_to_admin=False):
        if supabase:
            try:
                res = _db_call(lambda: supabase.table("bookings").select("*").eq("id", booking_id).execute())
                if res.data:
                    b_row = res.data[0]
                    rid_upper = (b_row.get("room_id") or "").upper()
                    rm_rows = _db_call(lambda: supabase.table("rooms").select("capacity,owner_email").eq("room_id", rid_upper).execute()).data or []
                    room_owner_lc = ((rm_rows[0].get("owner_email") if rm_rows else "") or "").strip().lower()
                    if not return_to_admin:
                        if self.session_role != "owner" or not room_owner_lc or room_owner_lc != (self.session_email or "").strip().lower():
                            self.snack("Access denied: Only this room's owner can approve/reject this request.", DANGER)
                            return
                    if status == "Approved" and b_row.get("status") != "Approved":
                        cap = int(rm_rows[0].get("capacity") or 0) if rm_rows else 0
                        approved_rows = _db_call(lambda: supabase.table("bookings").select("id").eq("room_id", rid_upper).eq("status", "Approved").execute()).data or []
                        if cap > 0 and len(approved_rows) >= cap:
                            self.snack("Room full! No vacancies available.", DANGER)
                            return
                    _db_call(lambda: supabase.table("bookings").update({"status": status, "reason": reason}).eq("id", booking_id).execute())
                    invalidate_cache("bookings")
                    threading.Thread(target=send_booking_email, args=(b_row.get("user_email", ""), b_row.get("user_name", "User"), b_row.get("room_id", ""), "Confirmed" if status == "Approved" else "Rejected", reason), daemon=True).start()
            except Exception as e:
                print(f"Booking Action Error: {e}")
        threading.Thread(target=auto_export_to_excel, daemon=True).start()
        self.snack(f"Booking Request {status}!", SUCCESS if status == "Approved" else WARNING)
        self.show_admin_dashboard(active_tab=3) if return_to_admin else self.show_owner_dashboard(active_tab=2)

    # ---------------- ADMIN DASHBOARD ----------------
    def show_admin_dashboard(self, active_tab=0, record_history=True):
        self._push_route("admin_dash", active_tab, record_history=record_history)
        items = [
            ("Users", ICONS.PEOPLE_ROUNDED, ft.Container(self.admin_records_view("users"), padding=14)),
            ("Owners", ICONS.BUSINESS_CENTER_ROUNDED, ft.Container(self.admin_records_view("owners"), padding=14)),
            ("Manage Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.admin_rooms_view(), padding=14)),
            ("Bookings Table", ICONS.EVENT_NOTE_ROUNDED, ft.Container(self.admin_bookings_table(), padding=14)),
            ("Global Search", ICONS.SEARCH_ROUNDED, ft.Container(self.admin_search_view(), padding=14)),
        ]
        self.set_body(ft.Column([build_tabs_section(items, initial_index=active_tab)], expand=True), [self.logout_btn()])

    def admin_records_view(self, table_name):
        rows = fetch_table_cached(table_name, ttl=1.0, force=True)
        entity_label = "Users" if table_name == "users" else "Owners"
        title_widget = section_title(f"System Master Log: {entity_label} Management", ICONS.PEOPLE_ROUNDED)
        if not rows:
            return ft.Column([title_widget, ft.Text(f"No {entity_label.lower()} registered yet.", color=MUTED, size=14)], spacing=10)
        dt_rows = []
        for r in rows:
            email, mobile, photo_path = r.get("email", ""), r.get("mobile", ""), r.get("photo_path", "")
            resolved_photo = resolve_data_path(photo_path)
            has_photo = bool(resolved_photo and (is_url_path(resolved_photo) or os.path.exists(resolved_photo)))
            dt_rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.Text(email, color=TEXT, size=13)),
                ft.DataCell(ft.Text(mobile, color=MUTED, size=13)),
                ft.DataCell(ft.Text("********", color=ACCENT, size=13)),
                ft.DataCell(ft.IconButton(ICONS.PHOTO_CAMERA_ROUNDED, icon_color=ACCENT if has_photo else DIM, disabled=not has_photo, on_click=lambda e, p=photo_path: self.show_photo_dialog(p))),
                ft.DataCell(ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, on_click=lambda e, t=table_name, em=email, lbl=entity_label[:-1]: self.admin_delete_record(t, em, lbl))),
            ]))
        table_widget = ft.Row([ft.DataTable(
            columns=[ft.DataColumn(ft.Text(h, size=13)) for h in ("Email ID", "Mobile", "Password", "Photo", "Action")],
            rows=dt_rows, border=border_all(1, BORDER), border_radius=12, heading_row_color=SURFACE_2,
        )], scroll=ft.ScrollMode.AUTO)
        return ft.Column([title_widget, ft.Text("Swipe left/right to view Email, Mobile, Password & Photo.", color=MUTED, size=12), table_widget], spacing=10)

    def admin_delete_record(self, table_name, target_email, entity_name):
        if table_name == "owners":
            notify_users_on_owner_deletion(target_email)
        if supabase:
            try:
                _db_call(lambda: supabase.table(table_name).delete().eq("email", target_email).execute())
                invalidate_cache(table_name)
            except Exception:
                pass
        threading.Thread(target=auto_export_to_excel, daemon=True).start()
        self.snack(f"Removed {entity_name} profile.", WARNING)
        self.show_admin_dashboard(active_tab=0 if table_name == "users" else 1)

    def admin_rooms_view(self):
        return ft.Column([section_title("Global Rooms Database Auditing", ICONS.MEETING_ROOM_ROUNDED), self.rooms_grid_view(trailing_fn=lambda r: [ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, on_click=lambda e, rid=r[0]: self.owner_delete_room(rid))])], spacing=14)

    def admin_bookings_table(self):
        b_rows = fetch_table_cached("bookings")
        f_rows = fetch_table_cached("feedback")
        rooms_map = {(r.get("room_id") or "").upper(): r for r in fetch_table_cached("rooms")}
        owners_map = {(o.get("email") or "").lower(): o for o in fetch_table_cached("owners")}
        users_map = {(u.get("email") or "").lower(): u for u in fetch_table_cached("users")}
        feedback_map = {((fr.get("user_email") or "").lower(), (fr.get("room_id") or "").upper()): fr.get("feedback_text", "") for fr in f_rows if fr.get("user_email") and fr.get("room_id")}

        rows = []
        for r in b_rows:
            booking_id, user_name, room_id, user_email = r.get("id"), r.get("user_name", ""), r.get("room_id", ""), r.get("user_email", "")
            status, reason = r.get("status", ""), r.get("reason", "")
            owner_email = (rooms_map.get(room_id.upper()) or {}).get("owner_email", "")
            owner_obj = owners_map.get(owner_email.lower()) or {}
            user_obj = users_map.get(user_email.lower()) or {}
            status_color = {"Pending": WARNING, "Approved": SUCCESS, "Rejected": DANGER}.get(status, MUTED)
            feedback_for_booking = feedback_map.get((user_email.lower(), room_id.upper()), "No Feedback Yet")

            rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.Text(room_id, color=TEXT, size=13)),
                ft.DataCell(ft.Text(owner_email or "-", color=TEXT, size=13)),
                ft.DataCell(ft.Text(owner_obj.get("mobile") or "-", color=MUTED, size=13)),
                ft.DataCell(ft.Text(user_name, color=TEXT, size=13)),
                ft.DataCell(ft.Text(user_obj.get("mobile") or "-", color=MUTED, size=13)),
                ft.DataCell(ft.Text(format_time_24h(r.get("timestamp")), color=MUTED, size=12)),
                ft.DataCell(ft.Text(status, color=status_color, size=13, weight=ft.FontWeight.W_600)),
                ft.DataCell(ft.Text(reason or "-", color=TEXT if status == "Rejected" else MUTED, size=13)),
                ft.DataCell(ft.Text(feedback_for_booking, color=ACCENT, size=13)),
                ft.DataCell(ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Delete Booking Record", on_click=lambda e, bid=booking_id: self.admin_delete_booking_record(bid))),
                ft.DataCell(ft.IconButton(ICONS.CHECK_CIRCLE, icon_color=SUCCESS, tooltip="Approve Booking", on_click=lambda e, bid=booking_id: self.process_booking_action(bid, "Approved", "", return_to_admin=True))),
                ft.DataCell(ft.IconButton(ICONS.CANCEL, icon_color=DANGER, tooltip="Reject Booking", on_click=lambda e, bid=booking_id: self.open_reject_reason_dialog(bid, return_to_admin=True))),
            ]))

        cols = ("Room ID", "Owner Email", "Owner Mobile", "User Name", "User Mobile", "Time (24h)", "Booking Status", "Reason for Rejection", "User Feedback", "Delete", "Approve", "Reject")
        bookings_table_widget = (
            ft.Text("No transaction history records in bookings log.", color=MUTED, size=14)
            if not rows else
            ft.Row([ft.DataTable(columns=[ft.DataColumn(ft.Text(c, size=13)) for c in cols], rows=rows, border=border_all(1, BORDER), border_radius=12, heading_row_color=SURFACE_2)], scroll=ft.ScrollMode.AUTO)
        )
        return ft.Column([section_title("Global Transaction Request Table Logs", ICONS.EVENT_NOTE_ROUNDED), ft.Text("Swipe left/right on the table to view Time, Delete, Approve & Reject.", color=MUTED, size=12), bookings_table_widget], spacing=12)

    def admin_delete_booking_record(self, booking_id):
        if supabase:
            try:
                _db_call(lambda: supabase.table("bookings").delete().eq("id", booking_id).execute())
                invalidate_cache("bookings")
                threading.Thread(target=auto_export_to_excel, daemon=True).start()
                self.snack("Booking record deleted.", WARNING)
                self.show_admin_dashboard(active_tab=3)
            except Exception:
                self.snack("Error deleting booking record.", DANGER)

    def admin_search_view(self):
        query_field, results = styled_field("Search Query String", hint="Type Name, Mobile No, Email, Room ID, Village, or District"), ft.Column(spacing=8)
        def do_search(e):
            q = (query_field.value or "").strip().lower()
            results.controls = []
            if not q:
                self.page.update()
                return
            found = False
            for r in fetch_table_cached("users"):
                line = f"{r.get('email', '')} | {r.get('mobile', '')} | {r.get('gender', '')}"
                if q in line.lower():
                    results.controls.append(ft.Container(content=ft.Row([chip("USER", SUCCESS, ICONS.PERSON_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8))
                    found = True
            for r in fetch_table_cached("owners"):
                line = f"{r.get('email', '')} | {r.get('mobile', '')}"
                if q in line.lower():
                    results.controls.append(ft.Container(content=ft.Row([chip("OWNER", SUCCESS, ICONS.BUSINESS_CENTER_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8))
                    found = True
            for r in fetch_table_cached("rooms"):
                line = f"{r.get('room_id', '')} | {r.get('owner_email', '')} | {r.get('village', '')} | {r.get('district', '')} | {r.get('rent', '')}"
                if q in line.lower():
                    results.controls.append(ft.Container(content=ft.Row([chip("ROOM", SUCCESS, ICONS.MEETING_ROOM_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8, ink=True, on_click=lambda ev, rid=r.get("room_id", ""): self.handle_search_result_click("ROOM", [rid])))
                    found = True
            if not found:
                results.controls.append(ft.Text("No master system matches found.", color=MUTED, size=14))
            self.page.update()
        return ft.Column([section_title("Global Universal Identity & Room Engine Search", ICONS.SEARCH_ROUNDED), query_field, primary_button("Search Now", icon=ICONS.SEARCH_ROUNDED, on_click=do_search), results], spacing=12)

    def handle_search_result_click(self, label, parts):
        if label == "ROOM":
            room_id = parts[0]
            for r in self.read_rooms():
                if r[0].upper() == room_id.upper():
                    self.open_detailed_room_dialog(r)
                    break


def main(page: ft.Page):
    StayFinderApp(page)


if __name__ == "__main__":
    if hasattr(ft, "app"):
        ft.app(target=main, assets_dir="assets")
    elif hasattr(ft, "run"):
        ft.run(main, assets_dir="assets")
