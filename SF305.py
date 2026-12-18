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
import warnings
from datetime import datetime
from email.message import EmailMessage
from math import atan2, cos, radians, sin, sqrt

try:
    import cv2
except Exception:
    cv2 = None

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
    if os.path.isabs(relative_path):
        return relative_path
    if os.path.exists(relative_path):
        return relative_path
    base_dir = get_app_data_dir()
    return os.path.join(base_dir, relative_path)


# ============================================================
#  CONFIGURATION & SUPABASE CLOUD SETUP
# ============================================================
SENDER_EMAIL = "stayfinder2026@gmail.com"
APP_PASSWORD = "rjpc poka cxnw jfsv"
SUPPORT_EMAIL = "sandhyamali2008@gmail.com"

SUPABASE_URL = "https://megjgldtssuedjtkfzwx.supabase.co"
SUPABASE_KEY = "sb_publishable_1ySYwcAkAKUjYZbRsZ4HVA_noflt-gs"

try:
    supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
except Exception as e:
    print(f"Supabase Connection Warning: {e}")
    supabase = None

DATA_DIR = get_app_data_dir()
PROFILES_DIR = os.path.join(DATA_DIR, "profiles")
ROOM_IMAGES_DIR = os.path.join(DATA_DIR, "room_images")
TEMP_DIR = os.path.join(DATA_DIR, "temp_media")
EXCEL_FILE_PATH = os.path.join(DATA_DIR, "StayFinder_Rooms.xlsx")

os.makedirs(PROFILES_DIR, exist_ok=True)
os.makedirs(ROOM_IMAGES_DIR, exist_ok=True)
os.makedirs(TEMP_DIR, exist_ok=True)

# ============================================================
#  THEME (SAME AS PC, BRIGHT READABLE ON ANDROID)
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

TAMP_BLACK_B64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="


def ensure_blank_preview_file():
    blank_path = os.path.join(TEMP_DIR, "blank_preview.png")
    if not os.path.exists(blank_path):
        try:
            with open(blank_path, "wb") as f:
                f.write(base64.b64decode(TAMP_BLACK_B64))
        except Exception:
            pass
    return blank_path


def ensure_default_room_file():
    default_path = os.path.join(ROOM_IMAGES_DIR, "default_room.png")
    if not os.path.exists(default_path):
        try:
            with open(default_path, "wb") as f:
                f.write(base64.b64decode(TAMP_BLACK_B64))
        except Exception:
            pass
    return default_path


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


def capture_live_photo(save_path):
    if is_android_runtime() or cv2 is None:
        return False
    try:
        cap = cv2.VideoCapture(0)
        if not cap.isOpened():
            return False
        ret, frame = cap.read()
        if ret and frame is not None:
            cv2.imwrite(save_path, frame)
        cap.release()
        try:
            cv2.destroyAllWindows()
        except Exception:
            pass
        return os.path.exists(save_path)
    except Exception as e:
        print(f"Live Camera Error: {e}")
        return False


def send_email(to_email, subject, body):
    try:
        msg = EmailMessage()
        msg["From"] = SENDER_EMAIL
        msg["To"] = to_email
        msg["Subject"] = subject
        msg.set_content(body)
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=15) as server:
            server.starttls()
            server.login(SENDER_EMAIL, APP_PASSWORD)
            server.send_message(msg)
        return True
    except Exception as e:
        print(f"Email Error: {e}")
        return False


def send_welcome_email(user_email, user_mobile):
    subject = "Welcome to StayFinder - Account Created Successfully! 🎉"
    body = (
        f"Hello,\n\n"
        f"Thank you for registering on StayFinder Khamgaon!\n\n"
        f"Login ID (Email): {user_email}\n"
        f"Registered Mobile: {user_mobile}\n"
        f"Time (24h): {now_24h()}\n\n"
        f"Best Regards,\nTeam StayFinder"
    )
    send_email(user_email, subject, body)


def notify_owner_on_registration(user_email, user_mobile, user_gender):
    current_time = now_24h()
    subject = "Alert: New User Registered on StayFinder"
    body = f"New User Registered:\nEmail: {user_email}\nMobile: {user_mobile}\nGender: {user_gender}\nTime (24h): {current_time}"
    send_email(SENDER_EMAIL, subject, body)


def send_booking_email(user_email, name, room_id, status="Confirmed", reason=""):
    current_time = now_24h()
    if status == "Confirmed":
        subject = f"StayFinder - Booking Confirmation: Room {room_id} Approved! 🎉"
        body = f"Dear {name},\n\nBooking for Room ID {room_id} Approved at {current_time}.\n\nTeam StayFinder"
    else:
        subject = f"Update: StayFinder Booking Request for Room {room_id}"
        body = f"Dear {name},\n\nBooking for Room ID {room_id} Rejected ({reason}) at {current_time}.\n\nTeam StayFinder"
    send_email(user_email, subject, body)


def send_approval_request_to_owner(owner_email, user_email, name, room_id):
    subject = f"StayFinder Action Required: New Booking Request for Room {room_id}"
    body = f"Room ID: {room_id}\nUser: {name} ({user_email})\nTime (24h): {now_24h()}"
    send_email(owner_email, subject, body)


def notify_users_on_room_deletion(room_id):
    if not supabase:
        return
    try:
        res = supabase.table("bookings").select("user_email").eq("room_id", room_id.upper()).execute()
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
        rooms_res = supabase.table("rooms").select("room_id").eq("owner_email", owner_email.lower()).execute()
        for r in (rooms_res.data if rooms_res and hasattr(rooms_res, "data") else []):
            rid = r.get("room_id")
            if rid:
                b_res = supabase.table("bookings").select("user_email").eq("room_id", rid.upper()).execute()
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
    if supabase:
        try:
            res = supabase.table("rooms").select("room_id").execute()
            for r in (res.data if res and hasattr(res, "data") else []):
                rid = r.get("room_id", "")
                if rid and rid.startswith("SF"):
                    try:
                        num = int(rid.replace("SF", ""))
                        if num > counter:
                            counter = num
                    except ValueError:
                        pass
        except Exception:
            pass
    counter += 1
    return f"SF{counter:04d}"


def is_user_email_exists(email):
    if not supabase:
        return False
    try:
        res = supabase.table("users").select("email").eq("email", email.lower()).execute()
        return len(res.data if res and hasattr(res, "data") else []) > 0
    except Exception:
        return False


def is_owner_email_exists(email):
    if not supabase:
        return False
    try:
        res = supabase.table("owners").select("email").eq("email", email.lower()).execute()
        return len(res.data if res and hasattr(res, "data") else []) > 0
    except Exception:
        return False


def get_room_booking_stats(room_id):
    if not room_id or not supabase:
        return 0
    try:
        res = supabase.table("bookings").select("id").eq("room_id", room_id.upper()).eq("status", "Approved").execute()
        return len(res.data if res and hasattr(res, "data") else [])
    except Exception:
        return 0


def get_owner_details_by_email(owner_email):
    if not supabase or not owner_email:
        return owner_email, ""
    try:
        res = supabase.table("owners").select("email, mobile").eq("email", owner_email.lower()).execute()
        data_list = res.data if res and hasattr(res, "data") else []
        if data_list:
            return data_list[0].get("email", owner_email), data_list[0].get("mobile", "")
    except Exception:
        pass
    return owner_email, ""


def get_user_details_by_email(user_email):
    if not supabase or not user_email:
        return user_email, ""
    try:
        res = supabase.table("users").select("email, mobile").eq("email", user_email.lower()).execute()
        data_list = res.data if res and hasattr(res, "data") else []
        if data_list:
            return data_list[0].get("email", user_email), data_list[0].get("mobile", "")
    except Exception:
        pass
    return user_email, ""


def get_owner_phone_by_email(owner_email):
    _, mobile = get_owner_details_by_email(owner_email)
    return mobile


def read_rooms_from_db():
    result = []
    if supabase:
        try:
            res = supabase.table("rooms").select("*").execute()
            for r in (res.data if res and hasattr(res, "data") else []):
                result.append([
                    r.get("room_id", ""), r.get("owner_email", ""), r.get("address", ""),
                    r.get("village", ""), r.get("taluka", ""), r.get("district", ""),
                    r.get("latitude", ""), r.get("longitude", ""), r.get("rent", ""),
                    r.get("safe_deposit", ""), r.get("cctv", ""), r.get("parking", ""),
                    r.get("medical", ""), r.get("size", ""), str(r.get("capacity", 0)),
                    r.get("electricity", ""), r.get("wifi", ""), r.get("water", ""),
                    r.get("mess", ""), r.get("geyser", ""), r.get("cleaning", ""),
                    r.get("cleaning_cost", ""), r.get("allowed_for", ""), r.get("photo_path", ""),
                    r.get("owner_living", "Yes"), r.get("created_at") or "",
                ])
        except Exception as e:
            print(f"Read Rooms Cloud Error: {e}")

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
                        str(row[23] or ensure_default_room_file()),
                        str(row[27] if len(row) > 27 else "Yes"), "",
                    ])
        except Exception as ex:
            print(f"Excel Fallback Error: {ex}")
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

        current_row = 5
        for r_parts in read_rooms_from_db():
            if len(r_parts) >= 23:
                room_data = r_parts[:23]
                room_id = room_data[0]
                room_img_path = r_parts[23] if len(r_parts) >= 24 else ensure_default_room_file()
                owner_living = r_parts[24] if len(r_parts) >= 25 else "Yes"
                room_data.append(room_img_path)
                total_cap = int(room_data[14]) if str(room_data[14]).isdigit() else 0
                booked_st = get_room_booking_stats(room_id)
                vac_count = max(0, total_cap - booked_st)
                room_data.extend([total_cap, booked_st, vac_count, owner_living])
                for col_idx, value in enumerate(room_data, 1):
                    ws.cell(row=current_row, column=col_idx, value=str(value))
                current_row += 1

        wb.save(EXCEL_FILE_PATH)
        return True
    except Exception:
        return False


# ============================================================
#  SAFE IMAGE HELPER (NO src_base64 — PC + ANDROID COMPATIBLE)
# ============================================================
def safe_image(path=None, width=340, height=220, radius=14, fit="COVER"):
    resolved = resolve_data_path(path) if path else None
    if resolved and os.path.exists(resolved):
        try:
            return ft.Image(src=resolved, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
        except Exception:
            pass
    default_room = ensure_default_room_file()
    if os.path.exists(default_room):
        try:
            return ft.Image(src=default_room, width=width, height=height, fit=fit_mode(fit), border_radius=radius)
        except Exception:
            pass
    return ft.Container(
        width=width, height=height, bgcolor=SURFACE_2, border_radius=radius,
        alignment=align_center(),
        content=ft.Icon(ICONS.IMAGE_NOT_SUPPORTED_ROUNDED, color=DIM, size=42),
    )


def image_file_to_control(path, width=340, height=220, radius=14):
    return safe_image(path=path, width=width, height=height, radius=radius, fit="COVER")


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
    controls.append(
        ft.Text(
            text,
            size=17 if is_android_runtime() else 20,
            weight=ft.FontWeight.BOLD,
            color=TEXT,
            expand=True,
        )
    )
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


class StayFinderApp:
    def __init__(self, page: ft.Page):
        self.page = page
        self.pending_otp = None
        self.current_dialog = None
        self.reg = {}
        self.reg_entity = None
        self.reg_step = 1
        self._room_photo_temp = {"path": None}
        self.editing_room_id = None
        self.editing_room_data = None
        self.camera_permission_granted = not is_android_runtime()
        self.location_permission_granted = not is_android_runtime()
        self.nav_history = []
        self._current_route = ("home", None)
        self._last_back_notice = 0.0
        self._startup_perms_checked = False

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

        self.header_title = ft.Text(
            "StayFinder Khamgaon",
            size=22 if is_android_runtime() else 24,
            weight=ft.FontWeight.BOLD,
            color=TEXT,
        )
        self.header_action = ft.Row(spacing=6, tight=True)
        top_pad = 38 if is_android_runtime() else 13
        self.header = ft.Container(
            content=ft.Row(
                [
                    ft.Row([ft.Image(src="stayfinder_app_icon.png", width=30, height=30, fit=fit_mode("CONTAIN")), self.header_title], spacing=8, expand=True),
                    self.header_action,
                ],
                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            ),
            padding=pad_only(left=16, right=16, top=top_pad, bottom=12),
            bgcolor=SURFACE,
        )

        self.body = ft.Column(expand=True, spacing=0, scroll=None)

        root_col = ft.Column([self.header, ft.Divider(height=1, color=BORDER, thickness=1), self.body], expand=True, spacing=0)
        safe_area_cls = getattr(ft, "SafeArea", None)
        if safe_area_cls is not None:
            page.add(safe_area_cls(content=root_col, expand=True))
        else:
            page.add(root_col)

        try:
            page.on_view_pop = self.handle_back_navigation
        except Exception:
            pass
        try:
            page.on_keyboard_event = self.handle_keyboard
        except Exception:
            pass

        self.show_home(record_history=False)

        if is_android_runtime() and not self._startup_perms_checked:
            self._startup_perms_checked = True
            self.request_startup_permissions()

    def request_startup_permissions(self):
        def _after_cam():
            self.request_location_permission_flow(on_granted=lambda: None)
        self.request_camera_permission_flow(on_granted=_after_cam)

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
        sb = ft.SnackBar(content=ft.Text(msg, color="#FFFFFF", size=14), bgcolor=color)
        for fn_name in ("show_dialog", "open"):
            fn = getattr(self.page, fn_name, None)
            if callable(fn):
                try:
                    fn(sb)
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
        for fn_name in ("show_dialog", "open"):
            fn = getattr(self.page, fn_name, None)
            if callable(fn):
                try:
                    fn(dlg)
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
        for fn_name in ("pop_dialog", "close"):
            fn = getattr(self.page, fn_name, None)
            if callable(fn):
                try:
                    if fn_name == "close" and dlg is not None:
                        fn(dlg)
                    else:
                        fn()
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
        if getattr(self.page, "dialog", None) is dlg:
            try:
                self.page.dialog = None
            except Exception:
                pass
        try:
            self.page.update()
        except Exception:
            pass

    def show_photo_dialog(self, path):
        resolved = resolve_data_path(path)
        if not resolved or not os.path.exists(resolved):
            self.snack("No photo available.", WARNING)
            return
        dlg = ft.AlertDialog(
            modal=True, bgcolor=SURFACE, title=ft.Text("Photo", color=TEXT),
            content=safe_image(path=resolved, width=300, height=300, radius=14, fit="CONTAIN"),
            actions=[ft.TextButton("Close Window", on_click=lambda e: self.close_dialog())],
        )
        self.open_dialog(dlg)

    def open_external_url(self, url, lat=None, lon=None):
        if hasattr(self.page, "launch_url"):
            try:
                self.page.launch_url(url)
                return True
            except Exception:
                pass
        if is_android_runtime():
            targets = [url]
            if lat and lon:
                targets.append(f"geo:{lat},{lon}?q={lat},{lon}")
            for target in targets:
                try:
                    subprocess.Popen(["am", "start", "-a", "android.intent.action.VIEW", "-d", target])
                    return True
                except Exception:
                    pass
        else:
            try:
                import webbrowser
                webbrowser.open(url)
                return True
            except Exception:
                pass
        return False

    def request_camera_permission_flow(self, on_granted, on_denied=None):
        if not is_android_runtime() or self.camera_permission_granted:
            on_granted()
            return

        def _allow(e):
            self.camera_permission_granted = True
            self.close_dialog()
            self.snack("Camera permission allowed!", SUCCESS)
            on_granted()

        def _deny(e):
            self.close_dialog()
            self.snack("Camera permission is required to proceed.", DANGER)
            if on_denied:
                on_denied()

        dlg = ft.AlertDialog(
            modal=True, bgcolor=SURFACE, title=ft.Text("Camera Permission Required", color=TEXT),
            content=ft.Text("StayFinder needs Camera access to verify your profile and capture room photos.", color=MUTED, size=14),
            actions=[ft.TextButton("Deny", on_click=_deny, style=ft.ButtonStyle(color=DANGER)), primary_button("Allow Camera", on_click=_allow)],
        )
        self.open_dialog(dlg)

    def request_location_permission_flow(self, on_granted, on_denied=None):
        if not is_android_runtime() or self.location_permission_granted:
            on_granted()
            return

        def _allow(e):
            self.location_permission_granted = True
            self.close_dialog()
            self.snack("Location permission allowed!", SUCCESS)
            on_granted()

        def _deny(e):
            self.close_dialog()
            self.snack("Location permission is required to open Google Maps coordinates.", DANGER)
            if on_denied:
                on_denied()

        dlg = ft.AlertDialog(
            modal=True, bgcolor=SURFACE, title=ft.Text("Location Permission Required", color=TEXT),
            content=ft.Text("StayFinder needs Location access so Google Maps can open room coordinates smoothly.", color=MUTED, size=14),
            actions=[ft.TextButton("Deny", on_click=_deny, style=ft.ButtonStyle(color=DANGER)), primary_button("Allow Location", on_click=_allow)],
        )
        self.open_dialog(dlg)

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

        content = ft.Column([
            ft.Container(height=6),
            ft.Text("Find Your Perfect Stay in Khamgaon", size=18 if is_android_runtime() else 22, weight=ft.FontWeight.W_600, color=TEXT),
            ft.Text("Verified rooms, live-verified profiles, and instant owner approvals.", size=14, color=MUTED),
            ft.Container(height=14),
            cards,
        ], spacing=6)
        self.set_body(content, [])

    def show_register(self, entity_type, record_history=True):
        self._push_route("register", entity_type, record_history=record_history)
        self.reg = {}
        self.reg_entity = entity_type
        self.reg_step = 1
        self._room_photo_temp = {"path": None}
        self.render_register_step()

    def wizard_wrapper(self, title, step, total, content):
        return ft.Column(
            [card(ft.Column([
                ft.Row([ft.Text(title, size=20, weight=ft.FontWeight.BOLD, color=TEXT), ft.Text(f"Step {step} of {total}", size=13, color=MUTED)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                ft.ProgressBar(value=step / total, color=PRIMARY, bgcolor=SURFACE_2, height=6),
                ft.Container(height=8), content,
            ], spacing=14), width=560)],
            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
        )

    def render_register_step(self):
        entity = self.reg_entity
        title = "User Registration" if entity == "user" else "Owner Registration"
        step = self.reg_step
        content = [self.reg_step_email, self.reg_step_mobile, self.reg_step_credentials, self.reg_step_photo][step - 1]()
        self.set_body(self.wizard_wrapper(title, step, 4, content), [self.home_btn()])

    def start_otp_cooldown(self, btn_ctrl, seconds=35):
        def cooldown_timer():
            for remaining in range(seconds, 0, -1):
                if btn_ctrl:
                    try:
                        btn_ctrl.disabled = True
                        btn_ctrl.text = f"Resend OTP ({remaining}s)"
                        self.page.update()
                    except Exception:
                        pass
                time.sleep(1)
            if btn_ctrl:
                try:
                    btn_ctrl.disabled = False
                    btn_ctrl.text = "Resend OTP"
                    self.page.update()
                except Exception:
                    pass
        threading.Thread(target=cooldown_timer, daemon=True).start()

    def send_and_verify_otp(self, send_to_email, subject, body_builder, purpose_label, display_target, on_verified, btn_ctrl=None):
        if btn_ctrl:
            btn_ctrl.disabled = True
            btn_ctrl.text = "Sending OTP (35s)..."
            try:
                self.page.update()
            except Exception:
                pass
        self.pending_otp = generate_otp()
        self.snack(f"Sending OTP to {display_target} ...", ACCENT)

        def _resend_from_dialog(e):
            self.pending_otp = generate_otp()
            self.snack(f"Resending OTP to {display_target}...", ACCENT)
            threading.Thread(target=send_email, args=(send_to_email, subject, body_builder(self.pending_otp)), daemon=True).start()
            self.start_otp_cooldown(btn_ctrl, seconds=35)

        self.open_otp_dialog(display_target, purpose_label, on_verified, on_resend=_resend_from_dialog)
        self.start_otp_cooldown(btn_ctrl, seconds=35)

        def background_send():
            ok = send_email(send_to_email, subject, body_builder(self.pending_otp))
            self.snack("OTP sent successfully!" if ok else "Could not send OTP.", SUCCESS if ok else DANGER)
        threading.Thread(target=background_send, daemon=True).start()

    def open_otp_dialog(self, display_target, purpose_label, on_verified, on_resend=None):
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

        actions = []
        if on_resend:
            actions.append(ft.TextButton("Resend OTP", on_click=on_resend, style=ft.ButtonStyle(color=ACCENT)))
        actions.append(primary_button("Verify", on_click=verify))
        self.open_dialog(ft.AlertDialog(modal=True, bgcolor=SURFACE, title=ft.Text(f"Verify {purpose_label}", color=TEXT), content=ft.Column([ft.Text(f"Enter OTP sent to {display_target}", color=MUTED, size=14), otp_field, err], tight=True, width=320), actions=actions))

    def reg_step_email(self):
        entity = self.reg_entity
        email_field = styled_field("Email Address")
        err = ft.Text("", color=DANGER, size=13)
        send_btn = primary_button("Send OTP")

        def cont(e):
            email = (email_field.value or "").strip()
            if "@" not in email:
                err.value = "Invalid email."
                self.page.update()
                return
            exists = is_user_email_exists(email) if entity == "user" else is_owner_email_exists(email)
            if exists:
                err.value = "Already registered."
                self.page.update()
                return
            self.send_and_verify_otp(email, "StayFinder - Email Verification OTP", lambda otp: f"Your StayFinder registration OTP is: {otp}", "Email", email, lambda: [self.reg.update({"email": email}), setattr(self, "reg_step", 2), self.render_register_step()], btn_ctrl=send_btn)

        send_btn.on_click = cont
        return ft.Column([ft.Text("Verify your email:", size=14, color=TEXT), email_field, err, send_btn], spacing=10)

    def reg_step_mobile(self):
        mobile_field = styled_field("Mobile Number", keyboard=ft.KeyboardType.NUMBER, max_length=10)
        err = ft.Text("", color=DANGER, size=13)
        send_btn = primary_button("Send OTP")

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
        entity = self.reg_entity
        name_field = styled_field("Full Name")
        pw = styled_field("Password (Min 8 chars, Letters, Digits, Special)", password=True, hint="e.g. Stay@2026")
        pw2 = styled_field("Confirm Password", password=True)
        gender_dd = styled_dropdown("Gender", ["Male", "Female"], value="Male") if entity == "user" else None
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
            self.reg["name"] = name_val
            self.reg["password"] = pw.value
            if entity == "user":
                self.reg["gender"] = gender_dd.value
            self.reg_step = 4
            self.render_register_step()

        fields = [name_field, pw, pw2] + ([gender_dd] if gender_dd else [])
        return ft.Column(fields + [err, primary_button("Continue", on_click=cont)], spacing=10)

    def reg_step_photo(self):
        entity = self.reg_entity
        blank_p = ensure_blank_preview_file()
        preview_img = safe_image(path=blank_p, width=320, height=220, radius=16, fit="COVER")
        android_mode = is_android_runtime() or (cv2 is None)
        hint = ft.Text("Android mode: Allow Camera permission to capture/verify profile photo." if android_mode else "Click the button below to open live camera and capture your profile photo.", color=WARNING if android_mode else MUTED, size=14)
        capture_btn = primary_button("Request Camera Permission & Continue" if android_mode else "Open Live Camera & Capture", icon=ICONS.CAMERA_ALT_ROUNDED)

        def _after_permission():
            if is_android_runtime() or cv2 is None:
                default_p = os.path.join(PROFILES_DIR, f"{self.reg['email'].split('@')[0]}_{entity}.png")
                if not os.path.exists(default_p):
                    try:
                        shutil.copy(blank_p, default_p)
                    except Exception:
                        default_p = blank_p
                self.finish_registration(default_p)
                return
            dest_path = os.path.join(PROFILES_DIR, f"{self.reg['email'].split('@')[0]}_{entity}.jpg")
            if capture_live_photo(dest_path):
                preview_img.src = dest_path
                self.page.update()
                time.sleep(0.6)
                self.finish_registration(dest_path)
            else:
                hint.value = "Camera capture failed or webcam not found."
                hint.color = DANGER
                self.page.update()

        capture_btn.on_click = lambda e: self.request_camera_permission_flow(on_granted=_after_permission)
        return ft.Column([ft.Text("Final Step: Profile photo verification.", size=14, color=TEXT), ft.Container(content=preview_img, bgcolor="#000000", border_radius=16, alignment=align_center()), hint, ft.Row([capture_btn], alignment=ft.MainAxisAlignment.CENTER)], spacing=14)

    def finish_registration(self, photo_path):
        entity, email, name, mobile, pw_hash = self.reg_entity, self.reg["email"], self.reg.get("name", "User"), self.reg["mobile"], hash_password(self.reg["password"])
        reg_time = now_24h()
        if supabase:
            try:
                if entity == "user":
                    payload = {"email": email.lower(), "name": name, "mobile": mobile, "password": pw_hash, "gender": self.reg["gender"], "photo_path": photo_path, "role": "user", "created_at": reg_time}
                    try:
                        supabase.table("users").upsert(payload).execute()
                    except Exception:
                        payload.pop("created_at", None)
                        supabase.table("users").upsert(payload).execute()
                    threading.Thread(target=send_welcome_email, args=(email, mobile), daemon=True).start()
                    threading.Thread(target=notify_owner_on_registration, args=(email, mobile, self.reg["gender"]), daemon=True).start()
                else:
                    payload = {"email": email.lower(), "mobile": mobile, "password": pw_hash, "photo_path": photo_path, "created_at": reg_time}
                    try:
                        supabase.table("owners").upsert(payload).execute()
                    except Exception:
                        payload.pop("created_at", None)
                        supabase.table("owners").upsert(payload).execute()
            except Exception as e:
                print(f"Supabase Write Error: {e}")
        auto_export_to_excel()
        self.show_success_screen("Success!", "Account created successfully.", lambda e: self.show_login(entity), "Login Now")

    def show_success_screen(self, title, subtitle, on_continue, continue_label):
        self.set_body(ft.Column([card(ft.Column([ft.Icon(ICONS.CHECK_CIRCLE_ROUNDED, size=64, color=SUCCESS), ft.Text(title, size=22, weight=ft.FontWeight.BOLD), ft.Text(subtitle), primary_button(continue_label, on_click=on_continue)], horizontal_alignment=ft.CrossAxisAlignment.CENTER), width=440)], horizontal_alignment=ft.CrossAxisAlignment.CENTER))

    def show_login(self, entity_type, record_history=True):
        self._push_route("login", entity_type, record_history=record_history)
        err = ft.Text("", color=DANGER, size=13)
        login_btn = primary_button("Login", width=None)

        def do_login(e=None):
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
            table_name = "users" if entity_type == "user" else "owners"
            login_success = False
            if supabase:
                try:
                    res = supabase.table(table_name).select("*").eq("email", uid.lower()).execute()
                    data_list = res.data if res and hasattr(res, "data") else []
                    if data_list and data_list[0].get("password") == hash_password(pw):
                        self.session_role, self.session_email = entity_type, uid
                        login_success = True
                except Exception as ex:
                    print(f"Login Error: {ex}")
            if login_success:
                if entity_type == "user":
                    self.show_user_dashboard()
                else:
                    self.show_owner_dashboard()
            else:
                err.value = "Invalid credentials. Please try again."
                self.page.update()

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

    def open_detailed_room_dialog(self, row):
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

        booked = get_room_booking_stats(room_id)
        remaining = max(0, int(capacity) - booked) if str(capacity).isdigit() else 0
        owner_phone = get_owner_phone_by_email(owner_email)

        def open_google_maps(e):
            def _launch():
                map_url = f"https://www.google.com/maps/search/?api=1&query={lat},{lon}"
                if not self.open_external_url(map_url, lat=lat, lon=lon):
                    self.snack(f"Coordinates: {lat}, {lon}", WARNING)
            self.request_location_permission_flow(on_granted=_launch)

        header_row = [ft.Text(f"Room ID: {room_id}", size=20, weight=ft.FontWeight.BOLD, color=PRIMARY)]
        if room_ts:
            header_row.append(ft.Text(short_time_24h(room_ts), size=11, color=MUTED))

        dlg_content = ft.Column([
            safe_image(path=photo, width=310, height=195, radius=14, fit="COVER"),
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

    def build_room_card(self, row, trailing_controls=None):
        room_id = row[0]
        village, district = row[3], row[5]
        rent, allowed_for, photo = row[8], row[22], row[23]
        capacity = int(row[14]) if str(row[14]).isdigit() else 0
        booked = get_room_booking_stats(room_id)
        remaining = max(0, capacity - booked)
        vac_color = SUCCESS if remaining > 0 else DANGER
        thumb = safe_image(path=photo, width=300, height=175, radius=14, fit="COVER")
        safe_dep_val = row[9] if len(row) > 9 and row[9] else "Deposit Info"
        room_ts = row[25] if len(row) > 25 and row[25] else ""

        bottom_meta = [ft.Text("Click card to view details & map", size=12, color=PRIMARY, italic=True)]
        if room_ts:
            bottom_meta.append(ft.Text(short_time_24h(room_ts), size=11, color=MUTED))

        info = ft.Column([
            ft.Row([ft.Text(f"Room {room_id}", size=17, weight=ft.FontWeight.BOLD, color=TEXT), chip(f"Seats: {capacity} | Vac: {remaining}", vac_color)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Row([ft.Icon(ICONS.LOCATION_ON_ROUNDED, size=14, color=MUTED), ft.Text(f"{village}, {district}", size=14, color=TEXT)], spacing=4),
            ft.Row([ft.Text(rent, size=15, color=ACCENT, weight=ft.FontWeight.W_600), chip(allowed_for, PRIMARY)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Text(f"Safe Deposit: {safe_dep_val}", size=13, color=SUCCESS, weight=ft.FontWeight.W_600),
            ft.Row(bottom_meta, alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
        ], spacing=6)

        card_controls = [thumb, info]
        if trailing_controls:
            card_controls.append(ft.Row(trailing_controls, spacing=8))
        return ft.Container(content=ft.Column(card_controls, spacing=10), width=330, padding=14, bgcolor=SURFACE, border_radius=18, border=border_all(1, BORDER), ink=True, on_click=lambda e: self.open_detailed_room_dialog(row))

    def read_rooms(self):
        return read_rooms_from_db()

    def rooms_grid_view(self, trailing_fn=None):
        rows = self.read_rooms()
        if not rows:
            return ft.Text("No rooms listed in the system yet.", color=MUTED, size=14)
        return ft.Row([self.build_room_card(r, trailing_fn(r) if trailing_fn else None) for r in rows], wrap=True, spacing=16, run_spacing=16)

    def owner_rooms_grid_view(self, owner_email, trailing_fn=None):
        if not owner_email:
            return ft.Text("Please log in again to view your rooms.", color=WARNING, size=14)
        rows = [r for r in self.read_rooms() if r[1] and owner_email and r[1].strip().lower() == owner_email.strip().lower()]
        if not rows:
            return ft.Text("You have not listed any rooms yet.", color=MUTED, size=14)
        return ft.Row([self.build_room_card(r, trailing_fn(r) if trailing_fn else None) for r in rows], wrap=True, spacing=16, run_spacing=16)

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
            for r in self.read_rooms():
                if r[0] == rid_f.value.strip().upper():
                    res.value = f"Calculated Distance: {calculate_distance(lat_f.value, lon_f.value, r[6], r[7])} KM"
                    self.page.update()
                    return
            res.value = "Room ID not found."
            self.page.update()

        return ft.Column([section_title("Calculate Distance from Hostel", ICONS.SOCIAL_DISTANCE_ROUNDED), lat_f, lon_f, rid_f, primary_button("Calculate", on_click=calc), res], spacing=12)

    def user_booking_view(self):
        name_f = styled_field("Your Full Name (Required)")
        err_msg = ft.Text("", color=DANGER, size=13)
        available_room_options = [r[0] for r in self.read_rooms() if max(0, (int(r[14]) if str(r[14]).isdigit() else 0) - get_room_booking_stats(r[0])) > 0]
        room_dropdown = styled_dropdown("Select Available Room ID", available_room_options, value=available_room_options[0] if available_room_options else None)
        submit_btn = primary_button("Submit Request")

        def submit(e):
            user_name = (name_f.value or "").strip()
            selected_rid = room_dropdown.value
            if not user_name or len(user_name) < 3:
                err_msg.value = "Please enter your valid full name (at least 3 characters)."
                self.snack("Name is required to submit booking!", DANGER)
                self.page.update()
                return
            if not selected_rid:
                err_msg.value = "Please select an available room."
                self.snack("Please select an available room.", DANGER)
                self.page.update()
                return
            err_msg.value = ""
            submit_btn.disabled = True
            submit_btn.text = "Submitting..."
            self.page.update()

            def process_booking():
                try:
                    ts_24 = now_24h()
                    if supabase:
                        supabase.table("bookings").insert({"user_name": user_name, "room_id": selected_rid.upper(), "user_type": "User", "timestamp": ts_24, "user_email": self.session_email, "status": "Pending", "reason": ""}).execute()
                    send_approval_request_to_owner(SENDER_EMAIL, self.session_email, user_name, selected_rid)
                    auto_export_to_excel()
                    self.snack("Booking Request Sent Successfully!", SUCCESS)
                except Exception:
                    self.snack("Failed to submit request.", DANGER)
                finally:
                    submit_btn.disabled = False
                    submit_btn.text = "Submit Request"
                    self.page.update()
            threading.Thread(target=process_booking, daemon=True).start()

        submit_btn.on_click = submit
        return ft.Column([section_title("Submit Booking Request", ICONS.BOOKMARK_ADD_ROUNDED), name_f, room_dropdown, err_msg, submit_btn], spacing=12)

    def user_feedback_view(self):
        approved_rooms = []
        if supabase:
            try:
                res = supabase.table("bookings").select("room_id").eq("user_email", self.session_email.lower()).eq("status", "Approved").execute()
                approved_rooms = [d.get("room_id", "").upper() for d in (res.data or []) if d.get("room_id")]
            except Exception:
                pass
        if not approved_rooms:
            return ft.Column([section_title("User Feedback", ICONS.FEEDBACK_ROUNDED), ft.Text("Feedback is available after approved booking.", color=WARNING, size=15)], spacing=12)

        room_id_field = styled_field("Enter Room ID Manually", hint="e.g., SF0001")
        feedback_field = styled_field("Write your feedback here...")
        err = ft.Text("", color=DANGER, size=13)
        submit_btn = primary_button("Submit Feedback")

        def submit_feedback(e):
            text = (feedback_field.value or "").strip()
            selected_room = (room_id_field.value or "").strip().upper()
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
                    existing = supabase.table("feedback").select("id").eq("user_email", self.session_email.lower()).eq("room_id", selected_room).execute()
                    if existing.data:
                        err.value = "Feedback already submitted."
                        self.page.update()
                        return
                    supabase.table("feedback").insert({"user_email": self.session_email, "room_id": selected_room, "feedback_text": text, "timestamp": now_24h()}).execute()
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
        if active_tab >= len(items):
            active_tab = 0
        self.set_body(ft.Column([build_tabs_section(items, initial_index=active_tab)], expand=True), [self.logout_btn()])

    def owner_feedback_view(self):
        owner_room_ids = [r[0].upper() for r in self.read_rooms() if r[1] and self.session_email and r[1].strip().lower() == self.session_email.strip().lower()]
        f_rows = []
        if supabase:
            try:
                f_rows = supabase.table("feedback").select("*").execute().data or []
            except Exception:
                pass
        rows_ui = [
            ft.Container(
                content=ft.Column([
                    ft.Row([ft.Text(f"User: {r.get('user_email', '')} | Room: {r.get('room_id', '')}", weight=ft.FontWeight.BOLD, color=PRIMARY, size=13), ft.Text(short_time_24h(r.get("timestamp", "")), color=MUTED, size=11)], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                    ft.Text(r.get("feedback_text", ""), color=TEXT, size=13),
                ], spacing=2),
                padding=12, bgcolor=SURFACE, border_radius=10, border=border_all(1, BORDER), margin=margin_only(bottom=8),
            )
            for r in f_rows if (r.get("room_id", "")).upper() in owner_room_ids
        ]
        if not rows_ui:
            return ft.Column([section_title("Room Feedbacks", ICONS.FEEDBACK_ROUNDED), ft.Text("No feedback received yet.", color=MUTED, size=14)], spacing=12)
        return ft.Column([section_title("Room Feedbacks", ICONS.FEEDBACK_ROUNDED), ft.Column(rows_ui, spacing=6)], spacing=12)

    def start_edit_room(self, row):
        self.editing_room_id = row[0]
        self.editing_room_data = row
        self.show_owner_dashboard(active_tab=0)

    def owner_delete_room(self, rid):
        notify_users_on_room_deletion(rid)
        if supabase:
            try:
                supabase.table("rooms").delete().eq("room_id", rid).execute()
            except Exception:
                pass
        auto_export_to_excel()
        self.snack(f"Room {rid} deleted.", WARNING)
        self.show_owner_dashboard(active_tab=0)

    def owner_add_room_view(self):
        is_edit = self.editing_room_id is not None
        edit_row = getattr(self, "editing_room_data", None) if is_edit else None

        title_f = styled_field("Room Title / Name", value=f"Room {self.editing_room_id}" if is_edit else "Hostel Room")
        address_f = styled_field("Address (Min 10 chars)", value=edit_row[2] if is_edit else "")
        village_f = styled_field("Village / Town", value=edit_row[3] if is_edit else "")
        taluka_f = styled_field("Taluka", value=edit_row[4] if is_edit else "")
        district_f = styled_field("District", value=edit_row[5] if is_edit else "")
        lat = styled_field("Map Latitude", keyboard=ft.KeyboardType.NUMBER, value=edit_row[6] if is_edit else "")
        lon = styled_field("Map Longitude", keyboard=ft.KeyboardType.NUMBER, value=edit_row[7] if is_edit else "")
        rent = styled_field("Monthly Rent (Rs.)", keyboard=ft.KeyboardType.NUMBER, value="".join(re.findall(r"\d+", str(edit_row[8]))) if is_edit else "")
        deposit_period_dd = styled_dropdown("Deposit Duration", ["1 month", "2 month", "6 month", "1 year"], value="1 month", width=160)
        deposit_amount_f = styled_field("Deposit Amount (Rs.)", keyboard=ft.KeyboardType.NUMBER, width=160, value="")
        length_f = styled_field("Length (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value="")
        width_f = styled_field("Width (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value="")
        cap = styled_field("Capacity", keyboard=ft.KeyboardType.NUMBER, value=edit_row[14] if is_edit else "")
        cleaning_cost_f = styled_field("Cleaning Cost (Rs.)", keyboard=ft.KeyboardType.NUMBER, value="")
        electricity_dd = styled_dropdown("Electricity Bill", ["Owner", "Renter"], value=edit_row[15] if is_edit else "Owner")
        cleaning_dd = styled_dropdown("Cleaning", ["Daily", "Weekly", "Monthly"], value=edit_row[20] if is_edit else "Weekly")
        allowed_dd = styled_dropdown("Allowed For", ["Male", "Female", "Any"], value=edit_row[22] if is_edit else "Any")
        owner_living_dd = styled_dropdown("Owner Stay at Location", ["Yes", "No"], value=edit_row[24] if is_edit and len(edit_row) > 24 else "Yes")

        cctv_sw = ft.Switch(value=(edit_row[10] == "Yes") if is_edit else False)
        parking_sw = ft.Switch(value=(edit_row[11] == "Yes") if is_edit else False)
        medical_sw = ft.Switch(value=(edit_row[12] == "Yes") if is_edit else False)
        wifi_sw = ft.Switch(value=(edit_row[16] == "Yes") if is_edit else False)
        water_sw = ft.Switch(value=(edit_row[17] == "Yes") if is_edit else False)
        mess_sw = ft.Switch(value=(edit_row[18] == "Yes") if is_edit else False)
        geyser_sw = ft.Switch(value=(edit_row[19] == "Yes") if is_edit else False)

        blank_p = ensure_blank_preview_file()
        self._room_photo_temp = {"path": edit_row[23] if is_edit and edit_row[23] else None}
        photo_sec = ft.Container(content=safe_image(path=self._room_photo_temp["path"] or blank_p, width=260, height=170, radius=14, fit="COVER"))

        def _after_cam():
            if is_android_runtime() or cv2 is None:
                default_p = ensure_default_room_file()
                self._room_photo_temp["path"] = default_p
                photo_sec.content = safe_image(path=default_p, width=260, height=170, radius=14, fit="COVER")
                self.snack("Android mode: default room photo attached.", WARNING)
                self.page.update()
                return
            rid = self.editing_room_id if is_edit else get_next_room_id()
            p = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg")
            if capture_live_photo(p):
                self._room_photo_temp["path"] = p
                photo_sec.content = safe_image(path=p, width=260, height=170, radius=14, fit="COVER")
                self.snack("Room photo captured!", SUCCESS)
                self.page.update()

        err_msg = ft.Text("", color=DANGER, size=13)

        def submit(e):
            addr_val = (address_f.value or "").strip()
            if len(addr_val) < 10 or not village_f.value or not rent.value or not self._room_photo_temp["path"]:
                err_msg.value = "Please fill required fields (address 10+ chars) and attach room photo."
                self.page.update()
                return
            rid = self.editing_room_id if is_edit else get_next_room_id()
            final_path = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg")
            src_resolved = resolve_data_path(self._room_photo_temp["path"])
            if src_resolved and src_resolved != final_path and os.path.exists(src_resolved):
                try:
                    shutil.copy(src_resolved, final_path)
                except Exception:
                    final_path = src_resolved

            ts_24 = now_24h()
            if supabase:
                try:
                    payload = {
                        "room_id": rid, "title": title_f.value or f"Room {rid}", "owner_email": self.session_email,
                        "address": addr_val, "village": village_f.value.strip(), "taluka": taluka_f.value.strip(),
                        "district": district_f.value.strip(), "latitude": lat.value, "longitude": lon.value,
                        "rent": f"Rs. {rent.value.strip()}/-", "safe_deposit": f"{deposit_period_dd.value} Rs. {deposit_amount_f.value.strip() or 0}/-",
                        "cctv": "Yes" if cctv_sw.value else "No", "parking": "Yes" if parking_sw.value else "No",
                        "medical": "Yes" if medical_sw.value else "No", "size": f"{length_f.value.strip() or 10}x{width_f.value.strip() or 10} Feet",
                        "capacity": int(cap.value) if str(cap.value).isdigit() else 1, "electricity": electricity_dd.value,
                        "wifi": "Yes" if wifi_sw.value else "No", "water": "Yes" if water_sw.value else "No",
                        "mess": "Yes" if mess_sw.value else "No", "geyser": "Yes" if geyser_sw.value else "No",
                        "cleaning": cleaning_dd.value, "cleaning_cost": f"Rs. {cleaning_cost_f.value.strip() or 0}/-",
                        "allowed_for": allowed_dd.value, "photo_path": final_path, "owner_living": owner_living_dd.value,
                        "created_at": ts_24,
                    }
                    try:
                        supabase.table("rooms").upsert(payload).execute()
                    except Exception:
                        payload.pop("created_at", None)
                        supabase.table("rooms").upsert(payload).execute()
                except Exception as ex:
                    print(f"Room Write Error: {ex}")
            self.editing_room_id = None
            self.editing_room_data = None
            auto_export_to_excel()
            self.snack(f"Room {rid} saved!", SUCCESS)
            self.show_owner_dashboard(active_tab=0)

        return ft.Column([
            section_title("Edit Room Profile" if is_edit else "Register New Hostel Room Profile", ICONS.ADD_HOME_ROUNDED),
            title_f, address_f, village_f, taluka_f, district_f, ft.Row([lat, lon], spacing=12, wrap=True), rent,
            ft.Row([deposit_period_dd, deposit_amount_f], spacing=12, wrap=True), ft.Row([length_f, width_f], spacing=12, wrap=True),
            cap, owner_living_dd,
            ft.Row([
                ft.Row([cctv_sw, ft.Text("CCTV", color=TEXT)]), ft.Row([parking_sw, ft.Text("Parking", color=TEXT)]),
                ft.Row([medical_sw, ft.Text("Medical", color=TEXT)]), ft.Row([wifi_sw, ft.Text("WiFi", color=TEXT)]),
                ft.Row([water_sw, ft.Text("Water", color=TEXT)]), ft.Row([mess_sw, ft.Text("Mess", color=TEXT)]),
                ft.Row([geyser_sw, ft.Text("Geyser", color=TEXT)]),
            ], wrap=True, spacing=12),
            electricity_dd, cleaning_dd, cleaning_cost_f, allowed_dd,
            primary_button("Capture Live Room Photo", icon=ICONS.CAMERA_ALT_ROUNDED, on_click=lambda e: self.request_camera_permission_flow(on_granted=_after_cam)),
            photo_sec, err_msg,
            primary_button("Update Room Listing" if is_edit else "Publish Room Listing", icon=ICONS.CHECK_CIRCLE_ROUNDED, on_click=submit),
        ], spacing=12)

    def owner_bookings_view(self):
        b_rows = []
        if supabase:
            try:
                b_rows = supabase.table("bookings").select("*").eq("status", "Pending").execute().data or []
            except Exception:
                pass
        if not b_rows:
            return ft.Text("No pending booking requests.", color=MUTED, size=14)
        return ft.Column([
            ft.Container(
                content=ft.Row([
                    ft.Column([
                        ft.Text(f"User: {r.get('user_name', '')} (Room ID: {r.get('room_id', '')})", color=TEXT, size=14),
                        ft.Text(short_time_24h(r.get("timestamp", "")), color=MUTED, size=11),
                    ], spacing=2, expand=True),
                    ft.IconButton(ICONS.CHECK_CIRCLE, icon_color=SUCCESS, on_click=lambda e, bid=r.get("id"): self.process_booking_action(bid, "Approved", "")),
                    ft.IconButton(ICONS.CANCEL, icon_color=DANGER, on_click=lambda e, bid=r.get("id"): self.open_reject_reason_dialog(bid)),
                ]),
                padding=10, bgcolor=SURFACE_2, border_radius=10, margin=margin_only(bottom=5),
            )
            for r in b_rows
        ])

    def open_reject_reason_dialog(self, booking_id, return_to_admin=False):
        reason_field = styled_field("Reason for Rejection")
        err = ft.Text("", color=DANGER, size=13)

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
                res = supabase.table("bookings").select("*").eq("id", booking_id).execute()
                if res.data:
                    b_row = res.data[0]
                    supabase.table("bookings").update({"status": status, "reason": reason}).eq("id", booking_id).execute()
                    threading.Thread(target=send_booking_email, args=(b_row.get("user_email", ""), b_row.get("user_name", "User"), b_row.get("room_id", ""), "Confirmed" if status == "Approved" else "Rejected", reason), daemon=True).start()
            except Exception as e:
                print(f"Booking Action Error: {e}")
        auto_export_to_excel()
        self.snack(f"Booking Request {status}!", SUCCESS if status == "Approved" else WARNING)
        if return_to_admin:
            self.show_admin_dashboard(active_tab=3)
        else:
            self.show_owner_dashboard(active_tab=1)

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
        rows = []
        if supabase:
            try:
                rows = supabase.table(table_name).select("*").execute().data or []
            except Exception:
                pass
        entity_label = "Users" if table_name == "users" else "Owners"
        title_widget = section_title(f"System Master Log: {entity_label} Management", ICONS.PEOPLE_ROUNDED)
        if not rows:
            return ft.Column([title_widget, ft.Text(f"No {entity_label.lower()} registered yet.", color=MUTED, size=14)], spacing=10)

        dt_rows = []
        for r in rows:
            email = r.get("email", "")
            mobile = r.get("mobile", "")
            photo_path = r.get("photo_path", "")
            resolved_photo = resolve_data_path(photo_path)
            has_photo = bool(resolved_photo and os.path.exists(resolved_photo))
            dt_rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.Text(email, color=TEXT, size=13)),
                ft.DataCell(ft.Text(mobile, color=MUTED, size=13)),
                ft.DataCell(ft.Text("********", color=ACCENT, size=13)),
                ft.DataCell(ft.IconButton(ICONS.PHOTO_CAMERA_ROUNDED, icon_color=ACCENT if has_photo else DIM, disabled=not has_photo, on_click=lambda e, p=photo_path: self.show_photo_dialog(p))),
                ft.DataCell(ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, on_click=lambda e, t=table_name, em=email, lbl=entity_label[:-1]: self.admin_delete_record(t, em, lbl))),
            ]))

        table_widget = ft.Row([ft.DataTable(
            columns=[ft.DataColumn(ft.Text("Email ID", size=13)), ft.DataColumn(ft.Text("Mobile", size=13)), ft.DataColumn(ft.Text("Password", size=13)), ft.DataColumn(ft.Text("Photo", size=13)), ft.DataColumn(ft.Text("Action", size=13))],
            rows=dt_rows, border=border_all(1, BORDER), border_radius=12, heading_row_color=SURFACE_2,
        )], scroll=ft.ScrollMode.AUTO)
        return ft.Column([title_widget, ft.Text("Swipe left/right to view Email, Mobile, Password & Photo.", color=MUTED, size=12), table_widget], spacing=10)

    def admin_delete_record(self, table_name, target_email, entity_name):
        if table_name == "owners":
            notify_users_on_owner_deletion(target_email)
        if supabase:
            try:
                supabase.table(table_name).delete().eq("email", target_email).execute()
            except Exception:
                pass
        auto_export_to_excel()
        self.snack(f"Removed {entity_name} profile.", WARNING)
        self.show_admin_dashboard(active_tab=0 if table_name == "users" else 1)

    def admin_rooms_view(self):
        return ft.Column([section_title("Global Rooms Database Auditing", ICONS.MEETING_ROOM_ROUNDED), self.rooms_grid_view(trailing_fn=lambda r: [ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, on_click=lambda e, rid=r[0]: self.owner_delete_room(rid))])], spacing=14)

    def admin_bookings_table(self):
        b_rows, f_rows = [], []
        if supabase:
            try:
                b_rows = supabase.table("bookings").select("*").execute().data or []
                f_rows = supabase.table("feedback").select("*").execute().data or []
            except Exception:
                pass
        feedback_map = {(fr.get("user_email", "").lower(), fr.get("room_id", "").upper()): fr.get("feedback_text", "") for fr in f_rows if fr.get("user_email") and fr.get("room_id")}
        rows = []
        for r in b_rows:
            booking_id = r.get("id")
            user_name = r.get("user_name", "")
            room_id = r.get("room_id", "")
            user_email = r.get("user_email", "")
            status = r.get("status", "")
            reason = r.get("reason", "")
            tx_time = format_time_24h(r.get("timestamp"))
            owner_email = ""
            if supabase:
                try:
                    rm_data = supabase.table("rooms").select("owner_email").eq("room_id", room_id).execute().data or []
                    if rm_data:
                        owner_email = rm_data[0].get("owner_email", "")
                except Exception:
                    pass
            owner_name, owner_mobile = get_owner_details_by_email(owner_email)
            _, user_mobile = get_user_details_by_email(user_email)
            status_color = {"Pending": WARNING, "Approved": SUCCESS, "Rejected": DANGER}.get(status, MUTED)
            feedback_for_booking = feedback_map.get((user_email.lower(), room_id.upper()), "No Feedback Yet")

            rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.Text(room_id, color=TEXT, size=13)),
                ft.DataCell(ft.Text(owner_name or "-", color=TEXT, size=13)),
                ft.DataCell(ft.Text(owner_mobile or "-", color=MUTED, size=13)),
                ft.DataCell(ft.Text(user_name, color=TEXT, size=13)),
                ft.DataCell(ft.Text(user_mobile or "-", color=MUTED, size=13)),
                ft.DataCell(ft.Text(tx_time, color=MUTED, size=12)),
                ft.DataCell(ft.Text(status, color=status_color, size=13, weight=ft.FontWeight.W_600)),
                ft.DataCell(ft.Text(reason or "-", color=TEXT if status == "Rejected" else MUTED, size=13)),
                ft.DataCell(ft.Text(feedback_for_booking, color=ACCENT, size=13)),
                ft.DataCell(ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Delete Booking Record", on_click=lambda e, bid=booking_id: self.admin_delete_booking_record(bid))),
                ft.DataCell(ft.IconButton(ICONS.CHECK_CIRCLE, icon_color=SUCCESS, tooltip="Approve Booking", on_click=lambda e, bid=booking_id: self.process_booking_action(bid, "Approved", "", return_to_admin=True))),
                ft.DataCell(ft.IconButton(ICONS.CANCEL, icon_color=DANGER, tooltip="Reject Booking", on_click=lambda e, bid=booking_id: self.open_reject_reason_dialog(bid, return_to_admin=True))),
            ]))

        bookings_table_widget = (
            ft.Text("No transaction history records in bookings log.", color=MUTED, size=14)
            if not rows else
            ft.Row([ft.DataTable(
                columns=[
                    ft.DataColumn(ft.Text("Room ID", size=13)), ft.DataColumn(ft.Text("Owner Name", size=13)),
                    ft.DataColumn(ft.Text("Owner Mobile", size=13)), ft.DataColumn(ft.Text("User Name", size=13)),
                    ft.DataColumn(ft.Text("User Mobile", size=13)), ft.DataColumn(ft.Text("Time (24h)", size=13)),
                    ft.DataColumn(ft.Text("Booking Status", size=13)), ft.DataColumn(ft.Text("Reason for Rejection", size=13)),
                    ft.DataColumn(ft.Text("User Feedback", size=13)), ft.DataColumn(ft.Text("Delete", size=13)),
                    ft.DataColumn(ft.Text("Approve", size=13)), ft.DataColumn(ft.Text("Reject", size=13)),
                ],
                rows=rows, border=border_all(1, BORDER), border_radius=12, heading_row_color=SURFACE_2,
            )], scroll=ft.ScrollMode.AUTO)
        )
        return ft.Column([section_title("Global Transaction Request Table Logs", ICONS.EVENT_NOTE_ROUNDED), ft.Text("Swipe left/right on the table to view Time, Delete, Approve & Reject.", color=MUTED, size=12), bookings_table_widget], spacing=12)

    def admin_delete_booking_record(self, booking_id):
        if supabase:
            try:
                supabase.table("bookings").delete().eq("id", booking_id).execute()
                auto_export_to_excel()
                self.snack("Booking record deleted.", WARNING)
                self.show_admin_dashboard(active_tab=3)
            except Exception:
                self.snack("Error deleting booking record.", DANGER)

    def admin_search_view(self):
        query_field = styled_field("Search Query String", hint="Type Name, Mobile No, Email, Room ID, Village, or District")
        results = ft.Column(spacing=8)

        def do_search(e):
            q = (query_field.value or "").strip().lower()
            results.controls = []
            if not q:
                self.page.update()
                return
            found = False
            if supabase:
                try:
                    for r in (supabase.table("users").select("*").execute().data or []):
                        line = f"{r.get('email', '')} | {r.get('mobile', '')} | {r.get('gender', '')}"
                        if q in line.lower():
                            results.controls.append(ft.Container(content=ft.Row([chip("USER", SUCCESS, ICONS.PERSON_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8))
                            found = True
                    for r in (supabase.table("owners").select("*").execute().data or []):
                        line = f"{r.get('email', '')} | {r.get('mobile', '')}"
                        if q in line.lower():
                            results.controls.append(ft.Container(content=ft.Row([chip("OWNER", SUCCESS, ICONS.BUSINESS_CENTER_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8))
                            found = True
                    for r in (supabase.table("rooms").select("*").execute().data or []):
                        line = f"{r.get('room_id', '')} | {r.get('owner_email', '')} | {r.get('village', '')} | {r.get('district', '')} | {r.get('rent', '')}"
                        if q in line.lower():
                            results.controls.append(ft.Container(content=ft.Row([chip("ROOM", SUCCESS, ICONS.MEETING_ROOM_ROUNDED), ft.Text(line, color=TEXT, size=13, expand=True)]), padding=12, bgcolor=SURFACE_2, border_radius=8, ink=True, on_click=lambda ev, rid=r.get("room_id", ""): self.handle_search_result_click("ROOM", [rid])))
                            found = True
                except Exception:
                    pass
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
