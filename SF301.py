import base64  # encoding file>txt
import hashlib  # encrypted pass. 8 bit encryption
import os  # file management profile>room images
import random  # OTP random numbers
import re  # regular expression pttern matching>validation check
import shutil  # copy>move>images to correct location placed
import smtplib  # mail transfer protocol
import threading  # bg processing
import time  # time delays to avoid debouncing
import warnings  # to control warning msg's
from datetime import datetime  # for correct date and time
from email.message import EmailMessage  # for creating email structure
from math import atan2, cos, radians, sin, sqrt  # for distance calculations needed maths function

try:
    import cv2  # for web_Cam (PC)
except Exception:
    cv2 = None

import flet as ft  # GUI
import openpyxl  # r/w in xl
from openpyxl.styles import Alignment, Font, PatternFill  # xl_design
from supabase import Client, create_client  # cloud_connections

warnings.filterwarnings("ignore")  # ignoring warnings

# ============================================================
#  NEW FLET COMPATIBILITY HELPERS (PC + ANDROID)
# ============================================================
ICONS = getattr(ft, "Icons", None) or getattr(ft, "icons", None)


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
    candidate = os.path.join(base_dir, relative_path)
    return candidate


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
TEXT = "#E8ECF1"
MUTED = "#8B96A5"
DIM = "#3A4453"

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
        f"Your account has been created successfully. You can now log in using the details below:\n"
        f"🔹 Login ID (Email): {user_email}\n"
        f"🔹 Registered Mobile: {user_mobile}\n\n"
        f"Find the best rooms and hostels easily through our portal.\n\n"
        f"If you have any questions or need assistance, feel free to contact us at {SUPPORT_EMAIL}.\n\n"
        f"Best Regards,\n"
        f"Team StayFinder"
    )
    send_email(user_email, subject, body)


def notify_owner_on_registration(user_email, user_mobile, user_gender):
    current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    subject = "Alert: New User Registered on StayFinder"
    body = f"New User Registered:\nEmail: {user_email}\nMobile: {user_mobile}\nGender: {user_gender}\nTime: {current_time}"
    send_email(SENDER_EMAIL, subject, body)


def send_booking_email(user_email, name, room_id, status="Confirmed", reason=""):
    current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if status == "Confirmed":
        subject = f"StayFinder - Booking Confirmation: Room {room_id} Approved! 🎉"
        body = (
            f"Dear {name},\n\n"
            f"Great news! Your room booking request for Room ID {room_id} has been Approved by the owner!\n\n"
            f"🔹 Status: Confirmed\n"
            f"🔹 Confirmation Time: {current_time}\n\n"
            f"Thank you for choosing StayFinder!\n\n"
            f"Best Regards,\n"
            f"Team StayFinder"
        )
    else:
        subject = f"Update: StayFinder Booking Request for Room {room_id}"
        body = (
            f"Dear {name},\n\n"
            f"We regret to inform you that your room booking request for Room ID {room_id} could not be approved at this time.\n\n"
            f"🔹 Status: Rejected / Cancelled\n"
            f"🔹 Reason: {reason}\n\n"
            f"Please browse through other available rooms on our portal or contact support at {SUPPORT_EMAIL} for assistance.\n\n"
            f"Best Regards,\n"
            f"Team StayFinder"
        )
    send_email(user_email, subject, body)


def send_approval_request_to_owner(owner_email, user_email, name, room_id):
    subject = f"StayFinder Action Required: New Booking Request for Room {room_id}"
    body = (
        f"Hello Owner,\n\n"
        f"You have received a new room booking request on StayFinder. Details below:\n\n"
        f"🔹 Room ID: {room_id}\n"
        f"🔹 User Name: {name}\n"
        f"🔹 User Email: {user_email}\n\n"
        f"Please log in to your StayFinder Owner Portal and go to 'Manage/Approve Bookings' to Approve or Reject this request.\n\n"
        f"StayFinder Portal\n\n"
        f"Best Regards,\n"
        f"Team StayFinder"
    )
    send_email(owner_email, subject, body)


def notify_users_on_room_deletion(room_id):
    if not supabase:
        return
    try:
        res = supabase.table("bookings").select("user_email").eq("room_id", room_id.upper()).execute()
        for b in (res.data if res and hasattr(res, "data") else []):
            u_email = b.get("user_email")
            if u_email:
                subject = f"StayFinder Update: Room {room_id} Removed"
                body = f"StayFinder Update: Dear User, your booked room (Room ID: {room_id}) has been removed by the owner. Your booking is now closed. Please explore other available rooms on the StayFinder app. For help, contact support. - Team StayFinder Khamgaon"
                threading.Thread(target=send_email, args=(u_email, subject, body), daemon=True).start()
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
                        subject = "StayFinder Update: Owner Account Removed"
                        body = "StayFinder Update: Dear User, the owner associated with your booking has left the portal, and their listings are no longer active. Your booking is now closed. Please explore other rooms on the StayFinder app. - Team StayFinder Khamgaon"
                        threading.Thread(target=send_email, args=(u_email, subject, body), daemon=True).start()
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
            data_list = res.data if res and hasattr(res, "data") else []
            for r in data_list:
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
        data_list = res.data if res and hasattr(res, "data") else []
        return len(data_list) > 0
    except Exception:
        return False


def is_owner_email_exists(email):
    if not supabase:
        return False
    try:
        res = supabase.table("owners").select("email").eq("email", email.lower()).execute()
        data_list = res.data if res and hasattr(res, "data") else []
        return len(data_list) > 0
    except Exception:
        return False


def get_room_booking_stats(room_id):
    if not room_id or not supabase:
        return 0
    try:
        res = supabase.table("bookings").select("id").eq("room_id", room_id.upper()).eq("status", "Approved").execute()
        data_list = res.data if res and hasattr(res, "data") else []
        return len(data_list)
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
            data_list = res.data if res and hasattr(res, "data") else []
            for r in data_list:
                result.append([
                    r.get("room_id", ""),
                    r.get("owner_email", ""),
                    r.get("address", ""),
                    r.get("village", ""),
                    r.get("taluka", ""),
                    r.get("district", ""),
                    r.get("latitude", ""),
                    r.get("longitude", ""),
                    r.get("rent", ""),
                    r.get("safe_deposit", ""),
                    r.get("cctv", ""),
                    r.get("parking", ""),
                    r.get("medical", ""),
                    r.get("size", ""),
                    str(r.get("capacity", 0)),
                    r.get("electricity", ""),
                    r.get("wifi", ""),
                    r.get("water", ""),
                    r.get("mess", ""),
                    r.get("geyser", ""),
                    r.get("cleaning", ""),
                    r.get("cleaning_cost", ""),
                    r.get("allowed_for", ""),
                    r.get("photo_path", ""),
                    r.get("owner_living", "Yes"),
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
                    r_id = str(row[0])
                    o_email = str(row[1] or "")
                    addr = str(row[2] or "")
                    vill = str(row[3] or "")
                    tal = str(row[4] or "")
                    dist = str(row[5] or "")
                    lat = str(row[6] or "")
                    lon = str(row[7] or "")
                    rent = str(row[8] or "")
                    dep = str(row[9] or "")
                    cctv = str(row[10] or "")
                    park = str(row[11] or "")
                    med = str(row[12] or "")
                    size = str(row[13] or "")
                    cap = str(row[14] or "0")
                    elec = str(row[15] or "")
                    wifi = str(row[16] or "")
                    water = str(row[17] or "")
                    mess = str(row[18] or "")
                    geys = str(row[19] or "")
                    clean = str(row[20] or "")
                    ccost = str(row[21] or "")
                    allow = str(row[22] or "")
                    photo = str(row[23] or ensure_default_room_file())
                    living = str(row[27] if len(row) > 27 else "Yes")
                    result.append([r_id, o_email, addr, vill, tal, dist, lat, lon, rent, dep, cctv, park, med, size, cap, elec, wifi, water, mess, geys, clean, ccost, allow, photo, living])
        except Exception as ex:
            print(f"Excel Fallback Error: {ex}")

    return result


def auto_export_to_excel():
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Rooms Report"
        ws.views.sheetView[0].showGridLines = True
        excel_headers = ["Room ID", "Owner Email", "Address", "Village", "Taluka", "District", "Latitude", "Longitude", "Rent", "Safe Deposit", "CCTV", "Parking", "Medical", "Size", "Total Capacity", "Electricity", "WiFi", "Water", "Mess", "Geyser", "Cleaning", "Cleaning Cost", "Allowed For", "Room Photo Path", "Total Seats", "Reserved", "Vacancies", "Is Owner Stay at the Location"]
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
        rooms = read_rooms_from_db()
        for r_parts in rooms:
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

        for col in ws.columns:
            max_len = 0
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            for cell in col:
                if cell.row > 2 and cell.value:
                    val_str = str(cell.value)
                    if len(val_str) > max_len:
                        max_len = len(val_str)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

        for row in ws.iter_rows(min_row=4):
            ws.row_dimensions[row[0].row].height = 24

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
        width=width,
        height=height,
        bgcolor=SURFACE_2,
        border_radius=radius,
        alignment=align_center(),
        content=ft.Icon(ICONS.IMAGE_NOT_SUPPORTED_ROUNDED, color=DIM, size=42),
    )


def image_file_to_control(path, width=340, height=220, radius=14):
    return safe_image(path=path, width=width, height=height, radius=radius, fit="COVER")


def styled_field(label, password=False, hint=None, keyboard=None, width=None, max_length=None, value=None):
    return ft.TextField(
        label=label,
        value=value,
        password=password,
        can_reveal_password=password,
        hint_text=hint,
        keyboard_type=keyboard,
        max_length=max_length,
        width=width,
        border_color=BORDER,
        focused_border_color=PRIMARY,
        filled=True,
        bgcolor=SURFACE_2,
        color=TEXT,
        label_style=ft.TextStyle(color=MUTED, size=14),
        text_style=ft.TextStyle(color=TEXT, size=15),
        border_radius=10,
        cursor_color=PRIMARY,
    )


def styled_dropdown(label, options, value=None, width=None):
    return ft.Dropdown(
        label=label,
        value=value,
        width=width,
        options=[ft.dropdown.Option(o) for o in options],
        border_color=BORDER,
        focused_border_color=PRIMARY,
        filled=True,
        bgcolor=SURFACE_2,
        color=TEXT,
        label_style=ft.TextStyle(color=MUTED, size=14),
        text_style=ft.TextStyle(color=TEXT, size=15),
        border_radius=10,
    )


def primary_button(text, on_click=None, icon=None, width=None, disabled=False):
    btn_cls = getattr(ft, "Button", None) or getattr(ft, "ElevatedButton", None)
    return btn_cls(
        text,
        icon=icon,
        on_click=on_click,
        width=width,
        disabled=disabled,
        bgcolor=PRIMARY,
        color="#FFFFFF",
        style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), padding=16),
    )


def outline_button(text, on_click=None, icon=None, color=TEXT):
    out_cls = getattr(ft, "OutlinedButton", None) or getattr(ft, "Button", None)
    return out_cls(
        text,
        icon=icon,
        on_click=on_click,
        style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), side=ft.BorderSide(1, BORDER), color=color, padding=16),
    )


def card(content, width=None, padding=22):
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
        controls.append(ft.Icon(icon, color=PRIMARY, size=22))
    controls.append(ft.Text(text, size=20, weight=ft.FontWeight.BOLD, color=TEXT, overflow=ft.TextOverflow.ELLIPSIS))
    return ft.Row(controls, spacing=8)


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
                    lbl,
                    icon=ico,
                    on_click=lambda e, i=idx: select_tab(i),
                    bgcolor=PRIMARY if active else SURFACE_2,
                    color="#FFFFFF" if active else TEXT,
                    style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=10), padding=12),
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
        self._otp_body_builder = None
        self._otp_subject = None
        self._otp_send_to = None
        self.reg = {}
        self.reg_entity = None
        self.reg_step = 1
        self._room_photo_temp = {"path": None}
        self.editing_room_id = None
        self.editing_room_data = None
        self.camera_permission_granted = not is_android_runtime()
        self.location_permission_granted = not is_android_runtime()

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

        self.header_title = ft.Text("StayFinder Khamgaon", size=20, weight=ft.FontWeight.BOLD, color=TEXT, overflow=ft.TextOverflow.ELLIPSIS)
        self.header_action = ft.Row(spacing=6, tight=True)
        self.header = ft.Container(
            content=ft.Row(
                [
                    ft.Row([ft.Image(src="stayfinder_app_icon.png", width=32, height=32, fit=fit_mode("CONTAIN")), self.header_title], spacing=8, expand=True),
                    self.header_action,
                ],
                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            ),
            padding=pad_sym(horizontal=18, vertical=14),
            bgcolor=SURFACE,
        )

        self.body = ft.Column(expand=True, spacing=0, scroll=None)
        page.add(ft.Column([self.header, ft.Divider(height=1, color=BORDER, thickness=1), self.body], expand=True, spacing=0))
        self.show_home()

    def set_body(self, content, header_actions=None):
        self.header_action.controls = header_actions or []
        wrapped = ft.Column(
            [ft.Container(content=content, padding=pad_all(18))],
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
        if hasattr(self.page, "show_dialog"):
            try:
                self.page.show_dialog(sb)
                return
            except Exception:
                pass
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
            self.show_home()
        return outline_button("Logout", icon=ICONS.LOGOUT_ROUNDED, on_click=_do, color=DANGER)

    def open_dialog(self, dlg):
        self.current_dialog = dlg
        if hasattr(self.page, "show_dialog"):
            try:
                self.page.show_dialog(dlg)
                return
            except Exception:
                pass
        if hasattr(self.page, "open"):
            try:
                self.page.open(dlg)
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
        if not getattr(self, "current_dialog", None):
            return
        dlg = self.current_dialog
        self.current_dialog = None
        if hasattr(self.page, "pop_dialog"):
            try:
                self.page.pop_dialog()
                return
            except Exception:
                pass
        if hasattr(self.page, "close"):
            try:
                self.page.close(dlg)
                return
            except Exception:
                pass
        try:
            dlg.open = False
            self.page.update()
        except Exception:
            pass

    def show_photo_dialog(self, path):
        resolved = resolve_data_path(path)
        if not resolved or not os.path.exists(resolved):
            self.snack("No photo available.", WARNING)
            return
        dlg = ft.AlertDialog(
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text("Photo", color=TEXT),
            content=safe_image(path=resolved, width=320, height=320, radius=14, fit="CONTAIN"),
            actions=[ft.TextButton("Close", on_click=lambda e: self.close_dialog())],
        )
        self.open_dialog(dlg)

    def open_external_url(self, url):
        if hasattr(self.page, "launch_url"):
            try:
                self.page.launch_url(url)
                return True
            except Exception:
                pass
        if is_android_runtime():
            try:
                import subprocess
                subprocess.Popen(["am", "start", "-a", "android.intent.action.VIEW", "-d", url])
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
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text("Camera Permission Required", color=TEXT),
            content=ft.Text(
                "StayFinder needs Camera access to verify your profile and capture room photos. "
                "Please Allow camera permission to continue safely.",
                color=MUTED,
                size=14,
            ),
            actions=[
                ft.TextButton("Deny", on_click=_deny, style=ft.ButtonStyle(color=DANGER)),
                primary_button("Allow Camera", on_click=_allow),
            ],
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
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text("Location Permission Required", color=TEXT),
            content=ft.Text(
                "StayFinder needs Location access so Google Maps can open room coordinates smoothly. "
                "Please Allow location access to proceed.",
                color=MUTED,
                size=14,
            ),
            actions=[
                ft.TextButton("Deny", on_click=_deny, style=ft.ButtonStyle(color=DANGER)),
                primary_button("Allow Location", on_click=_allow),
            ],
        )
        self.open_dialog(dlg)

    def show_home(self):
        def nav_card(icon, title, subtitle, color, on_click):
            return ft.Container(
                content=ft.Column([
                    ft.Container(
                        content=ft.Icon(icon, size=32, color=color),
                        width=60,
                        height=60,
                        bgcolor=f"#24{color.lstrip('#')}",
                        border_radius=16,
                        alignment=align_center(),
                    ),
                    ft.Text(title, size=17, weight=ft.FontWeight.BOLD, color=TEXT),
                    ft.Text(subtitle, size=13, color=MUTED),
                ], spacing=10),
                width=250,
                padding=22,
                bgcolor=SURFACE,
                border_radius=18,
                border=border_all(1, BORDER),
                ink=True,
                on_click=on_click,
            )

        cards = ft.Row([
            nav_card(ICONS.PERSON_ADD_ALT_1_ROUNDED, "User Registration", "Create a user account", PRIMARY, lambda e: self.show_register("user")),
            nav_card(ICONS.LOGIN_ROUNDED, "User Login", "Browse & book a room", ACCENT, lambda e: self.show_login("user")),
            nav_card(ICONS.ADD_BUSINESS_ROUNDED, "Owner Registration", "List your hostel/rooms", SUCCESS, lambda e: self.show_register("owner")),
            nav_card(ICONS.APARTMENT_ROUNDED, "Owner Login", "Manage rooms & bookings", WARNING, lambda e: self.show_login("owner")),
            nav_card(ICONS.ADMIN_PANEL_SETTINGS_ROUNDED, "Admin Portal", "System administration", DANGER, lambda e: self.show_login("admin")),
        ], wrap=True, spacing=20, run_spacing=20)

        content = ft.Column([
            ft.Container(height=10),
            ft.Text("Find Your Perfect Stay in Khamgaon", size=30, weight=ft.FontWeight.BOLD, color=TEXT),
            ft.Text("Verified rooms, live-verified profiles, and instant owner approvals.", size=15, color=MUTED),
            ft.Container(height=20),
            cards,
        ], spacing=6)
        self.set_body(content, [])

    def show_register(self, entity_type):
        self.reg = {}
        self.reg_entity = entity_type
        self.reg_step = 1
        self._room_photo_temp = {"path": None}
        self.render_register_step()

    def wizard_wrapper(self, title, step, total, content):
        return ft.Column(
            [card(ft.Column([
                ft.Row([
                    ft.Text(title, size=20, weight=ft.FontWeight.BOLD, color=TEXT),
                    ft.Text(f"Step {step} of {total}", size=13, color=MUTED),
                ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                ft.ProgressBar(value=step / total, color=PRIMARY, bgcolor=SURFACE_2, height=6),
                ft.Container(height=8),
                content,
            ], spacing=14), width=560)],
            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
        )

    def render_register_step(self):
        entity = self.reg_entity
        title = "User Registration" if entity == "user" else "Owner Registration"
        step = self.reg_step
        if step == 1:
            content = self.reg_step_email()
        elif step == 2:
            content = self.reg_step_mobile()
        elif step == 3:
            content = self.reg_step_credentials()
        else:
            content = self.reg_step_photo()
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
        self._otp_body_builder = body_builder
        self._otp_subject = subject
        self._otp_send_to = send_to_email
        self.snack(f"Sending OTP to {display_target} ...", ACCENT)

        def _resend_from_dialog(e):
            self.pending_otp = generate_otp()
            self.snack(f"Resending OTP to {display_target}...", ACCENT)
            threading.Thread(
                target=send_email,
                args=(send_to_email, subject, body_builder(self.pending_otp)),
                daemon=True,
            ).start()
            self.start_otp_cooldown(btn_ctrl, seconds=35)

        self.open_otp_dialog(display_target, purpose_label, on_verified, on_resend=_resend_from_dialog)
        self.start_otp_cooldown(btn_ctrl, seconds=35)

        def background_send():
            success = send_email(send_to_email, subject, body_builder(self.pending_otp))
            if success:
                self.snack("OTP sent successfully!", SUCCESS)
            else:
                self.snack("Could not send OTP. Check console for error.", DANGER)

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
                try:
                    self.page.update()
                except Exception:
                    pass

        actions = []
        if on_resend:
            actions.append(ft.TextButton("Resend OTP", on_click=on_resend, style=ft.ButtonStyle(color=ACCENT)))
        actions.append(primary_button("Verify", on_click=verify))

        dlg = ft.AlertDialog(
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text(f"Verify {purpose_label}", color=TEXT),
            content=ft.Column([
                ft.Text(f"Enter OTP sent to {display_target}", color=MUTED, size=14),
                otp_field,
                err,
            ], tight=True, width=320),
            actions=actions,
        )
        self.open_dialog(dlg)

    def reg_step_email(self):
        entity = self.reg_entity
        email_field = styled_field("Email Address")
        err = ft.Text("", color=DANGER, size=13)
        send_btn = primary_button("Send OTP")

        def cont(e):
            email = (email_field.value or "").strip()
            if "@" not in email:
                err.value = "Invalid email."
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            exists = is_user_email_exists(email) if entity == "user" else is_owner_email_exists(email)
            if exists:
                err.value = "Already registered."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            self.send_and_verify_otp(
                email,
                "StayFinder - Email Verification OTP",
                lambda otp: f"Hello,\n\nYour 4-digit verification OTP for StayFinder registration is: {otp}\n\nBest Regards,\nTeam StayFinder",
                "Email",
                email,
                lambda: [self.reg.update({"email": email}), setattr(self, "reg_step", 2), self.render_register_step()],
                btn_ctrl=send_btn,
            )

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
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            target_email = self.reg["email"]
            self.send_and_verify_otp(
                target_email,
                "StayFinder - Mobile Number Verification OTP",
                lambda otp: f"Hello,\n\nYour 4-digit Mobile Verification OTP for number {mobile} is: {otp}\n\nBest Regards,\nTeam StayFinder",
                "Mobile",
                mobile,
                lambda: [self.reg.update({"mobile": mobile}), setattr(self, "reg_step", 3), self.render_register_step()],
                btn_ctrl=send_btn,
            )

        send_btn.on_click = cont
        return ft.Column([ft.Text("Verify mobile number (OTP will be sent to your verified email):", size=14, color=TEXT), mobile_field, err, send_btn], spacing=10)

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
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            valid_pw, pw_msg = validate_strong_password(pw.value)
            if not valid_pw:
                err.value = pw_msg
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if pw.value != pw2.value:
                err.value = "Passwords do not match."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            self.reg["name"] = name_val
            self.reg["password"] = pw.value
            if entity == "user":
                self.reg["gender"] = gender_dd.value
            self.reg_step = 4
            self.render_register_step()

        fields = [name_field, pw, pw2]
        if gender_dd:
            fields.append(gender_dd)
        return ft.Column(fields + [err, primary_button("Continue", on_click=cont)], spacing=10)

    def reg_step_photo(self):
        entity = self.reg_entity
        blank_p = ensure_blank_preview_file()
        preview_img = safe_image(path=blank_p, width=320, height=220, radius=16, fit="COVER")
        android_mode = is_android_runtime() or (cv2 is None)
        hint = ft.Text(
            "Android mode: Allow Camera permission to capture/verify profile photo."
            if android_mode else "Click the button below to open live camera and capture your profile photo.",
            color=WARNING if android_mode else MUTED,
            size=14,
        )
        capture_btn = primary_button(
            "Request Camera Permission & Continue" if android_mode else "Open Live Camera & Capture",
            icon=ICONS.CAMERA_ALT_ROUNDED,
        )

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
            hint.value = "Opening Live Camera... Please look at the camera."
            hint.color = ACCENT
            try:
                self.page.update()
            except Exception:
                pass

            success = capture_live_photo(dest_path)
            if success and os.path.exists(dest_path):
                preview_img.src = dest_path
                hint.value = "Live Photo Captured Successfully! Completing registration..."
                hint.color = SUCCESS
                try:
                    self.page.update()
                except Exception:
                    pass
                time.sleep(0.8)
                self.finish_registration(dest_path)
            else:
                hint.value = "Camera capture failed or webcam not found. Please try again."
                hint.color = DANGER
                try:
                    self.page.update()
                except Exception:
                    pass

        def capture_photo(e):
            self.request_camera_permission_flow(on_granted=_after_permission)

        capture_btn.on_click = capture_photo

        return ft.Column([
            ft.Text("Final Step: Profile photo verification.", size=14, color=TEXT),
            ft.Container(content=preview_img, bgcolor="#000000", border_radius=16, alignment=align_center()),
            hint,
            ft.Row([capture_btn], alignment=ft.MainAxisAlignment.CENTER),
        ], spacing=14)

    def finish_registration(self, photo_path):
        entity, email, name, mobile, pw_hash = self.reg_entity, self.reg["email"], self.reg.get("name", "User"), self.reg["mobile"], hash_password(self.reg["password"])
        if supabase:
            try:
                if entity == "user":
                    supabase.table("users").upsert({
                        "email": email.lower(),
                        "name": name,
                        "mobile": mobile,
                        "password": pw_hash,
                        "gender": self.reg["gender"],
                        "photo_path": photo_path,
                        "role": "user",
                    }).execute()
                    threading.Thread(target=send_welcome_email, args=(email, mobile), daemon=True).start()
                    threading.Thread(target=notify_owner_on_registration, args=(email, mobile, self.reg["gender"]), daemon=True).start()
                else:
                    supabase.table("owners").upsert({
                        "email": email.lower(),
                        "mobile": mobile,
                        "password": pw_hash,
                        "photo_path": photo_path,
                    }).execute()
            except Exception as e:
                print(f"Supabase Write Error: {e}")
        auto_export_to_excel()
        self.show_success_screen("Success!", "Account created successfully.", lambda e: self.show_login(entity), "Login Now")

    def show_success_screen(self, title, subtitle, on_continue, continue_label):
        self.set_body(ft.Column([card(ft.Column([
            ft.Icon(ICONS.CHECK_CIRCLE_ROUNDED, size=64, color=SUCCESS),
            ft.Text(title, size=22, weight=ft.FontWeight.BOLD),
            ft.Text(subtitle),
            primary_button(continue_label, on_click=on_continue),
        ], horizontal_alignment=ft.CrossAxisAlignment.CENTER), width=440)], horizontal_alignment=ft.CrossAxisAlignment.CENTER))

    def show_login(self, entity_type):
        id_field, pw_field = styled_field("Username/Email"), styled_field("Password", password=True)
        err = ft.Text("", color=DANGER, size=13)

        def do_login(e):
            uid, pw = (id_field.value or "").strip(), pw_field.value or ""

            if entity_type == "admin" and uid == "admin" and pw == "admin123":
                self.session_role = "admin"
                self.show_admin_dashboard()
                return

            valid_pw, pw_msg = validate_strong_password(pw)
            if not valid_pw:
                err.value = f"Invalid login password format: {pw_msg}"
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            table_name = "users" if entity_type == "user" else "owners"
            login_success = False

            if supabase:
                try:
                    res = supabase.table(table_name).select("*").eq("email", uid.lower()).execute()
                    data_list = res.data if res and hasattr(res, "data") else []
                    if data_list:
                        data = data_list[0]
                        if data.get("password") == hash_password(pw):
                            self.session_role, self.session_email = entity_type, uid
                            login_success = True
                except Exception as e:
                    print(f"Login Error: {e}")

            if login_success:
                if entity_type == "user":
                    self.show_user_dashboard()
                else:
                    self.show_owner_dashboard()
            else:
                err.value = "Invalid credentials. Please try again."
                try:
                    self.page.update()
                except Exception:
                    pass

        self.set_body(ft.Column([card(ft.Column([
            ft.Text(f"{entity_type.upper()} LOGIN", size=20, weight=ft.FontWeight.BOLD),
            id_field,
            pw_field,
            err,
            primary_button("Login", on_click=do_login),
        ], spacing=10), width=440)], horizontal_alignment=ft.CrossAxisAlignment.CENTER), [self.home_btn()])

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

        booked = get_room_booking_stats(room_id)
        remaining = max(0, int(capacity) - booked) if str(capacity).isdigit() else 0
        owner_phone = get_owner_phone_by_email(owner_email)

        def open_google_maps(e):
            def _launch():
                map_url = f"https://www.google.com/maps/search/?api=1&query={lat},{lon}"
                if not self.open_external_url(map_url):
                    self.snack(f"Coordinates: {lat}, {lon}", WARNING)

            self.request_location_permission_flow(on_granted=_launch)

        dlg_content = ft.Column([
            safe_image(path=photo, width=320, height=200, radius=14, fit="COVER"),
            ft.Text(f"Room ID: {room_id}", size=20, weight=ft.FontWeight.BOLD, color=PRIMARY),
            ft.Divider(color=BORDER),
            ft.Text(f"💰 Rent Amount: {rent}", size=15, color=ACCENT, weight=ft.FontWeight.BOLD),
            ft.Text(f"🛡️ Safe Deposit: {safe_deposit}", size=14, color=SUCCESS, weight=ft.FontWeight.BOLD),
            ft.Text(f"📍 Address: {address}", size=14, color=TEXT),
            ft.Text(f"🏡 Village: {village} | Taluka: {taluka} | District: {district}", size=14, color=TEXT),
            ft.Text(f"🏠 Is Owner Stay at Location: {owner_living_status}", size=14, color=SUCCESS if "Yes" in owner_living_status else WARNING, weight=ft.FontWeight.W_600),
            ft.Text(f"👥 Allowed For: {allowed_for}", size=14, color=TEXT),
            ft.Text(f"🗂️ Total Seats: {capacity} | Reserved: {booked} | Vacancies: {remaining}", size=14, color=SUCCESS if remaining > 0 else DANGER, weight=ft.FontWeight.W_600),
            ft.Text(f"📐 Room Size: {size}", size=14, color=TEXT),
            ft.Text(f"⚡ Electricity Bill: Paid by {electricity}", size=14, color=TEXT),
            ft.Text(f"🧹 Cleaning Service: {cleaning} ({cleaning_cost})", size=14, color=TEXT),
            ft.Text(f"📧 Owner Contact Email: {owner_email}", size=13, color=TEXT),
            ft.Text(f"📞 Owner Mobile Number: {owner_phone}", size=13, color=SUCCESS, weight=ft.FontWeight.BOLD),
            ft.Row([
                ft.Icon(ICONS.LOCATION_ON, color=ACCENT, size=18),
                ft.TextButton("View Location in Google Maps", on_click=open_google_maps, style=ft.ButtonStyle(color=ACCENT)),
            ], spacing=4),
            ft.Divider(color=BORDER),
            ft.Text("Available Facilities:", size=16, weight=ft.FontWeight.BOLD, color=TEXT),
            ft.Row([
                amenity_icon(ICONS.WIFI_ROUNDED, "WiFi", wifi == "Yes"),
                amenity_icon(ICONS.LOCAL_PARKING_ROUNDED, "Parking", parking == "Yes"),
                amenity_icon(ICONS.VIDEOCAM_ROUNDED, "CCTV", cctv == "Yes"),
                amenity_icon(ICONS.MEDICAL_SERVICES_ROUNDED, "Medical", medical == "Yes"),
                amenity_icon(ICONS.RESTAURANT_ROUNDED, "Mess", mess == "Yes"),
                amenity_icon(ICONS.WATER_DROP_ROUNDED, "Water", water == "Yes"),
                amenity_icon(ICONS.HOT_TUB_ROUNDED, "Geyser", geyser == "Yes"),
            ], spacing=10, scroll=ft.ScrollMode.AUTO),
        ], tight=True, scroll=ft.ScrollMode.AUTO, width=340)

        dlg = ft.AlertDialog(
            modal=False,
            bgcolor=SURFACE,
            content=dlg_content,
            actions=[ft.TextButton("Close Window", on_click=lambda e: self.close_dialog())],
            actions_alignment=ft.MainAxisAlignment.END,
        )
        self.open_dialog(dlg)

    def build_room_card(self, row, trailing_controls=None):
        room_id, owner_email = row[0], row[1]
        address, village, taluka, district = row[2], row[3], row[4], row[5]
        rent, allowed_for, photo = row[8], row[22], row[23]
        capacity = int(row[14]) if str(row[14]).isdigit() else 0

        booked = get_room_booking_stats(room_id)
        remaining = max(0, capacity - booked)
        vac_color = SUCCESS if remaining > 0 else DANGER

        thumb = safe_image(path=photo, width=300, height=175, radius=14, fit="COVER")
        safe_dep_val = row[9] if len(row) > 9 and row[9] else "Deposit Info"

        info = ft.Column([
            ft.Row([
                ft.Text(f"Room {room_id}", size=17, weight=ft.FontWeight.BOLD, color=TEXT),
                chip(f"Seats: {capacity} | Vac: {remaining}", vac_color),
            ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Row([
                ft.Icon(ICONS.LOCATION_ON_ROUNDED, size=14, color=MUTED),
                ft.Text(f"{village}, {district}", size=14, color=TEXT, max_lines=1, overflow=ft.TextOverflow.ELLIPSIS),
            ], spacing=4),
            ft.Row([
                ft.Text(rent, size=15, color=ACCENT, weight=ft.FontWeight.W_600),
                chip(allowed_for, PRIMARY),
            ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            ft.Text(f"🛡️ Safe Deposit: {safe_dep_val}", size=13, color=SUCCESS, weight=ft.FontWeight.W_600),
            ft.Text("Click card to view details & map", size=12, color=PRIMARY, italic=True),
        ], spacing=6)

        card_controls = [thumb, info]
        if trailing_controls:
            card_controls.append(ft.Row(trailing_controls, spacing=8))

        return ft.Container(
            content=ft.Column(card_controls, spacing=10),
            width=330,
            padding=14,
            bgcolor=SURFACE,
            border_radius=18,
            border=border_all(1, BORDER),
            ink=True,
            on_click=lambda e: self.open_detailed_room_dialog(row),
        )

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
    def show_user_dashboard(self):
        items = [
            ("View All Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.rooms_grid_view(), padding=16)),
            ("Distance & Search", ICONS.SOCIAL_DISTANCE_ROUNDED, ft.Container(self.user_distance_view(), padding=16)),
            ("Book Room", getattr(ICONS, "BOOKMARK_ADD_ROUNDED", ICONS.BOOKMARK), ft.Container(self.user_booking_view(), padding=16)),
            ("Feedback", getattr(ICONS, "FEEDBACK_ROUNDED", ICONS.FEEDBACK), ft.Container(self.user_feedback_view(), padding=16)),
        ]
        self.set_body(ft.Column([build_tabs_section(items)], expand=True), [self.logout_btn()])

    def user_distance_view(self):
        lat_f, lon_f, rid_f = styled_field("Your Latitude"), styled_field("Your Longitude"), styled_field("Room ID")
        res = ft.Text("", size=15, color=ACCENT, weight=ft.FontWeight.BOLD)

        def calc(e):
            for r in self.read_rooms():
                if r[0] == rid_f.value.strip().upper():
                    res.value = f"Calculated Distance: {calculate_distance(lat_f.value, lon_f.value, r[6], r[7])} KM"
                    try:
                        self.page.update()
                    except Exception:
                        pass
                    return
            res.value = "Room ID not found."
            try:
                self.page.update()
            except Exception:
                pass

        return ft.Column([section_title("Calculate Distance from Hostel", ICONS.SOCIAL_DISTANCE_ROUNDED), lat_f, lon_f, rid_f, primary_button("Calculate", on_click=calc), res], spacing=12)

    def user_booking_view(self):
        name_f = styled_field("Your Full Name")

        available_room_options = []
        for r in self.read_rooms():
            r_id = r[0]
            total_cap = int(r[14]) if str(r[14]).isdigit() else 0
            booked = get_room_booking_stats(r_id)
            if total_cap - booked > 0:
                available_room_options.append(r_id)

        room_dropdown = styled_dropdown("Select Available Room ID", available_room_options, value=available_room_options[0] if available_room_options else None)
        submit_btn = primary_button("Submit Request")

        def submit(e):
            selected_rid = room_dropdown.value
            if not selected_rid:
                self.snack("Please select an available room.", DANGER)
                return

            submit_btn.disabled = True
            submit_btn.text = "Submitting..."
            try:
                self.page.update()
            except Exception:
                pass

            def process_booking():
                try:
                    if supabase:
                        supabase.table("bookings").insert({
                            "user_name": name_f.value,
                            "room_id": selected_rid.upper(),
                            "user_type": "User",
                            "timestamp": str(datetime.now()),
                            "user_email": self.session_email,
                            "status": "Pending",
                            "reason": "",
                        }).execute()
                    send_approval_request_to_owner(SENDER_EMAIL, self.session_email, name_f.value, selected_rid)
                    auto_export_to_excel()
                    self.snack("Booking Request Sent Successfully!", SUCCESS)
                except Exception:
                    self.snack("Failed to submit request.", DANGER)
                finally:
                    submit_btn.disabled = False
                    submit_btn.text = "Submit Request"
                    try:
                        self.page.update()
                    except Exception:
                        pass

            threading.Thread(target=process_booking, daemon=True).start()

        submit_btn.on_click = submit
        return ft.Column([section_title("Submit Booking Request", ICONS.BOOKMARK_ADD_ROUNDED), name_f, room_dropdown, submit_btn], spacing=12)

    def user_feedback_view(self):
        approved_rooms = []
        try:
            if supabase:
                res = supabase.table("bookings").select("room_id").eq("user_email", self.session_email.lower()).eq("status", "Approved").execute()
                data_list = res.data if res and hasattr(res, "data") else []
                for d in data_list:
                    rid = d.get("room_id", "")
                    if rid:
                        approved_rooms.append(rid.upper())
        except Exception:
            pass

        if not approved_rooms:
            return ft.Column([
                section_title("User Feedback", ICONS.FEEDBACK_ROUNDED),
                ft.Text("You can only give feedback after your room booking has been successfully completed and approved.", color=WARNING, size=15),
            ], spacing=12)

        room_id_field = styled_field("Enter Room ID Manually", hint="e.g., SF0001")
        feedback_field = styled_field("Write your feedback here...")
        err = ft.Text("", color=DANGER, size=13)
        submit_btn = primary_button("Submit Feedback")

        def submit_feedback(e):
            text = (feedback_field.value or "").strip()
            selected_room = (room_id_field.value or "").strip().upper()

            if not selected_room:
                err.value = "Please enter the Room ID manually."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if selected_room not in approved_rooms:
                err.value = "You do not have an approved booking for this Room ID."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if not text:
                err.value = "Feedback cannot be empty."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if supabase:
                try:
                    res = supabase.table("feedback").select("id").eq("user_email", self.session_email.lower()).eq("room_id", selected_room).execute()
                    data_list = res.data if res and hasattr(res, "data") else []
                    if data_list:
                        err.value = "tumhi feedback adhi ch dela aahe"
                        try:
                            self.page.update()
                        except Exception:
                            pass
                        return

                    supabase.table("feedback").insert({
                        "user_email": self.session_email,
                        "room_id": selected_room,
                        "feedback_text": text,
                        "timestamp": str(datetime.now()),
                    }).execute()
                    self.snack("Feedback submitted successfully!", SUCCESS)
                    self.show_user_dashboard()
                except Exception:
                    self.snack("Failed to submit feedback.", DANGER)

        submit_btn.on_click = submit_feedback
        return ft.Column([
            section_title("User Feedback", ICONS.FEEDBACK_ROUNDED),
            ft.Text("Type your approved booking Room ID manually below to share your experience:", color=MUTED, size=14),
            room_id_field,
            feedback_field,
            err,
            submit_btn,
        ], spacing=12)

    # ---------------- OWNER DASHBOARD ----------------
    def show_owner_dashboard(self, active_tab=0):
        def trailing(row):
            def make_delete(rid=row[0]):
                return lambda e: self.owner_delete_room(rid)

            def make_edit(r_data=row):
                return lambda e: self.start_edit_room(r_data)

            return [
                ft.IconButton(ICONS.EDIT_ROUNDED, icon_color=ACCENT, tooltip="Edit Room Details", on_click=make_edit()),
                ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Delete Room Listing", on_click=make_delete()),
            ]

        items = []
        if self.editing_room_id:
            items.append((f"Edit Room ({self.editing_room_id})", ICONS.EDIT_NOTE_ROUNDED, ft.Container(self.owner_add_room_view(), padding=16)))
        else:
            items.append(("Add New Room", ICONS.ADD_HOME_ROUNDED, ft.Container(self.owner_add_room_view(), padding=16)))

        items.extend([
            ("My Listed Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.owner_rooms_grid_view(self.session_email, trailing_fn=trailing), padding=16)),
            ("Manage Bookings", ICONS.EVENT_NOTE_ROUNDED, ft.Container(self.owner_bookings_view(), padding=16)),
            ("Feedback", getattr(ICONS, "FEEDBACK_ROUNDED", ICONS.FEEDBACK), ft.Container(self.owner_feedback_view(), padding=16)),
        ])

        if active_tab >= len(items):
            active_tab = 0

        self.set_body(ft.Column([build_tabs_section(items, initial_index=active_tab)], expand=True), [self.logout_btn()])

    def owner_feedback_view(self):
        owner_room_ids = [r[0].upper() for r in self.read_rooms() if r[1] and self.session_email and r[1].strip().lower() == self.session_email.strip().lower()]

        f_rows = []
        if supabase:
            try:
                res = supabase.table("feedback").select("*").execute()
                f_rows = res.data if res and hasattr(res, "data") else []
            except Exception:
                pass

        rows_ui = []
        for r in f_rows:
            user_email = r.get("user_email", "")
            room_id = (r.get("room_id", "")).upper()
            feedback_text = r.get("feedback_text", "")
            timestamp = r.get("timestamp", "")

            if room_id in owner_room_ids:
                rows_ui.append(
                    ft.Container(
                        content=ft.Column([
                            ft.Row([
                                ft.Text(f"User: {user_email} | Room ID: {room_id}", weight=ft.FontWeight.BOLD, color=PRIMARY, size=13),
                                ft.Text(timestamp, color=MUTED, size=11),
                            ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
                            ft.Text(feedback_text, color=TEXT, size=13),
                        ], spacing=2),
                        padding=12,
                        bgcolor=SURFACE,
                        border_radius=10,
                        border=border_all(1, BORDER),
                        margin=margin_only(bottom=8),
                    )
                )

        if not rows_ui:
            return ft.Column([
                section_title("Room Feedbacks", ICONS.FEEDBACK_ROUNDED),
                ft.Text("No feedback received for your rooms yet.", color=MUTED, size=14),
            ], spacing=12)

        return ft.Column([
            section_title("Room Feedbacks", ICONS.FEEDBACK_ROUNDED),
            ft.Text("Feedback submitted by users for your listed rooms:", color=MUTED, size=14),
            ft.Column(rows_ui, spacing=6),
        ], spacing=12)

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
        self.snack(f"Room {rid} deleted successfully.", WARNING)
        self.show_owner_dashboard(active_tab=0)

    def owner_add_room_view(self):
        is_edit = self.editing_room_id is not None
        edit_row = getattr(self, "editing_room_data", None) if is_edit else None

        def_addr = edit_row[2] if is_edit else ""
        def_vill = edit_row[3] if is_edit else ""
        def_tal = edit_row[4] if is_edit else ""
        def_dist = edit_row[5] if is_edit else ""
        def_lat = edit_row[6] if is_edit else ""
        def_lon = edit_row[7] if is_edit else ""

        def_rent = ""
        if is_edit and len(edit_row) > 8 and edit_row[8]:
            rent_raw = str(edit_row[8])
            nums = re.findall(r"\d+", rent_raw.replace(",", ""))
            def_rent = "".join(nums) if nums else rent_raw.replace("Rs.", "").replace("/-", "").strip()

        def_dep_period = "1 month"
        def_dep_amt = ""
        if is_edit and len(edit_row) > 9 and edit_row[9]:
            dep_raw = edit_row[9]
            for p_opt in ["1 month", "2 month", "6 month", "1 year"]:
                if p_opt in dep_raw:
                    def_dep_period = p_opt
                    break
            try:
                parts_sub = dep_raw.split("Rs.")
                if len(parts_sub) > 1:
                    def_dep_amt = "".join([c for c in parts_sub[1].split("/")[0] if c.isdigit()])
            except Exception:
                pass

        def_len, def_wid = "", ""
        if is_edit and len(edit_row) > 13 and "x" in str(edit_row[13]):
            parts = str(edit_row[13]).replace("Feet", "").strip().split("x")
            def_len, def_wid = parts[0].strip(), parts[1].strip()

        def_cap = edit_row[14] if is_edit else ""
        def_elec = edit_row[15] if is_edit else "Owner"
        def_clean_freq = edit_row[20] if is_edit else "Weekly"
        def_clean_cost = edit_row[21].replace("Rs.", "").replace("/-", "").strip() if is_edit else ""
        def_allowed = edit_row[22] if is_edit else "Any"
        def_owner_living = edit_row[24] if is_edit and len(edit_row) > 24 else "Yes"

        title_f = styled_field("Room Title / Name", hint="e.g., Deluxe Hostel Room", value=f"Room {self.editing_room_id}" if is_edit else "Hostel Room")
        address_f = styled_field("Address (Minimum 10 characters)", hint="Enter at least 10 chars", value=def_addr)
        village_f = styled_field("Village / Town", hint="e.g., Khamgaon", value=def_vill)
        taluka_f = styled_field("Taluka", hint="e.g., Khamgaon", value=def_tal)
        district_f = styled_field("District", hint="e.g., Buldhana", value=def_dist)

        lat = styled_field("Map Latitude GPS Coordinate", keyboard=ft.KeyboardType.NUMBER, value=def_lat)
        lon = styled_field("Map Longitude GPS Coordinate", keyboard=ft.KeyboardType.NUMBER, value=def_lon)
        rent = styled_field("Monthly Rent Amount (Rs.)", keyboard=ft.KeyboardType.NUMBER, value=def_rent)

        deposit_period_dd = styled_dropdown("Safe Deposit Duration", ["1 month", "2 month", "6 month", "1 year"], value=def_dep_period, width=160)
        deposit_amount_f = styled_field("Safe Deposit Amount (Rs.)", keyboard=ft.KeyboardType.NUMBER, hint="e.g., 5000", width=160, value=def_dep_amt)

        length_f = styled_field("Room Length (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value=def_len)
        width_f = styled_field("Room Width (ft)", keyboard=ft.KeyboardType.NUMBER, width=150, value=def_wid)
        cap = styled_field("Maximum User Capacity", keyboard=ft.KeyboardType.NUMBER, value=def_cap)
        cleaning_cost_f = styled_field("Cleaning Cost Amount (Rs.)", keyboard=ft.KeyboardType.NUMBER, value=def_clean_cost)

        cctv_sw = ft.Switch(value=(edit_row[10] == "Yes") if is_edit else False)
        parking_sw = ft.Switch(value=(edit_row[11] == "Yes") if is_edit else False)
        medical_sw = ft.Switch(value=(edit_row[12] == "Yes") if is_edit else False)
        wifi_sw = ft.Switch(value=(edit_row[16] == "Yes") if is_edit else False)
        water_sw = ft.Switch(value=(edit_row[17] == "Yes") if is_edit else False)
        mess_sw = ft.Switch(value=(edit_row[18] == "Yes") if is_edit else False)
        geyser_sw = ft.Switch(value=(edit_row[19] == "Yes") if is_edit else False)

        def switch_row(sw, label, icon):
            return ft.Row([sw, ft.Icon(icon, size=16, color=MUTED), ft.Text(label, color=TEXT, size=14)], spacing=8)

        electricity_dd = styled_dropdown("Electricity Bill Payer", ["Owner", "Renter"], value=def_elec)
        cleaning_dd = styled_dropdown("Cleaning Frequency", ["Daily", "Weekly", "Monthly"], value=def_clean_freq)
        allowed_dd = styled_dropdown("Allowed For Gender Type", ["Male", "Female", "Any"], value=def_allowed)
        owner_living_dd = styled_dropdown("Is Owner Stay at Location", ["Yes", "No"], value=def_owner_living)

        blank_p = ensure_blank_preview_file()
        self._room_photo_temp = {"path": edit_row[23] if is_edit and edit_row[23] else None}
        photo_sec = ft.Container(
            content=safe_image(path=self._room_photo_temp["path"] or blank_p, width=260, height=170, radius=14, fit="COVER")
        )

        def _after_room_cam_permission():
            if is_android_runtime() or cv2 is None:
                default_p = ensure_default_room_file()
                self._room_photo_temp["path"] = default_p
                photo_sec.content = safe_image(path=default_p, width=260, height=170, radius=14, fit="COVER")
                self.snack("Android mode: camera permission verified; default room photo attached.", WARNING)
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            rid = self.editing_room_id if is_edit else get_next_room_id()
            p = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg")
            if capture_live_photo(p):
                self._room_photo_temp["path"] = p
                photo_sec.content = safe_image(path=p, width=260, height=170, radius=14, fit="COVER")
                self.snack("Room Photo Captured Successfully via Live Camera!", SUCCESS)
                try:
                    self.page.update()
                except Exception:
                    pass
            else:
                self.snack("Live Camera Capture Failed.", DANGER)

        def select_room_photo(e):
            self.request_camera_permission_flow(on_granted=_after_room_cam_permission)

        cam_panel = primary_button("Capture Live Room Photo", icon=ICONS.CAMERA_ALT_ROUNDED, on_click=select_room_photo)
        err_msg = ft.Text("", color=DANGER, size=13)

        def cancel_edit(e):
            self.editing_room_id = None
            self.editing_room_data = None
            self.show_owner_dashboard(active_tab=0)

        def submit(e):
            addr_val = (address_f.value or "").strip()
            if not addr_val or len(addr_val) < 10:
                err_msg.value = "Address must be at least 10 characters long."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            if not village_f.value or not taluka_f.value or not district_f.value or not lat.value or not lon.value or not rent.value or not deposit_amount_f.value or not self._room_photo_temp["path"]:
                err_msg.value = "Please complete all fields and capture a room photo."
                try:
                    self.page.update()
                except Exception:
                    pass
                return

            rid = self.editing_room_id if is_edit else get_next_room_id()
            t_val = (title_f.value or f"Room {rid}").strip()
            final_path = os.path.join(ROOM_IMAGES_DIR, f"{rid}_room.jpg")

            src_resolved = resolve_data_path(self._room_photo_temp["path"])
            if src_resolved and src_resolved != final_path and os.path.exists(src_resolved):
                try:
                    shutil.copy(src_resolved, final_path)
                except Exception:
                    final_path = src_resolved

            rent_str = f"Rs. {rent.value.strip()}/-"
            safe_dep_str = f"{deposit_period_dd.value} Rs. {deposit_amount_f.value.strip()}/- (Refundable)"
            size_str = f"{length_f.value.strip()}x{width_f.value.strip()} Feet"
            cost_str = f"Rs. {cleaning_cost_f.value.strip()}/-"

            vill_val = village_f.value.strip()
            tal_val = taluka_f.value.strip()
            dist_val = district_f.value.strip()
            owner_living_val = owner_living_dd.value

            if supabase:
                try:
                    supabase.table("rooms").upsert({
                        "room_id": rid,
                        "title": t_val,
                        "owner_email": self.session_email,
                        "address": addr_val,
                        "village": vill_val,
                        "taluka": tal_val,
                        "district": dist_val,
                        "latitude": lat.value,
                        "longitude": lon.value,
                        "rent": rent_str,
                        "safe_deposit": safe_dep_str,
                        "cctv": "Yes" if cctv_sw.value else "No",
                        "parking": "Yes" if parking_sw.value else "No",
                        "medical": "Yes" if medical_sw.value else "No",
                        "size": size_str,
                        "capacity": int(cap.value) if str(cap.value).isdigit() else 1,
                        "electricity": electricity_dd.value,
                        "wifi": "Yes" if wifi_sw.value else "No",
                        "water": "Yes" if water_sw.value else "No",
                        "mess": "Yes" if mess_sw.value else "No",
                        "geyser": "Yes" if geyser_sw.value else "No",
                        "cleaning": cleaning_dd.value,
                        "cleaning_cost": cost_str,
                        "allowed_for": allowed_dd.value,
                        "photo_path": final_path,
                        "owner_living": owner_living_val,
                    }).execute()
                except Exception as e:
                    print(f"Room Write Error: {e}")

            if is_edit:
                self.snack(f"Room {rid} Updated Successfully!", SUCCESS)
            else:
                self.snack(f"Room Added Successfully! Generated ID: {rid}", SUCCESS)

            self.editing_room_id = None
            self.editing_room_data = None
            auto_export_to_excel()
            self.show_owner_dashboard(active_tab=0)

        action_buttons = [primary_button("Update Room Listing" if is_edit else "Publish Room Listing", icon=ICONS.CHECK_CIRCLE_ROUNDED, on_click=submit)]
        if is_edit:
            action_buttons.append(outline_button("Cancel Editing", on_click=cancel_edit, color=DANGER))

        return ft.Column([
            section_title("Edit Room Profile" if is_edit else "Register New Hostel Room Profile", ICONS.EDIT_NOTE_ROUNDED if is_edit else ICONS.ADD_HOME_ROUNDED),
            title_f,
            address_f,
            village_f,
            taluka_f,
            district_f,
            ft.Row([lat, lon], spacing=12, wrap=True),
            rent,
            ft.Row([deposit_period_dd, deposit_amount_f], spacing=12, wrap=True),
            ft.Row([length_f, width_f], spacing=12, wrap=True),
            cap,
            owner_living_dd,
            ft.Row([
                switch_row(cctv_sw, "CCTV Surveillance", ICONS.VIDEOCAM_ROUNDED),
                switch_row(parking_sw, "Vehicle Parking", ICONS.LOCAL_PARKING_ROUNDED),
                switch_row(medical_sw, "Medical Kit Facility", ICONS.MEDICAL_SERVICES_ROUNDED),
            ], wrap=True, spacing=16),
            ft.Row([
                switch_row(wifi_sw, "High Speed WiFi", ICONS.WIFI_ROUNDED),
                switch_row(water_sw, "24/7 Water Supply", ICONS.WATER_DROP_ROUNDED),
                switch_row(mess_sw, "Mess / Food Service", ICONS.RESTAURANT_ROUNDED),
                switch_row(geyser_sw, "Hot Water Geyser", ICONS.HOT_TUB_ROUNDED),
            ], wrap=True, spacing=16),
            electricity_dd,
            cleaning_dd,
            cleaning_cost_f,
            allowed_dd,
            ft.Divider(color=BORDER),
            cam_panel,
            photo_sec,
            err_msg,
            ft.Row(action_buttons, spacing=12, wrap=True),
        ], spacing=12)

    def owner_bookings_view(self):
        ui = ft.Column()
        b_rows = []
        if supabase:
            try:
                res = supabase.table("bookings").select("*").eq("status", "Pending").execute()
                b_rows = res.data if res and hasattr(res, "data") else []
            except Exception:
                pass

        has_pending = False
        for r in b_rows:
            has_pending = True
            b_id = r.get("id")
            user_name = r.get("user_name", "")
            room_id = r.get("room_id", "")

            def make_approve(bid=b_id):
                return lambda e: self.process_booking_action(bid, "Approved", "")

            def make_reject_dialog(bid=b_id):
                return lambda e: self.open_reject_reason_dialog(bid)

            ui.controls.append(
                ft.Container(
                    content=ft.Row([
                        ft.Text(f"User: {user_name} (Room ID: {room_id})", color=TEXT, size=14, expand=True),
                        ft.IconButton(ICONS.CHECK_CIRCLE, icon_color=SUCCESS, tooltip="Approve Booking", on_click=make_approve()),
                        ft.IconButton(ICONS.CANCEL, icon_color=DANGER, tooltip="Reject Booking", on_click=make_reject_dialog()),
                    ]),
                    padding=10,
                    bgcolor=SURFACE_2,
                    border_radius=10,
                    margin=margin_only(bottom=5),
                )
            )
        if not has_pending:
            return ft.Text("No pending booking requests.", color=MUTED, size=14)
        return ui

    def open_reject_reason_dialog(self, booking_id):
        reason_field = styled_field("Reason for Rejection", hint="e.g., Room full / Maintenance")
        err = ft.Text("", color=DANGER, size=13)

        def submit_rejection(e):
            val = reason_field.value
            if not val or not str(val).strip():
                err.value = "Please enter a reason."
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            self.close_dialog()
            self.process_booking_action(booking_id, "Rejected", str(val).strip())

        dlg = ft.AlertDialog(
            modal=True,
            bgcolor=SURFACE,
            title=ft.Text("Reject Request", color=TEXT),
            content=ft.Column([ft.Text("Enter why you are rejecting this booking:", color=MUTED, size=14), reason_field, err], tight=True, width=340),
            actions=[primary_button("Submit Rejection", on_click=submit_rejection)],
        )
        self.open_dialog(dlg)

    def process_booking_action(self, booking_id, status, reason):
        if supabase:
            try:
                res = supabase.table("bookings").select("*").eq("id", booking_id).execute()
                data_list = res.data if res and hasattr(res, "data") else []
                if data_list:
                    b_row = data_list[0]
                    supabase.table("bookings").update({"status": status, "reason": reason}).eq("id", booking_id).execute()
                    threading.Thread(
                        target=send_booking_email,
                        args=(b_row.get("user_email", ""), b_row.get("user_name", "User"), b_row.get("room_id", ""), "Confirmed" if status == "Approved" else "Rejected", reason),
                        daemon=True,
                    ).start()
            except Exception as e:
                print(f"Booking Action Error: {e}")

        auto_export_to_excel()
        self.snack(f"Booking Request {status} successfully!", SUCCESS if status == "Approved" else WARNING)
        self.show_owner_dashboard(active_tab=1)

    # ---------------- ADMIN DASHBOARD ----------------
    def show_admin_dashboard(self, active_tab=0):
        items = [
            ("Users", ICONS.PEOPLE_ROUNDED, ft.Container(self.admin_records_view("users"), padding=16)),
            ("Owners", ICONS.BUSINESS_CENTER_ROUNDED, ft.Container(self.admin_records_view("owners"), padding=16)),
            ("Manage Rooms", ICONS.MEETING_ROOM_ROUNDED, ft.Container(self.admin_rooms_view(), padding=16)),
            ("Bookings Table", ICONS.EVENT_NOTE_ROUNDED, ft.Container(self.admin_bookings_table(), padding=16)),
            ("Global Search", ICONS.SEARCH_ROUNDED, ft.Container(self.admin_search_view(), padding=16)),
        ]
        self.set_body(ft.Column([build_tabs_section(items, initial_index=active_tab)], expand=True), [self.logout_btn()])

    def admin_records_view(self, table_name):
        rows = []
        if supabase:
            try:
                res = supabase.table(table_name).select("*").execute()
                rows = res.data if res and hasattr(res, "data") else []
            except Exception:
                pass

        if not rows:
            entity_name = "User" if table_name == "users" else "Owner"
            return ft.Container(content=ft.Text(f"No {entity_name.lower()}s registered yet.", color=MUTED, size=14), padding=20)

        rows_ui = []
        for idx, r in enumerate(rows):
            email = r.get("email", "")
            mobile = r.get("mobile", "")
            photo_path = r.get("photo_path", "")

            display_str = f"{email} | {mobile} | ********"
            resolved_photo = resolve_data_path(photo_path)
            has_photo = bool(resolved_photo and os.path.exists(resolved_photo))

            def make_delete(t=table_name, target_email=email, name="User" if table_name == "users" else "Owner"):
                return lambda e: self.admin_delete_record(t, target_email, name)

            def make_view(p=photo_path):
                return lambda e: self.show_photo_dialog(p)

            rows_ui.append(
                ft.Container(
                    content=ft.Row([
                        ft.Text(f"{idx + 1}.", color=MUTED, width=26, size=14),
                        ft.Text(display_str, color=TEXT, size=13, expand=True, overflow=ft.TextOverflow.ELLIPSIS),
                        ft.IconButton(ICONS.PHOTO_CAMERA_ROUNDED, icon_color=ACCENT if has_photo else DIM, on_click=make_view(), disabled=not has_photo),
                        ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, on_click=make_delete()),
                    ]),
                    padding=10,
                    bgcolor=SURFACE_2,
                    border_radius=10,
                    margin=margin_only(bottom=8),
                )
            )
        entity_label = "User" if table_name == "users" else "Owner"
        return ft.Column([section_title(f"System Master Log: {entity_label}s Management", ICONS.PEOPLE_ROUNDED), ft.Column(rows_ui)], spacing=10)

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
        t_idx = 0 if table_name == "users" else 1
        self.show_admin_dashboard(active_tab=t_idx)

    def admin_rooms_view(self):
        def trailing(row):
            def make_delete(rid=row[0]):
                return lambda e: self.owner_delete_room(rid)

            return [ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Terminate Listing", on_click=make_delete())]

        return ft.Column([section_title("Global Rooms Database Auditing", ICONS.MEETING_ROOM_ROUNDED), self.rooms_grid_view(trailing_fn=trailing)], spacing=14)

    def admin_bookings_table(self):
        b_rows, f_rows = [], []
        if supabase:
            try:
                b_res = supabase.table("bookings").select("*").execute()
                b_rows = b_res.data if b_res and hasattr(b_res, "data") else []
                f_res = supabase.table("feedback").select("*").execute()
                f_rows = f_res.data if f_res and hasattr(f_res, "data") else []
            except Exception:
                pass

        feedback_map = {}
        for fr in f_rows:
            f_email = fr.get("user_email", "")
            f_room = fr.get("room_id", "")
            f_text = fr.get("feedback_text", "")
            if f_email and f_room:
                feedback_map[(f_email.lower(), f_room.upper())] = f_text

        rows = []
        for r in b_rows:
            booking_id = r.get("id")
            user_name = r.get("user_name", "")
            room_id = r.get("room_id", "")
            user_email = r.get("user_email", "")
            status = r.get("status", "")
            reason = r.get("reason", "")

            owner_email = ""
            if supabase:
                try:
                    rm_res = supabase.table("rooms").select("owner_email").eq("room_id", room_id).execute()
                    rm_data = rm_res.data if rm_res and hasattr(rm_res, "data") else []
                    if rm_data:
                        owner_email = rm_data[0].get("owner_email", "")
                except Exception:
                    pass

            owner_name, owner_mobile = get_owner_details_by_email(owner_email)
            _, user_mobile = get_user_details_by_email(user_email)

            owner_name_str = owner_name if owner_name else "-"
            owner_mobile_str = owner_mobile if owner_mobile else "-"
            user_mobile_str = user_mobile if user_mobile else "-"
            status_color = {"Pending": WARNING, "Approved": SUCCESS, "Rejected": DANGER}.get(status, MUTED)
            feedback_for_booking = feedback_map.get((user_email.lower(), room_id.upper()), "No Feedback Yet") if room_id and user_email else "No Feedback Yet"

            def make_delete_booking(bid=booking_id):
                return lambda e: self.admin_delete_booking_record(bid)

            rows.append(
                ft.DataRow(cells=[
                    ft.DataCell(ft.Text(room_id, color=TEXT, size=13)),
                    ft.DataCell(ft.Text(owner_name_str, color=TEXT, size=13)),
                    ft.DataCell(ft.Text(owner_mobile_str, color=MUTED, size=13)),
                    ft.DataCell(ft.Text(user_name, color=TEXT, size=13)),
                    ft.DataCell(ft.Text(user_mobile_str, color=MUTED, size=13)),
                    ft.DataCell(ft.Text(status, color=status_color, size=13, weight=ft.FontWeight.W_600)),
                    ft.DataCell(ft.Text(reason or "-", color=TEXT if status == "Rejected" else MUTED, size=13)),
                    ft.DataCell(ft.Text(feedback_for_booking, color=ACCENT, size=13)),
                    ft.DataCell(ft.IconButton(ICONS.DELETE_ROUNDED, icon_color=DANGER, tooltip="Delete Booking Record", on_click=make_delete_booking())),
                ])
            )

        if not rows:
            bookings_table_widget = ft.Text("No transaction history records in bookings log.", color=MUTED, size=14)
        else:
            dt = ft.DataTable(
                columns=[
                    ft.DataColumn(ft.Text("Room ID", size=13)),
                    ft.DataColumn(ft.Text("Owner Name", size=13)),
                    ft.DataColumn(ft.Text("Owner Mobile", size=13)),
                    ft.DataColumn(ft.Text("User Name", size=13)),
                    ft.DataColumn(ft.Text("User Mobile", size=13)),
                    ft.DataColumn(ft.Text("Booking Status", size=13)),
                    ft.DataColumn(ft.Text("Reason for Rejection", size=13)),
                    ft.DataColumn(ft.Text("User Feedback", size=13)),
                    ft.DataColumn(ft.Text("Action", size=13)),
                ],
                rows=rows,
                border=border_all(1, BORDER),
                border_radius=12,
                heading_row_color=SURFACE_2,
            )
            bookings_table_widget = ft.Row([dt], scroll=ft.ScrollMode.AUTO)

        return ft.Column([
            section_title("Global Transaction Request Table Logs", ICONS.EVENT_NOTE_ROUNDED),
            ft.Text("Swipe left/right on the table to view all columns.", color=MUTED, size=12),
            bookings_table_widget,
        ], spacing=12)

    def admin_delete_booking_record(self, booking_id):
        if supabase:
            try:
                supabase.table("bookings").delete().eq("id", booking_id).execute()
                auto_export_to_excel()
                self.snack("Booking record deleted successfully.", WARNING)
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
                try:
                    self.page.update()
                except Exception:
                    pass
                return
            found = False

            if supabase:
                try:
                    u_res = supabase.table("users").select("*").execute()
                    u_data = u_res.data if u_res and hasattr(u_res, "data") else []
                    for r in u_data:
                        line = f"{r.get('email', '')} | {r.get('mobile', '')} | {r.get('gender', '')}"
                        if q in line.lower():
                            results.controls.append(ft.Container(
                                content=ft.Row([
                                    chip("USER", SUCCESS, ICONS.PERSON_ROUNDED),
                                    ft.Text(line, color=TEXT, size=13, expand=True, overflow=ft.TextOverflow.ELLIPSIS),
                                ], spacing=10),
                                padding=12,
                                bgcolor=SURFACE_2,
                                border_radius=8,
                                margin=margin_only(bottom=6),
                            ))
                            found = True

                    o_res = supabase.table("owners").select("*").execute()
                    o_data = o_res.data if o_res and hasattr(o_res, "data") else []
                    for r in o_data:
                        line = f"{r.get('email', '')} | {r.get('mobile', '')}"
                        if q in line.lower():
                            results.controls.append(ft.Container(
                                content=ft.Row([
                                    chip("OWNER", SUCCESS, ICONS.BUSINESS_CENTER_ROUNDED),
                                    ft.Text(line, color=TEXT, size=13, expand=True, overflow=ft.TextOverflow.ELLIPSIS),
                                ], spacing=10),
                                padding=12,
                                bgcolor=SURFACE_2,
                                border_radius=8,
                                margin=margin_only(bottom=6),
                            ))
                            found = True

                    rm_res = supabase.table("rooms").select("*").execute()
                    rm_data = rm_res.data if rm_res and hasattr(rm_res, "data") else []
                    for r in rm_data:
                        line = f"{r.get('room_id', '')} | {r.get('owner_email', '')} | {r.get('village', '')} | {r.get('district', '')} | {r.get('rent', '')}"
                        if q in line.lower():
                            def make_click_room(rid=r.get("room_id", "")):
                                return lambda ev: self.handle_search_result_click("ROOM", [rid])

                            results.controls.append(ft.Container(
                                content=ft.Row([
                                    chip("ROOM", SUCCESS, ICONS.MEETING_ROOM_ROUNDED),
                                    ft.Text(line, color=TEXT, size=13, expand=True, overflow=ft.TextOverflow.ELLIPSIS),
                                ], spacing=10),
                                padding=12,
                                bgcolor=SURFACE_2,
                                border_radius=8,
                                margin=margin_only(bottom=6),
                                ink=True,
                                on_click=make_click_room(),
                            ))
                            found = True
                except Exception:
                    pass

            if not found:
                results.controls.append(ft.Text("No master system matches found for your query.", color=MUTED, size=14))
            try:
                self.page.update()
            except Exception:
                pass

        search_btn = primary_button("Search Now", icon=ICONS.SEARCH_ROUNDED, on_click=do_search)
        return ft.Column([
            section_title("Global Universal Identity & Room Engine Search", ICONS.SEARCH_ROUNDED),
            query_field,
            ft.Row([search_btn], alignment=ft.MainAxisAlignment.START),
            results,
        ], spacing=12)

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
