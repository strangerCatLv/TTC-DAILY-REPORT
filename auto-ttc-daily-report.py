import datetime
import io
import logging
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WIB = datetime.timezone(datetime.timedelta(hours=7))

TB_URL = os.getenv("TB_URL", "https://telkomsel.solu.co.id")
TB_USERNAME = os.getenv("TB_USERNAME", "admin.pdu@gmail.com")
TB_PASSWORD = os.getenv("TB_PASSWORD", "6sYzfuqHdmsrZqpfsa7P")

DEVICE_PROFILES = [
    {"id": "3ece1520-96bb-11f1-bf07-8f54da64c4d6", "sheet_name": "RACK-01", "key": "rPDU2DeviceStatusEnergy"},
    {"id": "ae7a7010-9aaf-11f1-b63f-8f54da64c4d6", "sheet_name": "RACK-02", "key": "rPDU2DeviceStatusEnergy"},
    {"id": "195298a0-745d-11f1-944e-5565d73ed207", "sheet_name": "TEMP HUM", "key": "temp"},
    {"id": "24a7d040-96e9-11f1-b63f-8f54da64c4d6", "sheet_name": "DOOR FRONT", "key": "door_front"},
    {"id": "59fac8b0-96e9-11f1-b63f-8f54da64c4d6", "sheet_name": "DOOR BACK", "key": "door_back"},
]

MAX_WORKERS = 8

# Google Drive config (OAuth 2.0)
GOOGLE_OAUTH_CLIENT_FILE = os.getenv("GOOGLE_OAUTH_CLIENT_FILE", "credentials.json")
GOOGLE_TOKEN_FILE = os.getenv("GOOGLE_TOKEN_FILE", "token.json")
DRIVE_FOLDER_ID = os.getenv("DRIVE_FOLDER_ID", "12mycT-Ax2vf1SKNinwzK7JBcbJpz6QDs")
DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive.file"]

# Jadwal otomatis harian (WIB)
SCHEDULE_HOUR = 8
SCHEDULE_MINUTE = 30

# Threshold status
ONLINE_MAX_SECONDS = 120    # 0 detik - 2 menit = ONLINE
OFFLINE_MIN_SECONDS = 600   # > 10 menit = OFFLINE (di antaranya = GAP)

COLUMNS = [
    "Tanggal",
    "Jam cek",
    "Nama device",
    "Last telemetry",
    "Status",
    "Lama gap",
    "Tindakan",
    "Catatan",
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
logger = logging.getLogger("tb-daily-status-drive")


def login_thingsboard(base_url: str, username: str, password: str) -> str:
    url = f"{base_url.rstrip('/')}/api/auth/login"
    resp = requests.post(
        url,
        json={"username": username, "password": password},
        timeout=30,
    )
    resp.raise_for_status()
    token = resp.json().get("token")
    if not token:
        raise RuntimeError("Token JWT tidak ditemukan pada response login.")
    return token


def get_device_display_name(device_info: dict) -> str:
    dev_id_obj = device_info.get("id") or {}
    device_id = dev_id_obj.get("id", "")
    return str(device_info.get("name") or device_info.get("label") or device_id).strip()


def get_drive_service():
    creds = None
    if os.path.exists(GOOGLE_TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(GOOGLE_TOKEN_FILE, DRIVE_SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(GOOGLE_OAUTH_CLIENT_FILE):
                raise FileNotFoundError(
                    f"File OAuth client tidak ditemukan: {GOOGLE_OAUTH_CLIENT_FILE}"
                )
            flow = InstalledAppFlow.from_client_secrets_file(
                GOOGLE_OAUTH_CLIENT_FILE, DRIVE_SCOPES
            )
            creds = flow.run_local_server(port=0)
        with open(GOOGLE_TOKEN_FILE, "w", encoding="utf-8") as token_f:
            token_f.write(creds.to_json())

    return build("drive", "v3", credentials=creds, cache_discovery=False)


def get_devices_by_profile(
    base_url: str,
    token: str,
    device_profile_id: str,
    page_size: int = 100,
) -> list[dict]:
    """Mengambil seluruh device berdasarkan deviceProfileId dan mengurutkan A-Z."""
    url = f"{base_url.rstrip('/')}/api/deviceInfos/all"
    headers = {"X-Authorization": f"Bearer {token}"}

    all_devices: list[dict] = []
    page = 0

    while True:
        params = {
            "pageSize": page_size,
            "page": page,
            "sortProperty": "name",
            "sortOrder": "ASC",
            "includeCustomers": "true",
            "deviceProfileId": device_profile_id,
        }
        resp = requests.get(url, headers=headers, params=params, timeout=30)
        resp.raise_for_status()
        payload = resp.json()

        items = payload.get("data", [])
        if not items:
            break

        all_devices.extend(items)
        if not payload.get("hasNext", False) or len(items) < page_size:
            break

        page += 1

    all_devices.sort(
        key=lambda d: (get_device_display_name(d).lower(), get_device_display_name(d))
    )
    return all_devices


def fetch_latest_telemetry_time(
    base_url: str,
    token: str,
    device_id: str,
    key: str,
) -> datetime.datetime | None:
    """Mengambil timestamp terakhir (WIB) dari telemetri key tertentu."""
    url = f"{base_url.rstrip('/')}/api/plugins/telemetry/DEVICE/{device_id}/values/timeseries"
    headers = {"X-Authorization": f"Bearer {token}"}
    params = {"keys": key, "limit": 1}
    try:
        resp = requests.get(url, headers=headers, params=params, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        points = data.get(key, [])
        if points:
            ts_ms = points[0].get("ts")
            val = points[0].get("value")
            if ts_ms is not None and val is not None and str(val).strip() != "":
                return datetime.datetime.fromtimestamp(ts_ms / 1000.0, tz=WIB).replace(microsecond=0)
    except requests.RequestException as exc:
        logger.warning("Gagal mengambil telemetri %s (%s): %s", device_id, key, exc)
    return None


def format_datetime_wib(dt: datetime.datetime) -> str:
    return f"{dt.year}-{dt.month:02d}-{dt.day:02d} {dt.hour}:{dt.minute:02d}:{dt.second:02d}"


def format_duration_compact(total_seconds: int) -> str:
    total_seconds = max(0, int(total_seconds))
    if total_seconds == 0:
        return "0s"

    days, rem = divmod(total_seconds, 86400)
    hours, rem = divmod(rem, 3600)
    minutes, seconds = divmod(rem, 60)

    parts = []
    if days > 0:
        parts.append(f"{days}d")
    if hours > 0:
        parts.append(f"{hours}h")
    if minutes > 0:
        parts.append(f"{minutes}m")
    if seconds > 0:
        parts.append(f"{seconds}s")

    return " ".join(parts)


def classify_status(gap_seconds: int | None) -> str:
    if gap_seconds is None:
        return "OFFLINE"
    if gap_seconds <= ONLINE_MAX_SECONDS:
        return "ONLINE"
    if gap_seconds > OFFLINE_MIN_SECONDS:
        return "OFFLINE"
    return "GAP"


def build_row_for_device(
    device_info: dict,
    telemetry_key: str,
    check_dt: datetime.datetime,
    base_url: str,
    token: str,
) -> list:
    device_name = get_device_display_name(device_info)
    device_id = (device_info.get("id") or {}).get("id", "")

    latest_dt = fetch_latest_telemetry_time(base_url, token, device_id, telemetry_key)

    tgl_str = check_dt.strftime("%d-%m-%Y")
    jam_cek_str = f"{check_dt.hour}:{check_dt.minute:02d}:{check_dt.second:02d}"

    if latest_dt is None:
        return [tgl_str, jam_cek_str, device_name, 0, "OFFLINE", "-", "", ""]

    gap_seconds = max(0, int((check_dt - latest_dt).total_seconds()))
    status = classify_status(gap_seconds)
    last_telemetry_str = format_datetime_wib(latest_dt)
    lama_gap_str = format_duration_compact(gap_seconds)

    return [
        tgl_str,
        jam_cek_str,
        device_name,
        last_telemetry_str,
        status,
        lama_gap_str,
        "",  # Tindakan (dikosongkan)
        "",  # Catatan (dikosongkan)
    ]


def build_status_excel_bytes(sheets_data: dict[str, list[list]]) -> io.BytesIO:
    wb = Workbook()
    if wb.active:
        wb.remove(wb.active)

    header_fill = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
    header_font = Font(color="000000", bold=True)

    online_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    online_font = Font(color="006100", bold=True)

    gap_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    gap_font = Font(color="333333", bold=True)

    offline_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    offline_font = Font(color="9C0006", bold=True)

    thin_side = Side(style="thin", color="000000")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    col_widths = {
        1: 14,  # Tanggal
        2: 12,  # Jam cek
        3: 32,  # Nama device
        4: 22,  # Last telemetry
        5: 13,  # Status
        6: 20,  # Lama gap
        7: 18,  # Tindakan
        8: 22,  # Catatan
    }

    status_col_idx = COLUMNS.index("Status")

    for sheet_name, rows in sheets_data.items():
        ws = wb.create_sheet(title=sheet_name[:31])

        ws.append(COLUMNS)
        for col_idx in range(1, len(COLUMNS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        sorted_rows = sorted(rows, key=lambda r: (str(r[2]).lower(), str(r[2])))

        for row_idx, row_vals in enumerate(sorted_rows, start=2):
            ws.append(row_vals)
            status_val = str(row_vals[status_col_idx] or "").strip().upper()

            for c_idx in range(1, len(COLUMNS) + 1):
                cell = ws.cell(row=row_idx, column=c_idx)
                cell.border = border

                if c_idx == 3:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 4:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 6:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 5:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if status_val == "ONLINE":
                        cell.fill = online_fill
                        cell.font = online_font
                    elif status_val == "GAP":
                        cell.fill = gap_fill
                        cell.font = gap_font
                    elif status_val == "OFFLINE":
                        cell.fill = offline_fill
                        cell.font = offline_font
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def upload_to_drive(excel_buffer: io.BytesIO, filename: str, folder_id: str) -> str:
    service = get_drive_service()

    media = MediaIoBaseUpload(
        excel_buffer,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )

    query = f"name = '{filename}' and '{folder_id}' in parents and trashed = false"
    existing = (
        service.files()
        .list(
            q=query,
            fields="files(id, name)",
            pageSize=1,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        .execute()
        .get("files", [])
    )

    if existing:
        file_id = existing[0]["id"]
        updated = (
            service.files()
            .update(
                fileId=file_id,
                media_body=media,
                fields="id, name, webViewLink",
                supportsAllDrives=True,
            )
            .execute()
        )
        logger.info(
            "File di Drive diperbarui: %s (%s)",
            updated.get("name"),
            updated.get("webViewLink"),
        )
        return updated["id"]

    file_metadata = {"name": filename, "parents": [folder_id]}
    created = (
        service.files()
        .create(
            body=file_metadata,
            media_body=media,
            fields="id, name, webViewLink",
            supportsAllDrives=True,
        )
        .execute()
    )
    logger.info(
        "File berhasil di-upload ke Drive: %s (%s)",
        created.get("name"),
        created.get("webViewLink"),
    )
    return created["id"]


def run_daily_job(check_dt: datetime.datetime | None = None) -> None:
    if check_dt is None:
        now_wib = datetime.datetime.now(WIB)
        check_dt = now_wib.replace(hour=SCHEDULE_HOUR, minute=SCHEDULE_MINUTE, second=0, microsecond=0)

    logger.info("Memulai pengecekan status device pada %s WIB...", check_dt.strftime("%d-%m-%Y %H:%M:%S"))

    token = login_thingsboard(TB_URL, TB_USERNAME, TB_PASSWORD)
    sheets_data: dict[str, list[list]] = {}

    for p_idx, profile in enumerate(DEVICE_PROFILES, start=1):
        profile_id = profile["id"]
        sheet_name = profile["sheet_name"]
        telemetry_key = profile["key"]

        logger.info("[%d/%d] Sheet: %s | Key: %s", p_idx, len(DEVICE_PROFILES), sheet_name, telemetry_key)
        devices = get_devices_by_profile(TB_URL, token, profile_id)
        if not devices:
            logger.warning("Tidak ada device untuk profile '%s'. Sheet dibuat kosong.", sheet_name)
            sheets_data[sheet_name] = []
            continue

        profile_rows: list[list] = []
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {
                executor.submit(build_row_for_device, dev, telemetry_key, check_dt, TB_URL, token): dev
                for dev in devices
            }
            for future in as_completed(futures):
                profile_rows.append(future.result())

        sheets_data[sheet_name] = profile_rows

    filename = f"{check_dt.strftime('%d-%m-%Y')}.xlsx"
    excel_buffer = build_status_excel_bytes(sheets_data)
    logger.info("Excel selesai dibuat di memori: %s", filename)

    upload_to_drive(excel_buffer, filename, DRIVE_FOLDER_ID)


def seconds_until_next_run(hour: int = SCHEDULE_HOUR, minute: int = SCHEDULE_MINUTE) -> tuple[float, datetime.datetime]:
    now_wib = datetime.datetime.now(WIB)
    target = now_wib.replace(hour=hour, minute=minute, second=0, microsecond=0)
    if target <= now_wib:
        target += datetime.timedelta(days=1)
    return max(1.0, (target - now_wib).total_seconds()), target


def main() -> None:
    if "--run-now" in sys.argv:
        now_wib = datetime.datetime.now(WIB).replace(microsecond=0)
        run_daily_job(check_dt=now_wib)
        return

    logger.info(
        "Service Daily Status Drive dimulai. Menunggu jadwal pukul %02d:%02d WIB...",
        SCHEDULE_HOUR,
        SCHEDULE_MINUTE,
    )
    while True:
        wait_seconds, next_run_dt = seconds_until_next_run()
        logger.info(
            "Jadwal berikutnya: %s WIB (sleep %.0f detik)",
            next_run_dt.strftime("%d-%m-%Y %H:%M:%S"),
            wait_seconds,
        )
        time.sleep(wait_seconds)

        try:
            run_daily_job(check_dt=next_run_dt)
        except Exception:
            logger.exception("Gagal menjalankan job harian untuk tanggal %s", next_run_dt.strftime("%d-%m-%Y"))


if __name__ == "__main__":
    main()