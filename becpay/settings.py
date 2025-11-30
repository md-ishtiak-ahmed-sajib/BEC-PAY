import os
from datetime import datetime
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

# Project paths
BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), os.pardir))
DATA_DIR = os.path.join(BASE_DIR, "data")
LOG_DIR = os.path.join(BASE_DIR, "logs")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
ASSETS_DIR = os.path.join(BASE_DIR, "assets")
QR_DIR = os.path.join(BASE_DIR, "qr_codes")
SLIPS_DIR = os.path.join(BASE_DIR, "slips")

# UI / domain settings
HALL_ROLL_LENGTH = 6
INPUT_BASENAME = "input_data"
SAFE_MODE_FLAG = False

# Assets
ICON_PATH = os.path.join(ASSETS_DIR, "BEC.ico")
# Optional premium font files for PDF slips (drop your TTFs into assets/)
PREMIUM_FONT_REGULAR = os.path.join(ASSETS_DIR, "premium_font.ttf")
PREMIUM_FONT_BOLD = os.path.join(ASSETS_DIR, "premium_font_bold.ttf")


def _detect_tz():
    try:
        return ZoneInfo("Asia/Dhaka")
    except ZoneInfoNotFoundError:
        return datetime.now().astimezone().tzinfo


LOCAL_TZ = _detect_tz()
