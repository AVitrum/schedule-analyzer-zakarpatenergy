"""Single place for every network-related setting."""

HOST = "api-outage-zakarpat-energy.inneti.net"
API_PATH = "/api/options"
OPTION_KEY_TODAY = "pw_gpv_image_today"
OPTION_KEY_TOMORROW = "pw_gpv_image_tomorrow"
MEDIA_PREFIX = "/media/"
IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg")

USER_AGENT = "schedule-analyzer"
TIMEZONE = "Europe/Kyiv"

TIMEOUT_SECONDS = 20
JSON_MAX_BYTES = 100 * 1024
IMAGE_MAX_BYTES = 10 * 1024 * 1024
MAX_REQUESTS_PER_FLOW = 3
COOLDOWN_SECONDS = 60

SETTINGS_LAST_FETCH_KEY = "net/last_fetch_epoch"
SETTINGS_AUTO_FETCH_KEY = "net/auto_fetch"
