"""Хелпери для фото з Google Drive / прямих URL."""
import io
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen


def extract_drive_file_id(photo_url: str | None) -> str | None:
    if not photo_url:
        return None
    try:
        url = str(photo_url).strip()
        if "/d/" in url:
            return url.split("/d/")[1].split("/")[0]
        if "id=" in url:
            return url.split("id=")[1].split("&")[0].split("#")[0]
        return None
    except Exception:
        return None


def convert_to_google_drive_url(photo_url: str | None) -> str | None:
    """URL, який Telegram може спробувати завантажити сам."""
    if not photo_url:
        return None
    url = str(photo_url).strip()
    if not url:
        return None
    file_id = extract_drive_file_id(url)
    if file_id:
        return f"https://drive.google.com/uc?export=download&id={file_id}"
    if url.startswith("http://") or url.startswith("https://"):
        return url
    return None


def download_drive_photo_bytes(photo_url: str | None, timeout: int = 30) -> io.BytesIO | None:
    """Завантаження байтів фото (fallback, коли Telegram не тягне URL)."""
    file_id = extract_drive_file_id(photo_url)
    urls = []
    if file_id:
        urls.extend([
            f"https://drive.google.com/uc?export=download&id={file_id}",
            f"https://drive.google.com/uc?id={file_id}",
        ])
    elif photo_url and str(photo_url).startswith(("http://", "https://")):
        urls.append(str(photo_url).strip())
    else:
        return None

    for url in urls:
        try:
            req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urlopen(req, timeout=timeout) as resp:
                data = resp.read()
                content_type = (resp.headers.get("Content-Type") or "").lower()
                if "text/html" in content_type:
                    continue
                if data and len(data) > 500:
                    return io.BytesIO(data)
        except (HTTPError, URLError, TimeoutError, Exception):
            continue
    return None
