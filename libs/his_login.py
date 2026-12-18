"""Đăng nhập VNPTHIS HIS (module khám bệnh ``/web_his``) dạng async cho bot.

Port từ ``-VNCare2/vnpthis_his_login.py`` nhưng trả cùng cấu trúc dict với
``libs/login.py`` để bot dùng chung một luồng:

    {success, error_kind, message, cookies, base_url, location, status_code,
     status, attempts, two_factor, captcha_image, captcha_mime}

Hai mô hình captcha, nhận diện theo **nội dung trang** ``/web_his/dangnhap``:

* **Client-side realperson** (``jquery.realperson.js``, phần lớn host như
  ``yte-lamdong``): client tự sinh mã 4 chữ A-Z, server chỉ so
  ``hash(mã + salt)`` với ``defaultRealHash``; không có ``#salt`` thì salt rỗng.
* **Captcha ảnh server-side** (``generateCaptcha`` / ``#captchaImage``, ví dụ
  ``yte-hanoi``): ảnh PNG lấy từ ``GET /web_his/generateCaptcha`` trên cùng
  phiên, thử đọc bằng ``libs/captcha_ocr.py`` (chỉ nhận khi chắc chắn); không
  đọc được thì trả ``error_kind="captcha_required"`` kèm bytes ảnh để bot gửi
  cho người dùng đọc.

Server kiểm tra captcha **trước** khi so mật khẩu nên ``FAIL_CAPTCHA`` không
tính vào 5 lần sai mật khẩu (HIS khoá sau 5 lần).
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import logging
import random
import re
from typing import Any
from urllib.parse import urlparse

import httpx

logger = logging.getLogger("his.login")

VNPTHIS_HOST_RE = re.compile(
    r"^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+vnpthis\.vn$"
)

LOGIN_PAGE_PATH = "/web_his/dangnhap"
LOGIN_POST_PATH = "/web_his/login_v2"
CAPTCHA_PATH = "/web_his/generateCaptcha"

CAPTCHA_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
CAPTCHA_LENGTH = 4

STATUS_SUCCESS = "SUCCESS"
STATUS_EXPIRED_PASSWORD = "EXPIRE_PASSWORD"
STATUS_FAIL_CAPTCHA = "FAIL_CAPTCHA"
STATUS_POLICY = "CHINHSACH"
LOCKED_TEXT = "Tài khoản đã bị khóa"
LOCKED_ATTEMPTS = 100

_BROWSER_HEADERS = {
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "vi;q=0.9",
    "Cache-Control": "no-cache",
    "Pragma": "no-cache",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/157.0.0.0 Safari/537.36"
    ),
}
_CAPTCHA_HEADERS = {
    "Accept": "image/png,image/webp;q=0.8,image/*;q=0.5,*/*;q=0.1",
    "X-Requested-With": "XMLHttpRequest",
}

_SALT_RE = re.compile(r'<[^>]*id="salt"[^>]*>(.*?)</', re.I | re.S)
_IMAGE_CAPTCHA_RE = re.compile(r"generateCaptcha|id=\"captchaImage\"", re.I)
_REALPERSON_RE = re.compile(r"jquery\.realperson\.js|realperson-regen", re.I)
_ATTEMPTS_RE = re.compile(r"!!!\s*(\d+)")
_MD5_RE = re.compile(r"^[0-9a-f]{32}$", re.I)


def is_his_url(url: str) -> bool:
    """True nếu host thuộc ``*.vnpthis.vn`` (VNPT-HIS ``/web_his``)."""
    raw = (url or "").strip().strip("'\"<>")
    if not raw:
        return False
    if "://" not in raw:
        raw = "https://" + raw
    try:
        host = (urlparse(raw).hostname or "").strip().lower().rstrip(".")
    except ValueError:
        return False
    return bool(VNPTHIS_HOST_RE.match(host))


def _his_base_url(url: str) -> str | None:
    raw = (url or "").strip().strip("'\"<>")
    if not raw:
        return None
    if "://" not in raw:
        raw = "https://" + raw
    try:
        host = (urlparse(raw).hostname or "").strip().lower().rstrip(".")
    except ValueError:
        return None
    if not VNPTHIS_HOST_RE.match(host):
        return None
    return f"https://{host}"


def _to_int32(value: int) -> int:
    value &= 0xFFFFFFFF
    return value - 0x100000000 if value >= 0x80000000 else value


def realperson_hash(text: str, salt: str = "") -> int:
    """Mô phỏng ``hash()`` của jquery.realperson.js (djb2, 32-bit như JS)."""
    current = 5381
    for char in text + salt:
        current = _to_int32(_to_int32(current) << 5) + current + ord(char)
    return current


def extract_salt(html: str) -> str:
    match = _SALT_RE.search(html)
    return match.group(1).strip() if match else ""


def uses_realperson(html: str) -> bool:
    if _IMAGE_CAPTCHA_RE.search(html):
        return False
    return bool(_REALPERSON_RE.search(html))


def make_captcha(length: int = CAPTCHA_LENGTH) -> str:
    return "".join(random.choice(CAPTCHA_ALPHABET) for _ in range(length))


def md5_hex(text: str) -> str:
    return hashlib.md5(text.encode("utf-8")).hexdigest()


def password_hash(password: str, *, is_md5: bool = False) -> str:
    if not is_md5:
        return md5_hex(password)
    value = password.strip().lower()
    if not _MD5_RE.match(value):
        raise ValueError("MD5 phải là 32 ký tự hex")
    return value


def decode_captcha_data_uri(text: str) -> tuple[str, bytes] | None:
    """``data:image/png;base64,...`` -> ``("png", bytes)``; lỗi -> ``None``."""
    text = (text or "").strip()
    if not text.startswith("data:"):
        return None
    header, _, payload = text.partition(",")
    if ";base64" not in header:
        return None
    subtype = header[5:].split(";")[0].strip().lower() or "png"
    subtype = subtype.rsplit("/", 1)[-1]
    extension = {"jpeg": "jpg", "svg+xml": "svg"}.get(subtype, subtype)
    try:
        return extension, base64.b64decode(payload, validate=False)
    except (binascii.Error, ValueError):
        return None


def _ocr_png(png: bytes) -> str:
    try:
        from . import captcha_ocr
    except Exception as exc:  # pragma: no cover
        logger.warning("Không import được captcha_ocr: %s", exc)
        return ""
    try:
        result = captcha_ocr.solve_png(png)
    except Exception as exc:
        logger.warning("OCR captcha lỗi: %s", exc)
        return ""
    if not result.confident:
        logger.info(
            "OCR captcha %r margin thấp (%.0f) — bỏ qua để hỏi tay",
            result.text,
            result.margin,
        )
        return ""
    text = (result.text or "").strip().upper()
    return text if len(text) == CAPTCHA_LENGTH else ""


def _result(
    *,
    success: bool = False,
    error_kind: str = "unexpected",
    message: str = "",
    base_url: str = "",
    cookies: dict[str, str] | None = None,
    status_code: int = 0,
    location: str = "",
    status: str = "error",
    attempts: int | None = None,
    two_factor: bool = False,
    captcha_image: bytes | None = None,
    captcha_mime: str | None = None,
) -> dict[str, Any]:
    return {
        "success": success,
        "error_kind": error_kind,
        "message": message,
        "cookies": cookies or {},
        "base_url": base_url,
        "location": location,
        "status_code": status_code,
        "status": status,
        "attempts": attempts,
        "two_factor": two_factor,
        "captcha_image": captcha_image,
        "captcha_mime": captcha_mime,
    }


def _classify(raw: str) -> tuple[str, int | None, str, str]:
    """Trả ``(status, attempts, message, error_kind)``."""
    if raw == STATUS_FAIL_CAPTCHA:
        return "captcha", None, "Sai mã kiểm tra captcha", "auth"
    if raw == STATUS_POLICY:
        return (
            "policy",
            None,
            "Tài khoản phải đồng ý điều khoản sử dụng và chính sách bảo mật",
            "auth",
        )
    if raw == STATUS_EXPIRED_PASSWORD:
        return (
            "expired_password",
            None,
            "Mật khẩu đã hết hạn, cần đổi mật khẩu trên hệ thống HIS",
            "auth",
        )
    if LOCKED_TEXT.lower() in raw.lower():
        return "locked", LOCKED_ATTEMPTS, "Tài khoản đã bị khoá", "auth"
    match = _ATTEMPTS_RE.search(raw)
    attempts = int(match.group(1)) if match else None
    if attempts is not None and attempts >= LOCKED_ATTEMPTS:
        return (
            "locked",
            attempts,
            "Tài khoản đã bị khoá (quá số lần sai mật khẩu)",
            "auth",
        )
    if attempts is not None:
        return (
            "wrong_password",
            attempts,
            f"Sai tài khoản hoặc mật khẩu (đã sai {attempts} lần, quá 5 lần sẽ bị khoá)",
            "auth",
        )
    return "error", None, raw[:300] or "Phản hồi không xác định từ máy chủ", "unexpected"


async def _fetch_captcha_image(
    client: httpx.AsyncClient, base_url: str
) -> tuple[bytes, str] | None:
    try:
        response = await client.get(base_url + CAPTCHA_PATH, headers=_CAPTCHA_HEADERS)
    except httpx.HTTPError as exc:
        logger.warning("GET captcha lỗi mạng: %s", exc)
        return None
    if response.status_code != 200:
        logger.warning("GET captcha HTTP %s", response.status_code)
        return None
    decoded = decode_captcha_data_uri(response.text)
    if not decoded:
        logger.warning("generateCaptcha trả dữ liệu lạ: %r", response.text[:80])
        return None
    extension, payload = decoded
    mime = "image/png" if extension == "png" else f"image/{extension}"
    return payload, mime


async def his_login(
    url: str,
    username: str,
    password: str,
    *,
    captcha: str | None = None,
    password_is_md5: bool = False,
    captcha_retries: int = 2,
    timeout: float = 30.0,
) -> dict[str, Any]:
    """Đăng nhập VNPTHIS HIS; trả dict cùng shape ``libs/login.py``.

    ``error_kind``:
      - ``ok``: thành công
      - ``auth``: sai tài khoản/mật khẩu/khoá/captcha sai/hết hạn/2FA — không thử lại
      - ``captcha_required``: cần người dùng đọc ảnh ``captcha_image``
      - ``network`` / ``unexpected``: lỗi tạm thời, nên thử lại
    """
    base_url = _his_base_url(url)
    if not base_url:
        return _result(
            error_kind="network",
            message="URL không phải host VNPTHIS HIS hợp lệ",
        )

    username = (username or "").strip()
    if not username or not (password or ""):
        return _result(
            error_kind="auth",
            message="Thiếu tài khoản hoặc mật khẩu",
            base_url=base_url,
        )

    try:
        secret = password_hash(password, is_md5=password_is_md5)
    except ValueError as exc:
        return _result(error_kind="auth", message=str(exc), base_url=base_url)

    try:
        async with httpx.AsyncClient(
            verify=False,
            timeout=timeout,
            trust_env=False,
            http1=True,
            http2=False,
            follow_redirects=True,
        ) as client:
            try:
                page = await client.get(
                    base_url + LOGIN_PAGE_PATH, headers=_BROWSER_HEADERS
                )
            except httpx.HTTPError as exc:
                return _result(
                    error_kind="network",
                    message=f"Không kết nối được tới máy chủ ({type(exc).__name__})",
                    base_url=base_url,
                )
            if page.status_code != 200:
                return _result(
                    error_kind="unexpected",
                    message=f"Trang đăng nhập trả HTTP {page.status_code}",
                    base_url=base_url,
                    status_code=page.status_code,
                )

            salt = extract_salt(page.text)
            client_captcha = uses_realperson(page.text)
            form_base = {"tendn": username.upper(), "matkhau": secret}
            post_headers = {
                "content-type": "application/x-www-form-urlencoded; charset=UTF-8",
                "x-requested-with": "XMLHttpRequest",
                "origin": base_url,
                "referer": base_url + LOGIN_PAGE_PATH,
                "user-agent": _BROWSER_HEADERS["User-Agent"],
            }

            async def _post(form: dict[str, str]) -> httpx.Response:
                return await client.post(
                    base_url + LOGIN_POST_PATH, data=form, headers=post_headers
                )

            async def _finish(
                raw: str, response: httpx.Response, used_captcha: str
            ) -> dict[str, Any]:
                if response.status_code >= 500:
                    if "EmptyResultDataAccessException" in response.text:
                        return _result(
                            error_kind="auth",
                            message=(
                                f"Đăng nhập thất bại: không tìm thấy tài khoản {username.upper()} "
                                "(sai tên đăng nhập, tài khoản bị khoá/ngừng hoạt động, "
                                "hoặc không thuộc cơ sở y tế này)"
                            ),
                            base_url=base_url,
                            status_code=response.status_code,
                            status="not_found",
                        )
                    return _result(
                        error_kind="unexpected",
                        message=f"Máy chủ lỗi HTTP {response.status_code}",
                        base_url=base_url,
                        status_code=response.status_code,
                    )

                if raw == STATUS_SUCCESS:
                    host = base_url.split("://", 1)[-1].split("/")[0]
                    client.cookies.set("booldangnhap", "1", domain=host, path="/")
                    cookies = {c.name: c.value for c in client.cookies.jar}
                    two_factor = cookies.get("enable2FA") == "1"
                    if two_factor:
                        return _result(
                            error_kind="auth",
                            message=(
                                "Tài khoản bật xác thực 2 lớp (2FA), "
                                "chưa hỗ trợ xuất dữ liệu tự động"
                            ),
                            base_url=base_url,
                            cookies=cookies,
                            status_code=response.status_code,
                            status="two_factor",
                            two_factor=True,
                        )
                    return _result(
                        success=True,
                        error_kind="ok",
                        message="Đăng nhập thành công",
                        base_url=base_url,
                        cookies=cookies,
                        status_code=response.status_code,
                        status="success",
                    )

                status, attempts, message, error_kind = _classify(raw)
                return _result(
                    error_kind=error_kind,
                    message=message,
                    base_url=base_url,
                    status_code=response.status_code,
                    status=status,
                    attempts=attempts,
                )

            if client_captcha:
                code = (captcha or make_captcha()).strip().upper() or make_captcha()
                form = dict(form_base)
                form["defaultReal"] = code
                form["defaultRealHash"] = str(realperson_hash(code, salt))
                try:
                    response = await _post(form)
                except httpx.HTTPError as exc:
                    return _result(
                        error_kind="network",
                        message=f"Lỗi kết nối khi đăng nhập ({type(exc).__name__})",
                        base_url=base_url,
                    )
                return await _finish(response.text.strip(), response, code)

            user_code = (captcha or "").strip().upper()
            code = user_code
            retries_left = max(0, int(captcha_retries))
            while True:
                image_bytes: bytes | None = None
                image_mime: str | None = None
                if not code:
                    fetched = await _fetch_captcha_image(client, base_url)
                    if not fetched:
                        return _result(
                            error_kind="unexpected",
                            message="Không tải được ảnh captcha từ máy chủ HIS",
                            base_url=base_url,
                        )
                    image_bytes, image_mime = fetched
                    code = _ocr_png(image_bytes)
                    if not code:
                        return _result(
                            error_kind="captcha_required",
                            message=(
                                "Host này dùng captcha ảnh — nhập 4 ký tự trong ảnh"
                            ),
                            base_url=base_url,
                            status="captcha_required",
                            captcha_image=image_bytes,
                            captcha_mime=image_mime,
                        )

                form = dict(form_base)
                form["defaultReal"] = code
                try:
                    response = await _post(form)
                except httpx.HTTPError as exc:
                    return _result(
                        error_kind="network",
                        message=f"Lỗi kết nối khi đăng nhập ({type(exc).__name__})",
                        base_url=base_url,
                    )
                raw = response.text.strip()
                if raw == STATUS_FAIL_CAPTCHA:
                    if not user_code and retries_left > 0:
                        retries_left -= 1
                        code = ""
                        continue
                    fetched = await _fetch_captcha_image(client, base_url)
                    if fetched:
                        return _result(
                            error_kind="captcha_required",
                            message="Mã captcha không đúng, nhập lại 4 ký tự trong ảnh mới",
                            base_url=base_url,
                            status="captcha_required",
                            captcha_image=fetched[0],
                            captcha_mime=fetched[1],
                        )
                    return _result(
                        error_kind="auth",
                        message="Sai mã kiểm tra captcha",
                        base_url=base_url,
                        status="captcha",
                    )
                return await _finish(raw, response, code)
    except httpx.HTTPError as exc:
        return _result(
            error_kind="network",
            message=f"Lỗi kết nối ({type(exc).__name__})",
            base_url=base_url,
        )
    except Exception as exc:
        logger.exception("Lỗi không xác định khi đăng nhập HIS")
        return _result(
            error_kind="network",
            message=f"Lỗi hạ tầng ({type(exc).__name__}): {exc}",
            base_url=base_url,
        )
