"""Xuất danh sách bệnh nhân VNPTHIS HIS ra Excel.

Hai chế độ:

* **Có khoảng thời gian** (``date_option``/``from_date``/``to_date``): lấy danh
  sách lượt khám từ ``layds_khamdieutri_captoachove`` theo đúng khoảng ngày,
  bổ sung hồ sơ (ngày sinh, điện thoại, địa chỉ, CMT, BHYT) qua
  ``chitietBenhNhan_ytcs`` theo từng ``MABENHNHAN``, khử trùng theo
  ``MA_KHAM_BENH``.
* **Không chọn ngày**: xuất toàn bộ danh sách bệnh nhân từ
  ``danhsachbenhnhan_ytcs`` (dedupe theo ``MA_BENHNHAN``).

Luồng ghi tiết kiệm RAM:

* Đăng nhập qua :func:`libs.his_login.his_login` (xử lý cả realperson lẫn
  captcha ảnh).
* Ghi nối tiếp ra CSV tạm (UTF-8-SIG), sau đó CSV -> XLSX bằng openpyxl
  ``write_only``; vượt giới hạn 1.048.575 dòng dữ liệu thì tách sheet
  ``Bệnh nhân``, ``Bệnh nhân 2``...
* XLSX > 5 MB thì nén ZIP (cùng ngưỡng với ``libs/export_excel.py``).
"""

from __future__ import annotations

import asyncio
import csv
import json
import logging
import os
import re
import tempfile
import time
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable
from urllib.parse import quote, urlencode

import httpx

from .his_login import his_login, _his_base_url

logger = logging.getLogger("his.patients")

DEFAULT_PATH = "/web_his/danhsachbenhnhan_ytcs"
DEFAULT_REFERER = "/web_his/BenhNhan"
VISIT_PAGE_PATH = "/web_his/ds_khamdieutri_captoachove"
VISIT_PATH = "/web_his/layds_khamdieutri_captoachove"
DETAIL_PATH = "/web_his/chitietBenhNhan_ytcs"
DEFAULT_ROWS = 50_000
EXCEL_MAX_ROWS = 1_048_576
KEY = "MA_BENHNHAN"
ZIP_THRESHOLD_MB = 5.0
DETAIL_CONCURRENCY = 8
VISIT_SEPARATOR = "```"

DEFAULT_FILTERS: dict[str, str] = {
    "hoten": "",
    "mabn": "",
    "socmt": "",
    "gioitinh": "",
    "vang_lai": "",
    "daghep": "1",
    "diachi": "",
    "sobhyt": "",
    "madangkykcb": "",
    "madv": "",
    "tieuchi": "",
    "tungaykham": "",
    "denngaykham": "",
    "cobhyt": "",
    "ngaybdtu": "",
    "ngaybdden": "",
    "thamso820390": "0",
}

VISIT_HEADERS: list[str] = [
    "MA_BENHNHAN",
    "HOTEN",
    "NGAYSINH",
    "GIOITINH",
    "DIENTHOAI",
    "DIACHI",
    "SOCMT",
    "SOBHYT",
    "NGAY_KB",
    "MA_KHAM_BENH",
    "SOPHIEUTHANHTOAN",
    "TEN_KHOA",
    "MA_ICD",
    "ICD_NGUYENNHAN",
    "TUOI",
    "DANTOC",
    "MIEN_PHI",
    "CAP_CUU",
    "TRONG_TINH",
]

_GRID_HEADERS = {
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Accept-Language": "vi-VN,vi;q=0.9",
    "X-Requested-With": "XMLHttpRequest",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/158.0.0.0 Safari/537.36"
    ),
}


class PageError(RuntimeError):
    """Một trang/API HIS không dùng được (mạng/HTTP/HTML lỗi)."""


def _parse_ddmmyyyy(value: Any) -> date | None:
    """Đọc ngày dạng dd/mm/yyyy (có thể kèm giờ) hoặc yyyy-mm-dd."""
    text = str(value or "").strip().split()[0] if str(value or "").strip() else ""
    if not text:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _resolve_date_range(
    date_option: Any, from_date: str | None, to_date: str | None
) -> tuple[date, date] | None:
    """Trả ``(từ ngày, đến ngày)`` khi có chọn thời gian, ``None`` khi xuất tất cả."""
    opt = str(date_option).strip() if date_option is not None else ""
    if not opt and not from_date and not to_date:
        return None

    today = datetime.now().date()
    start: date | None = None
    end: date | None = None

    if from_date:
        start = _parse_ddmmyyyy(from_date)
    if to_date:
        end = _parse_ddmmyyyy(to_date)

    if start is None:
        if opt == "today":
            start = today
        elif opt in {"1", "2", "3", "4", "5", "6"}:
            # 1 -> 2021, 2 -> 2022, ..., 6 -> 2026
            start = date(2020 + int(opt), 1, 1)
        elif opt.isdigit() and 2021 <= int(opt) <= 2026:
            start = date(int(opt), 1, 1)

    if start is None and end is not None:
        start = end
    if end is None:
        end = today
    if start is None:
        start = end
    if end < start:
        start, end = end, start
    return start, end


def _date_filters(
    date_option: Any, from_date: str | None, to_date: str | None
) -> dict[str, str]:
    date_range = _resolve_date_range(date_option, from_date, to_date)
    if not date_range:
        return {}
    start, end = date_range
    return {
        "tungaykham": start.strftime("%d/%m/%Y"),
        "denngaykham": end.strftime("%d/%m/%Y"),
    }


def _build_query(
    date_option: Any, from_date: str | None, to_date: str | None
) -> str:
    filters = dict(DEFAULT_FILTERS)
    filters.update(_date_filters(date_option, from_date, to_date))
    return urlencode(filters)


async def _notify(callback: Callable | None, text: str) -> None:
    if not callback:
        return
    try:
        res = callback(text)
        if asyncio.iscoroutine(res):
            await res
    except Exception:
        logger.debug("progress_callback lỗi", exc_info=True)


def _cell(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def _id_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


async def _fetch_page(
    client: httpx.AsyncClient,
    *,
    query: str,
    page: int,
    rows: int,
    retries: int = 3,
) -> dict[str, Any]:
    last: Exception | None = None
    for attempt in range(1, retries + 1):
        url = (
            f"{DEFAULT_PATH}?{query}&_search=false&nd={int(time.time() * 1000)}"
            f"&rows={rows}&page={page}&sidx=&sord=asc"
        )
        try:
            response = await client.get(url)
        except httpx.HTTPError as exc:
            last = exc
            logger.warning(
                "Trang %d lỗi mạng (%s), thử lại %d/%d",
                page,
                type(exc).__name__,
                attempt,
                retries,
            )
            await asyncio.sleep(2 * attempt)
            continue

        if response.status_code != 200:
            last = PageError(f"HTTP {response.status_code}")
            await asyncio.sleep(2 * attempt)
            continue

        try:
            payload = response.json()
        except (json.JSONDecodeError, ValueError) as exc:
            # Cookie hết hạn hoặc thiếu tham số lọc → server trả HTML.
            raise PageError(
                f"trang {page}: không phải JSON ({response.text[:120]!r}) — "
                "kiểm tra cookie/tham số"
            ) from exc

        if not isinstance(payload, dict) or "rows" not in payload:
            raise PageError(f"trang {page}: envelope lạ {str(payload)[:120]}")

        page_rows = payload.get("rows") or []
        total_pages = int(payload.get("total") or 0)
        records = int(payload.get("records") or 0)
        # Trang 1 rỗng dù server báo có dữ liệu là lỗi tạm thời, không phải hết data.
        if page == 1 and not page_rows and records > 0 and total_pages > 0:
            last = PageError(
                f"trang 1 rỗng nhưng API báo {records:,} bản ghi / {total_pages} trang"
            )
            logger.warning("%s, thử lại %d/%d", last, attempt, retries)
            await asyncio.sleep(2 * attempt)
            continue
        return payload

    raise PageError(f"trang {page}: thất bại sau {retries} lần ({last})")


async def _fetch_dvtt(client: httpx.AsyncClient, base_url: str) -> str:
    """Đọc mã đơn vị (dvtt) từ trang báo cáo khám điều trị của HIS."""
    last: Exception | None = None
    for attempt in range(1, 4):
        try:
            response = await client.get(
                VISIT_PAGE_PATH,
                headers={"Referer": f"{base_url}{DEFAULT_REFERER}"},
            )
        except httpx.HTTPError as exc:
            last = exc
            await asyncio.sleep(2 * attempt)
            continue
        if response.status_code != 200:
            last = PageError(f"trang khám điều trị HTTP {response.status_code}")
            await asyncio.sleep(2 * attempt)
            continue
        match = re.search(r'var\s+dvtt\s*=\s*["\'](\d+)["\']', response.text)
        if not match:
            match = re.search(r'dvtt\s*=\s*["\'](\d+)["\']', response.text)
        if match:
            return match.group(1)
        last = PageError("không đọc được mã đơn vị (dvtt) từ trang HIS")
        break
    raise PageError(str(last or "không lấy được dvtt"))


async def _fetch_visits(
    client: httpx.AsyncClient,
    base_url: str,
    dvtt: str,
    start: date,
    end: date,
    *,
    retries: int = 3,
) -> list[dict[str, Any]]:
    """Tải danh sách lượt khám theo khoảng ngày từ HIS."""
    arr = [
        dvtt,
        start.strftime("%Y-%m-%d"),
        end.strftime("%Y-%m-%d"),
        "0",
        "0",
        "0",
        "0",
        "200",
        "2",
        "-1",
        "-1",
    ]
    url = VISIT_PATH + "?url=" + quote(VISIT_SEPARATOR.join(arr))
    referer = f"{base_url}{VISIT_PAGE_PATH}"
    last: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            response = await client.get(url, headers={"Referer": referer})
        except httpx.HTTPError as exc:
            last = exc
            logger.warning(
                "Danh sách khám lỗi mạng (%s), thử lại %d/%d",
                type(exc).__name__,
                attempt,
                retries,
            )
            await asyncio.sleep(2 * attempt)
            continue

        if response.status_code != 200:
            last = PageError(f"danh sách khám HTTP {response.status_code}")
            if response.status_code >= 500:
                await asyncio.sleep(2 * attempt)
                continue
            break

        try:
            payload = response.json()
        except (json.JSONDecodeError, ValueError) as exc:
            last = PageError(
                f"danh sách khám trả về không phải JSON ({response.text[:120]!r})"
            )
            await asyncio.sleep(2 * attempt)
            continue

        if isinstance(payload, dict):
            rows = payload.get("rows") or []
        elif isinstance(payload, list):
            rows = payload
        else:
            last = PageError(f"danh sách khám sai định dạng: {str(payload)[:120]}")
            await asyncio.sleep(2 * attempt)
            continue
        return [row for row in rows if isinstance(row, dict)]

    raise PageError(f"không tải được danh sách khám ({last})")


async def _fetch_patient_detail(
    client: httpx.AsyncClient,
    base_url: str,
    mabn: str,
    *,
    retries: int = 2,
) -> dict[str, Any] | None:
    """Lấy hồ sơ chi tiết một bệnh nhân theo mã bệnh nhân."""
    url = (
        DETAIL_PATH
        + "?url="
        + quote(VISIT_SEPARATOR.join([mabn, "", "0"]))
    )
    referer = f"{base_url}{DEFAULT_REFERER}"
    for attempt in range(1, retries + 1):
        try:
            response = await client.get(url, headers={"Referer": referer})
        except httpx.HTTPError:
            if attempt < retries:
                await asyncio.sleep(attempt)
                continue
            return None

        if response.status_code == 200:
            try:
                payload = response.json()
            except (json.JSONDecodeError, ValueError):
                return None
            if isinstance(payload, dict):
                return payload
            if isinstance(payload, list) and payload and isinstance(payload[0], dict):
                return payload[0]
            return None

        if response.status_code >= 500 and attempt < retries:
            await asyncio.sleep(attempt)
            continue
        return None
    return None


def _build_visit_record(
    visit: dict[str, Any], detail: dict[str, Any]
) -> dict[str, Any]:
    """Ghép một lượt khám với hồ sơ bệnh nhân thành dòng xuất Excel."""
    gender = _clean_text(visit.get("GIOITINH"))
    if not gender:
        g = _clean_text(detail.get("GIOI_TINH"))
        if g == "1":
            gender = "Nam"
        elif g == "0":
            gender = "Nữ"
        else:
            gender = g

    return {
        "MA_BENHNHAN": (
            _id_text(visit.get("MABENHNHAN"))
            or _id_text(detail.get("MA_BENH_NHAN"))
        ),
        "HOTEN": _clean_text(detail.get("TEN_BENH_NHAN"))
        or _clean_text(visit.get("TEN_BENH_NHAN")),
        "NGAYSINH": _clean_text(detail.get("NGAY_SINH"))
        or _clean_text(visit.get("NGAY_SINH")),
        "GIOITINH": gender,
        "DIENTHOAI": _clean_text(detail.get("SO_DIEN_THOAI")),
        "DIACHI": _clean_text(detail.get("DIA_CHI"))
        or _clean_text(visit.get("DIA_CHI")),
        "SOCMT": _clean_text(detail.get("CMT_BENHNHAN")),
        "SOBHYT": _clean_text(detail.get("SOTHE_BHYT"))
        or _clean_text(visit.get("SO_THE_BHYT")),
        "NGAY_KB": _clean_text(visit.get("NGAY_KB")),
        "MA_KHAM_BENH": _clean_text(visit.get("MA_KHAM_BENH")),
        "SOPHIEUTHANHTOAN": _clean_text(visit.get("SOPHIEUTHANHTOAN")),
        "TEN_KHOA": _clean_text(visit.get("TEN_KHOA")),
        "MA_ICD": _clean_text(visit.get("MA_ICD")),
        "ICD_NGUYENNHAN": _clean_text(visit.get("ICD_NGUYENNHAN")),
        "TUOI": _cell(visit.get("TUOI")),
        "DANTOC": _clean_text(visit.get("DANTOC"))
        or _clean_text(detail.get("TEN_DANTOC")),
        "MIEN_PHI": _cell(visit.get("MIEN_PHI")),
        "CAP_CUU": _cell(visit.get("CAP_CUU")),
        "TRONG_TINH": _clean_text(visit.get("TRONG_TINH")),
    }


def _csv_to_xlsx(
    csv_path: Path,
    xlsx_path: Path,
    *,
    max_rows_per_sheet: int = EXCEL_MAX_ROWS - 1,
) -> int:
    """Đọc CSV theo dòng, ghi XLSX streaming; tách sheet khi vượt giới hạn Excel."""
    from openpyxl import Workbook

    workbook = Workbook(write_only=True)
    sheet = None
    sheet_index = 0
    header: list[str] | None = None
    written = 0

    def _new_sheet() -> Any:
        nonlocal sheet, sheet_index
        sheet_index += 1
        title = "Bệnh nhân" if sheet_index == 1 else f"Bệnh nhân {sheet_index}"
        ws = workbook.create_sheet(title=title[:31])
        ws.freeze_panes = "A2"
        if header is not None:
            ws.append(header)
        return ws

    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        header = next(reader, None)
        if not header:
            raise ValueError("CSV rỗng, không có tiêu đề cột")
        sheet = _new_sheet()
        rows_in_sheet = 0
        for row in reader:
            if rows_in_sheet >= max_rows_per_sheet:
                sheet = _new_sheet()
                rows_in_sheet = 0
            sheet.append([cell if cell != "" else None for cell in row])
            rows_in_sheet += 1
            written += 1
            if written % 100_000 == 0:
                logger.info("Đã ghi %s dòng vào XLSX...", f"{written:,}")

    workbook.save(xlsx_path)
    return written


async def _grid_client(base_url: str, cookies: dict[str, str]) -> httpx.AsyncClient:
    timeout = httpx.Timeout(120.0, connect=30.0, read=300.0, write=30.0, pool=30.0)
    return httpx.AsyncClient(
        base_url=base_url,
        cookies=cookies,
        headers={**_GRID_HEADERS, "Referer": f"{base_url}{DEFAULT_REFERER}"},
        verify=False,
        trust_env=False,
        http1=True,
        http2=False,
        follow_redirects=True,
        timeout=timeout,
    )


async def _finalize_csv_to_response(
    csv_path: Path,
    out_dir: Path,
    hospital_name: str,
    *,
    written: int,
    headers: list[str],
    expected_records: int,
    duplicates: int,
    procedures: list[str],
    partial_reason: str | None,
    progress_callback: Callable | None,
) -> dict[str, Any]:
    """Chuyển CSV tạm thành XLSX (zip nếu >5MB) và trả dict kết quả cho bot."""
    tolerance = max(10, expected_records // 1000) if expected_records else 0
    missing = max(0, expected_records - written - duplicates)
    if partial_reason is None and expected_records and missing > tolerance:
        partial_reason = "api_short"

    await _notify(
        progress_callback,
        (
            f"📊 Đã tải <b>{written:,}</b> dòng — đang tạo file Excel "
            "(streaming, vui lòng chờ)..."
        ),
    )

    filename_base = f"[{hospital_name}][{written}]"
    xlsx_name = f"{filename_base}.xlsx"
    xlsx_path = out_dir / xlsx_name

    await asyncio.to_thread(_csv_to_xlsx, csv_path, xlsx_path)
    xlsx_size = os.path.getsize(xlsx_path)

    if xlsx_size > ZIP_THRESHOLD_MB * 1024 * 1024:
        zip_name = f"{filename_base}.zip"
        zip_path = out_dir / zip_name

        def _make_zip() -> None:
            with zipfile.ZipFile(
                zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6
            ) as zf:
                zf.write(xlsx_path, arcname=xlsx_name)

        await asyncio.to_thread(_make_zip)
        zip_size = os.path.getsize(zip_path)
        return {
            "success": True,
            "file_path": str(zip_path),
            "raw_file_path": str(xlsx_path),
            "filename": zip_name,
            "is_zip": True,
            "original_size": xlsx_size,
            "file_size": zip_size,
            "count": written,
            "headers": headers,
            "total_records": written,
            "partial": partial_reason is not None,
            "partial_reason": partial_reason,
            "expected_records": expected_records,
            "missing_records": missing if partial_reason else 0,
            "procedures_matched": procedures,
            "duplicates_skipped": duplicates,
        }

    return {
        "success": True,
        "file_path": str(xlsx_path),
        "raw_file_path": str(xlsx_path),
        "filename": xlsx_name,
        "is_zip": False,
        "original_size": xlsx_size,
        "file_size": xlsx_size,
        "count": written,
        "headers": headers,
        "total_records": written,
        "partial": partial_reason is not None,
        "partial_reason": partial_reason,
        "expected_records": expected_records,
        "missing_records": missing if partial_reason else 0,
        "procedures_matched": procedures,
        "duplicates_skipped": duplicates,
    }


async def export_his_patients_excel(
    url: str,
    username: str,
    password: str,
    *,
    hospital_name: str = "his",
    date_option: Any = None,
    from_date: str | None = None,
    to_date: str | None = None,
    output_dir: str = ".",
    fetch_all: bool = True,
    progress_callback: Callable | None = None,
    stop_requested: Callable[[], bool] | None = None,
    max_pages: int | None = None,
    rows: int = DEFAULT_ROWS,
    captcha: str | None = None,
    login_result: dict | None = None,
) -> dict[str, Any]:
    """Đăng nhập HIS và xuất danh sách bệnh nhân ra XLSX (zip nếu >5MB).

    Khi truyền ``date_option``/``from_date``/``to_date`` (hoặc ở chế độ bot
    luôn chọn ngày), dữ liệu được lọc đúng theo khoảng thời gian khám.
    Không có thông tin ngày thì xuất toàn bộ danh sách bệnh nhân.
    """
    base_url = _his_base_url(url)
    if not base_url:
        return {
            "success": False,
            "error_kind": "network",
            "message": "URL không phải host VNPTHIS HIS hợp lệ",
        }

    if not login_result or not login_result.get("success"):
        login_result = await his_login(url, username, password, captcha=captcha)
    if not login_result.get("success"):
        return {
            "success": False,
            "error_kind": login_result.get("error_kind", "unexpected"),
            "message": login_result.get("message", "Đăng nhập thất bại"),
            "captcha_image": login_result.get("captcha_image"),
            "captcha_mime": login_result.get("captcha_mime"),
        }

    cookies = login_result.get("cookies") or {}
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    date_range = _resolve_date_range(date_option, from_date, to_date)
    rows = max(1, int(rows))

    fd, csv_name = tempfile.mkstemp(
        prefix=".his-benhnhan-", suffix=".csv", dir=str(out_dir)
    )
    os.close(fd)
    csv_path = Path(csv_name)

    expected_records = 0
    written = 0
    duplicates = 0
    partial_reason: str | None = None
    headers: list[str] = []

    try:
        async with await _grid_client(base_url, cookies) as client:
            if date_range is not None:
                start_date, end_date = date_range
                try:
                    dvtt = await _fetch_dvtt(client, base_url)
                    await _notify(
                        progress_callback,
                        (
                            f"📅 HIS: đang tải danh sách khám "
                            f"<b>{start_date.strftime('%d/%m/%Y')}</b> → "
                            f"<b>{end_date.strftime('%d/%m/%Y')}</b>..."
                        ),
                    )
                    visits = await _fetch_visits(
                        client, base_url, dvtt, start_date, end_date
                    )
                except PageError as exc:
                    logger.warning("Lỗi tải danh sách khám HIS: %s", exc)
                    return {
                        "success": False,
                        "error_kind": "network",
                        "message": f"Không tải được danh sách khám HIS: {exc}",
                        "count": 0,
                        "headers": VISIT_HEADERS,
                        "total_records": 0,
                        "procedures_matched": [],
                    }

                if not visits:
                    return {
                        "success": False,
                        "error_kind": "empty",
                        "message": (
                            "Không có lượt khám nào trong khoảng thời gian "
                            f"{start_date.strftime('%d/%m/%Y')} - "
                            f"{end_date.strftime('%d/%m/%Y')}."
                        ),
                        "count": 0,
                        "headers": VISIT_HEADERS,
                        "total_records": 0,
                        "procedures_matched": [],
                    }

                if stop_requested and stop_requested():
                    return {
                        "success": False,
                        "error_kind": "stopped",
                        "message": "Đã dừng theo yêu cầu.",
                        "count": 0,
                        "headers": VISIT_HEADERS,
                        "total_records": 0,
                        "procedures_matched": [],
                    }

                expected_records = len(visits)
                unique_visits: list[dict[str, Any]] = []
                seen_visits: set[str] = set()
                for visit in visits:
                    visit_key = _id_text(visit.get("MA_KHAM_BENH"))
                    if not visit_key:
                        visit_key = "|".join(
                            [
                                _id_text(visit.get("MABENHNHAN")),
                                _clean_text(visit.get("NGAY_KB")),
                            ]
                        )
                    if visit_key in seen_visits:
                        duplicates += 1
                        continue
                    seen_visits.add(visit_key)
                    unique_visits.append(visit)

                patient_ids = list(
                    dict.fromkeys(
                        _id_text(v.get("MABENHNHAN"))
                        for v in unique_visits
                        if _id_text(v.get("MABENHNHAN"))
                    )
                )
                details: dict[str, dict[str, Any]] = {}
                if patient_ids:
                    await _notify(
                        progress_callback,
                        (
                            f"👤 Đã có <b>{len(unique_visits):,}</b> lượt khám / "
                            f"<b>{len(patient_ids):,}</b> bệnh nhân — "
                            "đang bổ sung hồ sơ (ngày sinh, điện thoại, địa chỉ)..."
                        ),
                    )
                    sem = asyncio.Semaphore(DETAIL_CONCURRENCY)
                    done = 0

                    async def _load_detail(mabn: str) -> None:
                        nonlocal done
                        async with sem:
                            info = await _fetch_patient_detail(
                                client, base_url, mabn
                            )
                        if info:
                            details[mabn] = info
                        done += 1
                        if done % 500 == 0 and done < len(patient_ids):
                            await _notify(
                                progress_callback,
                                (
                                    "👤 Đang bổ sung hồ sơ bệnh nhân: "
                                    f"<b>{done:,}/{len(patient_ids):,}</b>"
                                ),
                            )

                    await asyncio.gather(*(_load_detail(m) for m in patient_ids))

                headers = list(VISIT_HEADERS)
                with csv_path.open(
                    "w", newline="", encoding="utf-8-sig"
                ) as handle:
                    writer = csv.writer(handle)
                    writer.writerow(headers)
                    for visit in unique_visits:
                        mabn_key = _id_text(visit.get("MABENHNHAN"))
                        record = _build_visit_record(
                            visit, details.get(mabn_key) or {}
                        )
                        writer.writerow([_cell(record.get(col)) for col in headers])
                        written += 1
                partial_reason = "user_stop" if (
                    stop_requested and stop_requested()
                ) else None

                if written <= 0:
                    return {
                        "success": False,
                        "message": (
                            "Không có dữ liệu bệnh nhân trong khoảng thời gian "
                            "đã chọn."
                        ),
                        "count": 0,
                        "headers": headers,
                        "total_records": 0,
                        "procedures_matched": [],
                    }

                return await _finalize_csv_to_response(
                    csv_path,
                    out_dir,
                    hospital_name,
                    written=written,
                    headers=headers,
                    expected_records=expected_records,
                    duplicates=duplicates,
                    procedures=["layds_khamdieutri_captoachove", "chitietBenhNhan_ytcs"],
                    partial_reason=partial_reason,
                    progress_callback=progress_callback,
                )

            # Không chọn thời gian → xuất toàn bộ danh sách bệnh nhân YTCS.
            query = _build_query(None, None, None)
            total_pages = 0
            seen: set[str] = set()
            with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                page = 1
                while True:
                    if max_pages and page > max_pages:
                        if total_pages and page <= total_pages:
                            partial_reason = "page_limit"
                        break
                    if stop_requested and stop_requested():
                        partial_reason = "user_stop"
                        break

                    page_started = time.perf_counter()
                    try:
                        payload = await _fetch_page(
                            client, query=query, page=page, rows=rows
                        )
                    except PageError as exc:
                        logger.warning("Lỗi tải trang %d: %s", page, exc)
                        partial_reason = "api_error"
                        break

                    payload_rows = payload.get("rows") or []
                    if page == 1:
                        total_pages = int(payload.get("total") or 0)
                        expected_records = int(payload.get("records") or 0)
                        if payload_rows and isinstance(payload_rows[0], dict):
                            headers = list(payload_rows[0].keys())
                            writer.writerow(headers)
                        await _notify(
                            progress_callback,
                            (
                                f"📥 HIS báo <b>{expected_records:,}</b> bản ghi / "
                                f"<b>{total_pages}</b> trang "
                                f"(ước tính ~{total_pages * 50 / 60:.0f} phút; "
                                "đang tải toàn bộ danh sách)"
                            ),
                        )
                    elif not payload_rows:
                        break

                    if not headers and payload_rows and isinstance(payload_rows[0], dict):
                        headers = list(payload_rows[0].keys())
                        writer.writerow(headers)
                    if not headers:
                        break

                    kept = 0
                    for row in payload_rows:
                        if not isinstance(row, dict):
                            continue
                        key = str(row.get(KEY) or "")
                        if key:
                            if key in seen:
                                duplicates += 1
                                continue
                            seen.add(key)
                        writer.writerow([_cell(row.get(col)) for col in headers])
                        kept += 1
                    handle.flush()
                    written += kept

                    elapsed = time.perf_counter() - page_started
                    remaining = (
                        max(0, min(total_pages, max_pages or total_pages) - page)
                        if total_pages
                        else 0
                    )
                    await _notify(
                        progress_callback,
                        (
                            f"📥 Trang <b>{page}/{total_pages or '?'}</b>: "
                            f"{len(payload_rows):,} dòng "
                            f"(+{kept:,}, tổng <b>{written:,}</b>) | {elapsed:.0f}s"
                            + (
                                f" | còn ~{remaining * elapsed / 60:.0f} phút"
                                if remaining and elapsed
                                else ""
                            )
                        ),
                    )

                    if total_pages and page >= total_pages:
                        break
                    if not fetch_all:
                        break
                    if not payload_rows:
                        break
                    page += 1

        if written <= 0:
            return {
                "success": False,
                "message": (
                    "Không có dữ liệu bệnh nhân từ HIS (danh sách rỗng hoặc phiên "
                    "không có quyền xem danh sách bệnh nhân)."
                ),
                "count": 0,
                "headers": headers,
                "total_records": 0,
                "procedures_matched": [],
            }

        return await _finalize_csv_to_response(
            csv_path,
            out_dir,
            hospital_name,
            written=written,
            headers=headers,
            expected_records=expected_records,
            duplicates=duplicates,
            procedures=["danhsachbenhnhan_ytcs"],
            partial_reason=partial_reason,
            progress_callback=progress_callback,
        )
    finally:
        csv_path.unlink(missing_ok=True)


async def get_his_patient_sample(
    url: str,
    username: str,
    password: str,
    limit: int = 5,
) -> dict[str, Any]:
    """Lấy mẫu bệnh nhân HIS để luồng lọc tỉnh kiểm tra ``DIACHI``."""
    base_url = _his_base_url(url)
    if not base_url:
        return {
            "success": False,
            "error_kind": "network",
            "message": "URL không phải host VNPTHIS HIS hợp lệ",
            "url": url,
            "patients": [],
        }

    login_result = await his_login(url, username, password)
    if not login_result.get("success"):
        return {
            "success": False,
            "error_kind": login_result.get("error_kind", "unexpected"),
            "message": login_result.get("message", "Đăng nhập thất bại"),
            "url": base_url,
            "patients": [],
        }

    query = _build_query(None, None, None)
    try:
        async with await _grid_client(
            base_url, login_result.get("cookies") or {}
        ) as client:
            payload = await _fetch_page(
                client, query=query, page=1, rows=max(1, int(limit))
            )
    except Exception as exc:
        logger.warning("Lấy mẫu bệnh nhân HIS lỗi: %s", exc)
        return {
            "success": False,
            "error_kind": "network",
            "message": str(exc),
            "url": base_url,
            "patients": [],
        }

    rows = [r for r in (payload.get("rows") or []) if isinstance(r, dict)]
    if not rows:
        return {
            "success": False,
            "error_kind": "unexpected",
            "message": "HIS trả danh sách bệnh nhân rỗng",
            "url": base_url,
            "patients": [],
        }

    patients = [
        {
            "raw": row,
            "dia_chi": str(row.get("DIACHI") or "").strip(),
            "ma_bn": str(row.get("MA_BENHNHAN") or ""),
            "ten_bn": str(row.get("HOTEN") or ""),
            "gioi_tinh": str(row.get("GIOITINH") or ""),
            "ngay_sinh": str(row.get("NGAYSINHNK") or row.get("NGAYSINH") or ""),
        }
        for row in rows[: max(1, int(limit))]
    ]
    return {
        "success": True,
        "error_kind": "ok",
        "message": "OK",
        "url": base_url,
        "date_label": "HIS",
        "patients": patients,
        "login_result": login_result,
    }
