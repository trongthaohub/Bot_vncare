"""Xuất danh sách bệnh nhân VNPTHIS HIS (``danhsachbenhnhan_ytcs``) ra Excel.

Dùng cho các host ``yte-*.vnpthis.vn`` (ví dụ ``yte-lamdong``): mỗi trang
jqGrid trả ``{"total": <số trang>, "page": n, "records": <tổng dòng>,
"rows": [...]}``. Server quét toàn bộ kết quả mỗi request nên ``rows=50000``
là tối ưu (~25 MB/trang, 28 trang cho 1.368.754 dòng).

Luồng ghi tiết kiệm RAM:

* Đăng nhập qua :func:`libs.his_login.his_login` (xử lý cả realperson lẫn
  captcha ảnh).
* Tải trang 1 rồi các trang tiếp theo tuần tự, khử trùng theo
  ``MA_BENHNHAN``, ghi nối tiếp ra CSV tạm (UTF-8-SIG).
* CSV -> XLSX bằng openpyxl ``write_only``; vượt giới hạn 1.048.575 dòng dữ
  liệu thì tách sheet ``Bệnh nhân``, ``Bệnh nhân 2``...
* XLSX > 5 MB thì nén ZIP (cùng ngưỡng với ``libs/export_excel.py``).

Bộ lọc ngày (``tungaykham``/``denngaykham``) được gửi đầy đủ theo hợp đồng
grid nhưng server HIS hiện bỏ qua — dữ liệu trả về là toàn bộ danh sách.
"""

from __future__ import annotations

import asyncio
import csv
import json
import logging
import os
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Callable
from urllib.parse import urlencode

import httpx

from .his_login import his_login, _his_base_url

logger = logging.getLogger("his.patients")

DEFAULT_PATH = "/web_his/danhsachbenhnhan_ytcs"
DEFAULT_REFERER = "/web_his/BenhNhan"
DEFAULT_ROWS = 50_000
EXCEL_MAX_ROWS = 1_048_576
KEY = "MA_BENHNHAN"
ZIP_THRESHOLD_MB = 5.0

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
    """Một trang jqGrid không dùng được (mạng/HTTP/HTML lỗi)."""


def _date_filters(
    date_option: Any, from_date: str | None, to_date: str | None
) -> dict[str, str]:
    filters: dict[str, str] = {}
    today = datetime.now()
    den = to_date or today.strftime("%d/%m/%Y")
    tu = from_date or ""
    opt = str(date_option) if date_option is not None else ""
    if not tu:
        if opt == "today":
            tu = today.strftime("%d/%m/%Y")
        elif opt in {"1", "2", "3", "4", "5", "6"}:
            # 1 -> 2021, 2 -> 2022, ..., 6 -> 2026
            tu = f"01/01/{2020 + int(opt)}"
    if tu:
        filters["tungaykham"] = tu
        filters["denngaykham"] = den
    return filters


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
    """Đăng nhập HIS và xuất danh sách bệnh nhân ra XLSX (zip nếu >5MB)."""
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

    query = _build_query(date_option, from_date, to_date)
    rows = max(1, int(rows))

    fd, csv_name = tempfile.mkstemp(
        prefix=".his-benhnhan-", suffix=".csv", dir=str(out_dir)
    )
    os.close(fd)
    csv_path = Path(csv_name)

    expected_records = 0
    total_pages = 0
    written = 0
    duplicates = 0
    partial_reason: str | None = None
    seen: set[str] = set()
    headers: list[str] = []

    try:
        async with await _grid_client(base_url, cookies) as client:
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
                                "HIS bỏ qua lọc ngày — tải toàn bộ)"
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

        tolerance = max(10, expected_records // 1000) if expected_records else 0
        missing = max(0, expected_records - written)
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
                "procedures_matched": ["danhsachbenhnhan_ytcs"],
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
            "procedures_matched": ["danhsachbenhnhan_ytcs"],
            "duplicates_skipped": duplicates,
        }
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
