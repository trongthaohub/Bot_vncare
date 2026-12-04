"""Kiểm tra một tài khoản VnCare thuộc tỉnh/thành nào.

Đăng nhập như bot, lấy mẫu bệnh nhân (``DIACHI``) rồi đọc tên tỉnh ở cấp tỉnh
trong từng địa chỉ — dùng đúng hàm ``libs.tinh_tp`` mà luồng lọc tài khoản
theo tỉnh đang dùng, nên kết quả phản ánh đúng thứ bot sẽ báo.

Ví dụ::

    python check_province.py -u 06033.BAYNT -p 'Bay@123#' ^
        --url https://vnpt-his.vncare.vn/vnpthis --limit 20

    # kèm đối chiếu với một tỉnh cụ thể (strict / merged / không khớp)
    python check_province.py -u 06033.BAYNT -p 'Bay@123#' --province "Thái Nguyên"
"""

from __future__ import annotations

import argparse
import asyncio
import getpass
import os
import sys
from collections import Counter
from pathlib import Path
from typing import Sequence

_ROOT = Path(__file__).resolve().parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

from Controller.bvlaichau import get_patient_sample  # noqa: E402
from libs import tinh_tp as provinces  # noqa: E402

DEFAULT_URL = "https://vnpt-his.vncare.vn/vnpthis"


def token_names() -> dict[str, str]:
    """Ánh xạ tên tỉnh đã chuẩn hoá → tên hiển thị (kể cả tên tỉnh mới sau sáp nhập)."""
    mapping: dict[str, str] = {}
    for province in provinces.load_provinces():
        name = province.get("name") or ""
        for value in (name, province.get("name_with_type") or ""):
            token = provinces.province_token(value)
            if token:
                mapping.setdefault(token, name)
    for merged in provinces.MERGED_INTO.values():
        mapping.setdefault(provinces.province_token(merged), merged)
    return mapping


def find_province(name: str) -> dict | None:
    wanted = provinces.normalize_text(name)
    for province in provinces.load_provinces():
        if provinces.normalize_text(province.get("name", "")) == wanted:
            return province
    return None


async def run(args: argparse.Namespace) -> int:
    result = await get_patient_sample(args.url, args.username, args.password, limit=args.limit)
    if not result.get("success"):
        print(f"Đăng nhập/lấy dữ liệu thất bại: {result.get('error_kind')} — {result.get('message')}")
        return 2

    base_url = result.get("url") or args.url
    patients = result.get("patients") or []
    print(f"Hệ thống: {base_url}")
    print(f"Mẫu: {len(patients)} bệnh nhân (ngày {result.get('date_label') or '?'})\n")

    names = token_names()
    counts: Counter[str] = Counter()
    for index, patient in enumerate(patients, start=1):
        address = patient.get("dia_chi") or ""
        token = provinces.province_in_address(address)
        label = names.get(token, token) if token else "không đọc được tỉnh"
        counts[label] += 1
        print(f"{index:2d}. {label:<24} {address}")

    if not counts:
        print("\nKhông có bệnh nhân nào để kết luận.")
        return 1

    print("\nTổng hợp:")
    for label, count in counts.most_common():
        print(f"  {label:<24} {count}/{len(patients)}")

    top_label, top_count = counts.most_common(1)[0]
    print(f"\nKết luận: tài khoản thuộc {top_label} ({top_count}/{len(patients)} mẫu).")

    if args.show_merge:
        for label in counts:
            for province in provinces.load_provinces():
                if provinces.normalize_text(province.get("name", "")) != provinces.normalize_text(label):
                    continue
                olds = provinces.merged_old_names(province)
                if olds:
                    display = ", ".join(names.get(token, token) for token in sorted(olds))
                    print(f"  ({label} gồm cả địa giới cũ: {display})")
                break

    if args.province:
        province = find_province(args.province)
        if not province:
            print(f"\nKhông thấy tỉnh {args.province!r} trong tinh_tp.json")
            return 2
        print(f"\nĐối chiếu với {province.get('name')}:")
        levels: Counter[str] = Counter()
        for patient in patients:
            level = provinces.address_match_level(patient.get("dia_chi") or "", province)
            levels[level or "không khớp"] += 1
        for level, count in levels.most_common():
            print(f"  {level:<24} {count}/{len(patients)}")

        if levels.get("strict"):
            verdict = "khớp đúng tên tỉnh (strict)"
        elif levels.get("merged"):
            merged = provinces.MERGED_INTO.get(provinces.normalize_text(province.get("name", "")))
            verdict = f"chỉ khớp theo địa giới sau sáp nhập ({merged})"
        else:
            verdict = "KHÔNG khớp"
        print(f"  → {verdict}")

    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Kiểm tra tài khoản VnCare thuộc tỉnh/thành nào (dựa trên DIACHI của bệnh nhân)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Ví dụ:\n"
            "  python check_province.py -u 06033.BAYNT -p 'Bay@123#'\n"
            "  python check_province.py -u 06033.BAYNT -p 'Bay@123#' --province 'Thái Nguyên'\n"
        ),
    )
    parser.add_argument("-u", "--username", help="Tên đăng nhập (hoặc biến môi trường VNCARE_USERNAME)")
    parser.add_argument("-p", "--password", help="Mật khẩu (bỏ trống thì hỏi)")
    parser.add_argument("--url", default=DEFAULT_URL, help=f"URL bệnh viện (mặc định {DEFAULT_URL})")
    parser.add_argument("--limit", type=int, default=20, help="Số bệnh nhân lấy làm mẫu (mặc định 20)")
    parser.add_argument("--province", help="Đối chiếu với tỉnh này (strict / merged / không khớp)")
    parser.add_argument(
        "--show-merge",
        action="store_true",
        help="Ghi chú tỉnh nào đã sáp nhập vào tỉnh phát hiện được",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    args.username = args.username or os.environ.get("VNCARE_USERNAME")
    args.password = args.password or os.environ.get("VNCARE_PASSWORD")
    if not args.username:
        args.username = input("Tài khoản: ").strip()
    if not args.password:
        args.password = getpass.getpass("Mật khẩu: ")
    if not args.username or not args.password:
        print("LỖI: cần cả tài khoản và mật khẩu", file=sys.stderr)
        return 2
    if args.limit < 1:
        print("LỖI: --limit phải >= 1", file=sys.stderr)
        return 2

    return asyncio.run(run(args))


if __name__ == "__main__":
    raise SystemExit(main())
