"""Kiểm tra nhận diện tỉnh/thành trong DIACHI (libs/tinh_tp.py).

Địa chỉ dùng ở đây lấy nguyên từ dữ liệu thật của tài khoản
``06033.BAYNT`` trên ``vnpt-his.vncare.vn`` (bệnh viện cũ của Bắc Kạn, nay
thuộc Thái Nguyên) — nơi tên tỉnh xuất hiện cả ở cấp phường/xã nên rất dễ
đọc nhầm.

Chạy: ``python test/kiem_tra_tinh.py``
"""

import os
import sys

project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if project_root not in sys.path:
    sys.path.insert(0, project_root)

from libs import tinh_tp as provinces  # noqa: E402

ADDR_NEW = "Tổ 4 , Phường Bắc Kạn, Tỉnh Thái Nguyên"
ADDR_OLD = "Tổ 5, Phường Phùng Chí Kiên, Thành Phố Bắc Kạn, Tỉnh Bắc Kạn"
ADDR_GLUED = "Phường Bắc Kạn-Tỉnh Thái Nguyên"
ADDR_MIXED = "Tổ 13, P.Sông Cầu, TP.Bắc Kạn, tỉnh Bắc Kạn, Phường Bắc Kạn, Tỉnh Thái Nguyên"
ADDR_CAOBANG = "TDP Hợp Giang 7, Phường Thục Phán, Tỉnh Cao Bằng"
ADDR_HANOI = "Số 12 Ngõ 5, Phường Dịch Vọng, Quận Cầu Giấy, Hà Nội"
ADDR_HCM = "123 Lê Lợi, Phường Bến Thành, Quận 1, TP. Hồ Chí Minh"
ADDR_BARIA = "Ấp 1, Xã An Ngãi, Huyện Long Điền, Tỉnh Bà Rịa - Vũng Tàu"

CASES = [
    # (địa chỉ, tên tỉnh chọn, mức mong đợi)
    (ADDR_NEW, "Thái Nguyên", "strict"),
    (ADDR_OLD, "Thái Nguyên", "merged"),
    (ADDR_GLUED, "Thái Nguyên", "strict"),
    (ADDR_MIXED, "Thái Nguyên", "strict"),
    (ADDR_CAOBANG, "Thái Nguyên", None),
    # Chọn tỉnh cũ: dữ liệu đã chuyển sang tỉnh mới là "merged", không phải strict.
    (ADDR_OLD, "Bắc Kạn", "strict"),
    (ADDR_NEW, "Bắc Kạn", "merged"),
    (ADDR_GLUED, "Bắc Kạn", "merged"),
    (ADDR_MIXED, "Bắc Kạn", "merged"),
    (ADDR_CAOBANG, "Bắc Kạn", None),
    # Tỉnh không sáp nhập.
    (ADDR_CAOBANG, "Cao Bằng", "strict"),
    (ADDR_CAOBANG, "Thái Nguyên", None),
    # Địa chỉ không ghi tiền tố tỉnh, chỉ có tên tỉnh ở đoạn cuối.
    (ADDR_HANOI, "Hà Nội", "strict"),
    (ADDR_HANOI, "Hồ Chí Minh", None),
    (ADDR_HCM, "Hồ Chí Minh", "strict"),
    # Tên tỉnh có dấu gạch nối, không được cắt thành hai đoạn.
    (ADDR_BARIA, "Bà Rịa - Vũng Tàu", "strict"),
    (ADDR_BARIA, "Hồ Chí Minh", "merged"),
]


def find(name: str) -> dict:
    for province in provinces.load_provinces():
        if provinces.normalize_text(province.get("name", "")) == provinces.normalize_text(name):
            return province
    raise AssertionError(f"không thấy tỉnh {name} trong tinh_tp.json")


def main() -> int:
    failures = 0
    for address, province_name, expected in CASES:
        province = find(province_name)
        got = provinces.address_match_level(address, province)
        ok = got == expected
        if not ok:
            failures += 1
        mark = "ok  " if ok else "FAIL"
        print(f"{mark} [{province_name:<18}] {str(got):<7} (mong đợi {str(expected):<7}) {address}")

    for address, expected in (
        (ADDR_NEW, "thai nguyen"),
        (ADDR_OLD, "bac kan"),
        (ADDR_GLUED, "thai nguyen"),
        (ADDR_HANOI, "ha noi"),
        (ADDR_HCM, "ho chi minh"),
        (ADDR_BARIA, "ba ria - vung tau"),
        ("Xóm 3 - Tây Sơn, Xã Yên Mạc", None),
    ):
        got = provinces.province_in_address(address)
        if got != expected:
            failures += 1
            print(f"FAIL province_in_address -> {got!r} (mong đợi {expected!r}) {address}")

    print(f"\n{len(CASES) + 7 - failures}/{len(CASES) + 7} trường hợp đạt")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
