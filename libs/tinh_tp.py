"""Đọc danh sách tỉnh/thành và ánh xạ sang bệnh viện VnCare tương ứng."""

import json
import pathlib
import re
import unicodedata

_ROOT = pathlib.Path(__file__).resolve().parent.parent
_PROVINCES_PATH = _ROOT / "tinh_tp.json"
_HOSPITALS_PATH = _ROOT / "hospitals.json"

# Luôn quét thêm 2 hệ thống dùng chung (chứa tài khoản của nhiều bệnh viện/tỉnh).
SHARED_HOSPITAL_DOMAINS = ("vnpt-his.vncare.vn", "bvdakhoa.vncare.vn")

# Tỉnh có tên không khớp tên bệnh viện trong hospitals.json.
PROVINCE_ALIASES = {
    "thua thien hue": ("hue",),
}

# --- Tỉnh CŨ → tỉnh MỚI (sáp nhập 01/07/2025) ---
# tinh_tp.json là danh sách 63 tỉnh trước sáp nhập, nhưng dữ liệu bệnh nhân
# trên VnCare đã ghi DIACHI theo tên tỉnh mới (ví dụ bệnh nhân Ninh Thuận
# thành "Tỉnh Khánh Hòa", Đắk Nông thành "Tỉnh Lâm Đồng"). Bảng này để vẫn
# lọc được khi người dùng chọn tỉnh cũ: địa chỉ khớp tên cũ (dữ liệu chưa
# chuyển) hoặc tên tỉnh mới chứa tỉnh đó (dữ liệu đã chuyển).
# address_match_level đọc bảng theo CẢ HAI CHIỀU (xem merged_old_names): chọn
# tỉnh mới vẫn lọc được bệnh nhân còn ghi tên tỉnh cũ.
MERGED_INTO = {
    # Miền Bắc
    "ha giang": "Tuyên Quang",
    "tuyen quang": "Tuyên Quang",
    "yen bai": "Lào Cai",
    "lao cai": "Lào Cai",
    "bac kan": "Thái Nguyên",
    "thai nguyen": "Thái Nguyên",
    "vinh phuc": "Phú Thọ",
    "hoa binh": "Phú Thọ",
    "phu tho": "Phú Thọ",
    "bac giang": "Bắc Ninh",
    "bac ninh": "Bắc Ninh",
    "thai binh": "Hưng Yên",
    "hung yen": "Hưng Yên",
    "hai duong": "Hải Phòng",
    "hai phong": "Hải Phòng",
    "ha nam": "Ninh Bình",
    "nam dinh": "Ninh Bình",
    "ninh binh": "Ninh Bình",
    # Miền Trung
    "quang binh": "Quảng Trị",
    "quang tri": "Quảng Trị",
    "quang nam": "Đà Nẵng",
    "da nang": "Đà Nẵng",
    "kon tum": "Quảng Ngãi",
    "quang ngai": "Quảng Ngãi",
    "binh dinh": "Gia Lai",
    "gia lai": "Gia Lai",
    "ninh thuan": "Khánh Hòa",
    "khanh hoa": "Khánh Hòa",
    "dak nong": "Lâm Đồng",
    "binh thuan": "Lâm Đồng",
    "lam dong": "Lâm Đồng",
    "phu yen": "Đắk Lắk",
    "dak lak": "Đắk Lắk",
    # Miền Nam
    "binh duong": "Hồ Chí Minh",
    "ba ria - vung tau": "Hồ Chí Minh",
    "ho chi minh": "Hồ Chí Minh",
    "binh phuoc": "Đồng Nai",
    "dong nai": "Đồng Nai",
    "long an": "Tây Ninh",
    "tay ninh": "Tây Ninh",
    "soc trang": "Cần Thơ",
    "hau giang": "Cần Thơ",
    "can tho": "Cần Thơ",
    "ben tre": "Vĩnh Long",
    "tra vinh": "Vĩnh Long",
    "vinh long": "Vĩnh Long",
    "tien giang": "Đồng Tháp",
    "dong thap": "Đồng Tháp",
    "kien giang": "An Giang",
    "an giang": "An Giang",
    "bac lieu": "Cà Mau",
    "ca mau": "Cà Mau",
    # Thành phố trực thuộc TW
    "thua thien hue": "Huế",
    "hue": "Huế",
    "ha noi": "Hà Nội",
}

_SPECIAL_CHARS = str.maketrans({"đ": "d", "Đ": "D"})


def normalize_text(value: str) -> str:
    """Bỏ dấu tiếng Việt, lowercase, gộp khoảng trắng."""
    if not value:
        return ""
    text = str(value).translate(_SPECIAL_CHARS)
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return " ".join(text.lower().split())


def _compact(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", normalize_text(value))


def load_provinces() -> list[dict]:
    """Trả về danh sách tỉnh/thành, sắp xếp theo tên."""
    with _PROVINCES_PATH.open(encoding="utf-8") as f:
        data = json.load(f)
    provinces = [dict(info, code=str(code)) for code, info in data.items()]
    provinces.sort(key=lambda p: normalize_text(p.get("name", "")))
    return provinces


def find_province(code: str) -> dict | None:
    for p in load_provinces():
        if p.get("code") == str(code):
            return p
    return None


def load_hospitals() -> list[dict]:
    with _HOSPITALS_PATH.open(encoding="utf-8") as f:
        return json.load(f).get("hospitals", [])


def _hospital_core(name: str) -> str:
    core = _compact(name)
    for prefix in ("staging", "benhvien", "bv"):
        if core.startswith(prefix) and len(core) > len(prefix):
            core = core[len(prefix):]
    return core


def province_hospitals(province: dict) -> list[dict]:
    """Trả về bệnh viện của tỉnh + các hệ thống dùng chung (VNPT-HIS, BVDAKHOA)."""
    hospitals = load_hospitals()
    province_name = normalize_text(province.get("name", ""))
    targets = {
        _compact(province.get("name", "")),
        _compact(province.get("name_with_type", "")),
        _compact(province.get("slug", "")),
    }
    for prefix in ("tinh", "thanhpho"):
        targets.discard(prefix)
    for alias in PROVINCE_ALIASES.get(province_name, ()):
        targets.add(_compact(alias))
    targets.discard("")

    matched: list[dict] = []
    seen: set[str] = set()

    def _add(h: dict) -> None:
        domain = (h.get("domain") or "").lower()
        if domain and domain not in seen:
            seen.add(domain)
            matched.append(h)

    for h in hospitals:
        core = _hospital_core(h.get("name", ""))
        if not core:
            continue
        for t in targets:
            if core == t or (len(t) >= 5 and t in core) or (len(core) >= 5 and core in t):
                _add(h)
                break

    for h in hospitals:
        if (h.get("domain") or "").lower() in SHARED_HOSPITAL_DOMAINS:
            _add(h)

    return matched


def province_strict_names(province: dict) -> set[str]:
    """Tên tỉnh đúng như người dùng đã chọn (chưa tính tỉnh mới sau sáp nhập)."""
    name = normalize_text(province.get("name", ""))
    names = {name, normalize_text(province.get("name_with_type", ""))}
    for n in list(names):
        for prefix in ("tinh ", "thanh pho ", "tp. ", "tp "):
            if n.startswith(prefix):
                names.add(n[len(prefix):])
    names.update(normalize_text(a) for a in PROVINCE_ALIASES.get(name, ()))
    names.discard("")
    return names


def province_search_names(province: dict) -> set[str]:
    """Các tên tỉnh có thể xuất hiện trong DIACHI (tên cũ, tên mới sau sáp nhập)."""
    names = province_strict_names(province)
    merged = MERGED_INTO.get(normalize_text(province.get("name", "")))
    if merged:
        names.add(normalize_text(merged))
    return names


# Tiền tố cấp tỉnh/thành phố trực thuộc TW. "TP." đứng một mình thường là
# thành phố thuộc tỉnh (vd "TP.Bắc Kạn" nằm trong tỉnh Thái Nguyên) nên chỉ
# được tính khi nó là đoạn cuối của địa chỉ.
_PROVINCE_PREFIXES = ("tinh ", "thanh pho ")
_CITY_PREFIXES = ("tp. ", "tp ")

# Tách đoạn địa chỉ theo dấu phẩy/chấm phẩy, và tách cả trường hợp dính liền
# kiểu "Phường Bắc Kạn-Tỉnh Thái Nguyên".
_SEGMENT_SPLIT_RE = re.compile(r"[,;]|\s*-\s*(?=(?:tinh|thanh pho|tp\.?)\s)")

_KNOWN_TOKENS: set[str] | None = None


def _strip_province_prefix(text: str) -> str:
    for prefix in _PROVINCE_PREFIXES + _CITY_PREFIXES:
        if text.startswith(prefix):
            return text[len(prefix):].strip()
    return text


def province_token(value: str) -> str:
    """Tên tỉnh đã chuẩn hoá, bỏ dấu và bỏ tiền tố.

    ``"Tỉnh Thái Nguyên"`` → ``"thai nguyen"``. Dùng để so khớp tên tỉnh đọc
    được từ DIACHI với danh mục tỉnh.
    """
    return _strip_province_prefix(normalize_text(value))


def _known_province_tokens() -> set[str]:
    """Mọi tên tỉnh/thành ở cấp tỉnh, đã bỏ dấu và bỏ tiền tố."""
    global _KNOWN_TOKENS
    if _KNOWN_TOKENS is not None:
        return _KNOWN_TOKENS

    values: list[str] = list(MERGED_INTO.values())
    for province in load_provinces():
        values.append(province.get("name", ""))
        values.append(province.get("name_with_type", ""))
    for aliases in PROVINCE_ALIASES.values():
        values.extend(aliases)

    tokens = {_strip_province_prefix(normalize_text(value)) for value in values}
    tokens.discard("")
    _KNOWN_TOKENS = tokens
    return tokens


def province_in_address(address: str) -> str | None:
    """Tên tỉnh/thành ở cấp tỉnh có trong DIACHI, hoặc None.

    Địa chỉ Việt Nam ghi tỉnh ở cuối, nhưng tên tỉnh còn xuất hiện ở cấp
    quận/phường (vd "Phường Bắc Kạn, Tỉnh Thái Nguyên"). Vì vậy chỉ lấy đoạn
    cấp tỉnh **cuối cùng**: đoạn có tiền tố "Tỉnh/Thành phố" (hoặc "TP." khi
    đứng cuối), hay đoạn cuối trùng đúng tên một tỉnh.
    """
    addr = normalize_text(address)
    if not addr:
        return None

    segments = [part.strip() for part in _SEGMENT_SPLIT_RE.split(addr) if part.strip()]
    found: str | None = None
    last = len(segments) - 1

    for index, segment in enumerate(segments):
        name = segment
        stripped = False
        for prefix in _PROVINCE_PREFIXES:
            if name.startswith(prefix):
                name = name[len(prefix):].strip()
                stripped = True
                break
        if not stripped and index == last:
            for prefix in _CITY_PREFIXES:
                if name.startswith(prefix):
                    name = name[len(prefix):].strip()
                    stripped = True
                    break

        if stripped:
            found = name or None
        elif index == last and name in _known_province_tokens():
            found = name

    return found


def merged_old_names(province: dict) -> set[str]:
    """Tên các tỉnh CŨ đã sáp nhập vào tỉnh đang chọn (chiều ngược MERGED_INTO).

    Dùng khi người dùng chọn tỉnh MỚI: dữ liệu bệnh nhân chưa chuyển vẫn ghi
    tên tỉnh cũ, vẫn phải lọc ra được. Chọn tỉnh CŨ (đã bị sáp nhập) thì trả
    về rỗng — chiều đó do ``province_search_names`` lo.
    """
    name = normalize_text(province.get("name", ""))
    target = normalize_text(MERGED_INTO.get(name) or name)
    if target != name:
        return set()
    olds = {
        normalize_text(old)
        for old, new in MERGED_INTO.items()
        if normalize_text(new) == target
    }
    olds.discard(target)
    olds.discard("")
    return olds


def address_match_level(address: str, province: dict) -> str | None:
    """"strict" | "merged" | None.

    - strict: DIACHI ghi đúng tên tỉnh người dùng chọn.
    - merged: DIACHI ghi tên tỉnh KHÁC nhưng cùng địa giới sau sáp nhập
      01/07/2025 — chọn tỉnh cũ mà dữ liệu đã chuyển sang tỉnh mới (Bắc Kạn →
      Thái Nguyên), hoặc chọn tỉnh mới mà dữ liệu còn tên tỉnh cũ.
    """
    found = province_in_address(address)
    if not found:
        return None

    strict = province_strict_names(province)
    if found in strict:
        return "strict"

    merged = (province_search_names(province) - strict) | merged_old_names(province)
    if found in merged:
        return "merged"
    return None


def address_matches_province(address: str, province: dict) -> bool:
    """True nếu chuỗi địa chỉ (DIACHI) chứa tên tỉnh/thành đã chọn.

    Chấp nhận cả tên tỉnh cũ (dữ liệu chưa chuyển) và tên tỉnh mới sau sáp
    nhập 01/07/2025 (xem MERGED_INTO).
    """
    return address_match_level(address, province) is not None
