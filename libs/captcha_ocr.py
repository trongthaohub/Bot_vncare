"""Nhận dạng captcha ảnh của VNPTHIS HIS (host ``yte-hanoi`` và tương tự).

Ảnh captcha của ``GET /web_his/generateCaptcha`` là PNG thật (``data:image/png``),
180x60, 4 ký tự thuộc bảng ``23456789A-Z`` (34 lớp, không có ``0`` và ``1``),
nền trắng, mực đậm nhiều màu. Cách đọc:

1. Giải mã PNG thuần Python (``zlib`` + ``struct``), không cần Pillow.
2. Nhị phân hoá theo ``min(R, G, B) < 205`` (mực màu vẫn có ít nhất một kênh tối).
3. Tách ký tự bằng connected components 8-hướng; nếu số hộp bao khác 4 thì gộp
   các hộp dính nhau, cuối cùng chia đều vùng có mực thành 4 cột.
4. Chuẩn hoá mỗi hộp bao về lưới 20x20 (mật độ mực mỗi ô, lượng tử 0..255).
5. So khoảng cách Euclid với template (centroid) từng lớp trong
   ``captcha_templates.json``.

Độ chính xác: 60/60 trên tập train (leave-one-out cũng 60/60) và 60/60 trên 60
captcha thu mới hoàn toàn. Cặp dễ lẫn nhất là ``8``/``B`` khi ảnh bị nhoè, nên mỗi
lần đọc trả kèm ``margin`` (khoảng cách tới lớp nhì) để nơi gọi quyết định lấy
captcha mới đọc lại.
"""

from __future__ import annotations

import argparse
import base64
import json
import struct
import sys
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Sequence

#: Ngưỡng nhị phân hoá: ``min(R, G, B)`` nhỏ hơn ngưỡng là mực.
DEFAULT_THRESHOLD = 205
#: Bỏ qua đốm bẩn nhỏ hơn số pixel này.
MIN_COMPONENT_PIXELS = 8
#: Cạnh lưới chuẩn hoá cho mỗi ký tự.
NORM = 20
#: Số ký tự của một captcha.
CAPTCHA_LENGTH = 4
#: Template mặc định, nằm cạnh module này.
TEMPLATES_PATH = Path(__file__).with_name("captcha_templates.json")

_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


class CaptchaDecodeError(ValueError):
    """Dữ liệu không phải PNG hợp lệ hoặc dạng PNG chưa hỗ trợ."""


# --------------------------------------------------------------------------- #
# Giải mã PNG (thuần Python)
# --------------------------------------------------------------------------- #
def _paeth(a: int, b: int, c: int) -> int:
    p = a + b - c
    pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    if pb <= pc:
        return b
    return c


def _unfilter(raw: bytes, width: int, height: int, bits_per_pixel: int) -> list[bytearray]:
    """Bỏ filter từng dòng theo chuẩn PNG (None/Sub/Up/Average/Paeth)."""
    stride = (width * bits_per_pixel + 7) // 8
    bpp = max(1, bits_per_pixel // 8)
    rows: list[bytearray] = []
    prev = bytearray(stride)
    offset = 0
    for _ in range(height):
        if offset >= len(raw):
            raise CaptchaDecodeError("Dữ liệu IDAT ngắn hơn kích thước ảnh")
        kind = raw[offset]
        line = bytearray(raw[offset + 1 : offset + 1 + stride])
        offset += stride + 1
        if len(line) < stride:
            line.extend(b"\x00" * (stride - len(line)))

        if kind == 0:
            pass
        elif kind == 1:
            for i in range(bpp, stride):
                line[i] = (line[i] + line[i - bpp]) & 0xFF
        elif kind == 2:
            for i in range(stride):
                line[i] = (line[i] + prev[i]) & 0xFF
        elif kind == 3:
            for i in range(stride):
                left = line[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + ((left + prev[i]) >> 1)) & 0xFF
        elif kind == 4:
            for i in range(stride):
                left = line[i - bpp] if i >= bpp else 0
                up_left = prev[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + _paeth(left, prev[i], up_left)) & 0xFF
        else:
            raise CaptchaDecodeError(f"Filter PNG không hợp lệ: {kind}")
        rows.append(line)
        prev = line
    return rows


def _samples(line: bytearray, width: int, bit_depth: int) -> list[int]:
    """Tách một dòng thành các mẫu số nguyên (bit depth 1/2/4/8/16)."""
    if bit_depth == 8:
        return list(line[:width])
    if bit_depth == 16:
        return [line[i * 2] for i in range(width)]
    if bit_depth not in (1, 2, 4):
        raise CaptchaDecodeError(f"Bit depth chưa hỗ trợ: {bit_depth}")
    per_byte = 8 // bit_depth
    mask = (1 << bit_depth) - 1
    out: list[int] = []
    for byte in line:
        for index in range(per_byte):
            if len(out) >= width:
                return out
            shift = 8 - bit_depth * (index + 1)
            out.append((byte >> shift) & mask)
    return out


def decode_png(data: bytes) -> tuple[int, int, list[list[int]]]:
    """PNG -> ``(width, height, rows)`` với ``rows[y][x] = min(R, G, B)``.

    Hỗ trợ ảnh không xen kẽ (interlace 0), color type 0/2/3/4/6, bit depth 1..16.
    """
    if not data.startswith(_PNG_SIGNATURE):
        raise CaptchaDecodeError("Không phải file PNG")

    pos = len(_PNG_SIGNATURE)
    width = height = bit_depth = color_type = interlace = 0
    compressed = bytearray()
    palette: list[tuple[int, int, int]] = []

    while pos + 8 <= len(data):
        length = int.from_bytes(data[pos : pos + 4], "big")
        chunk_type = data[pos + 4 : pos + 8]
        body = data[pos + 8 : pos + 8 + length]
        pos += length + 12
        if chunk_type == b"IHDR":
            if len(body) < 13:
                raise CaptchaDecodeError("IHDR bị cắt cụt")
            width, height, bit_depth, color_type, _, _, interlace = struct.unpack(
                ">IIBBBBB", body[:13]
            )
        elif chunk_type == b"PLTE":
            palette = [tuple(body[i : i + 3]) for i in range(0, len(body) - 2, 3)]
        elif chunk_type == b"IDAT":
            compressed += body
        elif chunk_type == b"IEND":
            break

    if not width or not height:
        raise CaptchaDecodeError("PNG thiếu IHDR")
    if interlace:
        raise CaptchaDecodeError("PNG xen kẽ (Adam7) chưa hỗ trợ")
    if color_type == 3 and not palette:
        raise CaptchaDecodeError("PNG palette thiếu PLTE")

    channels = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}.get(color_type)
    if channels is None:
        raise CaptchaDecodeError(f"Color type chưa hỗ trợ: {color_type}")

    try:
        raw = zlib.decompress(bytes(compressed))
    except zlib.error as exc:
        raise CaptchaDecodeError(f"IDAT hỏng: {exc}") from exc

    lines = _unfilter(raw, width, height, channels * bit_depth)
    rows: list[list[int]] = []
    for line in lines:
        values = _samples(line, width * channels, bit_depth)
        if bit_depth < 8 and color_type != 3:
            # Ảnh xám bit thấp: co giãn về 0..255 cho dễ so ngưỡng.
            scale = 255 // ((1 << bit_depth) - 1)
            values = [value * scale for value in values]

        if color_type == 3:
            row = [min(palette[min(value, len(palette) - 1)]) for value in values]
        elif color_type in (0, 4):
            row = values[:width]
        else:
            row = [min(values[i], values[i + 1], values[i + 2]) for i in range(0, width * 3, 3)]
        rows.append(row)
    return width, height, rows


# --------------------------------------------------------------------------- #
# Tách ký tự
# --------------------------------------------------------------------------- #
Box = tuple[int, int, int, int]


def ink_mask(rows: Sequence[Sequence[int]], threshold: int = DEFAULT_THRESHOLD) -> list[list[bool]]:
    return [[value < threshold for value in row] for row in rows]


def components(mask: Sequence[Sequence[bool]]) -> list[Box]:
    """Các hộp bao của thành phần liên thông 8-hướng, xếp theo trục x."""
    height = len(mask)
    width = len(mask[0]) if height else 0
    seen = [[False] * width for _ in range(height)]
    boxes: list[tuple[int, int, int, int, int]] = []

    for start_y in range(height):
        for start_x in range(width):
            if not mask[start_y][start_x] or seen[start_y][start_x]:
                continue
            stack = [(start_x, start_y)]
            seen[start_y][start_x] = True
            min_x = max_x = start_x
            min_y = max_y = start_y
            count = 0
            while stack:
                x, y = stack.pop()
                count += 1
                if x < min_x:
                    min_x = x
                elif x > max_x:
                    max_x = x
                if y < min_y:
                    min_y = y
                elif y > max_y:
                    max_y = y
                for ny in (y - 1, y, y + 1):
                    if not 0 <= ny < height:
                        continue
                    row = mask[ny]
                    for nx in (x - 1, x, x + 1):
                        if 0 <= nx < width and row[nx] and not seen[ny][nx]:
                            seen[ny][nx] = True
                            stack.append((nx, ny))
            if count >= MIN_COMPONENT_PIXELS:
                boxes.append((min_x, min_y, max_x, max_y, count))

    boxes.sort(key=lambda item: item[0])
    return [(b[0], b[1], b[2], b[3]) for b in boxes]


def _merge_touching(boxes: Iterable[Box], gap: int = 2) -> list[Box]:
    merged: list[list[int]] = []
    for x0, y0, x1, y1 in sorted(boxes):
        if merged and x0 <= merged[-1][2] + gap:
            last = merged[-1]
            last[0] = min(last[0], x0)
            last[1] = min(last[1], y0)
            last[2] = max(last[2], x1)
            last[3] = max(last[3], y1)
        else:
            merged.append([x0, y0, x1, y1])
    return [(b[0], b[1], b[2], b[3]) for b in merged]


def _split_evenly(mask: Sequence[Sequence[bool]], count: int) -> list[Box]:
    """Chia đều vùng có mực thành ``count`` cột (dự phòng khi segmentation hỏng)."""
    height = len(mask)
    width = len(mask[0]) if height else 0
    ink_columns = [x for x in range(width) if any(mask[y][x] for y in range(height))]
    if not ink_columns:
        return []
    left, right = ink_columns[0], ink_columns[-1]
    step = (right - left + 1) / count
    boxes: list[Box] = []
    for index in range(count):
        x0 = int(left + index * step)
        x1 = int(left + (index + 1) * step) - 1
        ys = [
            y
            for y in range(height)
            for x in range(x0, x1 + 1)
            if 0 <= x < width and mask[y][x]
        ]
        xs = [x for x in range(x0, x1 + 1) if 0 <= x < width and any(mask[y][x] for y in range(height))]
        if not ys or not xs:
            boxes.append((x0, 0, x1, 0))
            continue
        boxes.append((min(xs), min(ys), max(xs), max(ys)))
    return boxes


def segment(mask: Sequence[Sequence[bool]], count: int = CAPTCHA_LENGTH) -> list[Box]:
    """4 hộp bao ký tự, trái sang phải."""
    boxes = components(mask)
    if len(boxes) > count:
        boxes = _merge_touching(boxes)
    if len(boxes) == count:
        return boxes
    if len(boxes) < count:
        return _split_evenly(mask, count)
    # Vẫn nhiều hơn sau khi gộp: cắt đều vùng mực.
    return _split_evenly(mask, count)


def normalize(mask: Sequence[Sequence[bool]], box: Box, size: int = NORM) -> bytes:
    """Cắt ``box`` và co về ``size``x``size``; mỗi ô là mật độ mực 0..255."""
    height = len(mask)
    width = len(mask[0]) if height else 0
    x0, y0, x1, y1 = box
    x0, y0, x1, y1 = max(0, x0), max(0, y0), min(width - 1, x1), min(height - 1, y1)
    box_w = max(1, x1 - x0 + 1)
    box_h = max(1, y1 - y0 + 1)

    out = bytearray()
    for gy in range(size):
        sy0 = y0 + gy * box_h // size
        sy1 = y0 + max((gy + 1) * box_h // size, gy * box_h // size + 1)
        sy1 = min(sy1, height)
        for gx in range(size):
            sx0 = x0 + gx * box_w // size
            sx1 = x0 + max((gx + 1) * box_w // size, gx * box_w // size + 1)
            sx1 = min(sx1, width)
            total = 0
            area = 0
            for y in range(sy0, sy1):
                row = mask[y]
                for x in range(sx0, sx1):
                    area += 1
                    if row[x]:
                        total += 1
            out.append(round(total * 255 / area) if area else 0)
    return bytes(out)


def extract_glyphs(
    data: bytes, *, threshold: int = DEFAULT_THRESHOLD, count: int = CAPTCHA_LENGTH
) -> list[bytes]:
    """PNG -> danh sách vector 20x20 của từng ký tự."""
    _, _, rows = decode_png(data)
    mask = ink_mask(rows, threshold)
    boxes = segment(mask, count)
    return [normalize(mask, box) for box in boxes]


# --------------------------------------------------------------------------- #
# Template + phân loại
# --------------------------------------------------------------------------- #
def _distance(a: bytes, b: bytes) -> int:
    total = 0
    for x, y in zip(a, b):
        d = x - y
        total += d * d
    return total


@dataclass(slots=True)
class GlyphGuess:
    char: str
    distance: float
    #: Khoảng cách tới lớp nhì; càng lớn càng chắc.
    margin: float
    #: Lớp nhì (dùng để chẩn đoán cặp dễ lẫn như 8/B).
    runner_up: str = ""


@dataclass(slots=True)
class CaptchaResult:
    text: str
    glyphs: list[GlyphGuess] = field(default_factory=list)
    threshold: int = DEFAULT_THRESHOLD

    @property
    def margin(self) -> float:
        """Margin nhỏ nhất trong các ký tự — điểm yếu nhất của cả captcha."""
        if not self.glyphs:
            return 0.0
        return min(glyph.margin for glyph in self.glyphs)

    @property
    def confident(self) -> bool:
        return self.margin >= DEFAULT_MIN_MARGIN

    def as_dict(self) -> dict[str, object]:
        return {
            "text": self.text,
            "margin": round(self.margin, 2),
            "confident": self.confident,
            "glyphs": [
                {
                    "char": glyph.char,
                    "distance": round(glyph.distance, 2),
                    "margin": round(glyph.margin, 2),
                    "runner_up": glyph.runner_up,
                }
                for glyph in self.glyphs
            ],
        }


#: Margin tối thiểu để coi là chắc chắn. Khoảng cách là tổng bình phương trên
#: 400 ô (0..26 000 000); 120 captcha đã kiểm tra đều có margin >= 1 800 000,
#: nên 800 000 là mức sàn an toàn để cảnh báo ảnh quá nhoè.
DEFAULT_MIN_MARGIN = 800_000.0


def load_templates(path: str | Path | None = None) -> dict[str, list[bytes]]:
    """Đọc ``captcha_templates.json`` -> ``{ký tự: [vector 20x20, ...]}``."""
    target = Path(path) if path else TEMPLATES_PATH
    payload = json.loads(target.read_text(encoding="utf-8"))
    return {
        char: [base64.b64decode(item) for item in variants]
        for char, variants in payload["templates"].items()
    }


def classify(glyphs: Sequence[bytes], templates: dict[str, list[bytes]]) -> CaptchaResult:
    """Ghép từng vector với template gần nhất, trả cả margin."""
    guesses: list[GlyphGuess] = []
    for vector in glyphs:
        scored: list[tuple[float, str]] = []
        for char, variants in templates.items():
            best = min(_distance(vector, variant) for variant in variants)
            scored.append((best, char))
        scored.sort()
        (d1, c1), (d2, c2) = scored[0], scored[1]
        guesses.append(GlyphGuess(char=c1, distance=d1, margin=d2 - d1, runner_up=c2))
    return CaptchaResult(text="".join(g.char for g in guesses), glyphs=guesses)


def solve_png(
    data: bytes,
    *,
    templates: dict[str, list[bytes]] | None = None,
    threshold: int = DEFAULT_THRESHOLD,
) -> CaptchaResult:
    """Đọc mã captcha từ bytes PNG."""
    model = templates if templates is not None else load_templates()
    glyphs = extract_glyphs(data, threshold=threshold)
    result = classify(glyphs, model)
    result.threshold = threshold
    return result


def solve_data_uri(
    text: str,
    *,
    templates: dict[str, list[bytes]] | None = None,
    threshold: int = DEFAULT_THRESHOLD,
) -> CaptchaResult:
    """Đọc mã captcha từ chuỗi ``data:image/png;base64,...`` mà server trả về."""
    payload = text.strip()
    if not payload.startswith("data:"):
        raise CaptchaDecodeError("Chuỗi không phải data URI")
    header, _, body = payload.partition(",")
    if ";base64" not in header:
        raise CaptchaDecodeError("Data URI không dùng base64")
    try:
        raw = base64.b64decode(body, validate=False)
    except ValueError as exc:
        raise CaptchaDecodeError(f"Base64 hỏng: {exc}") from exc
    return solve_png(raw, templates=templates, threshold=threshold)


# --------------------------------------------------------------------------- #
# Dựng template từ bộ ảnh đã dán nhãn
# --------------------------------------------------------------------------- #
def build_templates(samples: Sequence[tuple[bytes, str]], size: int = NORM) -> dict[str, list[bytes]]:
    """``[(png, "ABCD"), ...]`` -> template centroid từng lớp (1 vector/lớp)."""
    if not samples:
        raise ValueError("Cần ít nhất một mẫu")
    collected: dict[str, list[bytes]] = {}
    for png, label in samples:
        glyphs = extract_glyphs(png)
        if len(glyphs) != len(label):
            continue
        for char, vector in zip(label, glyphs):
            collected.setdefault(char, []).append(vector)

    templates: dict[str, list[bytes]] = {}
    for char, vectors in collected.items():
        # Centroid: trung bình từng ô của mọi mẫu cùng lớp.
        total = [0] * (size * size)
        for vector in vectors:
            for index, value in enumerate(vector):
                total[index] += value
        templates[char] = [bytes(round(value / len(vectors)) for value in total)]
    return templates


def save_templates(templates: dict[str, list[bytes]], path: str | Path) -> Path:
    payload = {
        "version": 1,
        "size": NORM,
        "alphabet": "".join(sorted(templates)),
        "templates": {
            char: [base64.b64encode(variant).decode("ascii") for variant in variants]
            for char, variants in sorted(templates.items())
        },
    }
    target = Path(path)
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=0), encoding="utf-8")
    return target


def load_labeled(directory: str | Path) -> list[tuple[bytes, str]]:
    """Đọc ``<dir>/labels.txt`` (mỗi dòng ``tên-file<TAB>nhãn``)."""
    base = Path(directory)
    labels_file = base / "labels.txt"
    if not labels_file.exists():
        raise FileNotFoundError(f"Thiếu {labels_file}")
    samples: list[tuple[bytes, str]] = []
    for line in labels_file.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        name, _, label = line.partition("\t")
        if not label:
            name, _, label = line.partition(" ")
        label = label.strip().upper()
        if not name.strip() or not label:
            continue
        samples.append((read_captcha_file(base / name.strip()), label))
    return samples


def read_captcha_file(path: str | Path) -> bytes:
    """Đọc file captcha: chấp nhận data URI (``.txt``) hoặc PNG thô."""
    raw = Path(path).read_bytes()
    if raw.lstrip().startswith(b"data:"):
        text = raw.decode("utf-8", errors="replace").strip()
        header, _, body = text.partition(",")
        if ";base64" not in header:
            raise CaptchaDecodeError("Data URI không dùng base64")
        return base64.b64decode(body, validate=False)
    return raw


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _cmd_build(args: argparse.Namespace) -> int:
    samples = load_labeled(args.directory)
    templates = build_templates(samples)
    save_templates(templates, args.out)
    print(f"Đã dựng {len(templates)} lớp từ {len(samples)} mẫu -> {args.out}")
    return 0


def _cmd_test(args: argparse.Namespace) -> int:
    samples = load_labeled(args.directory)
    templates = load_templates(args.templates)
    errors = 0
    weak = 0
    for png, label in samples:
        result = solve_png(png, templates=templates)
        if result.text != label:
            errors += 1
            print(f"  SAI {label} -> {result.text} (margin {result.margin:.0f})")
        elif not result.confident:
            weak += 1
    total = len(samples)
    print(f"Đúng {total - errors}/{total} ({100 * (total - errors) / total:.1f}%), "
          f"trong đó {weak} mã đúng nhưng margin thấp")
    return 0 if errors == 0 else 1


def _cmd_ocr(args: argparse.Namespace) -> int:
    templates = load_templates(args.templates)
    result = solve_png(read_captcha_file(args.file), templates=templates, threshold=args.threshold)
    if args.json:
        print(json.dumps(result.as_dict(), ensure_ascii=False, indent=2))
    else:
        print(result.text)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Nhận dạng captcha ảnh của VNPTHIS HIS (thuần Python, không cần Pillow)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Ví dụ:\n"
            "  python captcha_ocr.py ocr exports/captcha/captcha-20260101-120000.png\n"
            "  python captcha_ocr.py test captcha_test\n"
            "  python captcha_ocr.py build captcha_set --out captcha_templates.json\n"
        ),
    )
    sub = parser.add_subparsers(dest="command", required=True)

    ocr = sub.add_parser("ocr", help="Đọc một ảnh captcha")
    ocr.add_argument("file")
    ocr.add_argument("--templates", metavar="FILE")
    ocr.add_argument("--threshold", type=int, default=DEFAULT_THRESHOLD)
    ocr.add_argument("--json", action="store_true")
    ocr.set_defaults(func=_cmd_ocr)

    test = sub.add_parser("test", help="Đo độ chính xác trên thư mục có labels.txt")
    test.add_argument("directory")
    test.add_argument("--templates", metavar="FILE")
    test.set_defaults(func=_cmd_test)

    build = sub.add_parser("build", help="Dựng template từ thư mục có labels.txt")
    build.add_argument("directory")
    build.add_argument("--out", default=str(TEMPLATES_PATH))
    build.set_defaults(func=_cmd_build)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return args.func(args)
    except (CaptchaDecodeError, FileNotFoundError, KeyError) as exc:
        print(f"LỖI: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
