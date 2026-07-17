"""
Convert table screenshot images to editable Excel.
One workbook, one sheet per image; data left, original image right.
"""

import io
import re
from pathlib import Path

import cv2
import numpy as np
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image
from rapidocr_onnxruntime import RapidOCR

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tiff", ".tif"}
IMAGE_COL_OFFSET = 12

HEADERS_10 = ["序号", "日期1", "车架号", "发动机号", "日期2", "车主", "身份证", "电话", "经办人", "车辆型号"]
HEADERS_8 = ["年检日期", "车架号", "发动机号", "初登日期", "车主", "身份证", "电话", "车辆型号"]
HEADERS_7 = ["年检日期", "车架号", "发动机号", "初登日期", "车主", "身份证", "电话"]

DATE_RE = re.compile(r"20?\d{2}[-/]\d{1,2}[-/]\d{1,2}")
VIN_RE = re.compile(r"[A-HJ-NPR-Z0-9]{17}")
ID_RE = re.compile(r"\d{17}[\dXx]")
PHONE_RE = re.compile(r"1[3-9]\d{9}")
HEADER_KEYWORDS = ("年检", "初登", "车架", "序号", "经办人", "车辆", "车主", "身份证", "电话", "发动机")


def read_image(image_path: Path) -> np.ndarray:
    """Read image with Unicode path support on Windows."""
    data = np.fromfile(str(image_path), dtype=np.uint8)
    if data.size == 0:
        raise ValueError(f"无法读取图片: {image_path.name}")
    img = cv2.imdecode(data, cv2.IMREAD_COLOR)
    if img is None:
        raise ValueError(f"无法解析图片: {image_path.name}")
    return img


def preprocess(img: np.ndarray, aggressive: bool = False) -> np.ndarray:
    """Enhance image for OCR."""
    h, w = img.shape[:2]
    max_dim = max(h, w)
    if max_dim < 2000:
        scale = 2.5
    elif max_dim < 4000:
        scale = 1.5
    else:
        scale = 1.0
    if aggressive and scale < 2.0:
        scale = 2.0

    if scale > 1.0:
        img = cv2.resize(img, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_CUBIC)

    lab = cv2.cvtColor(img, cv2.COLOR_BGR2LAB)
    l, a, b = cv2.split(lab)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    l = clahe.apply(l)
    return cv2.cvtColor(cv2.merge([l, a, b]), cv2.COLOR_LAB2BGR)


def crop_content(img: np.ndarray) -> np.ndarray:
    h, w = img.shape[:2]
    return img[int(h * 0.02) : int(h * 0.98), int(w * 0.01) : int(w * 0.99)]


def merge_line_positions(projection: np.ndarray, threshold: float, min_gap: int) -> list[int]:
    positions: list[int] = []
    in_line = False
    start = 0
    for i, val in enumerate(projection):
        if val > threshold and not in_line:
            start = i
            in_line = True
        elif val <= threshold and in_line:
            positions.append((start + i) // 2)
            in_line = False
    if in_line:
        positions.append((start + len(projection) - 1) // 2)

    merged: list[int] = []
    for pos in positions:
        if merged and pos - merged[-1] < min_gap:
            merged[-1] = (merged[-1] + pos) // 2
        else:
            merged.append(pos)
    return merged


def detect_grid(img: np.ndarray) -> tuple[list[int], list[int]] | None:
    """Detect table grid lines. Returns (x_lines, y_lines) or None."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape
    binary = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 15, 4
    )

    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(w // 25, 15), 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(h // 25, 15)))
    h_lines = cv2.morphologyEx(binary, cv2.MORPH_OPEN, h_kernel)
    v_lines = cv2.morphologyEx(binary, cv2.MORPH_OPEN, v_kernel)

    h_proj = h_lines.sum(axis=1)
    v_proj = v_lines.sum(axis=0)
    h_thresh = max(h_proj.max() * 0.22, w * 0.12 * 255)
    v_thresh = max(v_proj.max() * 0.22, h * 0.12 * 255)

    xs = merge_line_positions(v_proj, v_thresh, max(w // 60, 6))
    ys = merge_line_positions(h_proj, h_thresh, max(h // 60, 6))

    if len(xs) >= 6 and len(ys) >= 4:
        return xs, ys
    return None


def normalize_date(text: str) -> str:
    if not text:
        return ""
    compact = re.sub(r"\s+", "", text).replace("/", "-").replace(".", "-")
    m = re.search(r"(20?\d{2,4})[-]?(\d{1,2})[-]?(\d{1,2})", compact)
    if not m:
        return text.strip()
    y, mo, d = m.groups()
    if len(y) == 3:
        y = "2" + y
    elif len(y) == 2:
        y = "20" + y
    return f"{y}-{int(mo)}-{int(d)}"


def normalize_cell(text: str, col_idx: int = -1, num_cols: int = 0) -> str:
    text = re.sub(r"\s+", " ", text.strip())
    if not text:
        return ""

    if DATE_RE.search(text) or re.search(r"\d{3,4}[-/]\d", text):
        fixed = normalize_date(text)
        if fixed:
            return fixed

    if col_idx >= 0 and num_cols >= 8 and col_idx in (5, 6):
        ids = ID_RE.findall(re.sub(r"\s+", "", text))
        phones = PHONE_RE.findall(re.sub(r"\s+", "", text))
        if col_idx == 5 and ids:
            return ids[0].upper()
        if col_idx == 6 and phones:
            return phones[0]
        if col_idx == 5 and phones and not ids:
            return phones[0]

    compact = re.sub(r"\s+", "", text)
    ids = ID_RE.findall(compact)
    if ids and len(compact) >= 17 and col_idx in (-1, 5, 6):
        return ids[0].upper()

    phones = PHONE_RE.findall(compact)
    if phones and col_idx in (-1, 6, 7):
        for ph in phones:
            if not ids or ph not in ids[0]:
                return ph

    vins = VIN_RE.findall(compact.upper())
    if vins and col_idx in (-1, 1, 2):
        return vins[0]

    return text.strip()


def is_header_row(row: list[str]) -> bool:
    joined = "".join(row)
    hits = sum(1 for kw in HEADER_KEYWORDS if kw in joined)
    return hits >= 2


def is_data_row(row: list[str]) -> bool:
    joined = re.sub(r"\s+", "", "".join(row))
    if len(joined) < 4:
        return False
    if is_header_row(row):
        return False
    if VIN_RE.search(joined.upper()):
        return True
    if ID_RE.search(joined):
        return True
    if PHONE_RE.search(joined):
        return True
    if DATE_RE.search(joined):
        return True
    if re.search(r"[\u4e00-\u9fff]{2,}", joined) and re.search(r"\d{5,}", joined):
        return True
    return sum(1 for c in row if c.strip()) >= 3


def headers_for_cols(num_cols: int, sample_text: str = "") -> list[str]:
    if num_cols >= 10 or ("经办人" in sample_text and "序号" in sample_text):
        return HEADERS_10
    if num_cols == 8:
        return HEADERS_8
    if num_cols == 7:
        return HEADERS_7
    if num_cols > 8:
        return HEADERS_10[:num_cols] + [f"列{i}" for i in range(len(HEADERS_10) + 1, num_cols + 1)]
    base = HEADERS_8[:num_cols] if num_cols > 7 else HEADERS_7[:num_cols]
    return base


def ocr_single_cell(engine: RapidOCR, cell_img: np.ndarray) -> str:
    if cell_img.size == 0:
        return ""
    ch, cw = cell_img.shape[:2]
    if ch < 4 or cw < 4:
        return ""
    scale = max(2, min(4, 72 // max(ch, 1)))
    if scale > 1:
        cell_img = cv2.resize(cell_img, (cw * scale, ch * scale), interpolation=cv2.INTER_CUBIC)

    result, _ = engine(cell_img)
    if not result:
        return ""
    texts = [item[1].strip() for item in result if float(item[2]) >= 0.25 and item[1].strip()]
    return " ".join(texts)


def ocr_by_grid(img: np.ndarray, engine: RapidOCR) -> tuple[list[list[str]], list[str]] | None:
    grid = detect_grid(img)
    if not grid:
        return None

    xs, ys = grid
    num_cols = len(xs) - 1
    table: list[list[str]] = []

    for ri in range(len(ys) - 1):
        y1, y2 = ys[ri] + 2, ys[ri + 1] - 1
        if y2 - y1 < 6:
            continue
        row = []
        for ci in range(num_cols):
            x1, x2 = xs[ci] + 2, xs[ci + 1] - 1
            if x2 - x1 < 6:
                row.append("")
                continue
            cell = img[y1:y2, x1:x2]
            row.append(ocr_single_cell(engine, cell))

        row = [normalize_cell(c, i, num_cols) for i, c in enumerate(row)]
        if is_data_row(row):
            table.append(row)

    if len(table) < 2:
        return None

    sample = " ".join(" ".join(r) for r in table[:3])
    headers = headers_for_cols(num_cols, sample)
    return table, headers


def cluster_rows(items: list[tuple[float, float, str]], y_tol: float) -> list[list[tuple]]:
    if not items:
        return []
    items = sorted(items, key=lambda x: (x[1], x[0]))
    rows: list[list[tuple]] = [[items[0]]]
    ref_y = items[0][1]
    for item in items[1:]:
        if abs(item[1] - ref_y) <= y_tol:
            rows[-1].append(item)
        else:
            rows.append([item])
            ref_y = item[1]
    return [sorted(r, key=lambda x: x[0]) for r in rows]


def row_to_text(row: list[tuple]) -> str:
    return " ".join(t for _x, _y, t in row)


def parse_vehicle_row(text: str, num_cols: int = 10) -> list[str]:
    text = re.sub(r"\s+", " ", text.strip())
    if not text:
        return [""] * num_cols

    if num_cols <= 8:
        return parse_simple_table_row(text, num_cols)

    result = [""] * 10
    remaining = text

    m = re.match(r"^(\d{3,5})\s*", remaining)
    if m:
        result[0] = m.group(1)
        remaining = remaining[m.end() :]

    remaining = re.sub(r"(20?\d{2,4}[-/]\d{1,2}[-/]\d{1,2})([A-HJ-NPR-Z0-9])", r"\1 \2", remaining)

    dates = [normalize_date(d) for d in DATE_RE.findall(remaining)]
    if dates:
        result[1] = dates[0]
        if len(dates) > 1:
            result[4] = dates[1]

    vins = VIN_RE.findall(remaining.upper())
    if vins:
        result[2] = vins[0]

    ids = ID_RE.findall(re.sub(r"\s+", "", remaining))
    if ids:
        result[6] = ids[0].upper()

    for ph in PHONE_RE.findall(re.sub(r"\s+", "", remaining)):
        if not ids or ph not in ids[0]:
            result[7] = ph
            break

    if vins:
        after_vin = remaining.split(vins[0], 1)[-1]
        before_date = DATE_RE.split(after_vin)[0] if DATE_RE.search(after_vin) else after_vin
        tokens = re.findall(r"[A-Z0-9]{5,20}", before_date.upper())
        if tokens:
            result[3] = tokens[0]

    short_names = [s for s in re.findall(r"[\u4e00-\u9fff]{2,4}", remaining) if 2 <= len(s) <= 4]
    if short_names:
        result[5] = short_names[0]
    if len(short_names) >= 2:
        result[8] = short_names[1]

    cn_segments = re.findall(r"[\u4e00-\u9fffA-Za-z0-9（）()+·\-\s]{10,}", remaining)
    vehicle_parts = [s.strip() for s in cn_segments if sum(1 for c in s if "\u4e00" <= c <= "\u9fff") >= 4]
    if vehicle_parts:
        result[9] = max(vehicle_parts, key=len)

    return result


def parse_simple_table_row(text: str, num_cols: int = 7) -> list[str]:
    text = re.sub(r"(20?\d{2,4}[-/]\d{1,2}[-/]\d{1,2})([A-HJ-NPR-Z0-9])", r"\1 \2", text)
    result = [""] * num_cols
    dates = [normalize_date(d) for d in DATE_RE.findall(text)]
    if dates:
        result[0] = dates[0]
        if len(dates) > 1 and num_cols > 3:
            result[3] = dates[1]
    vins = VIN_RE.findall(text.upper())
    if vins and num_cols > 1:
        result[1] = vins[0]
    compact = re.sub(r"\s+", "", text)
    ids = ID_RE.findall(compact)
    phones = PHONE_RE.findall(compact)
    if ids and num_cols > 5:
        result[5 if num_cols <= 7 else 5] = ids[0].upper()
    if phones and num_cols > 6:
        for ph in phones:
            if not ids or ph not in ids[0]:
                result[6 if num_cols <= 7 else 6] = ph
                break
    if vins and num_cols > 2:
        after = text.split(vins[0], 1)[-1]
        tokens = re.findall(r"[A-Z0-9]{4,15}", after.upper())
        if tokens:
            result[2] = tokens[0]
    names = [s for s in re.findall(r"[\u4e00-\u9fff]{2,4}", text) if 2 <= len(s) <= 4]
    if names and num_cols > 4:
        result[4] = names[0]
    if num_cols >= 8:
        cn_segments = re.findall(r"[\u4e00-\u9fffA-Za-z0-9（）()+·\-\s]{8,}", text)
        if cn_segments:
            result[7] = max(cn_segments, key=len).strip()
    return result


def assign_columns_spatial(row: list[tuple], col_bounds: list[tuple[float, float]]) -> list[str]:
    cells = [""] * len(col_bounds)
    for x, _y, text in row:
        best_i = min(range(len(col_bounds)), key=lambda i: abs(x - (col_bounds[i][0] + col_bounds[i][1]) / 2))
        lo, hi = col_bounds[best_i]
        if lo <= x <= hi:
            cells[best_i] = (cells[best_i] + " " + text).strip() if cells[best_i] else text
    return cells


def infer_col_bounds(all_rows: list[list[tuple]], n_cols: int) -> list[tuple[float, float]]:
    xs = [item[0] for row in all_rows for item in row]
    if not xs:
        return []
    xmin, xmax = min(xs), max(xs)
    width = xmax - xmin
    if width <= 0:
        return []

    bins = np.zeros(n_cols)
    counts = np.zeros(n_cols)
    for x in xs:
        idx = min(n_cols - 1, int((x - xmin) / width * n_cols))
        bins[idx] += x
        counts[idx] += 1
    centers = [bins[i] / counts[i] if counts[i] else xmin + (i + 0.5) * width / n_cols for i in range(n_cols)]

    bounds = []
    for i in range(n_cols):
        lo = xmin - 10 if i == 0 else (centers[i - 1] + centers[i]) / 2
        hi = xmax + 10 if i == n_cols - 1 else (centers[i] + centers[i + 1]) / 2
        bounds.append((lo, hi))
    return bounds


def ocr_by_spatial(img: np.ndarray, engine: RapidOCR, num_cols: int = 10) -> tuple[list[list[str]], list[str]]:
    processed = preprocess(crop_content(img))
    result, _ = engine(processed)
    if not result:
        processed = preprocess(crop_content(img), aggressive=True)
        result, _ = engine(processed)
    if not result:
        return [], headers_for_cols(num_cols)

    items: list[tuple[float, float, str]] = []
    heights = []
    for box, text, score in result:
        if float(score) < 0.25:
            continue
        text = text.strip()
        if not text:
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        items.append((sum(xs) / 4, sum(ys) / 4, text))
        heights.append(max(ys) - min(ys))

    if not items:
        return [], headers_for_cols(num_cols)

    sample_text = " ".join(t for _x, _y, t in items[:40])
    if num_cols == 10 and "年检" in sample_text and "初登" in sample_text:
        num_cols = 7
    if "经办人" in sample_text or ("序号" in sample_text and "车辆" in sample_text):
        num_cols = 10

    y_tol = max(float(np.median(heights)) * 0.55, 10.0)
    raw_rows = cluster_rows(items, y_tol)
    col_bounds = infer_col_bounds(raw_rows, num_cols)
    spatial_rows = [assign_columns_spatial(row, col_bounds) for row in raw_rows]

    parsed_rows = []
    for spatial, raw in zip(spatial_rows, raw_rows):
        merged_text = row_to_text(raw)
        if num_cols <= 8:
            final = [normalize_cell(c, i, num_cols) for i, c in enumerate(spatial)]
            regex_row = parse_simple_table_row(merged_text, num_cols)
            for i in range(num_cols):
                if not final[i] and regex_row[i]:
                    final[i] = regex_row[i]
                elif i in (0, 3) and regex_row[i]:
                    final[i] = regex_row[i]
        else:
            regex_row = parse_vehicle_row(merged_text, num_cols)
            final = list(regex_row)
            for idx in [5, 8, 9]:
                if spatial[idx].strip() and len(spatial[idx]) > len(final[idx]):
                    final[idx] = normalize_cell(spatial[idx], idx, num_cols)
            for i in range(num_cols):
                if not final[i].strip() and spatial[i].strip():
                    final[i] = normalize_cell(spatial[i], i, num_cols)

        if is_data_row(final):
            parsed_rows.append(final)

    return parsed_rows, headers_for_cols(num_cols, sample_text)


def ocr_image(image_path: Path, engine: RapidOCR) -> tuple[list[list[str]], list[str]]:
    """OCR one image. Returns (table_rows, headers)."""
    img = read_image(image_path)

    # Prefer grid OCR for clean tables (WeChat screenshots, exported PNG, etc.)
    grid_result = ocr_by_grid(img, engine)
    if grid_result:
        return grid_result

    # Also try on preprocessed image
    enhanced = preprocess(img)
    grid_result = ocr_by_grid(enhanced, engine)
    if grid_result:
        return grid_result

    # Fallback for screen photos
    default_cols = 10 if image_path.suffix.lower() in {".jpg", ".jpeg"} else 8
    return ocr_by_spatial(img, engine, default_cols)


def write_sheet(
    ws,
    sheet_name: str,
    table: list[list[str]],
    image_path: Path,
    headers: list[str],
    include_original_image: bool = True,
):
    ws.title = sheet_name[:31]

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    for ci, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for ri, row in enumerate(table, start=2):
        for ci, val in enumerate(row, start=1):
            if ci > len(headers):
                break
            ws.cell(row=ri, column=ci, value=val.strip()).alignment = Alignment(wrap_text=True, vertical="top")

    for ci in range(1, len(headers) + 1):
        letter = get_column_letter(ci)
        max_len = len(headers[ci - 1]) + 2
        for ri in range(2, min(len(table) + 2, 80)):
            v = ws.cell(row=ri, column=ci).value
            if v:
                max_len = max(max_len, min(len(str(v)), 45))
        ws.column_dimensions[letter].width = max_len + 2

    if not include_original_image:
        return

    img_col = IMAGE_COL_OFFSET + 1
    ws.cell(row=1, column=img_col, value="原图对照").font = Font(bold=True, size=12)

    pil_img = Image.open(image_path)
    ratio = min(1.0, 650 / pil_img.width)
    buf = io.BytesIO()
    pil_img.save(buf, format="PNG")
    buf.seek(0)
    xl_img = XLImage(buf)
    xl_img.width = int(pil_img.width * ratio)
    xl_img.height = int(pil_img.height * ratio)
    ws.add_image(xl_img, f"{get_column_letter(img_col)}2")

    for off in range(3):
        ws.column_dimensions[get_column_letter(img_col + off)].width = 22


def sort_image_paths(paths: list[Path]) -> list[Path]:
    return sorted(
        paths,
        key=lambda p: (int(m.group()) if (m := re.search(r"\d+", p.stem)) else 0, p.name),
    )


def convert_images(
    image_paths: list[Path],
    output_path: Path,
    include_original_image: bool = True,
    on_progress=None,
) -> dict:
    images = sort_image_paths([Path(p) for p in image_paths if Path(p).suffix.lower() in IMAGE_EXTENSIONS])
    if not images:
        raise ValueError("未选择有效的图片文件。")

    engine = RapidOCR()
    wb = Workbook()
    wb.remove(wb.active)

    summary = {"sheets": [], "errors": [], "output": str(output_path)}

    for i, img_path in enumerate(images, 1):
        msg = f"正在识别 ({i}/{len(images)}): {img_path.name}"
        if on_progress:
            on_progress(i - 1, len(images), msg)

        try:
            table, headers = ocr_image(img_path, engine)
            ws = wb.create_sheet(img_path.stem[:31])
            write_sheet(ws, img_path.stem, table, img_path, headers, include_original_image=include_original_image)
            summary["sheets"].append({"name": img_path.name, "rows": len(table)})
        except Exception as exc:
            summary["errors"].append({"name": img_path.name, "error": str(exc)})
            ws = wb.create_sheet(img_path.stem[:31])
            write_sheet(ws, img_path.stem, [], HEADERS_8, img_path, include_original_image=include_original_image)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    if on_progress:
        on_progress(len(images), len(images), "转换完成")

    return summary


def main():
    base_dir = Path(__file__).parent
    images = sort_image_paths([p for p in base_dir.iterdir() if p.suffix.lower() in IMAGE_EXTENSIONS])
    if not images:
        print("未找到图片。")
        return

    print(f"找到 {len(images)} 张图片，开始识别...")

    def progress(_cur, _total, msg):
        print(msg, flush=True)

    out = base_dir / "图片转Excel结果.xlsx"
    summary = convert_images(images, out, include_original_image=True, on_progress=progress)

    for sheet in summary["sheets"]:
        print(f"  {sheet['name']} -> {sheet['rows']} 行", flush=True)
    for err in summary["errors"]:
        print(f"  错误 {err['name']}: {err['error']}", flush=True)

    print(f"\n完成！文件已保存: {out}")


if __name__ == "__main__":
    main()
