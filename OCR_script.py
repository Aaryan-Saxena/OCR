import os
import re
import cv2
import fitz  # PyMuPDF
import numpy as np
import pandas as pd
from PIL import Image
from tqdm import tqdm

# Monkey-patch paddlex dependency checks to bypass strict assertions
# This prevents PyInstaller from crashing due to missing unused NLP libraries (tiktoken, etc.)
try:
    import paddlex.utils.deps
    paddlex.utils.deps.require_extra = lambda *args, **kwargs: None
    paddlex.utils.deps.require_deps = lambda *args, **kwargs: None
    paddlex.utils.deps.is_extra_available = lambda *args, **kwargs: True
    paddlex.utils.deps.is_dep_available = lambda *args, **kwargs: True
    
    # Also patch the decorators just in case they are used
    paddlex.utils.deps.function_requires_deps = lambda *args, **kwargs: lambda f: f
    paddlex.utils.deps.class_requires_deps = lambda *args, **kwargs: lambda c: c
    paddlex.utils.deps.pipeline_requires_extra = lambda *args, **kwargs: lambda c: c
except Exception:
    pass

from paddleocr import PaddleOCR
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# ============================================================
# CONFIGURATION
# ============================================================

INPUT_DIR = "input_pdfs"
OUTPUT_DIR = "output_excels"
DEBUG_DIR = "debug_output"

# Render quality for PDF -> image
RENDER_DPI = 300

# OCR settings
OCR_LANG = "en"   # change if needed
USE_ANGLE_CLS = True

# Cell OCR filtering
OCR_CONFIDENCE_THRESHOLD = 0.0  # keep all text by default for raw extraction

# Image preprocessing
GAUSSIAN_BLUR_KERNEL = (3, 3)
ADAPTIVE_BLOCK_SIZE = 15
ADAPTIVE_C = 2

# Morphology settings for grid detection
# These are ratios of image width/height; adjust if needed for your PDFs
VERTICAL_KERNEL_DIVISOR = 60
HORIZONTAL_KERNEL_DIVISOR = 20

# Contour / cell filtering
MIN_CELL_WIDTH = 20
MIN_CELL_HEIGHT = 15
MIN_TABLE_CELLS = 8  # minimum number of cells to consider something a valid table

# Cell crop padding before OCR
CELL_PADDING = 8

# Row / column grouping tolerances
ROW_GROUP_TOLERANCE = 8
COL_GROUP_TOLERANCE = 20

# Header detection keywords
HEADER_KEYWORDS = [
    "si", "sl", "sr", "no", "item", "description", "part",
    "qty", "quantity", "price", "cost", "delivery", "period"
]

# If a row contains at least this many header keyword hits, treat it as a header row
HEADER_MATCH_THRESHOLD = 3

# If True, preserve line breaks inside OCR cell text
PRESERVE_LINE_BREAKS = True

# If True, save debug images showing detected cells
SAVE_DEBUG_IMAGES = True

# ============================================================
# OCR INITIALIZATION (lazy – avoids "PDX already initialized")
# ============================================================

_ocr_instance = None

def _get_ocr():
    """Lazy-init PaddleOCR so it only starts when actually needed."""
    global _ocr_instance
    if _ocr_instance is None:
        print(f"[{os.path.basename(__file__)}] Initializing PaddleOCR model...")
        _ocr_instance = PaddleOCR(
            use_angle_cls=USE_ANGLE_CLS,
            lang=OCR_LANG,
            enable_mkldnn=False,
        )
        print(f"[{os.path.basename(__file__)}] Model initialized successfully.")
    return _ocr_instance

# ============================================================
# UTILITY FUNCTIONS
# ============================================================

def ensure_dirs():
    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    if SAVE_DEBUG_IMAGES:
        os.makedirs(DEBUG_DIR, exist_ok=True)

def clean_text(text: str) -> str:
    """
    Light cleanup only, because user wants raw extraction.
    Preserves line breaks if configured.
    """
    if text is None:
        return ""

    text = text.replace("\r", "\n")

    # Normalize multiple spaces within lines, but do not destroy line breaks
    if PRESERVE_LINE_BREAKS:
        lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
        # remove empty lines at ends, but preserve meaningful internal blanks minimally
        while lines and lines[0] == "":
            lines.pop(0)
        while lines and lines[-1] == "":
            lines.pop()
        return "\n".join(lines).strip()
    else:
        text = text.replace("\n", " ")
        text = re.sub(r"\s+", " ", text).strip()
        return text

def normalize_for_header_check(text: str) -> str:
    text = text.lower()
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text

def row_looks_like_header(row_values):
    """
    Detect whether a row is likely a repeated table header.
    """
    combined = " ".join([str(x) for x in row_values if str(x).strip() != ""])
    combined_norm = normalize_for_header_check(combined)

    hits = 0
    for kw in HEADER_KEYWORDS:
        if kw in combined_norm:
            hits += 1

    return hits >= HEADER_MATCH_THRESHOLD

def set_excel_wrap_text(xlsx_path):
    """
    Enable wrap text for all cells so line breaks inside cells display properly in Excel.
    """
    wb = load_workbook(xlsx_path)
    ws = wb.active

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    # Optional: auto-ish width based on content length
    for col_cells in ws.columns:
        max_len = 0
        col_letter = col_cells[0].column_letter
        for cell in col_cells:
            val = "" if cell.value is None else str(cell.value)
            longest_line = max([len(x) for x in val.split("\n")], default=0)
            max_len = max(max_len, longest_line)
        ws.column_dimensions[col_letter].width = min(max(12, max_len + 2), 60)

    wb.save(xlsx_path)

# ============================================================
# PDF -> IMAGE
# ============================================================

def render_pdf_to_images(pdf_path, dpi=300):
    """
    Render each PDF page to a BGR OpenCV image.
    """
    doc = fitz.open(pdf_path)
    images = []

    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)

    for page_index in range(len(doc)):
        page = doc[page_index]
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        img = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)
        images.append(img)

    doc.close()
    return images

# ============================================================
# IMAGE PREPROCESSING
# ============================================================

def preprocess_for_grid_detection(image_bgr):
    """
    Preprocess page image to strengthen grid detection.
    """
    gray = cv2.cvtColor(image_bgr, cv2.COLOR_BGR2GRAY)

    # Slight blur
    gray = cv2.GaussianBlur(gray, GAUSSIAN_BLUR_KERNEL, 0)

    # Adaptive threshold
    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV,
        ADAPTIVE_BLOCK_SIZE,
        ADAPTIVE_C
    )

    return gray, binary

# ============================================================
# TABLE GRID DETECTION
# ============================================================

def detect_table_grid(binary_img):
    """
    Detect horizontal and vertical lines and combine them into a grid mask.
    """
    h, w = binary_img.shape

    vertical_kernel_len = max(10, h // VERTICAL_KERNEL_DIVISOR)
    horizontal_kernel_len = max(10, w // HORIZONTAL_KERNEL_DIVISOR)

    vertical_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, vertical_kernel_len))
    horizontal_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (horizontal_kernel_len, 1))

    vertical_lines = cv2.erode(binary_img, vertical_kernel, iterations=1)
    vertical_lines = cv2.dilate(vertical_lines, vertical_kernel, iterations=2)

    horizontal_lines = cv2.erode(binary_img, horizontal_kernel, iterations=1)
    horizontal_lines = cv2.dilate(horizontal_lines, horizontal_kernel, iterations=2)

    grid_mask = cv2.addWeighted(vertical_lines, 0.5, horizontal_lines, 0.5, 0.0)
    grid_mask = cv2.threshold(grid_mask, 50, 255, cv2.THRESH_BINARY)[1]

    return vertical_lines, horizontal_lines, grid_mask

def find_candidate_cells(grid_mask):

    contours, _ = cv2.findContours(
    grid_mask,
    cv2.RETR_LIST,
    cv2.CHAIN_APPROX_SIMPLE
)

    cells = []

    for cnt in contours:

        x, y, w, h = cv2.boundingRect(cnt)

        if w < MIN_CELL_WIDTH:
            continue

        if h < MIN_CELL_HEIGHT:
            continue
        page_area = grid_mask.shape[0] * grid_mask.shape[1]

        if w * h > page_area * 0.15:
            continue
        cells.append((x, y, w, h))

    print("CELL COUNT =", len(cells))

    for cell in cells[:20]:
        print(cell)

    return cells

def deduplicate_nested_boxes(boxes):
    """
    Remove boxes fully contained within larger boxes or near-duplicates.
    Keeps likely actual cells.
    """
    if not boxes:
        return []

    # Sort by area ascending
    boxes_sorted = sorted(boxes, key=lambda b: b[2] * b[3])

    keep = []
    for i, box in enumerate(boxes_sorted):
        x, y, w, h = box
        x2, y2 = x + w, y + h

        contained = False
        for other in boxes_sorted[i+1:]:
            ox, oy, ow, oh = other
            ox2, oy2 = ox + ow, oy + oh

            # If current box is almost fully inside a larger box, drop it
            if x >= ox - 2 and y >= oy - 2 and x2 <= ox2 + 2 and y2 <= oy2 + 2:
                # But only if the larger one isn't absurdly huge compared to it
                if ow * oh > w * h * 1.2:
                    contained = True
                    break

        if not contained:
            keep.append(box)

    return keep

def cluster_rows(cells, tolerance=ROW_GROUP_TOLERANCE):
    """
    Group cells into rows based on y-coordinate proximity.
    """
    if not cells:
        return []

    # sort by y, then x
    cells = sorted(cells, key=lambda c: (c[1], c[0]))

    rows = []
    current_row = [cells[0]]
    current_y = cells[0][1]

    for cell in cells[1:]:
        x, y, w, h = cell
        if abs(y - current_y) <= tolerance:
            current_row.append(cell)
        else:
            rows.append(sorted(current_row, key=lambda c: c[0]))
            current_row = [cell]
            current_y = y

    if current_row:
        rows.append(sorted(current_row, key=lambda c: c[0]))

    return rows

def refine_rows_by_overlap(rows):
    """
    Optional row refinement using vertical overlap. Helps if some rows are split oddly.
    """
    refined = []
    for row in rows:
        row = sorted(row, key=lambda c: c[0])
        refined.append(row)
    return refined

def choose_main_table_rows(rows):
    """
    Choose the largest contiguous table-like row block.
    Since the page may contain non-table rectangles, we select the block with
    enough cells and the largest total number of cells.
    """
    valid_rows = [r for r in rows if len(r) >= 2]

    if not valid_rows:
        return []

    # Find contiguous row groups by vertical proximity
    blocks = []
    current_block = [valid_rows[0]]

    for prev_row, row in zip(valid_rows, valid_rows[1:]):
        prev_y = min(c[1] for c in prev_row)
        curr_y = min(c[1] for c in row)

        # if the next row is not too far away, assume same table block
        if abs(curr_y - prev_y) < 180:
            current_block.append(row)
        else:
            blocks.append(current_block)
            current_block = [row]

    if current_block:
        blocks.append(current_block)

    # Score blocks by total cells
    for i, block in enumerate(blocks):
        print(
            f"BLOCK {i}: rows={len(block)}, cells={sum(len(r) for r in block)}"
        )

    best_block = max(blocks, key=lambda block: sum(len(r) for r in block))

    total_cells = sum(len(r) for r in best_block)
    if total_cells < MIN_TABLE_CELLS:
        return []

    return best_block

def draw_debug_cells(image_bgr, rows, output_path):
    debug_img = image_bgr.copy()
    color_cycle = [
        (0, 255, 0), (255, 0, 0), (0, 0, 255),
        (255, 255, 0), (255, 0, 255), (0, 255, 255)
    ]

    for row_idx, row in enumerate(rows):
        color = color_cycle[row_idx % len(color_cycle)]
        for x, y, w, h in row:
            cv2.rectangle(debug_img, (x, y), (x + w, y + h), color, 2)
            cv2.putText(debug_img, f"R{row_idx}", (x, max(0, y - 5)),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.5, color, 1, cv2.LINE_AA)

    cv2.imwrite(output_path, debug_img)

# ============================================================
# OCR ON CELL IMAGES
# ============================================================

# Removed ocr_cell and crop_with_padding as we use full-page OCR now.

# ============================================================
# PAGE TABLE EXTRACTION
# ============================================================

def extract_table_from_page(page_img_bgr, pdf_name="pdf", page_num=1):
    """
    Extract the main table from a scanned page image.

    Returns:
        page_rows_text: list of rows, each row is a list of cell texts
    """
    gray, binary = preprocess_for_grid_detection(page_img_bgr)
    vertical_lines, horizontal_lines, grid_mask = detect_table_grid(binary)

    # ============================================================
    # DEBUG IMAGE DUMP
    # ============================================================

    if SAVE_DEBUG_IMAGES:

        cv2.imwrite(
            os.path.join(
                DEBUG_DIR,
                f"{pdf_name}_{page_num}_binary.jpg"
            ),
            binary
        )

        cv2.imwrite(
            os.path.join(
                DEBUG_DIR,
                f"{pdf_name}_{page_num}_vertical.jpg"
            ),
            vertical_lines
        )

        cv2.imwrite(
            os.path.join(
                DEBUG_DIR,
                f"{pdf_name}_{page_num}_horizontal.jpg"
            ),
            horizontal_lines
        )

        cv2.imwrite(
            os.path.join(
                DEBUG_DIR,
                f"{pdf_name}_{page_num}_grid.jpg"
            ),
            grid_mask
        )

    # ============================================================
    # GRID DIAGNOSTICS
    # ============================================================

    print("=" * 70)
    print(f"PAGE {page_num}")

    h, w = binary.shape

    vertical_kernel_len = max(
        10,
        h // VERTICAL_KERNEL_DIVISOR
    )

    horizontal_kernel_len = max(
        10,
        w // HORIZONTAL_KERNEL_DIVISOR
    )

    print("IMAGE SIZE:", w, "x", h)
    print("VERTICAL KERNEL:", vertical_kernel_len)
    print("HORIZONTAL KERNEL:", horizontal_kernel_len)

    candidate_cells = find_candidate_cells(grid_mask)

    print("BEFORE DEDUP:", len(candidate_cells))

    candidate_cells = deduplicate_nested_boxes(candidate_cells)

    print("AFTER DEDUP:", len(candidate_cells))
    print(f"[DEBUG] candidate_cells = {len(candidate_cells)}")

    if not candidate_cells:
        return []

    rows = cluster_rows(candidate_cells, tolerance=ROW_GROUP_TOLERANCE)
    print(f"[DEBUG] rows after clustering = {len(rows)}")
    rows = refine_rows_by_overlap(rows)
    rows = choose_main_table_rows(rows)
    for i, row in enumerate(rows[:20]):
        print(
            f"Row {i}: "
            f"{len(row)} cells"
        )
    print(f"[DEBUG] rows after table selection = {len(rows)}")

    if not rows:
        print("[DEBUG] table selection returned zero rows")
        return []

    # Sort rows and cells left-to-right
    rows = [sorted(row, key=lambda c: c[0]) for row in rows]

    if SAVE_DEBUG_IMAGES:
        debug_path = os.path.join(DEBUG_DIR, f"{pdf_name}_page_{page_num}_cells.jpg")
        draw_debug_cells(page_img_bgr, rows, debug_path)

    # Determine max columns on this page
    print(
    "[DEBUG] row lengths:",
    [len(r) for r in rows[:10]]
    )
    


    # ============================================================
    # FULL PAGE OCR AND INTERSECTION
    # ============================================================
    print(f"Running full-page OCR on {pdf_name} page {page_num}...")
    
    # Scale down the image by 50% for 4x faster OCR inference on CPU
    scale_factor = 0.5
    h_orig, w_orig = page_img_bgr.shape[:2]
    img_small = cv2.resize(page_img_bgr, (int(w_orig * scale_factor), int(h_orig * scale_factor)))
    
    try:
        ocr_result = _get_ocr().ocr(img_small)
    except Exception as e:
        print("\nOCR CRASH ON FULL PAGE")
        print("ERROR:", repr(e))
        raise

    text_blocks = []
    if ocr_result and len(ocr_result) > 0:
        if isinstance(ocr_result[0], dict):
            # PaddleOCR 3.7+ (PaddleX) format
            res_dict = ocr_result[0]
            polys = res_dict.get('dt_polys', [])
            texts = res_dict.get('rec_texts', [])
            scores = res_dict.get('rec_scores', [])
            
            # Use zip to iterate through them safely
            for i in range(len(polys)):
                if i >= len(texts) or i >= len(scores): break
                poly, text, conf = polys[i], texts[i], scores[i]
                
                if conf < OCR_CONFIDENCE_THRESHOLD: continue
                if not text: continue
                
                inv_scale = 1.0 / scale_factor
                x_coords = [p[0] * inv_scale for p in poly]
                y_coords = [p[1] * inv_scale for p in poly]
                bx, by = min(x_coords), min(y_coords)
                bw, bh = max(x_coords) - bx, max(y_coords) - by
                cx = bx + bw / 2
                cy = by + bh / 2
                text_blocks.append({"bx": bx, "by": by, "bw": bw, "bh": bh, "cx": cx, "cy": cy, "text": text, "conf": conf})
        else:
            # Legacy PaddleOCR format
            for block in ocr_result[0]:
                if not block or len(block) < 2: continue
                points = block[0]
                text_info = block[1]
                if not text_info: continue
                text = text_info[0] if len(text_info) > 0 else ""
                conf = text_info[1] if len(text_info) > 1 else 0.0
                
                if conf < OCR_CONFIDENCE_THRESHOLD: continue
                if not text: continue
                
                inv_scale = 1.0 / scale_factor
                x_coords = [p[0] * inv_scale for p in points]
                y_coords = [p[1] * inv_scale for p in points]
                bx, by = min(x_coords), min(y_coords)
                bw, bh = max(x_coords) - bx, max(y_coords) - by
                cx = bx + bw / 2
                cy = by + bh / 2
                text_blocks.append({"bx": bx, "by": by, "bw": bw, "bh": bh, "cx": cx, "cy": cy, "text": text, "conf": conf})

    # ============================================================
    # BEST-MATCH CELL ASSIGNMENT (each text block -> exactly 1 cell)
    # ============================================================
    # Build a flat list of all cells with strict boundaries (no padding)
    # Padding causes adjacent columns to overlap, causing text shifting.
    all_cells = []  # list of (row_idx, col_idx, cx1, cy1, cx2, cy2)
    for row_idx, row in enumerate(rows):
        for col_idx, (x, y, w, h) in enumerate(row):
            all_cells.append((row_idx, col_idx, x, y, x + w, y + h))

    # For each text block, find the single best-matching cell
    # This prevents duplication: one text block can only appear in one cell
    cell_assignments = {}  # key: (row_idx, col_idx) -> list of text blocks
    for cell_key in [(c[0], c[1]) for c in all_cells]:
        cell_assignments[cell_key] = []

    for tb in text_blocks:
        tx1, ty1 = tb["bx"], tb["by"]
        tx2, ty2 = tb["bx"] + tb["bw"], tb["by"] + tb["bh"]
        text_area = max(1.0, tb["bw"] * tb["bh"])

        best_cell = None
        best_overlap = 0.0

        for (row_idx, col_idx, cx1, cy1, cx2, cy2) in all_cells:
            # Intersection
            ix1 = max(cx1, tx1)
            iy1 = max(cy1, ty1)
            ix2 = min(cx2, tx2)
            iy2 = min(cy2, ty2)

            if ix1 < ix2 and iy1 < iy2:
                intersection_area = (ix2 - ix1) * (iy2 - iy1)
                overlap_ratio = intersection_area / text_area
                if overlap_ratio > best_overlap:
                    best_overlap = overlap_ratio
                    best_cell = (row_idx, col_idx)

        if best_cell and best_overlap > 0.01:
            cell_assignments[best_cell].append(tb)
        else:
            tb["unassigned"] = True

    # Now build the output rows from the assignments
    page_rows_text = []
    for row_idx, row in enumerate(rows):
        row_texts = []
        for col_idx in range(len(row)):
            blocks = cell_assignments.get((row_idx, col_idx), [])
            # Sort text blocks vertically within the cell
            blocks = sorted(blocks, key=lambda b: b["cy"])
            lines = [b["text"] for b in blocks]
            
            if PRESERVE_LINE_BREAKS:
                joined = "\n".join(lines)
            else:
                joined = " ".join(lines)
                
            row_texts.append(clean_text(joined))

        page_rows_text.append(row_texts)

    # ============================================================
    # RECOVER MISSING HEADERS
    # ============================================================
    # If OpenCV failed to detect the top line of the table (due to gray shading),
    # the headers will be unassigned and sit above the first row of cells.
    unassigned_blocks = [tb for tb in text_blocks if tb.get("unassigned")]
    if all_cells and unassigned_blocks:
        # Find the top boundary of the detected grid
        top_y = min([c[3] for c in all_cells])
        header_blocks = [tb for tb in unassigned_blocks if tb["cy"] < top_y]
        
        if header_blocks:
            num_cols = len(rows[0]) if rows else 0
            header_row = [""] * num_cols
            
            for tb in header_blocks:
                best_col = None
                best_col_overlap = 0.0
                
                # Match header text to the column it aligns with horizontally
                for col_idx, (x, y, w, h) in enumerate(rows[0]):
                    ix1 = max(x, tb["bx"])
                    ix2 = min(x + w, tb["bx"] + tb["bw"])
                    if ix1 < ix2:
                        overlap = (ix2 - ix1) / max(1.0, tb["bw"])
                        if overlap > best_col_overlap:
                            best_col_overlap = overlap
                            best_col = col_idx
                
                if best_col is not None:
                    header_row[best_col] += tb["text"] + " "
                    
            header_row = [h.strip() for h in header_row]
            # Prepend the recovered header row
            if any(header_row):
                page_rows_text.insert(0, header_row)

    return page_rows_text

# ============================================================
# TABLE NORMALIZATION ACROSS PAGES
# ============================================================

def pad_rows_to_max_columns(rows):
    """
    Since OCR/grid detection may yield slightly varying row lengths,
    pad rows to the maximum number of columns found.
    """
    if not rows:
        return rows

    max_cols = max(len(r) for r in rows)
    padded = []
    for row in rows:
        new_row = row[:] + [""] * (max_cols - len(row))
        padded.append(new_row)
    return padded

def remove_repeated_headers(all_rows):
    """
    Keep the first header row if present, remove subsequent repeated headers.
    """
    if not all_rows:
        return all_rows

    cleaned = []
    header_seen = False

    for idx, row in enumerate(all_rows):
        is_header = row_looks_like_header(row)

        if is_header:
            if not header_seen:
                cleaned.append(row)
                header_seen = True
            else:
                # skip repeated header
                continue
        else:
            cleaned.append(row)

    return cleaned

def remove_fully_empty_rows(rows):
    cleaned = []
    for row in rows:
        if any(str(cell).strip() != "" for cell in row):
            cleaned.append(row)
    return cleaned

# ============================================================
# PDF LEVEL PROCESSING
# ============================================================

def process_single_pdf(pdf_path, output_dir=OUTPUT_DIR, progress_callback=None):
    pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]
    msg = f"\nProcessing PDF: {pdf_name}"
    print(msg)
    if progress_callback: progress_callback(msg)

    page_images = render_pdf_to_images(pdf_path, dpi=RENDER_DPI)
    all_rows = []
    
    total_pages = len(page_images)

    for page_idx, page_img in enumerate(page_images, start=1):
        msg = f"Extracting {pdf_name} - Page {page_idx}/{total_pages}..."
        print(msg)
        if progress_callback: progress_callback(msg)
        
        page_rows = extract_table_from_page(page_img, pdf_name=pdf_name, page_num=page_idx)

        if page_rows:
            all_rows.extend(page_rows)

    if not all_rows:
        msg = f"  No table extracted from {pdf_name}"
        print(msg)
        if progress_callback: progress_callback(msg)
        return

    # Normalize row lengths after combining pages
    all_rows = pad_rows_to_max_columns(all_rows)

    # Disabled repeated headers removal to preserve data
    # all_rows = remove_repeated_headers(all_rows)

    # Remove empty rows
    all_rows = remove_fully_empty_rows(all_rows)

    if not all_rows:
        msg = f"  Table rows were empty after cleanup for {pdf_name}"
        print(msg)
        if progress_callback: progress_callback(msg)
        return

    # Create DataFrame without forcing first row as column names,
    # because user wants raw extracted table.
    df = pd.DataFrame(all_rows)

    os.makedirs(output_dir, exist_ok=True)
    output_xlsx = os.path.join(output_dir, f"{pdf_name}.xlsx")
    df.to_excel(output_xlsx, index=False, header=False)

    # Preserve wrap text / line breaks in Excel
    set_excel_wrap_text(output_xlsx)

    msg = f"  Saved: {output_xlsx}"
    print(msg)
    if progress_callback: progress_callback(msg)

# ============================================================
# MAIN
# ============================================================

def main():
    ensure_dirs()

    pdf_files = [
        os.path.join(INPUT_DIR, f)
        for f in os.listdir(INPUT_DIR)
        if f.lower().endswith(".pdf")
    ]

    if not pdf_files:
        print(f"No PDF files found in '{INPUT_DIR}'")
        return

    for pdf_path in pdf_files:
        try:
            process_single_pdf(pdf_path)
        except Exception as e:
            print(f"Error processing {os.path.basename(pdf_path)}: {e}")

    print("\nDone.")

if __name__ == "__main__":
    main()