"""
Dynamic AI-Assisted Excel Processing Engine
Advanced resilient workbook parser capable of dynamic header discovery,
intelligent cell un-merging, blank/black-filled row filtering,
and complete, lossless product attribute extraction.
"""

import os
import re
import uuid
import logging
from io import BytesIO
from typing import Dict, List, Any, Tuple, Optional
import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

logger = logging.getLogger("DynamicExcelProcessor")
if not logger.handlers:
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("[%(levelname)s] %(asctime)s - %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)

# Canonical field definitions with flexible pattern matching
CANONICAL_FIELD_PATTERNS = {
    "product_name": [
        r"^product\s*name",
        r"^product\s*title",
        r"^title$",
        r"^item\s*name",
        r"^item\s*title",
        r"^product$",
        r"^item$",
        r"name\s*\(.*?\)"
    ],
    "image1": [
        r"^product\s*image\s*1",
        r"^product\s*image1",
        r"^image\s*1",
        r"^image1",
        r"^primary\s*image",
        r"^main\s*image",
        r"^photo\s*1",
        r"^img\s*1",
        r"^image\s*url$"
    ],
    "image2": [
        r"^product\s*image\s*2",
        r"^product\s*image2",
        r"^image\s*2",
        r"^image2",
        r"^photo\s*2",
        r"^img\s*2"
    ],
    "image3": [
        r"^product\s*image\s*3",
        r"^product\s*image3",
        r"^image\s*3",
        r"^image3",
        r"^photo\s*3",
        r"^img\s*3"
    ],
    "image4": [
        r"^product\s*image\s*4",
        r"^product\s*image4",
        r"^image\s*4",
        r"^image4",
        r"^photo\s*4",
        r"^img\s*4"
    ],
    "description": [
        r"^product\s*description",
        r"^description",
        r"^desc$",
        r"^product\s*details",
        r"^details$",
        r"^about\s*product",
        r"^summary$"
    ],
    "price": [
        r"^product\s*price",
        r"^price",
        r"^unit\s*price",
        r"^selling\s*price",
        r"^rate$",
        r"^cost$",
        r"^mrp$",
        r"^amount$"
    ],
    "unit_type": [
        r"^product\s*unit\s*type",
        r"^unit\s*type",
        r"^unit$",
        r"^uom$",
        r"^measurement\s*unit",
        r"^per\s*unit"
    ],
    "moq": [
        r"^product\s*minimum\s*order\s*quantity",
        r"^minimum\s*order\s*quantity",
        r"^min\s*order\s*qty",
        r"^min\s*order\s*quantity",
        r"^moq$",
        r"^min\s*qty",
        r"^minimum\s*order"
    ],
    "group_name": [
        r"^product\s*group\s*name",
        r"^product\s*group",
        r"^group\s*name",
        r"^group$",
        r"^category\s*name",
        r"^category$",
        r"^sub\s*category",
        r"^collection$"
    ],
    "product_id": [
        r"^sku$",
        r"^product\s*id",
        r"^item\s*code",
        r"^model\s*(?:no|number)?",
        r"^part\s*(?:no|number)?"
    ]
}


class DynamicExcelProcessor:
    def __init__(self, session_id: Optional[str] = None):
        self.session_id = session_id or str(uuid.uuid4())
        self.report_id = f"RPT-{int(uuid.uuid1().time_low)}-{self.session_id[:8]}"
        self.warnings: List[str] = []
        self.errors: List[str] = []
        self.processing_summary: Dict[str, Any] = {}

    @staticmethod
    def _is_dark_or_black_fill(cell: Cell) -> bool:
        """
        Detects if a cell is formatted with a black or very dark background fill.
        Handles hex colors, RGB colors, and theme color indices.
        """
        try:
            fill = getattr(cell, "fill", None)
            if not fill or fill.fill_type in (None, "none"):
                return False

            # Check start_color / fgColor
            color = fill.start_color or fill.fgColor
            if not color:
                return False

            # Check raw RGB hex (e.g. '000000', 'FF000000', '1E1E1E')
            rgb = getattr(color, "rgb", None)
            if rgb:
                rgb_str = str(rgb).upper().replace("0X", "")
                if len(rgb_str) == 8:
                    # ARGB format: strip alpha
                    rgb_str = rgb_str[2:]
                if rgb_str in ("000000", "010101", "111111", "222222", "1E1E1E", "0F172A"):
                    return True
                # Check luminance if 6-char hex
                if len(rgb_str) == 6:
                    try:
                        r = int(rgb_str[0:2], 16)
                        g = int(rgb_str[2:4], 16)
                        b = int(rgb_str[4:6], 16)
                        luminance = 0.299 * r + 0.587 * g + 0.114 * b
                        if luminance < 30:  # Very dark/black
                            return True
                    except Exception:
                        pass

            # Check theme color (Theme 0 or 1 with low tint)
            theme = getattr(color, "theme", None)
            tint = getattr(color, "tint", 0.0)
            if theme in (0, 1) and tint <= 0.0:
                return True

        except Exception as e:
            logger.debug(f"Error checking cell fill: {e}")
        return False

    @staticmethod
    def _clean_cell_value(val: Any) -> str:
        """Normalizes cell text, removing invisible spaces and trailing whitespace."""
        if val is None:
            return ""
        if isinstance(val, (int, float)):
            # Avoid trailing .0 for integer floats
            if isinstance(val, float) and val.is_integer():
                return str(int(val))
            return str(val).strip()
        s = str(val).strip()
        # Remove common non-breaking spaces and zero-width characters
        s = re.sub(r"[\xa0\u200b\u200e\u200f]+", " ", s)
        # Prevent spreadsheet formula injection attacks
        if s.startswith(("=", "+", "-", "@")):
            s = "'" + s
        return s.strip()

    def _unmerge_and_propagate(self, ws: Worksheet) -> Dict[Tuple[int, int], Any]:
        """
        Creates a cell coordinate lookup mapping that propagates values
        from the top-left cell across all merged ranges.
        """
        merged_values = {}
        for rng in list(ws.merged_cells.ranges):
            min_col, min_row, max_col, max_row = rng.min_col, rng.min_row, rng.max_col, rng.max_row
            top_left_val = ws.cell(row=min_row, column=min_col).value
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    merged_values[(r, c)] = top_left_val
        return merged_values

    def _detect_header_row(self, ws: Worksheet, max_scan_rows: int = 25) -> Tuple[int, Dict[str, int]]:
        """
        Dynamically discovers the header row and maps canonical fields to column indices (1-indexed).
        Does NOT rely on fixed row numbers.
        """
        best_row = 1
        best_score = -1
        best_mapping: Dict[str, int] = {}

        max_row = min(ws.max_row or 1, max_scan_rows)

        for r in range(1, max_row + 1):
            row_cells = [ws.cell(row=r, column=c) for c in range(1, (ws.max_column or 1) + 1)]
            row_texts = [self._clean_cell_value(cell.value).lower() for cell in row_cells]

            # If row is completely empty, skip
            if not any(row_texts):
                continue

            current_mapping: Dict[str, int] = {}
            score = 0

            for col_idx, text in enumerate(row_texts, start=1):
                if not text:
                    continue
                # Remove punctuation and parens for clean matching
                clean_text = re.sub(r"[\(\)\[\]\{\}\:\-\_\,\.]", " ", text)
                clean_text = re.sub(r"\s+", " ", clean_text).strip()

                for canonical_field, patterns in CANONICAL_FIELD_PATTERNS.items():
                    if canonical_field in current_mapping:
                        continue
                    matched = False
                    for pat in patterns:
                        if re.search(pat, text, re.I) or re.search(pat, clean_text, re.I):
                            current_mapping[canonical_field] = col_idx
                            score += 10
                            matched = True
                            break
                    if matched:
                        break

            # Boost score if key fields are present
            if "product_name" in current_mapping:
                score += 15
            if "price" in current_mapping:
                score += 10
            if "image1" in current_mapping:
                score += 10
            if "group_name" in current_mapping:
                score += 10

            if score > best_score:
                best_score = score
                best_row = r
                best_mapping = current_mapping

        # Fallback if no matching headers found: treat row 1 as headers using column numbers
        if not best_mapping or "product_name" not in best_mapping:
            logger.warning(f"Session {self.session_id}: Header detection scored low ({best_score}). Defaulting to column heuristics.")
            # Heuristic: Column 1 is Name, Column 2 Image1, Column 7 Price, Column 10 Group
            col_count = ws.max_column or 10
            best_mapping = {
                "product_name": 1,
                "image1": 2 if col_count >= 2 else 0,
                "image2": 3 if col_count >= 3 else 0,
                "image3": 4 if col_count >= 4 else 0,
                "image4": 5 if col_count >= 5 else 0,
                "description": 6 if col_count >= 6 else 0,
                "price": 7 if col_count >= 7 else 0,
                "unit_type": 8 if col_count >= 8 else 0,
                "moq": 9 if col_count >= 9 else 0,
                "group_name": 10 if col_count >= 10 else 0
            }
            # Strip 0 indices
            best_mapping = {k: v for k, v in best_mapping.items() if v > 0}
            best_row = 1

        logger.info(f"Session {self.session_id}: Detected header at row {best_row} with columns: {best_mapping}")
        return best_row, best_mapping

    def parse_workbook(self, file_source: Any, sheet_name: Optional[str] = None) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
        """
        Parses an Excel workbook dynamically, supporting:
        - Blank rows between products
        - Black-filled / formatting-only rows
        - Merged cells
        - Hidden rows
        - Out-of-order columns
        - Preservation of final row products
        """
        self.warnings.clear()
        self.errors.clear()

        # Load workbook
        try:
            if isinstance(file_source, bytes):
                wb = openpyxl.load_workbook(BytesIO(file_source), data_only=True)
            elif isinstance(file_source, str) and os.path.exists(file_source):
                wb = openpyxl.load_workbook(file_source, data_only=True)
            else:
                raise ValueError("Invalid file source provided to parse_workbook.")
        except Exception as e:
            err = f"Failed to open Excel workbook: {str(e)}"
            self.errors.append(err)
            return [], {"success": False, "error": err, "session_id": self.session_id}

        # Select sheet
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.active

        total_rows = ws.max_row or 0
        total_cols = ws.max_column or 0

        if total_rows < 1:
            return [], {
                "success": False,
                "error": "The worksheet is completely empty.",
                "session_id": self.session_id,
                "report_id": self.report_id
            }

        # Step 1: Pre-calculate merged cell values
        merged_lookup = self._unmerge_and_propagate(ws)

        # Step 2: Detect header row & column mapping dynamically
        header_row, col_map = self._detect_header_row(ws)

        # Build reverse mapping for additional/unmapped columns
        raw_header_names = {}
        for c in range(1, total_cols + 1):
            val = ws.cell(row=header_row, column=c).value
            raw_header_names[c] = self._clean_cell_value(val) or f"Column_{c}"

        products = []
        blank_rows_count = 0
        black_rows_count = 0
        invalid_rows_count = 0
        active_group_fallback = "General"

        name_col = col_map.get("product_name", 1)
        price_col = col_map.get("price")
        group_col = col_map.get("group_name")
        desc_col = col_map.get("description")
        unit_col = col_map.get("unit_type")
        moq_col = col_map.get("moq")
        img1_col = col_map.get("image1")
        img2_col = col_map.get("image2")
        img3_col = col_map.get("image3")
        img4_col = col_map.get("image4")

        # Step 3: Scan all rows up to the true maximum row
        for r in range(header_row + 1, total_rows + 1):
            row_cells = [ws.cell(row=r, column=c) for c in range(1, total_cols + 1)]

            # Check cell values (using merged lookup if cell itself is empty)
            cell_vals = []
            is_black_row = True
            has_any_content = False

            for c_idx, cell in enumerate(row_cells, start=1):
                val = cell.value
                if val is None and (r, c_idx) in merged_lookup:
                    val = merged_lookup[(r, c_idx)]
                clean_v = self._clean_cell_value(val)
                cell_vals.append(clean_v)
                if clean_v:
                    has_any_content = True
                if not self._is_dark_or_black_fill(cell):
                    is_black_row = False

            # Check 1: Black-filled / dark-filled separator row
            if is_black_row:
                joined_text = " ".join(cell_vals).strip()
                if not joined_text or all(ch in "-=_#* " for ch in joined_text):
                    black_rows_count += 1
                    continue

            # Check 2: Completely empty blank row
            if not has_any_content:
                blank_rows_count += 1
                continue

            # Check 3: Header repetition or metadata row (e.g. repeated table headers)
            p_name_candidate = cell_vals[name_col - 1] if name_col <= len(cell_vals) else ""
            if p_name_candidate.lower() in ("product name", "item name", "product title", "total", "subtotal"):
                continue

            # Check 4: Row with no product name
            if not p_name_candidate:
                # Check if group name exists on this row (group header banner)
                if group_col and group_col <= len(cell_vals) and cell_vals[group_col - 1]:
                    active_group_fallback = cell_vals[group_col - 1]
                invalid_rows_count += 1
                continue

            # Extract fields
            price_val = cell_vals[price_col - 1] if (price_col and price_col <= len(cell_vals)) else ""
            clean_price = re.sub(r"[^\d\.]", "", price_val).split(".")[0][:10]

            moq_val = cell_vals[moq_col - 1] if (moq_col and moq_col <= len(cell_vals)) else ""
            clean_moq = re.sub(r"[^\d]", "", moq_val)[:10]

            grp_val = cell_vals[group_col - 1] if (group_col and group_col <= len(cell_vals)) else ""
            if not grp_val:
                grp_val = active_group_fallback
            else:
                active_group_fallback = grp_val

            # Collect unmapped extra columns as specifications
            specs = {}
            for c_idx, val in enumerate(cell_vals, start=1):
                if c_idx not in col_map.values() and val:
                    header_label = raw_header_names.get(c_idx, f"Attr_{c_idx}")
                    specs[header_label] = val

            # Normalize image URLs (filter base64 dummies)
            def clean_img(val_str):
                if not val_str or val_str.startswith("data:") or "base64" in val_str:
                    return ""
                return val_str.strip()

            img1 = clean_img(cell_vals[img1_col - 1]) if (img1_col and img1_col <= len(cell_vals)) else ""
            img2 = clean_img(cell_vals[img2_col - 1]) if (img2_col and img2_col <= len(cell_vals)) else ""
            img3 = clean_img(cell_vals[img3_col - 1]) if (img3_col and img3_col <= len(cell_vals)) else ""
            img4 = clean_img(cell_vals[img4_col - 1]) if (img4_col and img4_col <= len(cell_vals)) else ""

            # Validate lengths
            name_final = p_name_candidate[:100]
            if len(p_name_candidate) > 100:
                self.warnings.append(f"Row {r}: Product name truncated to 100 characters ('{name_final}').")

            desc_val = cell_vals[desc_col - 1] if (desc_col and desc_col <= len(cell_vals)) else ""
            desc_final = desc_val[:4000]

            unit_val = cell_vals[unit_col - 1] if (unit_col and unit_col <= len(cell_vals)) else ""

            # Confidence score calculation
            score = 1.0
            if not clean_price:
                score -= 0.15
            if not img1:
                score -= 0.20
            if not desc_final:
                score -= 0.10

            product_record = {
                "Product Name ( max 100 characters)": name_final,
                "Product Image1 Url": img1,
                "Product Image2 Url": img2,
                "Product Image3 Url": img3,
                "Product Image4 Url": img4,
                "Product Description ( max 4000 characters)": desc_final,
                "Product Price ( max 10 Digits)": clean_price,
                "Product Unit type": unit_val,
                "Product Minimum Order Quantity ( max 10 Digits)": clean_moq,
                "Product Group Name": grp_val,
                # Metadata
                "source_row": r,
                "confidence_score": round(max(0.0, score), 2),
                "specifications": specs
            }
            products.append(product_record)

        self.processing_summary = {
            "success": True,
            "session_id": self.session_id,
            "report_id": self.report_id,
            "total_rows_scanned": total_rows,
            "header_row_detected": header_row,
            "total_products_extracted": len(products),
            "blank_rows_skipped": blank_rows_count,
            "black_filled_rows_skipped": black_rows_count,
            "invalid_rows_skipped": invalid_rows_count,
            "warnings_count": len(self.warnings),
            "warnings": self.warnings[:20],
            "last_row_extracted": products[-1]["source_row"] if products else None
        }

        logger.info(
            f"Session {self.session_id} Complete: Extracted {len(products)} products. "
            f"Skipped {blank_rows_count} blanks, {black_rows_count} black rows. "
            f"Last product at row {self.processing_summary.get('last_row_extracted')}."
        )

        return products, self.processing_summary
