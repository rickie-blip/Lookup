"""Excel enrichment workflow for appending image URLs row by row."""

from __future__ import annotations

import logging
import time
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence

import requests
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import (
    IMAGE_COLUMNS,
    LOOKUP_COLUMN_CANDIDATES,
    NO_IMAGE_FOUND,
    OUTPUT_SHEET_SUFFIX,
    RATE_LIMIT_SECONDS,
    SAVE_EVERY_N_ROWS,
)
from web_image_client import search_web_images

ProgressCallback = Callable[[int, int, str], None]
LogCallback = Callable[[str], None]


def normalize_query(value: object) -> str:
    """Normalize query text for consistent caching and API usage."""
    if value is None:
        return ""
    return str(value).strip()


def build_image_cells(image_urls: List[str]) -> List[str]:
    """Return exactly four cells for the output image columns."""
    filled = image_urls[:4]
    if len(filled) < 4:
        filled.extend([NO_IMAGE_FOUND] * (4 - len(filled)))
    return filled


def normalize_header(value: object) -> str:
    """Normalize header text for resilient column matching."""
    return normalize_query(value).casefold()


def _header_score(header_values: List[str], candidates: List[str]) -> int:
    """Score potential header rows so we can detect the real header line."""
    if not header_values:
        return 0

    keyword_tokens = {
        "item",
        "title",
        "name",
        "product",
        "sku",
        "article",
        "handle",
        "universe",
    }
    score = 0
    for header in header_values:
        if not header:
            continue
        if header in candidates:
            score += 10
        if any(token in header for token in keyword_tokens):
            score += 3
        if 1 <= len(header) <= 40:
            score += 1
    return score


def detect_header_row(sheet: Worksheet, max_scan_rows: int = 20) -> int:
    """Detect which row contains actual column headers."""
    candidates = [name.casefold() for name in LOOKUP_COLUMN_CANDIDATES]
    best_row = 1
    best_score = -1

    sheet_max_row = sheet.max_row or max_scan_rows
    upper_row = min(max_scan_rows, sheet_max_row)
    for row_idx in range(1, upper_row + 1):
        row_headers = [normalize_header(cell.value) for cell in sheet[row_idx]]
        score = _header_score(row_headers, candidates)
        if score > best_score:
            best_score = score
            best_row = row_idx

    return best_row


def find_lookup_column_index(sheet: Worksheet, header_row: int) -> Optional[int]:
    """Find preferred lookup column index by candidate names."""
    header_values = [normalize_header(cell.value) for cell in sheet[header_row]]
    candidates = [name.casefold() for name in LOOKUP_COLUMN_CANDIDATES]

    for candidate in candidates:
        for col_index, header in enumerate(header_values, start=1):
            if header == candidate:
                return col_index

    # Fallback: partial match on meaningful lookup words.
    lookup_words = ("title", "item", "name", "product", "sku", "article", "handle", "universe")
    for col_index, header in enumerate(header_values, start=1):
        if header and any(word in header for word in lookup_words):
            return col_index

    # Last resort: first non-empty header cell.
    for col_index, header in enumerate(header_values, start=1):
        if header:
            return col_index
    return None


def ensure_unique_sheet_title(workbook, desired_title: str) -> str:
    """Generate a unique sheet title if the desired one already exists."""
    if desired_title not in workbook.sheetnames:
        return desired_title

    counter = 2
    while True:
        candidate = f"{desired_title}_{counter}"
        if candidate not in workbook.sheetnames:
            return candidate
        counter += 1


def add_image_headers(sheet: Worksheet, header_row: int) -> Dict[str, int]:
    """Append image header columns and return their column indexes."""
    start_col = sheet.max_column + 1
    positions: Dict[str, int] = {}

    for offset, header in enumerate(IMAGE_COLUMNS):
        col_index = start_col + offset
        sheet.cell(row=header_row, column=col_index, value=header)
        positions[header] = col_index

    return positions


def enrich_products_excel(
    input_file: Path,
    output_file: Path,
    domains: Optional[Sequence[str]] = None,
    progress_callback: Optional[ProgressCallback] = None,
    log_callback: Optional[LogCallback] = None,
) -> None:
    """Duplicate input sheet, then enrich rows one by one with web image URLs."""
    if log_callback:
        log_callback(f"Opening workbook: {input_file}")
    try:
        workbook = load_workbook(input_file)
    except Exception as exc:  # pylint: disable=broad-except
        logging.exception("Failed to read Excel file '%s': %s", input_file, exc)
        if log_callback:
            log_callback(f"Failed to read workbook: {exc}")
        return

    source_sheet = workbook.active
    duplicate_sheet = workbook.copy_worksheet(source_sheet)
    duplicate_sheet.title = ensure_unique_sheet_title(
        workbook, f"{source_sheet.title}{OUTPUT_SHEET_SUFFIX}"
    )
    if log_callback:
        log_callback(f"Created duplicate sheet: {duplicate_sheet.title}")

    header_row = detect_header_row(duplicate_sheet)
    if log_callback:
        log_callback(f"Detected header row: {header_row}")

    lookup_col_index = find_lookup_column_index(duplicate_sheet, header_row=header_row)
    if lookup_col_index is None:
        available_headers = [
            normalize_query(cell.value)
            for cell in duplicate_sheet[header_row]
            if normalize_query(cell.value)
        ]
        logging.error(
            "No lookup column found on header row %s. Expected one of: %s. Found headers: %s",
            header_row,
            ", ".join(LOOKUP_COLUMN_CANDIDATES),
            ", ".join(available_headers),
        )
        if log_callback:
            log_callback(
                f"No lookup column found on row {header_row}. "
                f"Headers: {', '.join(available_headers) or 'None'}"
            )
        return

    selected_header = normalize_query(duplicate_sheet.cell(row=header_row, column=lookup_col_index).value)
    if log_callback:
        log_callback(f"Using lookup column: {selected_header} (column {lookup_col_index})")

    image_col_positions = add_image_headers(duplicate_sheet, header_row=header_row)

    # Save once immediately so duplicated sheet exists before processing starts.
    try:
        workbook.save(output_file)
    except Exception as exc:  # pylint: disable=broad-except
        logging.exception("Failed to create output workbook '%s': %s", output_file, exc)
        if log_callback:
            log_callback(f"Failed to create output workbook: {exc}")
        return

    cache: Dict[str, List[str]] = {}
    total_rows = max(duplicate_sheet.max_row - header_row, 0)
    processed = 0
    if log_callback:
        log_callback(f"Starting enrichment for {total_rows} rows.")

    for row_index in range(header_row + 1, duplicate_sheet.max_row + 1):
        raw_value = duplicate_sheet.cell(row=row_index, column=lookup_col_index).value
        query = normalize_query(raw_value)
        processed += 1
        print(f"[{processed}/{total_rows}] Processing product: {query or '<empty>'}")
        if progress_callback:
            progress_callback(processed, total_rows, query or "<empty>")

        if not query:
            image_cells = [NO_IMAGE_FOUND] * 4
        else:
            cache_key = query.casefold()
            if cache_key in cache:
                image_cells = build_image_cells(cache[cache_key])
            else:
                try:
                    image_urls = search_web_images(query=query, domains=domains)
                    if not image_urls:
                        logging.warning("No images found for product: %s", query)
                        if log_callback:
                            log_callback(f"No images found: {query}")
                    cache[cache_key] = image_urls
                    image_cells = build_image_cells(image_urls)
                except requests.RequestException as exc:
                    logging.error("Network/API failure for '%s': %s", query, exc)
                    if log_callback:
                        log_callback(f"Network/API error for {query}: {exc}")
                    cache[cache_key] = []
                    image_cells = [NO_IMAGE_FOUND] * 4
                except Exception as exc:  # pylint: disable=broad-except
                    logging.error("Unhandled error for '%s': %s", query, exc)
                    if log_callback:
                        log_callback(f"Unhandled error for {query}: {exc}")
                    cache[cache_key] = []
                    image_cells = [NO_IMAGE_FOUND] * 4
                finally:
                    time.sleep(RATE_LIMIT_SECONDS)

        for idx, header in enumerate(IMAGE_COLUMNS):
            col_index = image_col_positions[header]
            duplicate_sheet.cell(row=row_index, column=col_index, value=image_cells[idx])

        if processed % SAVE_EVERY_N_ROWS == 0:
            try:
                workbook.save(output_file)
            except Exception as exc:  # pylint: disable=broad-except
                logging.exception(
                    "Failed while saving output workbook during row %s: %s", row_index, exc
                )
                if log_callback:
                    log_callback(f"Save failed during row {row_index}: {exc}")
                return

    try:
        workbook.save(output_file)
        logging.info("Successfully wrote output file: %s", output_file.resolve())
        if log_callback:
            log_callback(f"Completed. Output saved to: {output_file}")
    except Exception as exc:  # pylint: disable=broad-except
        logging.exception("Failed to write output Excel file '%s': %s", output_file, exc)
        if log_callback:
            log_callback(f"Final save failed: {exc}")
