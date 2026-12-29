from datetime import datetime
from pathlib import Path
import re
from urllib.parse import urljoin
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_SATP_URL = "https://www.satp.org/"

# Seed pages to inspect and discover real sub-links on SATP.
# Update/expand these once you inspect actual SATP Pakistan pages in your browser/log.
SEED_URLS_BY_DATASET = {
    "Fatalities": [
        "https://www.satp.org/datasheet-terrorist-attack/fatalities/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/casualties.htm",
    ],
    "Major Incidents": [
        "https://www.satp.org/datasheet-terrorist-attack/major-incidents/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/majorincidents.htm",
    ],
    "Suicide Attacks": [
        "https://www.satp.org/datasheet-terrorist-attack/suicide-attacks/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/suicideattacks.htm",
    ],
    "Arms Recovery": [
        "https://www.satp.org/datasheet-terrorist-attack/arms-recovery/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/arms_recovery.htm",
    ],
    "Explosions": [
        "https://www.satp.org/datasheet-terrorist-attack/explosions/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/explosions.htm",
    ],
    "Arrests": [
        "https://www.satp.org/datasheet-terrorist-attack/arrests/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/arrests.htm",
    ],
    "Surrenders": [
        "https://www.satp.org/datasheet-terrorist-attack/surrenders/pakistan",
        "https://www.satp.org/satporgtp/countries/pakistan/database/surrenders.htm",
    ],
    "Other Data": [
        "https://www.satp.org/datasheet-terrorist-attack/other-data/pakistan",
    ],
    "Terrorism-related Incidents": [
        "https://www.satp.org/datasheet-terrorist-attack/terrorism-related-incidents/pakistan",
    ],
    "Official Data": [
        "https://www.satp.org/datasheet-terrorist-attack/official-data/pakistan",
    ],
    "Archive Data": [
        "https://www.satp.org/datasheet-terrorist-attack/archive-data/pakistan",
    ],
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
DESCRIPTION_HEADER_KEYWORDS = (
    "description",
    "details",
    "incident",
    "summary",
    "remarks",
    "narrative",
    "notes",
    "report",
)
BOILERPLATE_PHRASES = (
    "copyright",
    "all rights reserved",
    "privacy policy",
    "terms of use",
    "south asia terrorism portal",
    "home |",
    "contact us",
    "sitemap",
)

# Friendly visual styles for Excel
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name="Calibri", size=11, italic=True, color="595959")
ZEBRA_FILL = PatternFill(start_color="F2F6FC", end_color="F2F6FC", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
BODY_FONT = Font(name="Calibri", size=10, color="1A1A1A")
LINK_FONT = Font(name="Calibri", size=10, color="0563C1", underline="single")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _clean_text(text: str) -> str:
    cleaned = ILLEGAL_XML_RE.sub("", text or "")
    return re.sub(r"\s+", " ", cleaned).strip()


def _sanitize_excel_value(value):
    if isinstance(value, str):
        return ILLEGAL_XML_RE.sub("", value)
    return value


def _parse_value(value: str):
    """Convert numeric strings (like '1,234' or '45') into real Excel numbers."""
    text = _clean_text(value)
    if not text:
        return ""
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+", text) or re.fullmatch(r"-?\d+", text):
        try:
            return int(text.replace(",", ""))
        except ValueError:
            return text
    if re.fullmatch(r"-?\d+\.\d+", text):
        try:
            return float(text)
        except ValueError:
            return text
    return text


def _safe_sheet_title(name: str, used_titles: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", name).strip()[:31] or "Sheet"
    candidate = cleaned
    counter = 2
    while candidate in used_titles:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1
    used_titles.add(candidate)
    return candidate


def _extract_year_from_text_or_url(text: str, default_label: str) -> str:
    match = re.search(r"\b(19\d{2}|20\d{2})\b", text)
    return match.group(1) if match else default_label


def _is_year_in_range(year_label: str, start_year: int, end_year: int) -> bool:
    if re.fullmatch(r"\d{4}", year_label):
        return start_year <= int(year_label) <= end_year
    return True


def _table_has_description_column(headers: list[str]) -> bool:
    return any(
        any(keyword in (h or "").lower() for keyword in DESCRIPTION_HEADER_KEYWORDS)
        for h in headers
    )


def _is_boilerplate(text: str) -> bool:
    lowered = text.lower()
    return any(phrase in lowered for phrase in BOILERPLATE_PHRASES)


def _discover_relevant_links(
    html: str,
    page_url: str,
    start_year: int,
    end_year: int,
) -> list[str]:
    soup = BeautifulSoup(html, "html.parser")
    found: list[str] = []
    seen: set[str] = {page_url}

    for anchor in soup.find_all("a", href=True):
        href = (anchor["href"] or "").strip()
        if not href or href.startswith(("#", "mailto:", "javascript:")):
            continue

        full_url = urljoin(page_url, href)
        if "satp.org" not in full_url.lower():
            continue

        link_text = _clean_text(anchor.get_text(" ", strip=True))
        combined = f"{full_url} {link_text}".lower()

        other_countries = (
            "india", "afghanistan", "bangladesh", "srilanka", "sri-lanka",
            "nepal", "bhutan", "maldives", "myanmar",
        )
        if "pakistan" not in combined and any(c in combined for c in other_countries):
            continue

        year_matches = re.findall(r"\b(19\d{2}|20\d{2})\b", combined)
        if year_matches:
            years_in_range = [int(y) for y in year_matches if start_year <= int(y) <= end_year]
            if not years_in_range:
                continue

        if full_url not in seen:
            seen.add(full_url)
            found.append(full_url)

    return found[:15]


def _extract_prose_descriptions(
    soup: BeautifulSoup,
    source_url: str,
    dataset: str,
    inferred_year: str,
    start_year: int,
    end_year: int,
) -> list[tuple[str, list]]:
    """Extract paragraph, div, and list-item incident descriptions as fallback rows."""
    prose_rows: list[tuple[str, list]] = []
    seen_texts: set[str] = set()

    # Remove nested tables so we don't duplicate table data as prose
    for tag in soup.find_all(["script", "style", "nav", "header", "footer", "form", "table"]):
        tag.decompose()

    candidates = soup.find_all(["p", "div", "li"])
    for el in candidates:
        # Avoid outer wrapper divs that repeat child paragraph/div text
        if el.name == "div" and el.find(["p", "div", "table"]):
            continue

        txt = _clean_text(el.get_text(" ", strip=True))
        if len(txt) < 35 or len(txt) > 3000:
            continue
        if _is_boilerplate(txt) or txt in seen_texts:
            continue
        seen_texts.add(txt)

        row_year = _extract_year_from_text_or_url(txt, inferred_year)
        if not _is_year_in_range(row_year, start_year, end_year):
            continue

        # Row layout: [Dataset, Description, Source Page, ExtraColumn1...]
        prose_rows.append((row_year, [dataset, txt, source_url]))

    return prose_rows


def _extract_structured_rows_from_html(
    html: str,
    source_url: str,
    dataset: str,
    start_year: int,
    end_year: int,
) -> tuple[list[str], list[tuple[str, list]]]:
    """
    Parse HTML tables into columns and populate Description from narrative
    columns or, when absent, from <p>/<div>/<li> incident descriptions.
    Returns (extra_column_headers, list_of_(year_key, [Dataset, Description, Source Page, ...])).
    """
    soup = BeautifulSoup(html, "html.parser")
    year_range_label = f"{start_year}-{end_year}"
    inferred_year = _extract_year_from_text_or_url(source_url, year_range_label)

    best_extra_headers: list[str] = []
    extracted_rows: list[tuple[str, list]] = []
    found_table_description = False

    for table in soup.find_all("table"):
        raw_table_rows: list[list[str]] = []
        for tr in table.find_all("tr"):
            cells = [
                _clean_text(cell.get_text(" ", strip=True))
                for cell in tr.find_all(["th", "td"])
            ]
            if sum(1 for c in cells if c) >= 2:
                raw_table_rows.append(cells)

        if len(raw_table_rows) < 2:
            continue

        first_tr = table.find("tr")
        has_th = bool(first_tr and first_tr.find_all("th"))
        if has_th:
            table_headers = raw_table_rows[0]
            data_rows = raw_table_rows[1:]
        else:
            if all(len(c) <= 40 for c in raw_table_rows[0]):
                table_headers = raw_table_rows[0]
                data_rows = raw_table_rows[1:]
            else:
                max_cols = max(len(r) for r in raw_table_rows)
                table_headers = [f"Column {i + 1}" for i in range(max_cols)]
                data_rows = raw_table_rows

        clean_headers = [
            h if h else f"Column {i + 1}" for i, h in enumerate(table_headers)
        ]

        desc_col_idx = next(
            (
                i
                for i, h in enumerate(clean_headers)
                if any(k in h.lower() for k in DESCRIPTION_HEADER_KEYWORDS)
            ),
            None,
        )
        if desc_col_idx is not None:
            found_table_description = True

        extra_headers = [
            h for i, h in enumerate(clean_headers) if i != desc_col_idx
        ]
        if len(extra_headers) > len(best_extra_headers):
            best_extra_headers = extra_headers

        for cells in data_rows:
            row_year = _extract_year_from_text_or_url(" ".join(cells), inferred_year)
            if not _is_year_in_range(row_year, start_year, end_year):
                continue

            if desc_col_idx is not None and desc_col_idx < len(cells):
                description = cells[desc_col_idx]
                remaining_cells = [
                    _parse_value(c) for i, c in enumerate(cells) if i != desc_col_idx
                ]
            else:
                description = ""
                remaining_cells = [_parse_value(c) for c in cells]

            extracted_rows.append(
                (row_year, [dataset, description, source_url] + remaining_cells)
            )

    # Fallback: if tables lacked a description column, extract <p>/<div>/<li> narratives
    if not found_table_description:
        prose_rows = _extract_prose_descriptions(
            BeautifulSoup(html, "html.parser"),
            source_url=source_url,
            dataset=dataset,
            inferred_year=inferred_year,
            start_year=start_year,
            end_year=end_year,
        )
        if prose_rows:
            # Attach prose descriptions to existing table rows if counts match, else append
            unfilled_indices = [
                i for i, (_, row) in enumerate(extracted_rows) if not row[1]
            ]
            if unfilled_indices and len(prose_rows) >= len(unfilled_indices):
                for idx_row, (_, prose_row) in zip(unfilled_indices, prose_rows):
                    extracted_rows[idx_row][1][1] = prose_row[1]
            else:
                extracted_rows.extend(prose_rows)

    return best_extra_headers, extracted_rows


def _style_year_sheet(ws, year_label: str, headers: list[str], rows: list[list]) -> None:
    """Apply clean, easy-to-read formatting to a single year's worksheet."""
    num_cols = max(len(headers), 1)
    last_col_letter = get_column_letter(num_cols)

    ws.merge_cells(f"A1:{last_col_letter}1")
    title_cell = ws["A1"]
    title_cell.value = _sanitize_excel_value(f"SATP Pakistan Data - Year {year_label}")
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f"A2:{last_col_letter}2")
    sub_cell = ws["A2"]
    sub_cell.value = _sanitize_excel_value(
        f"Total rows for {year_label}: {len(rows)}  |  "
        "Tip: Use the dropdown arrows on row 4 to filter by Dataset or any column."
    )
    sub_cell.font = SUBTITLE_FONT
    sub_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[3].height = 8

    header_row_idx = 4
    ws.row_dimensions[header_row_idx].height = 26
    for col_idx in range(1, num_cols + 1):
        header_val = headers[col_idx - 1] if col_idx - 1 < len(headers) else f"Column {col_idx}"
        cell = ws.cell(row=header_row_idx, column=col_idx, value=_sanitize_excel_value(header_val))
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_WRAP
        cell.border = THIN_BORDER

    for row_offset, row_data in enumerate(rows):
        excel_row_idx = header_row_idx + 1 + row_offset
        padded = row_data + [""] * (num_cols - len(row_data))
        padded = padded[:num_cols]
        fill = ZEBRA_FILL if row_offset % 2 == 1 else WHITE_FILL

        for col_idx, value in enumerate(padded, start=1):
            clean_val = _sanitize_excel_value(value)
            cell = ws.cell(row=excel_row_idx, column=col_idx, value=clean_val)
            cell.fill = fill
            cell.border = THIN_BORDER

            header_name = headers[col_idx - 1] if col_idx - 1 < len(headers) else ""
            if header_name == "Source Page" and isinstance(clean_val, str) and clean_val.startswith("http"):
                cell.value = "Open Source Page"
                cell.hyperlink = clean_val
                cell.font = LINK_FONT
                cell.alignment = CENTER_WRAP
            elif isinstance(clean_val, (int, float)):
                cell.font = BODY_FONT
                cell.alignment = CENTER_WRAP
            else:
                cell.font = BODY_FONT
                cell.alignment = LEFT_WRAP

        desc_text = str(padded[1]) if len(padded) > 1 else ""
        ws.row_dimensions[excel_row_idx].height = 48 if len(desc_text) > 140 else 24

    ws.freeze_panes = f"A{header_row_idx + 1}"
    if rows:
        ws.auto_filter.ref = f"A{header_row_idx}:{last_col_letter}{header_row_idx + len(rows)}"

    for col_idx in range(1, num_cols + 1):
        col_letter = get_column_letter(col_idx)
        header_label = str(headers[col_idx - 1]) if col_idx - 1 < len(headers) else ""
        if header_label == "Description":
            ws.column_dimensions[col_letter].width = 65
            continue
        max_len = len(header_label)
        for row_idx in range(header_row_idx + 1, min(header_row_idx + 1 + len(rows), 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)


def _build_summary_sheet(
    ws,
    start_year: int,
    end_year: int,
    summary_items: list[tuple[str, str, int]],
) -> None:
    """Create a super simple 'Start Here' overview tab linking to each year."""
    ws.title = "Start Here"
    ws.merge_cells("A1:C1")
    ws["A1"].value = "SATP Pakistan Data - By Year"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:C2")
    ws["A2"].value = (
        f"Years requested: {start_year} to {end_year}  |  "
        f"Generated: {datetime.now().strftime('%B %d, %Y %I:%M %p')}"
    )
    ws["A2"].font = SUBTITLE_FONT
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[3].height = 10

    headers = ["Year", "Rows Found", "Go To Sheet"]
    ws.row_dimensions[4].height = 26
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=text)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_WRAP
        cell.border = THIN_BORDER

    for idx, (year_label, sheet_name, count) in enumerate(summary_items):
        r = 5 + idx
        fill = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
        safe_ref = sheet_name.replace("'", "''")

        c1 = ws.cell(row=r, column=1, value=_sanitize_excel_value(year_label))
        c1.font = BODY_FONT
        c1.fill = fill
        c1.alignment = CENTER_WRAP
        c1.border = THIN_BORDER

        c2 = ws.cell(row=r, column=2, value=count)
        c2.font = BODY_FONT
        c2.fill = fill
        c2.alignment = CENTER_WRAP
        c2.border = THIN_BORDER

        c3 = ws.cell(row=r, column=3, value=f"Open '{sheet_name}'")
        c3.hyperlink = f"#'{safe_ref}'!A1"
        c3.font = LINK_FONT
        c3.fill = fill
        c3.alignment = CENTER_WRAP
        c3.border = THIN_BORDER
        ws.row_dimensions[r].height = 22

    total_row = 5 + len(summary_items)
    t1 = ws.cell(row=total_row, column=1, value="TOTAL ROWS")
    t1.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
    t1.alignment = CENTER_WRAP
    t1.border = THIN_BORDER
    t2 = ws.cell(row=total_row, column=2, value=f"=SUM(B5:B{total_row - 1})")
    t2.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
    t2.alignment = CENTER_WRAP
    t2.border = THIN_BORDER
    t3 = ws.cell(row=total_row, column=3, value="")
    t3.border = THIN_BORDER
    ws.row_dimensions[total_row].height = 24

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 28


def _year_sort_key(year_label: str):
    if re.fullmatch(r"\d{4}", year_label):
        return (0, int(year_label))
    return (1, year_label)


def download_and_export_workbook(
    selected_datasets: list[str],
    start_year: int,
    end_year: int,
    output_folder: Path,
    on_progress=None,
    on_log=None,
    cancel_event=None,
) -> Path:
    """Fetch selected SATP datasets and write one .xlsx workbook with one sheet per year."""

    def log(msg: str) -> None:
        if on_log:
            on_log(msg)

    def report(value: float, status: str) -> None:
        if on_progress:
            on_progress(value, status)

    output_folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    workbook_path = output_folder / f"SATP_Pakistan_{start_year}_{end_year}_{stamp}.xlsx"

    session = requests.Session()
    session.headers.update(HEADERS)

    rows_by_year: dict[str, list[list]] = {}
    headers_by_year: dict[str, list[str]] = {}
    seen_keys: set[tuple] = set()

    total = max(len(selected_datasets), 1)
    total_records = 0

    for idx, dataset in enumerate(selected_datasets):
        if cancel_event and cancel_event.is_set():
            log("Download cancelled by user.")
            report(0.0, "Cancelled.")
            return workbook_path

        base_pct = (idx / total) * 85.0
        report(base_pct, f"Fetching {dataset} ({idx + 1}/{total})...")
        log(f"Starting dataset: {dataset}")

        seed_urls = SEED_URLS_BY_DATASET.get(dataset, [BASE_SATP_URL])
        visited_urls: set[str] = set()
        urls_to_fetch: list[str] = list(seed_urls)

        while urls_to_fetch:
            if cancel_event and cancel_event.is_set():
                break

            url = urls_to_fetch.pop(0)
            if url in visited_urls:
                continue
            visited_urls.add(url)

            try:
                resp = session.get(url, timeout=20)
                if resp.status_code == 200 and resp.text.strip():
                    page_headers, extracted = _extract_structured_rows_from_html(
                        resp.text, url, dataset, start_year, end_year
                    )

                    added_for_page = 0
                    for row_year, row_values in extracted:
                        dedup_key = (row_year, tuple(str(x) for x in row_values))
                        if dedup_key not in seen_keys:
                            seen_keys.add(dedup_key)
                            rows_by_year.setdefault(row_year, []).append(row_values)
                            if len(page_headers) > len(headers_by_year.get(row_year, [])):
                                headers_by_year[row_year] = page_headers
                            added_for_page += 1
                            total_records += 1

                    log(f"  {url} -> {added_for_page} unique row(s)")

                    if url in seed_urls and len(visited_urls) <= 5:
                        discovered = _discover_relevant_links(
                            resp.text, resp.url, start_year, end_year
                        )
                        for sub_url in discovered:
                            if sub_url not in visited_urls and sub_url not in urls_to_fetch:
                                urls_to_fetch.append(sub_url)
                else:
                    log(f"  {url} -> HTTP {resp.status_code}")
            except requests.RequestException as exc:
                log(f"  {url} -> Request error: {exc}")

        end_pct = ((idx + 1) / total) * 85.0
        report(end_pct, f"Completed {dataset}.")

    report(92.0, "Building year sheets...")
    log("Building Excel workbook sheets...")

    wb = Workbook()
    summary_ws = wb.active
    used_titles: set[str] = {"Start Here"}
    summary_items: list[tuple[str, str, int]] = []

    if rows_by_year:
        sorted_years = sorted(rows_by_year.keys(), key=_year_sort_key)
        for year_label in sorted_years:
            sheet_title = _safe_sheet_title(year_label, used_titles)
            ws = wb.create_sheet(title=sheet_title)
            extra_headers = headers_by_year.get(year_label) or []
            final_headers = ["Dataset", "Description", "Source Page"] + extra_headers
            year_rows = [
                [_sanitize_excel_value(v) for v in r]
                for r in rows_by_year[year_label]
            ]

            _style_year_sheet(ws, year_label, final_headers, year_rows)
            summary_items.append((year_label, sheet_title, len(year_rows)))
    else:
        fallback_year = f"{start_year}-{end_year}"
        sheet_title = _safe_sheet_title(fallback_year, used_titles)
        ws = wb.create_sheet(title=sheet_title)
        fallback_rows = [[
            "None",
            "No table data or incident descriptions were found for the selected years.",
            BASE_SATP_URL,
        ]]
        _style_year_sheet(ws, fallback_year, ["Dataset", "Description", "Source Page"], fallback_rows)
        summary_items.append((fallback_year, sheet_title, 0))

    _build_summary_sheet(summary_ws, start_year, end_year, summary_items)

    report(96.0, "Saving combined Excel workbook...")
    try:
        wb.save(workbook_path)
    except Exception as exc:
        log(f"ERROR saving workbook: {type(exc).__name__}: {exc}")
        raise

    report(100.0, f"Done - saved {total_records} row(s) across {len(summary_items)} year tab(s)")
    log(f"Exported workbook: {workbook_path}")
    return workbook_path