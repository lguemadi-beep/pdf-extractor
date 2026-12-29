"""
excel_writer.py
----------------
Takes a list of PdfResult objects (see extractor.py) and writes a
professionally formatted .xlsx workbook:

  - "Summary"     : one row per PDF (name, pages, #tables, #fields, status)
  - "Fields"      : every Key/Value pair found, one row per pair
  - "Tables"      : every table found, stacked with source file/page columns
  - "Table_<n>"   : (optional) each table also gets its own clean sheet

Formatting: header styling, frozen header row, autosized columns,
banded rows, autofilter, and a document-wide color theme.
"""

from __future__ import annotations

import logging
import os
import time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from .extractor import PdfResult
from .facture_parser import Facture

logger = logging.getLogger("pdf_extractor")

# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
TITLE_FONT = Font(color="1F4E78", bold=True, size=16, name="Calibri")
SUBTITLE_FONT = Font(color="595959", italic=True, size=10, name="Calibri")
BAND_FILL = PatternFill(start_color="EEF3F8", end_color="EEF3F8", fill_type="solid")
ERROR_FILL = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=False)
TOTAL_FONT = Font(bold=True, size=11, name="Calibri")
TOTAL_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
NUMBER_FORMAT = "#,##0.00"

# Fixed dropdown choices for the "Owner CPM / BA" column.
OWNER_OPTIONS = ["Lacette Sabrina", "Med Hacene Riadh", "Kenza Ghidouche", "Salima Saidi"]

# Fixed dropdown choices for the "Status" column.
SERVICE_FAIT_OPTIONS = ["Oui", "Non"]
STATUS_OPTIONS = ["Transmis pour la DA", "Basculer vers le PO", "Faire le GR", "GR Done", "Déposer la facture"]


def _add_dropdown(ws: Worksheet, options: list[str], column_index: int, first_row: int, last_row: int = 1000, title: str = "") -> None:
    """Restrict a column to a fixed list of options via an Excel dropdown."""
    formula = '"' + ",".join(options) + '"'
    dv = DataValidation(
        type="list",
        formula1=formula,
        allow_blank=True,
        showDropDown=False,
        showErrorMessage=True,
        showInputMessage=True,
    )
    dv.error = "Choisissez une valeur dans la liste."
    dv.errorTitle = "Valeur invalide"
    dv.prompt = "Sélectionnez une valeur dans la liste."
    dv.promptTitle = title
    col_letter = get_column_letter(column_index)
    dv.add(f"{col_letter}{first_row}:{col_letter}{last_row}")
    ws.add_data_validation(dv)


def _make_columns_readonly(ws: Worksheet, columns: list[int], first_row: int, last_row: int = 1000) -> None:
    """
    Blocks manual edits to the given columns WITHOUT using Excel sheet
    protection — confirmed by direct testing that turning on sheet
    protection (ws.protection.sheet = True) makes the Owner/Status
    dropdown arrows stop appearing in at least one real-world Excel
    install, which matters more than strict enforcement. Instead, each
    cell gets a "reject everything" custom data validation rule: typing
    any new value shows an error and the edit is rejected, while the
    existing extracted value stays exactly as written by the app. This
    coexists cleanly with the separate Owner/Status list validations
    since data validation doesn't depend on sheet protection at all.
    """
    for col in columns:
        col_letter = get_column_letter(col)
        dv = DataValidation(
            type="custom",
            formula1="FALSE()",
            allow_blank=True,
            showDropDown=False,
            showErrorMessage=True,
            showInputMessage=False,
        )
        dv.error = "Cette colonne est générée automatiquement et n'est pas modifiable."
        dv.errorTitle = "Colonne en lecture seule"
        dv.add(f"{col_letter}{first_row}:{col_letter}{last_row}")
        ws.add_data_validation(dv)


def _protect_extracted_columns(
    ws: Worksheet,
    locked_columns: list[int],
    editable_columns: list[int],
    first_row: int,
    last_row: int = 1000,
) -> None:
    """
    Marks the extracted-data columns as locked and the manual tracking
    columns (Owner CPM / BA, Affectation, Status) as unlocked — but does
    NOT turn on sheet protection itself. Confirmed by direct testing:
    enabling sheet protection (even with these same cells correctly
    unlocked) makes the Owner/Status dropdown arrows stop appearing in at
    least one real-world Excel install, which matters more than strict
    read-only enforcement. If read-only enforcement is wanted, it can be
    turned on manually in Excel via Review > Protect Sheet — the correct
    locked/unlocked state per column is already baked in, so that will
    "just work" without needing to redo anything.
    """
    for row in range(first_row, last_row + 1):
        for col in locked_columns:
            ws.cell(row=row, column=col).protection = Protection(locked=True)
        for col in editable_columns:
            ws.cell(row=row, column=col).protection = Protection(locked=False)


def _protection_enabled() -> bool:
    """Sheet protection on/off, from config.json ("protect_sheet", default True)."""
    try:
        from .config import load_config
        cfg = load_config()
        return True if cfg is None else bool(cfg.protect_sheet)
    except Exception:
        return True


def _enable_sheet_protection(ws: Worksheet, first_data_row: int, last_row: int = 1000) -> None:
    """
    Real protection (no password) of columns A-F against ANY change — typing,
    the Delete key, paste, cut. Columns G-L stay editable on every row down
    to `last_row` (not only the rows that already have data), so the Owner /
    Status / Service Fait dropdowns also work on rows added later. Users can
    still filter, resize columns/rows and select any cell.
    """
    for row in range(first_data_row, last_row + 1):
        for col in range(1, 7):
            ws.cell(row=row, column=col).protection = Protection(locked=True)
        for col in range(7, 13):
            ws.cell(row=row, column=col).protection = Protection(locked=False)
    prot = ws.protection
    prot.sheet = True
    prot.formatColumns = False   # allowed: resize columns
    prot.formatRows = False      # allowed: resize rows
    prot.autoFilter = False      # allowed: use filters
    prot.sort = False            # allowed (only affects unlocked cells)
    prot.selectLockedCells = False
    prot.selectUnlockedCells = False


def _write_header(ws: Worksheet, headers: list[str], row: int = 1) -> None:
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col_idx, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    ws.freeze_panes = ws.cell(row=row + 1, column=1)
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"
    ws.row_dimensions[row].height = 30


def _autosize(
    ws: Worksheet,
    min_width: int = 10,
    max_width: int = 60,
    start_row: int = 1,
    column_min_overrides: dict[int, int] | None = None,
    column_max_overrides: dict[int, int] | None = None,
) -> None:
    """
    Auto-size each column from its actual data, ignoring rows above
    start_row — this matters because the merged title/subtitle block at
    the top of each sheet can contain a long string (e.g. "Dossier
    source: ... | Factures: 21 | Lignes: 26") that would otherwise
    inflate the first column's width far beyond its real content.

    column_min_overrides lets specific columns (by 1-based index) use a
    higher minimum — used for the Owner/Status dropdown columns so they're
    wide enough for the longest option even before anyone picks a value.
    column_max_overrides lets specific columns use a higher (or lower)
    cap than the shared max_width — used for the Description column so
    it follows its real (often long) content instead of being capped at
    the same width as every other column.
    """
    column_min_overrides = column_min_overrides or {}
    column_max_overrides = column_max_overrides or {}
    for col_cells in ws.columns:
        length = max(
            (len(str(c.value)) for c in col_cells if c.value is not None and c.row >= start_row),
            default=0,
        )
        col_index = col_cells[0].column
        col_letter = get_column_letter(col_index)
        col_min = max(min_width, column_min_overrides.get(col_index, 0))
        col_max = column_max_overrides.get(col_index, max_width)
        ws.column_dimensions[col_letter].width = max(col_min, min(col_max, length + 4))


def _band_rows(ws: Worksheet, start_row: int, end_row: int, n_cols: int) -> None:
    for r in range(start_row, end_row + 1):
        if (r - start_row) % 2 == 1:
            for c in range(1, n_cols + 1):
                ws.cell(row=r, column=c).fill = BAND_FILL
        for c in range(1, n_cols + 1):
            ws.cell(row=r, column=c).border = THIN_BORDER
            if ws.cell(row=r, column=c).alignment.horizontal is None:
                ws.cell(row=r, column=c).alignment = LEFT


def _title_block(ws: Worksheet, title: str, subtitle: str, span_cols: int) -> int:
    """Write a title + subtitle at the top of a sheet, return next free row."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span_cols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = TITLE_FONT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span_cols)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = SUBTITLE_FONT
    ws.row_dimensions[1].height = 24
    return 4  # header row starts here


def _facture_to_rows(fac: Facture) -> list[tuple]:
    """
    Flatten one Facture into (fournisseur, demandeur, numero, date, description,
    montant_ht, owner, affectation, status) rows. Owner/Affectation/Status are
    not extracted from the PDF — they're free-form tracking columns left blank
    (Status is left blank by default, to be picked from the dropdown) for
    manual follow-up in Excel; existing
    values already typed in for older rows are preserved on later runs.
    """
    if fac.lignes:
        return [
            (fac.societe, fac.demandeur, fac.numero, fac.date, ligne.designation, ligne.montant_ht, "", "", "", "", "", "")
            for ligne in fac.lignes
        ]
    # Invoice with no parsed line items: still show one row so it isn't lost
    return [(fac.societe, fac.demandeur, fac.numero, fac.date, "", fac.sous_total_ht, "", "", "", "", "", "")]


def _fill_factures_sheet(
    ws: Worksheet, rows: list[tuple], source_folder: str, invoice_count: int, title: str = "Factures Proforma"
) -> Worksheet:
    header_row = _title_block(
        ws,
        title,
        f"Dossier source : {source_folder}  |  Factures : {invoice_count}  |  Lignes : {len(rows)}",
        span_cols=12,
    )
    headers = [
        "Fournisseur", "Demandeur", "Numéro facture", "Date de facture", "Description", "Montant HT",
        "Owner CPM / BA", "Nom du projet / Affectation", "Status", "Service Fait", "DA", "PO",
    ]
    _write_header(ws, headers, row=header_row)
    _add_dropdown(ws, OWNER_OPTIONS, column_index=7, first_row=header_row + 1, title="Owner CPM / BA")
    _add_dropdown(ws, STATUS_OPTIONS, column_index=9, first_row=header_row + 1, title="Status")
    _add_dropdown(ws, SERVICE_FAIT_OPTIONS, column_index=10, first_row=header_row + 1, title="Service Fait")
    r = header_row + 1
    for row_vals in rows:
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            if c_idx == 6 and isinstance(val, (int, float)):
                cell.number_format = NUMBER_FORMAT
                cell.alignment = RIGHT
        r += 1

    last_data_row = r - 1

    # Grand-total row
    if rows:
        total_row = r
        ws.cell(row=total_row, column=1, value="TOTAL").font = TOTAL_FONT
        total_ht = sum(row[5] for row in rows if isinstance(row[5], (int, float)))
        cell = ws.cell(row=total_row, column=6, value=total_ht)
        cell.number_format = NUMBER_FORMAT
        cell.alignment = RIGHT
        cell.font = TOTAL_FONT
        for c in range(1, len(headers) + 1):
            ws.cell(row=total_row, column=c).fill = TOTAL_FILL
            ws.cell(row=total_row, column=c).border = THIN_BORDER
        r += 1

    _band_rows(ws, header_row + 1, max(r - 1, header_row + 1), len(headers))
    _autosize(
        ws, start_row=header_row,
        column_min_overrides={
            6: 16,
            7: max(len(o) for o in OWNER_OPTIONS) + 2,
            9: max(len(o) for o in STATUS_OPTIONS) + 2,
            10: 14,
            11: 16,
            12: 16,
        },
        column_max_overrides={5: 110},
    )
    # Applied LAST: fill/border operations above (_band_rows, TOTAL row) would
    # otherwise silently reset the per-cell locked/unlocked protection flag
    # set here, which is what made the Owner/Status dropdowns stop showing
    # once sheet protection was turned on.
    if last_data_row >= header_row + 1:
        _protect_extracted_columns(
            ws, locked_columns=[1, 2, 3, 4, 5, 6], editable_columns=[7, 8, 9, 10, 11, 12],
            first_row=header_row + 1, last_row=last_data_row,
        )
        _make_columns_readonly(ws, columns=[1, 2, 3, 4, 5, 6], first_row=header_row + 1, last_row=last_data_row)
    if _protection_enabled():
        _enable_sheet_protection(ws, header_row + 1)
    return ws


MONTHS_FR = [
    "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
    "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre",
]
UNKNOWN_MONTH = "Date inconnue"
_GENERIC_SHEETS = {"Summary", "Fields", "Tables"}


def _month_key(date_str) -> tuple[int, int] | None:
    """'15/10/2026' (dd/mm/yyyy) -> (2026, 10); None if not parseable."""
    if hasattr(date_str, "year") and hasattr(date_str, "month"):
        return date_str.year, date_str.month
    parts = str(date_str or "").strip().split("/")
    if len(parts) != 3:
        return None
    try:
        dd, mm, yy = int(parts[0]), int(parts[1]), int(parts[2])
    except ValueError:
        return None
    if yy < 100:
        yy += 2000
    if not 1 <= mm <= 12:
        return None
    return yy, mm


def _group_rows_by_month(rows: list[tuple]) -> list[tuple[str, list[tuple]]]:
    """
    Split rows into one group per month (chronological), named after the
    French month ("Octobre"). If the data spans several years the year is
    added ("Octobre 2026") so two Octobers never collide. Rows with an
    unreadable date go to a final "Date inconnue" sheet.
    """
    buckets: dict[tuple[int, int] | None, list[tuple]] = {}
    for row in rows:
        buckets.setdefault(_month_key(row[3]), []).append(row)
    keys = sorted(k for k in buckets if k is not None)
    multi_year = len({k[0] for k in keys}) > 1
    groups = []
    for k in keys:
        name = f"{MONTHS_FR[k[1] - 1]} {k[0]}" if multi_year else MONTHS_FR[k[1] - 1]
        groups.append((name, buckets[k]))
    if None in buckets:
        groups.append((UNKNOWN_MONTH, buckets[None]))
    return groups


def _load_existing_factures_sheet(output_path: Path) -> tuple[list[tuple], set[str]]:
    """
    If invoice_summary.xlsx already exists, read back every invoice sheet
    (the monthly sheets, or the legacy single "Factures" sheet) — data rows
    only, skipping title block, header and TOTAL row — so data extracted in
    earlier runs, including manually typed Owner / Affectation / Status
    values, is never lost. Rows are re-distributed into monthly sheets by
    write_workbook. Returns (existing_rows, existing_invoice_numbers).
    """
    if not output_path.exists():
        return [], set()
    try:
        existing_wb = load_workbook(str(output_path))
    except Exception:
        logger.warning("Could not read existing %s (will start fresh).", output_path.name)
        return [], set()

    rows: list[tuple] = []
    numeros: set[str] = set()
    seen_keys: set[tuple] = set()  # keys read from PREVIOUS sheets only
    for ws in existing_wb.worksheets:
        if ws.title in _GENERIC_SHEETS:
            continue
        sheet_keys: set[tuple] = set()
        header_row = None
        for r in range(1, min(ws.max_row, 15) + 1):
            if ws.cell(row=r, column=1).value == "Fournisseur":
                header_row = r
                break
        if header_row is None:
            continue
        for r in range(header_row + 1, ws.max_row + 1):
            first_cell = ws.cell(row=r, column=1).value
            if first_cell is None or first_cell == "TOTAL":
                continue
            row_vals = tuple(ws.cell(row=r, column=c).value for c in range(1, 13))
            row_vals = tuple(
                ("" if (i >= 6 and v is None) else v) for i, v in enumerate(row_vals)
            )
            key = (str(row_vals[2]), str(row_vals[4]), row_vals[5])
            # A row already read from ANOTHER sheet is a leftover copy (skip it);
            # identical lines inside the SAME sheet are legitimate (an invoice can
            # contain the same line twice) and must all be kept.
            if key in seen_keys:
                continue
            sheet_keys.add(key)
            rows.append(row_vals)
            if row_vals[2]:
                numeros.add(str(row_vals[2]))
        seen_keys |= sheet_keys
    return rows, numeros


def _needs_layout_upgrade(output_path: Path) -> bool:
    """
    True if the existing workbook was written by an older version of the app
    (legacy single "Factures" sheet, or missing the current last column
    "Service Fait" or the renamed "Nom du projet / Affectation" header), so
    it gets rewritten once into the current layout even when no new invoice
    arrived. Existing rows and manual entries are preserved by the rewrite.
    """
    try:
        wb = load_workbook(str(output_path))
    except Exception:
        return False
    want_protection = _protection_enabled()
    for ws in wb.worksheets:
        if ws.title in _GENERIC_SHEETS:
            continue
        if ws.title == "Factures":
            return True
        for r in range(1, 16):
            if ws.cell(row=r, column=1).value == "Fournisseur":
                row = [ws.cell(row=r, column=c).value for c in range(1, 13)]
                layout_ok = (row[7] == "Nom du projet / Affectation" and row[9] == "Service Fait"
                             and row[10] == "DA" and row[11] == "PO")
                return (not layout_ok) or (bool(ws.protection.sheet) != want_protection)
    return False


def _safe_save(wb: Workbook, output_path: Path) -> None:
    tmp_path = output_path.with_name(output_path.stem + ".saving.tmp")
    try:
        # Write to a temp file then swap it in: the real file is never left
        # half-written (e.g. if the PC powers off or OneDrive syncs mid-save).
        wb.save(str(tmp_path))
        os.replace(str(tmp_path), str(output_path))
    except PermissionError as exc:
        raise PermissionError(
            f"Cannot write '{output_path.name}' — it looks like the file is currently open "
            f"in Excel (or another program). Close it and try again."
        ) from exc


def merge_manual_columns(source_path: Path, target_path: Path) -> dict:
    """
    Copy the manually edited columns (G..J : Owner CPM / BA, Nom du projet /
    Affectation, Status, Service Fait) from a COPY of the report
    (`source_path`, e.g. a file a colleague edited elsewhere) into the live
    report (`target_path`). Rows are matched by invoice number + description
    + amount. Only NON-EMPTY values of the copy are applied (a blank in the
    copy never erases a value already in the live file). The live file is
    edited in place, so its sheets, dropdowns, formatting and read-only
    columns are all preserved. Returns counters for display.
    """
    stats = {"rows_matched": 0, "cells_updated": 0, "rows_not_found": 0, "rows_in_copy": 0}
    src_rows, _ = _load_existing_factures_sheet(source_path)
    stats["rows_in_copy"] = len(src_rows)
    lookup: dict[tuple, tuple] = {}
    for row in src_rows:
        key = (str(row[2]), str(row[4]), row[5])
        lookup[key] = tuple(row[6:12])

    wb = load_workbook(str(target_path))
    seen: set[tuple] = set()
    for ws in wb.worksheets:
        if ws.title in _GENERIC_SHEETS:
            continue
        header_row = None
        for r in range(1, min(ws.max_row, 15) + 1):
            if ws.cell(row=r, column=1).value == "Fournisseur":
                header_row = r
                break
        if header_row is None:
            continue
        for r in range(header_row + 1, ws.max_row + 1):
            first = ws.cell(row=r, column=1).value
            if first is None or first == "TOTAL":
                continue
            key = (str(ws.cell(row=r, column=3).value), str(ws.cell(row=r, column=5).value),
                   ws.cell(row=r, column=6).value)
            vals = lookup.get(key)
            if vals is None:
                continue
            seen.add(key)
            stats["rows_matched"] += 1
            for offset, new_val in enumerate(vals):
                if new_val in (None, ""):
                    continue
                cell = ws.cell(row=r, column=7 + offset)
                if cell.value != new_val:
                    cell.value = new_val
                    stats["cells_updated"] += 1
    stats["rows_not_found"] = len(set(lookup) - seen)
    if stats["cells_updated"]:
        _safe_save(wb, target_path)
    return stats


def write_workbook(
    results: list[PdfResult],
    output_path: Path,
    source_folder: str,
    factures: list[Facture] | None = None,
    cancelled_numeros: set[str] | None = None,
) -> Path:
    factures = factures or []
    cancelled_numeros = cancelled_numeros or set()
    matched_names = {f.file_name for f in factures}
    generic_results = [r for r in results if r.file_name not in matched_names]
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Never lose previously extracted invoices: read back what's already in
    # the file (if any) and only append rows for genuinely new invoice numbers.
    existing_rows, existing_numeros = _load_existing_factures_sheet(output_path)

    removed = 0
    if cancelled_numeros:
        removed = sum(1 for row in existing_rows if str(row[2]) in cancelled_numeros)
        existing_rows = [row for row in existing_rows if str(row[2]) not in cancelled_numeros]
        existing_numeros -= cancelled_numeros
        if removed:
            logger.info(
                "Removed %d existing row(s) for cancelled invoice(s): %s",
                removed, ", ".join(sorted(cancelled_numeros)),
            )

    new_factures = [
        f for f in factures
        if not (f.numero and f.numero in existing_numeros) and f.numero not in cancelled_numeros
    ]
    skipped = len(factures) - len(new_factures)
    if skipped:
        logger.info("%d invoice(s) already present in %s — not re-added.", skipped, output_path.name)

    new_rows: list[tuple] = []
    for fac in new_factures:
        new_rows.extend(_facture_to_rows(fac))

    # Nothing to change -> do NOT touch the file. The service re-scans the
    # folder every few minutes; rewriting an unchanged workbook each time
    # would overwrite what the user is typing in Excel (unsaved edits,
    # OneDrive sync conflicts) and make their entries "disappear".
    if output_path.exists() and not new_rows and not removed and not generic_results \
            and not _needs_layout_upgrade(output_path):
        logger.info("No new or cancelled invoice - %s left untouched.", output_path.name)
        return output_path

    # Never write while someone is working in the file: Excel creates a
    # "~$invoice_summary.xlsx" owner file while it is open, and a very recent
    # modification means the user just saved. In both cases postpone — the
    # service re-scans every 5 minutes, so the new invoices are added as soon
    # as the file is closed, and the user's edits are never overwritten.
    lock_file = output_path.parent / ("~$" + output_path.name)
    if output_path.exists():
        busy = lock_file.exists()
        try:
            recent = (time.time() - output_path.stat().st_mtime) < 60
        except OSError:
            recent = False
        if busy or recent:
            logger.info(
                "%s is open/being edited (%s) - %d new row(s) postponed to the next scan.",
                output_path.name, "Excel lock file" if busy else "just modified", len(new_rows) + removed,
            )
            return output_path

    all_rows = existing_rows + new_rows
    invoice_count = len(existing_numeros | {f.numero for f in new_factures if f.numero})

    wb = Workbook()
    wb.remove(wb.active)  # we'll add sheets explicitly in the right order

    # ------------------------------------------------------- Factures / Lignes
    month_sheet_names: set[str] = set()
    if all_rows:
        for sheet_name, month_rows in _group_rows_by_month(all_rows):
            ws_m = wb.create_sheet(sheet_name)
            month_sheet_names.add(sheet_name)
            month_invoices = len({str(r[2]) for r in month_rows if r[2]})
            _fill_factures_sheet(
                ws_m, month_rows, source_folder, month_invoices,
                title=f"Factures Proforma — {sheet_name}",
            )
        wb.active = 0

    # If nothing was auto-recognized, fall back fully to the generic report
    if not generic_results:
        if not all_rows:
            wb.create_sheet("Summary")  # keep a sheet so the workbook isn't empty
        _safe_save(wb, output_path)
        return output_path

    # ---------------------------------------------------------------- Summary
    ws_summary = wb.create_sheet("Summary")
    header_row = _title_block(
        ws_summary,
        "PDF Extraction Summary",
        f"Source folder: {source_folder}  |  Files (not matching a known template): {len(generic_results)}  |  "
        f"Generated: {generic_results[0].extracted_at if generic_results else ''}",
        span_cols=7,
    )
    headers = ["File name", "Pages", "Tables found", "Fields found", "Dates found", "Amounts found", "Status"]
    _write_header(ws_summary, headers, row=header_row)
    r = header_row + 1
    for res in generic_results:
        status = "Error" if res.error else "OK"
        row_vals = [
            res.file_name,
            res.page_count,
            len(res.tables),
            len(res.key_values),
            len(res.dates_found),
            len(res.amounts_found),
            res.error if res.error else status,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_summary.cell(row=r, column=c_idx, value=val)
            if res.error:
                cell.fill = ERROR_FILL
        r += 1
    _band_rows(ws_summary, header_row + 1, r - 1, len(headers))
    _autosize(ws_summary, start_row=header_row)

    # ----------------------------------------------------------------- Fields
    ws_fields = wb.create_sheet("Fields")
    header_row = _title_block(
        ws_fields, "Extracted Key / Value Fields", "One row per field found in each document.", span_cols=4
    )
    headers = ["File name", "Page count", "Field", "Value"]
    _write_header(ws_fields, headers, row=header_row)
    r = header_row + 1
    for res in generic_results:
        for key, value in res.key_values.items():
            ws_fields.cell(row=r, column=1, value=res.file_name)
            ws_fields.cell(row=r, column=2, value=res.page_count)
            ws_fields.cell(row=r, column=3, value=key)
            ws_fields.cell(row=r, column=4, value=value)
            r += 1
    _band_rows(ws_fields, header_row + 1, max(r - 1, header_row + 1), len(headers))
    _autosize(ws_fields, start_row=header_row)

    # ----------------------------------------------------------------- Tables
    ws_tables = wb.create_sheet("Tables")
    header_row = _title_block(
        ws_tables, "Extracted Tables (combined)", "All tables from all documents, stacked together.", span_cols=6
    )
    headers = ["File name", "Page", "Table #", "Row #", "Column", "Value"]
    _write_header(ws_tables, headers, row=header_row)
    r = header_row + 1
    for res in generic_results:
        for tbl in res.tables:
            for row_idx, row in enumerate(tbl.rows, start=1):
                for col_idx, val in enumerate(row):
                    col_name = tbl.headers[col_idx] if col_idx < len(tbl.headers) else f"col_{col_idx+1}"
                    ws_tables.cell(row=r, column=1, value=res.file_name)
                    ws_tables.cell(row=r, column=2, value=tbl.page_number)
                    ws_tables.cell(row=r, column=3, value=tbl.table_index)
                    ws_tables.cell(row=r, column=4, value=row_idx)
                    ws_tables.cell(row=r, column=5, value=col_name)
                    ws_tables.cell(row=r, column=6, value=val)
                    r += 1
    _band_rows(ws_tables, header_row + 1, max(r - 1, header_row + 1), len(headers))
    _autosize(ws_tables, start_row=header_row)

    # ------------------------------------------------- One clean sheet / table
    used_names = {"Factures", "Résumé Factures", "Summary", "Fields", "Tables"} | month_sheet_names
    for res in generic_results:
        for tbl in res.tables:
            base = f"{Path(res.file_name).stem}_p{tbl.page_number}_t{tbl.table_index}"
            sheet_name = base[:31]
            suffix = 1
            while sheet_name in used_names:
                sheet_name = f"{base[:28]}_{suffix}"[:31]
                suffix += 1
            used_names.add(sheet_name)

            ws_t = wb.create_sheet(sheet_name)
            header_row_t = _title_block(
                ws_t, f"{res.file_name}", f"Page {tbl.page_number} — Table {tbl.table_index}", span_cols=max(1, len(tbl.headers))
            )
            _write_header(ws_t, tbl.headers, row=header_row_t)
            rr = header_row_t + 1
            for row in tbl.rows:
                for c_idx, val in enumerate(row, start=1):
                    ws_t.cell(row=rr, column=c_idx, value=val)
                rr += 1
            _band_rows(ws_t, header_row_t + 1, max(rr - 1, header_row_t + 1), max(1, len(tbl.headers)))
            _autosize(ws_t, start_row=header_row_t)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    _safe_save(wb, output_path)
    return output_path
