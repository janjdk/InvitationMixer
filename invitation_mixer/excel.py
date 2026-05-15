from __future__ import annotations

from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

from invitation_mixer.models import GuestRecord, WorkbookPreview


def _normalize_cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def _normalize_headers(header_row: tuple[object, ...]) -> list[str]:
    counts: Counter[str] = Counter()
    headers: list[str] = []

    for index, raw_header in enumerate(header_row, start=1):
        base_name = _normalize_cell(raw_header) or f"Column {index}"
        counts[base_name] += 1

        if counts[base_name] == 1:
            headers.append(base_name)
        else:
            headers.append(f"{base_name} ({counts[base_name]})")

    return headers


def load_workbook_preview(path: str | Path, sheet_name: str | None = None) -> WorkbookPreview:
    workbook_path = Path(path)
    workbook = load_workbook(filename=workbook_path, data_only=True)

    try:
        if not workbook.sheetnames:
            raise ValueError("The workbook does not contain any worksheets.")

        selected_sheet = sheet_name or workbook.sheetnames[0]
        if selected_sheet not in workbook.sheetnames:
            raise ValueError(f'Worksheet "{selected_sheet}" was not found in the workbook.')

        worksheet = workbook[selected_sheet]
        rows = list(worksheet.iter_rows(values_only=True))

        if not rows:
            raise ValueError("The selected worksheet is empty.")

        headers = _normalize_headers(rows[0])
        data_rows: list[dict[str, str]] = []

        for row in rows[1:]:
            padded_row = list(row[: len(headers)])
            if len(padded_row) < len(headers):
                padded_row.extend([None] * (len(headers) - len(padded_row)))

            data_rows.append(
                {
                    headers[column_index]: _normalize_cell(cell_value)
                    for column_index, cell_value in enumerate(padded_row)
                }
            )

        return WorkbookPreview(
            sheet_names=list(workbook.sheetnames),
            selected_sheet=selected_sheet,
            headers=headers,
            rows=data_rows,
        )
    finally:
        workbook.close()


def resolve_guest_records(
    rows: list[dict[str, str]],
    guest_name_column: str,
    filename_column: str | None = None,
) -> tuple[list[GuestRecord], list[str]]:
    if not guest_name_column:
        raise ValueError("Choose the guest name column before generating invitations.")

    records: list[GuestRecord] = []
    warnings: list[str] = []

    for index, row in enumerate(rows, start=2):
        if guest_name_column not in row:
            raise ValueError(f'Column "{guest_name_column}" was not found in the selected worksheet.')

        guest_name = row[guest_name_column].strip()
        if not guest_name:
            warnings.append(f"Row {index}: guest name is blank and will be skipped.")
            continue

        raw_filename = guest_name
        if filename_column:
            if filename_column not in row:
                raise ValueError(f'Column "{filename_column}" was not found in the selected worksheet.')
            raw_filename = row[filename_column].strip() or guest_name

        records.append(
            GuestRecord(
                guest_name=guest_name,
                filename_stem=raw_filename,
                source_row=index,
            )
        )

    return records, warnings
