from __future__ import annotations

from math import ceil
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from invoice_processing.bulk_models import PerFileOutcome
from invoice_processing.exceptions import ExportError
from invoice_processing.exporters.public_transform import (
    PUBLIC_AMOUNT_FIELDS,
    PUBLIC_COLUMN_LABELS,
    PUBLIC_ITEM_COLUMNS,
    PUBLIC_RATE_FIELDS,
    public_item_record,
)


PUBLIC_SHEET_NAME = "Invoice Items"
NO_ITEMS_NOTE = "No successfully parsed invoice items were available for this batch."


class BulkPublicWorkbookExporter:
    def export(self, outcomes: list[PerFileOutcome], output_path: Path) -> Path:
        output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = PUBLIC_SHEET_NAME
            self._build_invoice_items_sheet(worksheet, outcomes)
            workbook.save(output_path)
        except Exception as exc:
            raise ExportError(f"Unable to write merged invoice workbook '{output_path.name}': {exc}") from exc

        return output_path

    def _build_invoice_items_sheet(self, worksheet: Any, outcomes: list[PerFileOutcome]) -> None:
        self._prepare_sheet(worksheet)
        border = self._thin_border()
        title_fill = PatternFill("solid", fgColor="EAF2F8")
        header_fill = PatternFill("solid", fgColor="DDEBF2")
        note_fill = PatternFill("solid", fgColor="F7F9FB")
        text_color = "1F2937"
        column_count = len(PUBLIC_ITEM_COLUMNS)

        worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=column_count)
        title = worksheet.cell(row=1, column=1, value=PUBLIC_SHEET_NAME)
        title.font = Font(size=16, bold=True, color=text_color)
        title.fill = title_fill
        title.alignment = Alignment(horizontal="center", vertical="center")
        title.border = border
        worksheet.row_dimensions[1].height = 30

        for column_index in range(1, column_count + 1):
            cell = worksheet.cell(row=1, column=column_index)
            cell.fill = title_fill
            cell.border = border

        header_row = 3
        for column_index, label in enumerate(PUBLIC_COLUMN_LABELS, start=1):
            cell = worksheet.cell(row=header_row, column=column_index, value=label)
            cell.fill = header_fill
            cell.font = Font(bold=True, color=text_color)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        worksheet.row_dimensions[header_row].height = 36

        next_row = header_row + 1
        for outcome in outcomes:
            if not outcome.succeeded:
                continue

            assert outcome.parsed_invoice is not None
            header = outcome.parsed_invoice.header
            public_items = [public_item_record(item, header) for item in outcome.parsed_invoice.line_items]
            if not public_items:
                continue

            block_start_row = next_row
            for item in public_items:
                self._write_item_row(
                    worksheet,
                    row_index=next_row,
                    item=item,
                    border=border,
                    text_color=text_color,
                )
                next_row += 1

            block_end_row = next_row - 1
            self._set_block_row_heights(worksheet, public_items, block_start_row, block_end_row)
            if block_end_row > block_start_row:
                self._merge_address_columns(
                    worksheet,
                    start_row=block_start_row,
                    end_row=block_end_row,
                    border=border,
                    text_color=text_color,
                )

        last_data_row = next_row - 1
        if last_data_row < header_row + 1:
            self._append_no_items_note(
                worksheet,
                row_index=header_row + 1,
                column_count=column_count,
                border=border,
                fill=note_fill,
                text_color=text_color,
            )
            filter_end_row = header_row
        else:
            filter_end_row = last_data_row

        worksheet.freeze_panes = "A4"
        worksheet.auto_filter.ref = f"A3:{get_column_letter(column_count)}{filter_end_row}"
        self._set_item_widths(worksheet)

    def _write_item_row(
        self,
        worksheet: Any,
        *,
        row_index: int,
        item: dict[str, Any],
        border: Border,
        text_color: str,
    ) -> None:
        for column_index, (_, field_name) in enumerate(PUBLIC_ITEM_COLUMNS, start=1):
            cell = worksheet.cell(row=row_index, column=column_index, value=item.get(field_name, ""))
            cell.border = border
            cell.font = Font(color=text_color)
            cell.alignment = Alignment(vertical="top", wrap_text=field_name.endswith("_display"))
            self._apply_number_format(cell, field_name)

    def _merge_address_columns(
        self,
        worksheet: Any,
        *,
        start_row: int,
        end_row: int,
        border: Border,
        text_color: str,
    ) -> None:
        for column_index in (1, 2):
            worksheet.merge_cells(
                start_row=start_row,
                start_column=column_index,
                end_row=end_row,
                end_column=column_index,
            )
            top_cell = worksheet.cell(row=start_row, column=column_index)
            top_cell.font = Font(color=text_color)
            top_cell.alignment = Alignment(vertical="top", wrap_text=True)

            for row_cells in worksheet.iter_rows(
                min_row=start_row,
                max_row=end_row,
                min_col=column_index,
                max_col=column_index,
            ):
                for cell in row_cells:
                    cell.border = border

    def _set_block_row_heights(
        self,
        worksheet: Any,
        public_items: list[dict[str, Any]],
        start_row: int,
        end_row: int,
    ) -> None:
        line_count = max(
            self._address_line_count(item)
            for item in public_items
        )
        block_row_count = end_row - start_row + 1
        target_height = max(34, min(120, (line_count * 16) + 8))
        row_height = target_height if block_row_count == 1 else max(24, min(44, ceil(target_height / block_row_count)))

        for row_index in range(start_row, end_row + 1):
            worksheet.row_dimensions[row_index].height = row_height

    def _address_line_count(self, item: dict[str, Any]) -> int:
        return max(
            len(str(item.get("shipping_address_display") or "").splitlines()),
            len(str(item.get("receiver_address_display") or "").splitlines()),
            1,
        )

    def _append_no_items_note(
        self,
        worksheet: Any,
        *,
        row_index: int,
        column_count: int,
        border: Border,
        fill: PatternFill,
        text_color: str,
    ) -> None:
        worksheet.merge_cells(start_row=row_index, start_column=1, end_row=row_index, end_column=column_count)
        note_cell = worksheet.cell(row=row_index, column=1, value=NO_ITEMS_NOTE)
        note_cell.fill = fill
        note_cell.font = Font(italic=True, color=text_color)
        note_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        worksheet.row_dimensions[row_index].height = 30

        for row_cells in worksheet.iter_rows(
            min_row=row_index,
            max_row=row_index,
            min_col=1,
            max_col=column_count,
        ):
            for cell in row_cells:
                cell.fill = fill
                cell.border = border

    def _prepare_sheet(self, worksheet: Any) -> None:
        worksheet.sheet_view.showGridLines = False

    def _apply_number_format(self, cell: Any, field_name: str) -> None:
        if field_name == "qty":
            cell.number_format = "#,##0"
        elif field_name in PUBLIC_RATE_FIELDS:
            cell.number_format = "0.00"
        elif field_name in PUBLIC_AMOUNT_FIELDS:
            cell.number_format = "#,##0.00"

    def _set_item_widths(self, worksheet: Any) -> None:
        preferred = {
            "A": 44,
            "B": 44,
            "C": 16,
            "D": 18,
            "E": 14,
            "F": 22,
            "G": 16,
            "H": 11,
            "I": 14,
            "J": 14,
            "K": 12,
            "L": 14,
            "M": 12,
            "N": 14,
            "O": 12,
            "P": 14,
            "Q": 16,
            "R": 14,
            "S": 16,
            "T": 14,
        }
        self._auto_fit_columns(worksheet, max_width=48, min_width=10, preferred=preferred)

    def _auto_fit_columns(
        self,
        worksheet: Any,
        *,
        max_width: int = 60,
        min_width: int = 10,
        preferred: dict[str, int] | None = None,
    ) -> None:
        preferred = preferred or {}
        for column_index, column in enumerate(worksheet.columns, start=1):
            column_letter = get_column_letter(column_index)
            max_length = preferred.get(column_letter, min_width)
            for cell in column:
                value = cell.value
                if value is None:
                    continue
                parts = str(value).splitlines() or [""]
                max_length = max(max_length, *(len(part) for part in parts))
            worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, min_width), max_width)

    def _thin_border(self, color: str = "D8E2E8") -> Border:
        side = Side(style="thin", color=color)
        return Border(left=side, right=side, top=side, bottom=side)
