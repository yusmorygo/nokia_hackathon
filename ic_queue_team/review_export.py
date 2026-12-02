"""Excel review report for the Investigation Queue: one row per posting.

Each row is a scored source posting plus the latest saved decision. Comments
are written as text so Cyrillic and line breaks survive Excel.
"""

from __future__ import annotations

import datetime as dt
import io
from typing import List, Mapping, Optional, Sequence
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

BUTTON_LABEL = "Download Excel review report"
XLSX_NAME = "investigation-queue.xlsx"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

TABLE_COLUMNS = (
    "Priority",
    "Transaction Risk Score",
    "Risk category",
    "Review status",
    "Company",
    "Account",
    "Account description",
    "Amount",
    "Currency",
    "Document",
    "Posting date",
    "Working group",
    "ERP",
    "Excel row",
    "Reason 1",
    "Reason 2",
    "ID",
    "Decision",
)
REVIEW_COLUMNS = (
    "Reviewer decision",
    "Reviewer comment",
    "Reviewed by",
    "Decision saved at",
)
REPORT_COLUMNS = TABLE_COLUMNS + REVIEW_COLUMNS
COMMENT_COLUMN = "Reviewer comment"
HUNGARY = ZoneInfo("Europe/Budapest")
ATTENTION_SCORE = 30


def review_status(uid: str, latest: Mapping[str, Mapping], score: int) -> str:
    """Short status for the queue table."""
    recorded = latest.get(uid, {}).get("verdict", "")
    if recorded:
        return f"Decided: {recorded}"
    if score >= ATTENTION_SCORE:
        return "Needs attention"
    return "Low priority"


def queue_rows(items, latest: Mapping[str, Mapping]) -> List[dict]:
    """One dict per posting, in the same columns the on-screen table can mirror."""
    rows = []
    for item in items:
        line = item.line
        uid = line["uid"]
        rows.append({
            "Priority": f"{item.category} · {item.score}",
            "Transaction Risk Score": item.score,
            "Risk category": item.category,
            "Review status": review_status(uid, latest, item.score),
            "Company": line.get("company") or "",
            "Account": line.get("account") or "",
            "Account description": line.get("account_name") or "",
            "Amount": line.get("amount"),
            "Currency": line.get("currency") or "",
            "Document": line.get("doc") or "",
            "Posting date": line.get("posting_date") or "",
            "Working group": line.get("working_group") or "",
            "ERP": line.get("erp") or "",
            "Excel row": line.get("row"),
            "Reason 1": item.reasons[0],
            "Reason 2": item.reasons[1],
            "ID": uid,
            "Decision": latest.get(uid, {}).get("verdict", ""),
        })
    return rows


def review_columns(saved: Optional[Mapping]) -> dict:
    """Latest decision for one posting. Comment, author and time stay blank without one."""
    saved = saved or {}
    verdict = saved.get("verdict") or ""
    if not verdict:
        return {name: "" for name in REVIEW_COLUMNS}
    return {
        "Reviewer decision": verdict,
        "Reviewer comment": saved.get("comment") or "",
        "Reviewed by": saved.get("reviewer") or "",
        "Decision saved at": saved.get("timestamp") or "",
    }


def report_rows(items, latest: Mapping[str, Mapping]) -> List[dict]:
    """Table columns plus the latest saved decision. One row per posting passed in."""
    rows = []
    for item, table_row in zip(items, queue_rows(items, latest)):
        rows.append({**table_row, **review_columns(latest.get(item.line["uid"]))})
    return rows


def _write_comment(cell: Cell, comment: str) -> None:
    """Store the comment as text. A leading '=' must not become a formula."""
    cell.value = comment
    cell.number_format = "@"
    cell.data_type = "s"
    cell.alignment = Alignment(wrap_text=True, vertical="top")


def download_clock(moment: Optional[dt.datetime] = None) -> dt.datetime:
    """Current Hungarian time, to the second.

    A naive value is read as Europe/Budapest. An aware value is converted to it.
    """
    if moment is None:
        moment = dt.datetime.now(HUNGARY)
    elif moment.tzinfo is None:
        moment = moment.replace(tzinfo=HUNGARY)
    else:
        moment = moment.astimezone(HUNGARY)
    return moment.replace(microsecond=0)


def to_xlsx(rows: Sequence[Mapping], downloaded_at: Optional[dt.datetime] = None) -> bytes:
    """Workbook bytes. The comment column is text, including Cyrillic and line breaks.

    Row 1 is the download time in Europe/Budapest. The file's created time
    stores that same instant in UTC, which Excel shows back in the local zone.
    """
    local = download_clock(downloaded_at)
    workbook = Workbook()
    utc = local.astimezone(dt.timezone.utc).replace(tzinfo=None)
    workbook.properties.created = utc
    workbook.properties.modified = utc
    workbook.properties.description = "Downloaded at " + local.strftime("%Y-%m-%d %H:%M:%S")
    sheet = workbook.active
    sheet.title = "Investigation Queue"
    bold = Font(bold=True)
    label = sheet.cell(1, 1, "Downloaded at (Hungary)")
    label.font = bold
    stamp = sheet.cell(1, 2, local.strftime("%Y-%m-%d %H:%M:%S"))
    stamp.number_format = "@"
    stamp.data_type = "s"
    header_row = 2
    for column, name in enumerate(REPORT_COLUMNS, start=1):
        cell = sheet.cell(header_row, column, name)
        cell.font = bold

    comment_column = REPORT_COLUMNS.index(COMMENT_COLUMN) + 1
    for row_number, row in enumerate(rows, start=header_row + 1):
        for column, name in enumerate(REPORT_COLUMNS, start=1):
            if name == COMMENT_COLUMN:
                continue
            sheet.cell(row_number, column, row.get(name, ""))
        comment = row.get(COMMENT_COLUMN) or ""
        comment = comment if isinstance(comment, str) else str(comment)
        _write_comment(sheet.cell(row_number, comment_column), comment)
        if "\n" in comment:
            sheet.row_dimensions[row_number].height = 15 * (comment.count("\n") + 1)

    sheet.freeze_panes = "A3"
    last_column = get_column_letter(len(REPORT_COLUMNS))
    last_row = header_row + len(rows)
    sheet.auto_filter.ref = f"A{header_row}:{last_column}{max(last_row, header_row)}"
    sheet.column_dimensions[get_column_letter(comment_column)].width = 42
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()
