"""Excel review report: one row per case, plus the latest saved decision.

Case columns are the ones the findings table already shows. The decision is the
last row in the decision log for that finding id. Comments are written as text
so Cyrillic and line breaks survive Excel.
"""

from __future__ import annotations

import datetime as dt
import io
from typing import List, Mapping, Optional, Sequence

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

BUTTON_LABEL = "Download Excel review report"
XLSX_NAME = "reconciliation-review.xlsx"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# Same order as the findings table on the page.
TABLE_COLUMNS = (
    "Reason for review",
    "Amount",
    "Currency",
    "Number of source rows",
    "Review status",
    "ID",
    "Working group",
    "ERP",
    "Company",
    "Account",
    "Account description",
    "Partner",
    "First posting",
    "Rule score",
    "Check decision",
    "AI explained",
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


def cases_matching_filters(findings, kinds, erps, groups) -> list:
    """Sidebar filters: check type, ERP and working group. Order is kept."""
    kinds, erps, groups = set(kinds), set(erps), set(groups)
    selected = []
    for finding in findings:
        if finding.kind not in kinds or finding.erp not in erps:
            continue
        if any(group in groups for group in finding.working_group.split(" + ")):
            selected.append(finding)
    return selected


def in_review_queue(finding, checks) -> bool:
    """Rule score over the threshold, and the check verdict asks for a person."""
    decision = checks[finding.finding_id]
    return finding.needs_review and decision["needs_human_review"]


def review_status(finding, latest, checks) -> str:
    """Short status for the findings table."""
    recorded = latest.get(finding.finding_id, {}).get("verdict", "")
    if recorded:
        return f"Decided: {recorded}"
    if in_review_queue(finding, checks):
        return "Reviewer Queue"
    if finding.needs_review:
        return f"High score · {checks[finding.finding_id]['suggested_verdict']}"
    return "Looks routine"


def finding_rows(findings, latest, ai_answers, checks) -> List[dict]:
    """One dict per case, in the same columns the on-screen table uses."""
    return [{
        "Reason for review": finding.kind,
        "Amount": finding.amount,
        "Currency": finding.currency,
        "Number of source rows": finding.line_count,
        "Review status": review_status(finding, latest, checks),
        "ID": finding.finding_id,
        "Working group": finding.working_group,
        "ERP": finding.erp,
        "Company": finding.company,
        "Account": finding.account,
        "Account description": finding.account_name,
        "Partner": finding.partner,
        "First posting": finding.first_date,
        "Rule score": finding.score,
        "Check decision": checks[finding.finding_id]["suggested_verdict"],
        "AI explained": finding.finding_id in ai_answers,
        "Decision": latest.get(finding.finding_id, {}).get("verdict", ""),
    } for finding in findings]


def review_columns(saved: Optional[Mapping]) -> dict:
    """Latest decision for one case. Comment, author and time stay blank without one."""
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


def report_rows(findings, latest, ai_answers, checks) -> List[dict]:
    """Table columns plus the latest saved decision. One row per case passed in."""
    rows = []
    for finding, table_row in zip(findings, finding_rows(findings, latest, ai_answers, checks)):
        rows.append({**table_row, **review_columns(latest.get(finding.finding_id))})
    return rows


def _write_comment(cell: Cell, comment: str) -> None:
    """Store the comment as text. A leading '=' must not become a formula."""
    cell.value = comment
    cell.number_format = "@"
    cell.data_type = "s"
    cell.alignment = Alignment(wrap_text=True, vertical="top")


def download_clock(moment: Optional[dt.datetime] = None) -> dt.datetime:
    """Local time on this computer, to the second.

    A naive value is read as this computer's zone. An aware value keeps its own
    clock time, so a test can pin 21:10 without depending on where it runs.
    """
    if moment is None:
        moment = dt.datetime.now().astimezone()
    elif moment.tzinfo is None:
        moment = moment.replace(tzinfo=dt.datetime.now().astimezone().tzinfo)
    return moment.replace(microsecond=0)


def to_xlsx(rows: Sequence[Mapping], downloaded_at: Optional[dt.datetime] = None) -> bytes:
    """Workbook bytes. The comment column is text, including Cyrillic and line breaks.

    Row 1 is the download time in this computer's local clock. The file's
    created/modified properties store that same instant in UTC, which Excel
    shows back in the local zone.
    """
    local = download_clock(downloaded_at)
    workbook = Workbook()
    utc = local.astimezone(dt.timezone.utc).replace(tzinfo=None)
    workbook.properties.created = utc
    workbook.properties.modified = utc
    workbook.properties.description = "Downloaded at " + local.strftime("%Y-%m-%d %H:%M:%S")
    sheet = workbook.active
    sheet.title = "Findings"
    bold = Font(bold=True)
    label = sheet.cell(1, 1, "Downloaded at")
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
