"""Excel review report: latest decision, blank fields, text comments for the queue."""

import datetime as dt
import io

from openpyxl import load_workbook

import review_export
import rules
import test_rules
import transaction_risk

COMMENT = "Сверено с документом\nвторая строка"


def scored_items():
    lines = test_rules.ic_lines(test_rules.SCENARIO)
    return transaction_risk.score_all(lines)


def sheet_from(data):
    book = load_workbook(io.BytesIO(data))
    sheet = book.active
    headers = [cell.value for cell in sheet[2]]
    return book, sheet, headers


def test_excel_report_uses_the_latest_saved_comment(tmp_path):
    items = scored_items()
    first, second = items[0], items[1]
    log = tmp_path / "decisions.csv"
    rules.append_line_decision(
        log, first.line, "unclear", "черновик", "Анна", risk_score=first.score,
        now=dt.datetime(2026, 12, 1, 9, 0, 0))
    rules.append_line_decision(
        log, first.line, "legitimate", COMMENT, "Борис", risk_score=first.score,
        now=dt.datetime(2026, 12, 2, 18, 45, 0))
    latest = rules.latest_verdicts(rules.read_decisions(log))
    rows = review_export.report_rows([first, second], latest)
    assert [row["ID"] for row in rows] == [first.line["uid"], second.line["uid"]]
    assert rows[0]["Reviewer decision"] == "legitimate"
    assert rows[0]["Reviewer comment"] == COMMENT
    assert rows[0]["Reviewed by"] == "Борис"
    assert rows[0]["Decision saved at"] == "2026-12-02T18:45:00"
    assert rows[0]["Decision"] == "legitimate"
    assert rows[0]["Review status"] == "Decided: legitimate"
    assert rows[0]["Amount"] == first.line["amount"]
    assert rows[0]["Transaction Risk Score"] == first.score
    for name in ("Reviewer decision", "Reviewer comment", "Reviewed by", "Decision saved at"):
        assert rows[1][name] == ""

    _book, sheet, headers = sheet_from(review_export.to_xlsx(rows))
    assert headers == list(review_export.REPORT_COLUMNS)
    assert sheet.title == "Investigation Queue"
    assert sheet.cell(1, 1).value == "Downloaded at (Hungary)"
    id_column = headers.index("ID") + 1
    comment_column = headers.index("Reviewer comment") + 1
    by_id = {sheet.cell(row, id_column).value: sheet.cell(row, comment_column)
             for row in range(3, sheet.max_row + 1)}
    comment_cell = by_id[first.line["uid"]]
    assert comment_cell.value == COMMENT
    assert comment_cell.data_type == "s"
    assert comment_cell.number_format == "@"
    assert comment_cell.alignment.wrap_text is True
    assert by_id[second.line["uid"]].value in ("", None)
    assert all(cell.value != "черновик" for row in sheet.iter_rows() for cell in row)
    assert review_export.XLSX_NAME == "investigation-queue.xlsx"
    assert review_export.BUTTON_LABEL == "Download Excel review report"


def test_saved_decision_with_an_empty_comment_keeps_author_and_time():
    item = scored_items()[0]
    latest = {item.line["uid"]: {
        "verdict": "data issue", "comment": "", "reviewer": "Анна",
        "timestamp": "2026-12-02T10:00:00",
    }}
    row = review_export.report_rows([item], latest)[0]
    assert row["Reviewer decision"] == "data issue"
    assert row["Reviewer comment"] == ""
    assert row["Reviewed by"] == "Анна"
    assert row["Decision saved at"] == "2026-12-02T10:00:00"


def test_download_time_is_the_local_clock():
    when = dt.datetime(2026, 12, 2, 21, 10, 5, tzinfo=dt.timezone(dt.timedelta(hours=1)))
    book, sheet, _headers = sheet_from(review_export.to_xlsx([], downloaded_at=when))
    stamp = sheet.cell(1, 2)
    assert stamp.value == "2026-12-02 21:10:05"
    assert stamp.data_type == "s"
    assert stamp.number_format == "@"
    assert book.properties.created == dt.datetime(2026, 12, 2, 20, 10, 5)


def test_comment_is_excel_text():
    rows = []
    for case_id, comment in (
        ("A", "Сверено с документом\nвторая строка"),
        ("B", "=1+1"),
        ("C", "00123"),
    ):
        row = {name: "" for name in review_export.REPORT_COLUMNS}
        row["ID"] = case_id
        row["Reviewer comment"] = comment
        rows.append(row)
    sheet, headers = sheet_from(review_export.to_xlsx(rows))[1:]
    comment_column = headers.index("Reviewer comment") + 1
    values = [sheet.cell(row, comment_column) for row in range(3, 6)]
    assert [cell.value for cell in values] == [
        "Сверено с документом\nвторая строка", "=1+1", "00123"]
    assert all(cell.data_type == "s" and cell.number_format == "@" for cell in values)


def test_review_status_uses_attention_threshold():
    assert review_export.review_status("u1", {}, 10) == "Low priority"
    assert review_export.review_status("u1", {}, 30) == "Needs attention"
    assert review_export.review_status(
        "u1", {"u1": {"verdict": "legitimate"}}, 80) == "Decided: legitimate"
