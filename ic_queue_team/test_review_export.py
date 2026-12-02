"""Excel review report: latest decision, blank fields, text comments, sidebar filters."""

import datetime as dt
import io

from openpyxl import load_workbook

import review_export
import rules
import test_rules

COMMENT = "Сверено с документом\nвторая строка"


def checks_for(findings):
    return {finding.finding_id: {"suggested_verdict": "unclear", "needs_human_review": True}
            for finding in findings}


def scenario_findings():
    found = {tuple(sorted({line["doc"] for line in finding.lines})): finding
             for finding in rules.find_all(test_rules.ic_lines(test_rules.SCENARIO))}
    return found[("D1", "D2")], found[("D3", "D4")]


def sheet_from(data):
    book = load_workbook(io.BytesIO(data))
    sheet = book.active
    headers = [cell.value for cell in sheet[2]]
    return book, sheet, headers


def test_excel_report_uses_the_latest_saved_comment(tmp_path):
    manual, robot = scenario_findings()
    log = tmp_path / "decisions.csv"
    rules.append_decision(log, manual, "unclear", "черновик", "Анна",
                          now=dt.datetime(2026, 12, 1, 9, 0, 0))
    rules.append_decision(log, manual, "legitimate", COMMENT, "Борис",
                          now=dt.datetime(2026, 12, 2, 18, 45, 0))
    latest = rules.latest_verdicts(rules.read_decisions(log))
    # The on-screen "Not decided yet" list would drop `manual` here. The report
    # is given every case that passed the data and check filters, decided or not.
    cases = [manual, robot]
    rows = review_export.report_rows(cases, latest, {}, checks_for(cases))
    assert [row["ID"] for row in rows] == [manual.finding_id, robot.finding_id]
    assert rows[0]["Reviewer decision"] == "legitimate"
    assert rows[0]["Reviewer comment"] == COMMENT
    assert rows[0]["Reviewed by"] == "Борис"
    assert rows[0]["Decision saved at"] == "2026-12-02T18:45:00"
    assert rows[0]["Decision"] == "legitimate"
    assert rows[0]["Review status"] == "Decided: legitimate"
    assert rows[0]["Amount"] == manual.amount
    assert rows[0]["Reason for review"] == manual.kind
    for name in ("Reviewer decision", "Reviewer comment", "Reviewed by", "Decision saved at"):
        assert rows[1][name] == ""

    _book, sheet, headers = sheet_from(review_export.to_xlsx(rows))
    assert headers == list(review_export.REPORT_COLUMNS)
    assert sheet.cell(1, 1).value == "Downloaded at (Hungary)"
    id_column = headers.index("ID") + 1
    comment_column = headers.index("Reviewer comment") + 1
    by_id = {sheet.cell(row, id_column).value: sheet.cell(row, comment_column)
             for row in range(3, sheet.max_row + 1)}
    comment_cell = by_id[manual.finding_id]
    assert comment_cell.value == COMMENT
    assert comment_cell.data_type == "s"
    assert comment_cell.number_format == "@"
    assert comment_cell.alignment.wrap_text is True
    assert by_id[robot.finding_id].value in ("", None)
    assert all(cell.value != "черновик" for row in sheet.iter_rows() for cell in row)
    assert review_export.XLSX_NAME == "reconciliation-review.xlsx"
    assert review_export.BUTTON_LABEL == "Download Excel review report"


def test_saved_decision_with_an_empty_comment_keeps_author_and_time():
    manual, _robot = scenario_findings()
    latest = {manual.finding_id: {
        "verdict": "data issue", "comment": "", "reviewer": "Анна",
        "timestamp": "2026-12-02T10:00:00",
    }}
    row = review_export.report_rows([manual], latest, {}, checks_for([manual]))[0]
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
    # Excel reads this UTC instant and shows it in the local zone.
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


def test_filters_limit_cases_by_check_erp_and_group():
    class Case:
        def __init__(self, kind, erp, group):
            self.kind, self.erp, self.working_group = kind, erp, group

    aged = Case(rules.KIND_AGED, "P10", "Payroll")
    dup = Case(rules.KIND_DUP, "P20", "Intercompany")
    cross = Case(rules.KIND_CROSS, "BPP", "Fixed Assets + Intercompany")
    cases = [aged, dup, cross]
    kept = review_export.cases_matching_filters(
        cases,
        kinds={rules.KIND_DUP, rules.KIND_CROSS, rules.KIND_AGED},
        erps={"P10", "P20", "BPP"},
        groups={"Payroll", "Intercompany", "Fixed Assets"},
    )
    assert kept == cases
    duplicates_only = review_export.cases_matching_filters(
        cases, kinds={rules.KIND_DUP}, erps={"P20", "BPP"}, groups={"Intercompany"})
    assert duplicates_only == [dup]
    # A cross-file case names both groups; a working-group filter still sees it.
    assert review_export.cases_matching_filters(
        cases, kinds={rules.KIND_CROSS}, erps={"BPP"}, groups={"Intercompany"}) == [cross]
    assert review_export.cases_matching_filters(
        cases, kinds={rules.KIND_DUP}, erps={"P10"}, groups={"Intercompany"}) == []
