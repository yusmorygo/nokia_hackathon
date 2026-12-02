import datetime as dt
import io
import zipfile
from xml.sax.saxutils import escape

import pytest

import rules

JAN_1 = 45658   # Excel serial for 2025-01-01


def rec(row, doc, amount, date=JAN_1, user="USER_001", **extra):
    record = {
        "CoCd": "C100", "Account": "239001", "Description": "AP Group Internal",
        "DocumentNo": doc, "Type": "KR", "Year": "2025", "Period": "1",
        "Amount in DC": str(amount), "Curr.": "EUR", "Amount in Local Currency": str(amount),
        "LCurr": "EUR", "Pstng Date": str(date), "Doc. Date": str(date), "User Name": user,
        "Text": "", "Doc.Header Text": "", "Reference": "", "Assignment": "",
        "Clrng doc.": "", "Tr.Prt": "TP-1", "Item": "001", "Reversal": "",
    }
    record.update(extra)
    record["row"] = row
    return record


def ic_lines(records, group="Intercompany", erp="P20"):
    return [line for line in (rules.to_line(r, group, erp, "test.xlsx") for r in records) if line]


SCENARIO = [
    # a person books the same adjustment twice on the same day
    rec(2, "D1", -2231.20, Reference="R1", Text="AP Posting Adj"),
    rec(3, "D2", -2231.2, Reference="R1", Text="AP Posting Adj"),
    # a robot books the same monthly recharge in January and February
    rec(4, "D3", 500, user="BOT_BATCH_001", Text="Monthly recharge"),
    rec(5, "D4", 500, date=JAN_1 + 31, user="BOT_BATCH_001", Text="Monthly recharge", Period="2"),
    # same amount but 45 days apart: not compared
    rec(6, "D5", 77),
    rec(7, "D6", 77, date=JAN_1 + 45),
    # two items of one document with the same amount: not a duplicate posting
    rec(8, "D7", 12, Item="001", **{"Tr.Prt": "TP-3"}),
    rec(9, "D7", 12, Item="002", **{"Tr.Prt": "TP-3"}),
    # zero amount and missing document are dropped
    rec(10, "D8", 0),
    rec(11, "", 10),
]


@pytest.fixture
def scenario():
    return ic_lines(SCENARIO)


def by_doc(findings):
    return {tuple(sorted({l["doc"] for l in f.lines})): f for f in findings}


def test_excel_date_conversion():
    assert rules.excel_date("45658") == "2025-01-01"
    assert rules.excel_date("45658.75") == "2025-01-01"
    assert rules.excel_date("2026-09-07") == "2026-09-07"
    assert rules.excel_date("") == ""


def test_rows_without_amount_or_document_are_dropped(scenario):
    assert len(scenario) == 8
    assert all(isinstance(l["amount"], float) for l in scenario)


def test_payroll_headers_map_to_the_same_fields():
    payroll = {
        "CoCd": "C141", "Account": "279010", "Description": "Accrued Holiday Pay",
        "DocumentNo": "6500000002", "ItemNo in Doc": "008", "DocumentType": "PA",
        "Year": "2026", "Period": "09", "Ammount in DC": "-25148.82", "Curr.": "GHS",
        "Amount in LC": "-1932.7", "Lcurr": "EUR", "Pstng Date": "2026-09-07",
        "Doc Date": "2026-09-05", "Clrng Doc.": "1500000001", "User Name": "BOT_RPA_001", "row": 2,
    }
    line = rules.to_line(payroll, "Payroll", "P20", "Hackathon_Payroll_Nokia.xlsx")
    assert line["amount"] == -25148.82
    assert line["amount_lc"] == -1932.7
    assert line["lcurr"] == "EUR"
    assert line["doc_type"] == "PA"
    assert line["item"] == "008"
    assert line["period"] == "9"
    assert line["doc_date"] == "2026-09-05"
    assert line["clearing_doc"] == "1500000001"
    assert line["user_kind"] == "automated"


def test_stage1_lists_same_amount_candidates(scenario):
    findings = by_doc(rules.find_all(scenario))
    assert set(findings) == {("D1", "D2"), ("D3", "D4")}
    assert all(f.kind == rules.KIND_DUP for f in findings.values())


def test_stage2_keeps_manual_same_day_repeat_and_drops_recurring_robot(scenario):
    findings = by_doc(rules.find_all(scenario))
    manual, robot = findings[("D1", "D2")], findings[("D3", "D4")]
    assert manual.needs_review and manual.score >= rules.REVIEW_THRESHOLD
    assert any("same day" in r for r in manual.reasons)
    assert any("same person posted both" in r for r in manual.reasons)
    assert "Open documents D1 and D2" in manual.suggested_action
    assert not robot.needs_review
    assert any("looks recurring" in r for r in robot.reasons)
    assert [f.finding_id for f in rules.needs_review(list(findings.values()))] == [manual.finding_id]


def test_reversal_and_clearing_lower_the_score():
    base = ic_lines([rec(2, "A1", 90, Text="x"), rec(3, "A2", 90, Text="x")])
    reversed_ = ic_lines([rec(2, "A1", 90, Text="x", Reversal="A9"), rec(3, "A2", 90, Text="x")])
    cleared = ic_lines([rec(2, "A1", 90, Text="x", **{"Clrng doc.": "C1"}),
                        rec(3, "A2", 90, Text="x", **{"Clrng doc.": "C2"})])
    score = lambda lines: rules.score_pair(lines[0], lines[1], float("inf"))[0]  # noqa: E731
    assert score(reversed_) == score(base) - 3
    assert score(cleared) == score(base) - 2 - 2   # loses "neither cleared" and gets "both cleared"


def test_finding_ids_are_stable(scenario):
    first = sorted(f.finding_id for f in rules.find_all(scenario))
    second = sorted(f.finding_id for f in rules.find_all(list(reversed(scenario))))
    assert first == second
    assert all(fid.startswith("DUP-") for fid in first)


def test_exact_repeated_row_is_flagged():
    lines = ic_lines([rec(2, "E1", 40), rec(3, "E1", 40), rec(4, "E2", 41)])
    repeats = [f for f in rules.find_all(lines) if f.kind == rules.KIND_REPEAT]
    assert len(repeats) == 1
    assert repeats[0].needs_review
    assert "Excel rows 2, 3" in repeats[0].explanation


def test_document_in_two_files():
    fixed = ic_lines([rec(2, "X9", 100), rec(3, "X10", 70)], group="Fixed Assets", erp="BPP")
    inter = ic_lines([rec(2, "X9", -100), rec(3, "X10", 70)], group="Intercompany", erp="BPP")
    cross = {f.lines[0]["doc"]: f for f in rules.find_all(fixed + inter) if f.kind == rules.KIND_CROSS}
    assert set(cross) == {"X9", "X10"}
    assert cross["X9"].working_group == "Fixed Assets + Intercompany"
    assert not cross["X9"].needs_review          # debit in one file, credit in the other
    assert cross["X10"].needs_review             # same signed amount in both files


def test_summary_counts(scenario):
    summary = rules.summarize(rules.find_all(scenario))
    assert summary == [{"Working group": "Intercompany", "Check": rules.KIND_DUP,
                        "Stage 1 candidates": 2, "Stage 2 need review": 1, "Lines involved": 4}]


def test_decision_log_and_segregation_of_duties(tmp_path, scenario):
    log = tmp_path / "decisions.csv"
    finding = by_doc(rules.find_all(scenario))[("D1", "D2")]
    when = dt.datetime(2026, 11, 15, 9, 0, 0)

    record = rules.append_decision(log, finding, "real duplicate", " reverse D2 ", "Anna",
                                   ai_assessment="likely duplicate", now=when)
    assert record["comment"] == "reverse D2"

    with pytest.raises(PermissionError):
        rules.append_decision(log, finding, "legitimate", "", "user_001")
    with pytest.raises(ValueError):
        rules.append_decision(log, finding, "approved", "", "Anna")
    with pytest.raises(ValueError):
        rules.append_decision(log, finding, "legitimate", "", "  ")

    saved = rules.read_decisions(log)
    assert len(saved) == 1
    assert saved[0]["timestamp"] == "2026-11-15T09:00:00"
    assert saved[0]["prepared_by"] == "USER_001"
    assert saved[0]["ai_assessment"] == "likely duplicate"
    assert rules.latest_verdicts(saved)[finding.finding_id]["verdict"] == "real duplicate"


def test_line_decision_uses_posting_uid(tmp_path, scenario):
    log = tmp_path / "decisions.csv"
    line = scenario[0]
    when = dt.datetime(2026, 12, 2, 11, 0, 0)
    record = rules.append_line_decision(
        log, line, "action needed", "check ageing", "Anna", risk_score=45, now=when)
    assert record["finding_id"] == line["uid"]
    assert record["kind"] == rules.KIND_TX
    assert record["rule_score"] == 45
    assert record["comment"] == "check ageing"
    with pytest.raises(PermissionError):
        rules.append_line_decision(log, line, "legitimate", "", line["user"])
    assert rules.latest_verdicts(rules.read_decisions(log))[line["uid"]]["verdict"] == "action needed"


def test_delete_removes_a_saved_comment_and_can_clear_the_log(tmp_path, scenario):
    log = tmp_path / "decisions.csv"
    findings = by_doc(rules.find_all(scenario))
    manual, robot = findings[("D1", "D2")], findings[("D3", "D4")]
    rules.append_decision(log, manual, "legitimate", "Сверено с документом", "Anna",
                          now=dt.datetime(2026, 12, 2, 9, 0, 0))
    rules.append_decision(log, robot, "unclear", "позже", "Anna",
                          now=dt.datetime(2026, 12, 2, 9, 5, 0))

    assert rules.delete_decisions(log, [manual.finding_id]) == 1
    kept = rules.read_decisions(log)
    assert [row["finding_id"] for row in kept] == [robot.finding_id]
    assert rules.latest_verdicts(kept).get(manual.finding_id) is None

    assert rules.delete_decisions(log) == 1
    assert rules.read_decisions(log) == []
    assert not log.exists()


# ---------------------------------------------------------------- reconciliation checks

OIM = {"OIM/Non-OIM/Subledger": "OIM"}


def test_ageing_follows_the_file_policy():
    own_status = rules.to_line(rec(2, "G1", 5, **{"Due/Not Due": "Not Aged", "Ageing(No of days)": "900"},
                                   **OIM), "Intercompany", "P10", "t.xlsx")
    aged_status = rules.to_line(rec(3, "G2", 5, **{"Due/Not Due Aged/Not Aged": "Aged more than 365 days"}),
                                "Payroll", "P20", "t.xlsx")
    no_status = rules.to_line(rec(4, "G3", 5, **{"Ageing(No of days)": "400"}, **OIM),
                              "Intercompany", "P20", "t.xlsx")
    fixed_asset = rules.to_line(rec(5, "G4", 5, **{"Ageing(No of days)": "4000",
                                                   "OIM/Non-OIM/Subledger": "Non-OIM"}),
                                "Fixed Assets", "BPP", "t.xlsx")
    assert not own_status["aged"]        # the file says not aged, even at 900 days
    assert aged_status["aged"]
    assert no_status["aged"]             # no status column: > 365 days on an open-item account
    assert not fixed_asset["aged"]       # long-lived assets: age alone is not an issue


def test_open_debit_and_credit_pair_on_open_item_account():
    lines = ic_lines([
        rec(2, "P1", 300, Reference="INV9", **OIM, **{"Ageing(No of days)": "500"}),
        rec(3, "P2", -300, Reference="INV9", Reversal="P1", **OIM, **{"Ageing(No of days)": "499"}),
        rec(4, "P3", 300, **{"OIM/Non-OIM/Subledger": "Non-OIM"}),
        rec(5, "P4", -300, **{"OIM/Non-OIM/Subledger": "Non-OIM"}),
    ])
    pairs = [f for f in rules.find_all(lines) if f.kind == rules.KIND_PAIR]
    assert len(pairs) == 1
    assert {l["doc"] for l in pairs[0].lines} == {"P1", "P2"}
    assert pairs[0].needs_review
    assert any("reversal of the other" in r for r in pairs[0].reasons)


def _fx(row, doc, header, text, lc, date):
    return rec(row, doc, 0, date=date, user="BOT_FX", Type="ZF", **OIM, **{
        "Doc.Header Text": header, "Text": text, "Amount in Local Currency": str(lc)})


def test_fx_valuation_without_reversal():
    lines = ic_lines([
        _fx(2, "V1", "FC valuation SAPF100", "349 - Valuation on 20250101", 50, JAN_1),
        _fx(3, "V2", "Reverse posting SAPF100", "349 - Valuation on 20250101 Reversl", -50, JAN_1 + 1),
        _fx(4, "V3", "FC valuation SAPF100", "349 - Valuation on 20250201", 70, JAN_1 + 31),
        _fx(5, "V4", "FC valuation SAPF100", "349 - Valuation on 20250301", 90, JAN_1 + 59),
        rec(6, "N1", 10, date=JAN_1 + 60),
    ], erp="BPP")
    fx = [f for f in rules.find_all(lines) if f.kind == rules.KIND_FX]
    assert len(fx) == 1
    # V1 is reversed; V4 is within the grace period before the extract date; V3 is overdue.
    assert [l["doc"] for l in fx[0].lines] == ["V3"]
    assert fx[0].amount == 70 and fx[0].currency == "EUR"
    assert not any(f.kind == rules.KIND_DUP for f in rules.find_all(lines))


def test_aged_balance_groups_by_partner_and_reports_the_net():
    lines = ic_lines([rec(2, "A1", -100, **{"Due/Not Due": "Aged More than 365", "Ageing(No of days)": "800"}),
                      rec(3, "A2", -40, **{"Due/Not Due": "Aged More than 365", "Ageing(No of days)": "400"}),
                      rec(4, "A3", 25, **{"Due/Not Due": "Not Aged"})])
    aged = [f for f in rules.find_all(lines) if f.kind == rules.KIND_AGED]
    assert len(aged) == 1
    assert aged[0].total == -140 and aged[0].line_count == 2
    assert aged[0].lines[0]["doc"] == "A1"          # oldest first


def test_account_risk_and_unusual_lines():
    records = [rec(i, f"U{i}", 100 + i, user="BOT_X", Text="Fee") for i in range(2, 32)]
    records.append(rec(40, "BIG", 250000, Text=""))
    lines = ic_lines(records)
    unusual = rules.unusual_lines(lines)
    big = next(l for l in lines if l["doc"] == "BIG")
    assert set(unusual) == {big["uid"]}
    assert "typical" in unusual[big["uid"]][1][0]
    risk = rules.account_risk(lines, rules.find_all(lines), unusual)
    assert len(risk) == 1 and 0 < risk[0]["Risk score"] <= 100
    assert "unusual line" in risk[0]["Contributing factors"]


# ---------------------------------------------------------------- loading real-format files

def _col(index):
    name = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def _xlsx_bytes(sheets):
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as book:
        entries, rels = [], []
        for number, (name, records) in enumerate(sheets.items(), start=1):
            header = [k for k in records[0] if k != "row"] if records else ["CoCd"]
            rows = []
            for r, values in enumerate([header] + [[x.get(c, "") for c in header] for x in records], start=1):
                cells = "".join(f'<c r="{_col(i)}{r}" t="inlineStr"><is><t>{escape(str(v))}</t></is></c>'
                                for i, v in enumerate(values) if v != "")
                rows.append(f'<row r="{r}">{cells}</row>')
            book.writestr(f"xl/worksheets/sheet{number}.xml",
                          f'<worksheet xmlns="{main}"><sheetData>{"".join(rows)}</sheetData></worksheet>')
            entries.append(f'<sheet name="{name}" sheetId="{number}" r:id="rId{number}"/>')
            rels.append(f'<Relationship Id="rId{number}" Type="{rel}/worksheet" '
                        f'Target="worksheets/sheet{number}.xml"/>')
        book.writestr("xl/workbook.xml",
                      f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>{"".join(entries)}</sheets></workbook>')
        book.writestr("xl/_rels/workbook.xml.rels",
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      f'{"".join(rels)}</Relationships>')
    return buffer.getvalue()


def test_load_three_files_from_zip_and_from_uploads(tmp_path):
    fixed = _xlsx_bytes({"Summary": [{"Note": "x"}], "BPP": [rec(2, "F1", 10), rec(3, "F2", 0)]})
    inter = _xlsx_bytes({"P20": SCENARIO[:4], "P10": [rec(2, "P1", 5)]})
    payroll = _xlsx_bytes({"P20": [{"CoCd": "C1", "DocumentNo": "6500", "Ammount in DC": "-3",
                                    "Curr.": "EUR", "Pstng Date": "2026-09-07", "DocumentType": "PA"}]})
    files = {"Hackathon_Fixed_Assets_Nokia.xlsx": fixed,
             "Hackathon_Intercompany_Nokia.xlsx": inter,
             "Hackathon_Payroll_Nokia.xlsx": payroll}
    zip_path = tmp_path / "OneDrive.zip"
    with zipfile.ZipFile(zip_path, "w") as archive:
        for name, data in files.items():
            archive.writestr(f"OneDrive_1/{name}", data)

    expected = [("Fixed Assets", "BPP", 2, 1), ("Intercompany", "P20", 4, 4),
                ("Intercompany", "P10", 1, 1), ("Payroll", "P20", 1, 1)]
    for sources in ([("OneDrive.zip", zip_path)], list(files.items())):
        lines, stats = rules.load_all(sources)
        assert [(s["working_group"], s["erp"], s["rows"], s["used"]) for s in stats] == expected
        assert len(lines) == 7
        payroll_line = next(l for l in lines if l["working_group"] == "Payroll")
        assert payroll_line["posting_date"] == "2026-09-07"
        assert payroll_line["amount"] == -3.0
        assert next(l for l in lines if l["doc"] == "F1")["posting_date"] == "2025-01-01"
