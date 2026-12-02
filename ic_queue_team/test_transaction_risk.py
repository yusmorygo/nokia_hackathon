"""Known answers for the Transaction Risk Score bands and the gaps in the extract."""

import transaction_risk as risk
import rules


def line(**kwargs):
    base = {
        "uid": "u", "company": "C1", "account": "1000", "erp": "P20", "currency": "EUR",
        "lcurr": "EUR", "amount": 100.0, "ageing_days": 10, "user": "BOT_BATCH_001",
        "clearing_doc": "", "clearing_column": True, "reference": "", "reference_key": "",
        "fx_role": "", "valuated_amount": None, "text": "rent", "header_text": "",
        "file": "t.xlsx", "row": 2, "working_group": "Intercompany",
    }
    base.update(kwargs)
    return base


def peers(amount=100.0, count=5, **kwargs):
    return [line(amount=amount, row=index, uid=f"p{index}", **kwargs) for index in range(count)]


def part(item, name):
    return next(piece for piece in item.parts if piece.name == name)


def test_ageing_bands_include_365_and_stop_before_366():
    stats = risk._amount_stats(peers())
    assert part(risk.assess(line(ageing_days=0), stats), "Ageing").points == 0
    assert part(risk.assess(line(ageing_days=30), stats), "Ageing").points == 0
    assert part(risk.assess(line(ageing_days=31), stats), "Ageing").points == 5
    assert part(risk.assess(line(ageing_days=90), stats), "Ageing").points == 5
    assert part(risk.assess(line(ageing_days=91), stats), "Ageing").points == 10
    assert part(risk.assess(line(ageing_days=180), stats), "Ageing").points == 10
    assert part(risk.assess(line(ageing_days=181), stats), "Ageing").points == 20
    assert part(risk.assess(line(ageing_days=365), stats), "Ageing").points == 20
    assert part(risk.assess(line(ageing_days=366), stats), "Ageing").points == 40
    negative = part(risk.assess(line(ageing_days=-5), stats), "Ageing")
    assert negative.points == 0 and negative.complete


def test_closed_item_scores_zero_and_p10_without_clearing_column_stays_open():
    stats = risk._amount_stats(peers())
    closed = part(risk.assess(line(ageing_days=400, clearing_doc="4450000112"), stats), "Ageing")
    assert closed.points == 0 and closed.complete
    open_p10 = part(risk.assess(line(ageing_days=400, clearing_column=False, clearing_doc=""), stats), "Ageing")
    assert open_p10.points == 40 and open_p10.source.startswith("Open for more than 365 days")


def test_amount_thresholds_small_sample_and_zero_base():
    fixed = {("C1", "1000", "P20", "EUR"): (5, 100.0)}
    assert part(risk.assess(line(amount=199), fixed), "Amount").points == 0
    assert part(risk.assess(line(amount=200), fixed), "Amount").points == 10
    assert part(risk.assess(line(amount=499.99), fixed), "Amount").points == 10
    assert part(risk.assess(line(amount=500), fixed), "Amount").points == 15
    assert part(risk.assess(line(amount=999), fixed), "Amount").points == 15
    assert part(risk.assess(line(amount=1000), fixed), "Amount").points == 25

    short = risk._amount_stats(peers(count=4))
    small = part(risk.assess(line(amount=10_000), short), "Amount")
    assert small.points == 0 and small.missing == "comparable postings"
    zeros = {("C1", "1000", "P20", "EUR"): (5, 0.0)}
    base = part(risk.assess(line(amount=0), zeros), "Amount")
    assert base.points == 0 and base.missing == "non-zero average amount"


def test_manual_correction_is_the_document_named_by_reversal():
    stats = {("C1", "1000", "BPP", "EUR"): (5, 100.0)}
    original = line(uid="B", doc="B", year="2026", user="USER_123", erp="BPP", reversal="")
    reversal = line(uid="A", doc="A", year="2026", user="BOT_RPA_003", erp="BPP", reversal="B")
    scored = {item.line["uid"]: item for item in risk.score_all([original, reversal, *peers(erp="BPP")])}
    assert part(scored["B"], "Manual intervention").points == 15
    assert part(scored["A"], "Manual intervention").points == 0
    # Two years with the same document number are not one document.
    other_year = line(uid="B2", doc="B", year="2025", user="USER_123", erp="BPP")
    ambiguous = {item.line["uid"]: item for item in risk.score_all([original, other_year, reversal])}
    assert part(ambiguous["B"], "Manual intervention").points == 10
    plain = part(risk.assess(line(user="USER_123"), stats), "Manual intervention")
    assert plain.points == 10 and plain.complete
    blank = part(risk.assess(line(user=""), stats), "Manual intervention")
    unknown = part(risk.assess(line(user="SAP_BATCH"), stats), "Manual intervention")
    assert blank.points == 0 and blank.missing == "User Name"
    assert unknown.points == 0 and unknown.missing == "User Name"


def test_recurring_pair_needs_signed_amount_and_reference_not_reference_key():
    left = line(uid="L", doc="D1", year="2026", amount=100, reference="R1",
                posting_date="2026-01-01", partner="TP")
    right = line(uid="R", doc="D2", year="2026", amount=100, reference="R1",
                 posting_date="2026-01-20", partner="TP")
    opposite = line(uid="O", doc="D3", year="2026", amount=-100, reference="R1",
                    posting_date="2026-01-20", partner="TP")
    key_only = line(uid="K", doc="D4", year="2026", amount=100, reference="",
                    reference_key="D1/C1/2026", posting_date="2026-01-10", partner="TP")
    scored = {item.line["uid"]: item for item in risk.score_all([left, right, opposite, key_only])}
    assert part(scored["L"], "Repetition / correction").points == 5
    assert part(scored["R"], "Repetition / correction").points == 5
    assert part(scored["O"], "Repetition / correction").points == 0
    assert part(scored["K"], "Repetition / correction").points == 0


def test_reversal_chain_scores_ten_and_replaces_a_recurring_five():
    first = line(uid="A", doc="A", year="2026", user="USER_001", reversal="",
                 reference="SAME", posting_date="2026-03-01", amount=100)
    second = line(uid="B", doc="B", year="2026", user="USER_002", reversal="A",
                  reference="SAME", posting_date="2026-03-10", amount=100)
    third = line(uid="C", doc="C", year="2026", user="BOT_BATCH_001", reversal="B",
                 posting_date="2026-03-20", amount=50)
    scored = {item.line["uid"]: item for item in risk.score_all([first, second, third])}
    assert part(scored["A"], "Repetition / correction").points == 10
    assert part(scored["B"], "Repetition / correction").points == 10
    assert part(scored["C"], "Repetition / correction").points == 10
    assert part(scored["B"], "Manual intervention").points == 15
    assert part(scored["A"], "Manual intervention").points == 15
    assert part(scored["C"], "Manual intervention").points == 0


def test_fx_zero_document_amount_is_kept_and_not_scored_as_significant():
    record = {
        "CoCd": "C1", "Account": "12050010", "Description": "FX", "DocumentNo": "9001",
        "Type": "SA", "Year": "2026", "Period": "10", "Amount in DC": "0", "Curr.": "USD",
        "Amount in Local Currency": "-1550", "LCurr": "EUR", "Pstng Date": "2026-10-02",
        "User Name": "BOT_RPA_003", "Text": "12050010 - Valuation on 20261002",
        "Doc.Header Text": "FC valuation SAPF100", "Reference": "R", "Reference Key": "K",
        "Clrng doc.": "", "Item": "1", "Valuated amount": "-15501903", "row": 8,
    }
    parsed = rules.to_line(record, "Intercompany", "BPP", "t.xlsx")
    assert parsed is not None and parsed["amount"] == 0
    assert parsed["fx_role"] == "valuation"
    assert parsed["valuated_amount"] == -15501903
    assert parsed["reference_key"] == "K" and parsed["reference"] == "R"
    stats = {("C1", "12050010", "BPP", "USD"): (5, 100.0)}
    item = risk.assess(parsed, stats)
    fx = part(item, "FX / valuation")
    assert fx.points == 5 and fx.missing == "Significant valuation impact"
    assert "effect" in fx.source


def test_local_currency_scores_zero_and_foreign_scores_five():
    stats = {("C1", "1000", "P20", "EUR"): (5, 100.0)}
    local = part(risk.assess(line(currency="EUR", lcurr="EUR"), stats), "FX / valuation")
    assert local.points == 0 and local.complete
    foreign = part(risk.assess(line(currency="USD", lcurr="EUR"), stats), "FX / valuation")
    assert foreign.points == 5 and not foreign.complete


def test_category_boundaries_and_queue_order():
    assert risk.category_for(0) == "Low"
    assert risk.category_for(29) == "Low"
    assert risk.category_for(30) == "Medium"
    assert risk.category_for(59) == "Medium"
    assert risk.category_for(60) == "High"
    assert risk.category_for(79) == "High"
    assert risk.category_for(80) == "Critical"
    assert risk.category_for(100) == "Critical"

    quiet = line(amount=100, ageing_days=10, user="BOT_BATCH_001", row=2, uid="quiet")
    aged = line(amount=100, ageing_days=400, user="BOT_BATCH_001", row=3, uid="aged")
    huge = line(amount=100, ageing_days=10, user="BOT_BATCH_001", row=4, uid="huge")
    # Both aged and quiet share a mean of 100, so amount stays 0. Age drives the order.
    ordered = risk.score_all(peers() + [quiet, huge, aged])
    ids = [item.line["uid"] for item in ordered]
    assert ids.index("aged") < ids.index("quiet")
    assert ordered[0].line["uid"] == "aged"
    assert ordered[0].score > next(item.score for item in ordered if item.line["uid"] == "quiet")


def test_significant_valuation_uses_the_ninetieth_percentile():
    small = [line(uid=f"s{i}", erp="BPP", currency="USD", lcurr="EUR",
                  valuated_amount=1000 + i, amount_lc=1000, row=i) for i in range(1, 21)]
    large = line(uid="big", erp="BPP", currency="USD", lcurr="EUR",
                 valuated_amount=5000, amount_lc=1000, row=99)
    scored = {item.line["uid"]: item for item in risk.score_all(small + [large])}
    assert part(scored["big"], "FX / valuation").points == 10
    assert part(scored["s1"], "FX / valuation").points == 5
    assert part(scored["s1"], "FX / valuation").complete
    alone = risk.assess(line(currency="USD", lcurr="EUR", valuated_amount=5000, amount_lc=1000),
                        {("C1", "1000", "P20", "USD"): (5, 100.0)})
    foreign = part(alone, "FX / valuation")
    assert foreign.points == 5 and foreign.missing == "Significant valuation impact"


def test_p10_open_items_use_ageing_days_not_the_not_aged_status():
    record = {
        "CoCd": "C9", "Account": "2000", "Description": "AR", "DocumentNo": "77",
        "Amount in DC": "50", "Curr.": "EUR", "Amount in Local Currency": "50", "LCurr": "EUR",
        "Pstng Date": "2026-01-01", "User Name": "USER_108", "Text": "invoice",
        "Reference": "REF-1", "Ageing(No of days)": "400", "Due/Not Due": "Not Aged",
        "Clearable Item": "Not Clearable", "row": 4,
    }
    parsed = rules.to_line(record, "Intercompany", "P10", "t.xlsx")
    assert parsed["clearing_column"] is False
    assert parsed["clearing_doc"] == ""
    assert parsed["reference"] == "REF-1"
    assert parsed["reference_key"] == ""
    assert parsed["valuated_amount"] is None
    item = risk.assess(parsed, {("C9", "2000", "P10", "EUR"): (5, 50.0)})
    ageing = part(item, "Ageing")
    assert ageing.points == 40 and ageing.complete
    assert ageing.source.startswith("Open for more than 365 days")


def test_formula_adds_only_the_five_confirmed_components():
    stats = {("C1", "1000", "P20", "USD"): (5, 100.0)}
    item = risk.assess(line(
        currency="USD", lcurr="EUR", amount=1000, ageing_days=400, user="USER_123"), stats)
    assert [part(item, name).points for name in (
        "Ageing", "Amount", "Manual intervention", "Repetition / correction", "FX / valuation"
    )] == [40, 25, 10, 0, 5]
    assert item.score == 80
    assert item.category == "Critical"
    assert item.complete is False
    assert "Significant valuation impact" in item.missing_fields
    assert risk.priority_label(item) == "At least Critical · 80 confirmed points"
