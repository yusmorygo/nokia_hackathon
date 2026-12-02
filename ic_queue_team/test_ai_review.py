"""AI module tests. No network: the OpenAI client is replaced by a fake."""

import json
from types import SimpleNamespace

import pytest

import ai_review
import rules
from test_rules import SCENARIO, by_doc, ic_lines, rec

FAKE_KEY = "sk-test-not-a-real-key"


class FakeClient:
    def __init__(self, answer):
        self.answer = answer
        self.calls = []
        self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        self.calls.append(kwargs)
        message = SimpleNamespace(content=self.answer)
        return SimpleNamespace(choices=[SimpleNamespace(message=message)])


GOOD_ANSWER = json.dumps({
    "assessment": "likely duplicate", "needs_human_review": True, "confidence": "high",
    "reason": "Same amount, text and reference on the same day by the same user.",
    "suggested_action": "Reverse document D2 after checking the invoice.",
})


@pytest.fixture
def finding():
    return by_doc(rules.find_all(ic_lines(SCENARIO)))[("D1", "D2")]


def test_payload_contains_only_selected_columns(finding):
    payload = ai_review.build_payload(finding, ["Amount", "Text"])
    assert payload["lines"] == [{"Amount": -2231.2, "Text": "AP Posting Adj"}] * 2
    assert payload["rule_score"] == finding.score
    assert payload["rule_reasons"] == finding.reasons
    assert payload["comparisons"]["same_user"] is True
    with pytest.raises(ValueError):
        ai_review.build_payload(finding, ["Salary of the CEO"])


def test_default_columns_leave_out_identifiers(finding):
    for hidden in ("Company code", "Partner", "User name"):
        assert hidden not in ai_review.DEFAULT_COLUMNS
    text = json.dumps(ai_review.build_payload(finding, ai_review.DEFAULT_COLUMNS))
    assert "USER_001" not in text
    assert "C100" not in text
    assert "TP-1" not in text


def test_payload_puts_closest_pair_first_and_caps_lines():
    records = [rules_rec for rules_rec in SCENARIO[:2]]
    lines = ic_lines(records + [dict(records[0], DocumentNo=f"Z{i}", row=20 + i) for i in range(10)])
    big = [f for f in rules.find_all(lines) if f.kind == rules.KIND_DUP][0]
    payload = ai_review.build_payload(big, ["Document number"], max_lines=3)
    assert payload["lines_in_finding"] == 12
    assert payload["lines_sent"] == 3
    focus_docs = {l["doc"] for l in big.lines if l["uid"] in big.focus}
    assert {row["Document number"] for row in payload["lines"][:2]} == focus_docs


def test_parse_response_validates_and_falls_back():
    good = ai_review.parse_response(GOOD_ANSWER)
    assert good["assessment"] == "likely duplicate" and good["needs_human_review"] is True
    odd = ai_review.parse_response(json.dumps({"assessment": "approve it", "needs_human_review": "no",
                                               "confidence": "total"}))
    assert odd["assessment"] == "unclear"
    assert odd["needs_human_review"] is False
    assert odd["confidence"] == "low"
    broken = ai_review.parse_response("not json")
    assert broken["assessment"] == "unclear" and broken["needs_human_review"] is True


def test_review_sends_payload_and_caches_without_the_key(tmp_path, finding):
    cache = ai_review.AiCache(tmp_path / "ai_cache.json")
    client = FakeClient(GOOD_ANSWER)
    columns = ["Amount", "Currency", "Posting date", "Text"]

    first = ai_review.review(finding, columns, FAKE_KEY, cache, "test-model", client=client)
    assert first["assessment"] == "likely duplicate"
    assert len(client.calls) == 1
    call = client.calls[0]
    assert call["model"] == "test-model"
    assert call["response_format"]["type"] == "json_schema"
    assert call["temperature"] == 0
    assert json.loads(call["messages"][1]["content"]) == ai_review.build_payload(finding, columns)

    again = ai_review.review(finding, columns, FAKE_KEY, ai_review.AiCache(cache.path), "test-model",
                             client=client)
    assert again["reason"] == first["reason"]
    assert len(client.calls) == 1                    # answered from the cache file
    assert FAKE_KEY not in cache.path.read_text(encoding="utf-8")

    ai_review.review(finding, columns + ["Reference"], FAKE_KEY, cache, "test-model", client=client)
    assert len(client.calls) == 2                    # different columns = new question
    assert ai_review.latest_for(cache, [finding.finding_id])[finding.finding_id]["finding_id"] == finding.finding_id


def test_explain_case_calls_api_only_on_demand(tmp_path, finding):
    """Page open / filters must not call OpenAI; one click, then cache on rerun."""
    cache = ai_review.AiCache(tmp_path / "explain_cache.json")
    client = FakeClient(GOOD_ANSWER)
    columns = ["Amount", "Currency", "Posting date", "Text"]

    assert len(client.calls) == 0
    first = ai_review.explain_case(finding, columns, FAKE_KEY, cache, "test-model",
                                   language="English", client=client)
    assert len(client.calls) == 1
    assert first["why"]
    assert first["check"]
    assert "Same amount" in first["why"] or first["why"]
    assert first["check"] == "Reverse document D2 after checking the invoice."

    # Streamlit rerun with the same case and inputs must reuse the cache.
    again = ai_review.explain_case(finding, columns, FAKE_KEY, cache, "test-model",
                                   language="English", client=client)
    assert again["why"] == first["why"]
    assert again["check"] == first["check"]
    assert len(client.calls) == 1


def test_explain_posting_uses_risk_parts_and_caches(tmp_path):
    import transaction_risk
    item = transaction_risk.score_all(ic_lines(SCENARIO))[0]
    cache = ai_review.AiCache(tmp_path / "posting_cache.json")
    answer = json.dumps({
        "why": "Ageing and amount push this posting into Critical.",
        "check": "Open the document and confirm clearing.",
    })
    client = FakeClient(answer)
    columns = ["Amount", "Currency", "Posting date", "Text"]
    first = ai_review.explain_posting(item, columns, FAKE_KEY, cache, "test-model",
                                      language="English", client=client)
    assert first["why"]
    assert first["check"] == "Open the document and confirm clearing."
    assert client.calls[0]["response_format"]["json_schema"]["name"] == "posting_explain"
    payload = json.loads(client.calls[0]["messages"][1]["content"])
    assert payload["score"] == item.score
    assert "parts" in payload
    again = ai_review.explain_posting(item, columns, FAKE_KEY, cache, "test-model",
                                      language="English", client=client)
    assert again["why"] == first["why"]
    assert len(client.calls) == 1


def test_ask_about_queue_answers_and_caches(tmp_path):
    import transaction_risk
    items = transaction_risk.score_all(ic_lines(SCENARIO))
    cache = ai_review.AiCache(tmp_path / "queue_cache.json")
    client = FakeClient("Start with the Critical rows this week.")
    first = ai_review.ask_about_queue(
        items, "What should we open first?", FAKE_KEY, cache, "m", client=client)
    assert "Critical" in first["answer"]
    assert first["rows"] == len(items)
    payload = json.loads(client.calls[0]["messages"][1]["content"])
    assert payload["question"] == "What should we open first?"
    assert payload["rows_in_view"] == len(items)
    ai_review.ask_about_queue(
        items, "What should we open first?", FAKE_KEY, cache, "m", client=client)
    assert len(client.calls) == 1


def test_answer_language_instruction(finding):
    client = FakeClient(GOOD_ANSWER)
    ai_review.ask_model({"x": 1}, FAKE_KEY, "m", "Russian", client)
    assert "in Russian" in client.calls[0]["messages"][0]["content"]


def test_decide_labels_the_known_patterns():
    grouped = by_doc(rules.find_all(ic_lines(SCENARIO)))
    assert ai_review.decide(grouped[("D1", "D2")])["suggested_verdict"] == "real duplicate"
    assert ai_review.decide(grouped[("D3", "D4")])["suggested_verdict"] == "legitimate"
    repeat = next(f for f in rules.find_all(ic_lines([rec(2, "E1", 40), rec(3, "E1", 40)]))
                  if f.kind == rules.KIND_REPEAT)
    assert ai_review.decide(repeat)["suggested_verdict"] == "data issue"


def test_review_keeps_the_rule_verdict_when_the_model_disagrees(tmp_path, finding):
    disagree = json.dumps({"assessment": "likely legitimate", "needs_human_review": False,
                           "confidence": "high", "suggested_verdict": "legitimate",
                           "reason": "These look fine.", "suggested_action": "Ignore."})
    result = ai_review.review(finding, ["Amount"], FAKE_KEY, model="m", client=FakeClient(disagree))
    assert result["assessment"] == "likely duplicate"
    assert result["suggested_verdict"] == "real duplicate"
    assert result["reason"].startswith("These look fine.")


def test_comparisons_and_suggested_verdict(finding):
    facts = ai_review.comparisons(finding.lines)
    assert facts["same_signed_amount"] and facts["identical_text"] and facts["identical_reference"]
    assert facts["posting_gap_days"] == 0 and facts["cleared_lines"] == 0
    assert "comparisons" in ai_review.build_payload(finding, ["Amount"])
    assert ai_review.suggested_verdict({"assessment": "likely duplicate"}, rules.KIND_REPEAT) == "data issue"
    assert ai_review.suggested_verdict({"assessment": "likely legitimate"}) == "legitimate"
    assert ai_review.suggested_verdict({"suggested_verdict": "unclear", "assessment": "likely duplicate"}) == "unclear"


def test_schema_rejection_falls_back_to_plain_json(finding):
    class Rejecting:
        def __init__(self):
            self.calls = []
            self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

        def _create(self, **kwargs):
            self.calls.append(kwargs["response_format"]["type"])
            if kwargs["response_format"]["type"] == "json_schema":
                raise type("BadRequestError", (Exception,), {})("schema not supported")
            message = SimpleNamespace(content=GOOD_ANSWER)
            return SimpleNamespace(choices=[SimpleNamespace(message=message)])

    client = Rejecting()
    result = ai_review.ask_model({"x": 1}, FAKE_KEY, "m", client=client)
    assert client.calls == ["json_schema", "json_object"]
    assert result["assessment"] == "likely duplicate"


def test_exposure_counts_only_what_a_person_must_open():
    findings = rules.find_all(ic_lines(SCENARIO))
    money = ai_review.exposure(findings)
    assert money["by_verdict"]["real duplicate"] == 1
    assert money["by_verdict"]["legitimate"] == 1
    assert money["amount_needing_review"] == {"EUR": 2231.20}


def test_review_adds_document_numbers_the_model_skipped(finding):
    silent = json.dumps({"assessment": "likely duplicate", "needs_human_review": True,
                         "confidence": "high", "suggested_verdict": "real duplicate",
                         "reason": "Same amount and text on one day.",
                         "suggested_action": "Open both documents."})
    result = ai_review.review(finding, ["Amount"], FAKE_KEY, model="m", client=FakeClient(silent))
    assert "D1" in result["reason"] and "D2" in result["reason"]


def test_briefing_drops_unknown_ids_and_caches(tmp_path, finding):
    raw = json.dumps({
        "summary": "One item needs a person.",
        "do_first": "NOPE",
        "themes": [{"title": "Same day", "finding_ids": [finding.finding_id, "NOPE"],
                    "amount_note": "2,231.20 EUR", "action": "Open both documents."}],
    })
    cache = ai_review.AiCache(tmp_path / "ai_cache.json")
    client = FakeClient(raw)
    result = ai_review.briefing([finding], FAKE_KEY, cache, model="m", client=client)
    assert result["do_first"] == ""
    assert result["themes"][0]["finding_ids"] == [finding.finding_id]
    assert client.calls[0]["response_format"]["json_schema"]["name"] == "risk_briefing"
    assert "C100" not in client.calls[0]["messages"][1]["content"]
    ai_review.briefing([finding], FAKE_KEY, ai_review.AiCache(cache.path), model="m", client=client)
    assert len(client.calls) == 1


def test_scan_explains_every_row_and_keeps_the_rule_verdict(tmp_path):
    findings = rules.find_all(ic_lines(SCENARIO))
    raw = json.dumps({"items": [{
        "id": findings[0].finding_id,
        "reason": "Posted on one day.",
        "suggested_action": "Open the two documents.",
    }]})
    progress = []
    client = FakeClient(raw)
    cache = ai_review.AiCache(tmp_path / "ai_cache.json")
    results = ai_review.scan(findings, FAKE_KEY, cache, model="m", client=client, batch_size=8,
                             on_progress=lambda done, total: progress.append((done, total)))
    by_id = {item["finding_id"]: item for item in results}
    assert set(by_id) == {finding.finding_id for finding in findings}
    assert by_id[findings[0].finding_id]["suggested_verdict"] == ai_review.decide(findings[0])["suggested_verdict"]
    missed = next(finding for finding in findings if finding.finding_id != findings[0].finding_id)
    assert missed.finding_id not in raw
    assert by_id[missed.finding_id]["reason"]
    assert "C100" not in client.calls[0]["messages"][1]["content"]
    assert progress[-1] == (len(findings), len(findings))
    ai_review.scan(findings, FAKE_KEY, ai_review.AiCache(cache.path), model="m", client=client)
    assert len(client.calls) == 1


def test_text_on_one_line_only_is_not_identical():
    lines = ic_lines([rec(2, "T1", 50, Text="Invoice 7"), rec(3, "T2", 50)])
    assert ai_review.comparisons(lines)["identical_text"] is False


def test_verdict_uses_the_closest_pair_not_the_whole_group():
    # Same-day repeat on day 0, plus a third line 20 days later stretching the group to 20 days.
    records = [rec(2, "W1", 900, Text="Invoice 9", Reference="R9"),
               rec(3, "W2", 900, Text="Invoice 9", Reference="R9"),
               rec(4, "W3", 900, date=45658 + 20, Text="Invoice 9", Reference="R9")]
    finding = next(f for f in rules.find_all(ic_lines(records)) if f.kind == rules.KIND_DUP)
    assert ai_review.comparisons(finding.lines)["posting_gap_days"] == 20
    assert finding.needs_review
    assert ai_review.decide(finding)["suggested_verdict"] == "real duplicate"


def test_below_threshold_is_never_a_duplicate_and_needs_nobody():
    records = [rec(2, "B1", 70, user="BOT_X", Text="Fee", **{"Clrng doc.": "C1"}),
               rec(3, "B2", 70, user="BOT_X", Text="Fee")]
    finding = next(f for f in rules.find_all(ic_lines(records)) if f.kind == rules.KIND_DUP)
    assert not finding.needs_review
    decision = ai_review.decide(finding)
    assert decision["suggested_verdict"] != "real duplicate"
    assert decision["needs_human_review"] is False


def test_document_in_two_files_with_opposite_signs_is_legitimate():
    fixed = ic_lines([rec(2, "X9", 100)], group="Fixed Assets", erp="BPP")
    inter = ic_lines([rec(2, "X9", -100)], group="Intercompany", erp="BPP")
    cross = next(f for f in rules.find_all(fixed + inter) if f.kind == rules.KIND_CROSS)
    assert ai_review.decide(cross)["suggested_verdict"] == "legitimate"


def test_scan_and_summary_send_only_the_selected_columns(tmp_path):
    findings = rules.find_all(ic_lines(SCENARIO))
    client = FakeClient(json.dumps({"items": []}))
    ai_review.scan(findings, FAKE_KEY, model="m", client=client, columns=["Amount", "Currency"])
    sent = json.loads(client.calls[0]["messages"][1]["content"])["items"][0]
    assert "Amount" in sent and "Currency" in sent
    assert "Text" not in sent and "Document number" not in sent
    summary_client = FakeClient(json.dumps({"summary": "x", "do_first": "", "themes": []}))
    ai_review.briefing(findings, FAKE_KEY, model="m", client=summary_client, columns=["Amount"])
    item = json.loads(summary_client.calls[0]["messages"][1]["content"])["largest_items"][0]
    assert "Amount" in item and "Text" not in item


def test_reconciliation_checks_get_their_own_verdicts():
    oim = {"OIM/Non-OIM/Subledger": "OIM", "Ageing(No of days)": "500"}
    pair_lines = ic_lines([rec(2, "P1", 300, Reference="INV9", **oim),
                           rec(3, "P2", -300, Reference="INV9", Reversal="P1", **oim)])
    pair = next(f for f in rules.find_all(pair_lines) if f.kind == rules.KIND_PAIR)
    assert ai_review.decide(pair)["suggested_verdict"] == "action needed"
    assert ai_review.decide(pair)["confidence"] == "high"

    aged_status = {"Due/Not Due": "Aged More than 365", "Ageing(No of days)": "900"}
    aged_lines = ic_lines([rec(2, "A1", -90000, Text="", **aged_status),
                           rec(3, "A2", -50000, Text="", **aged_status),
                           *[rec(i, f"S{i}", 10) for i in range(4, 20)]])
    aged = next(f for f in rules.find_all(aged_lines) if f.kind == rules.KIND_AGED)
    assert aged.needs_review
    decision = ai_review.decide(aged)
    assert decision["suggested_verdict"] == "unclear" and decision["needs_human_review"]
    payload = ai_review.build_payload(aged, ai_review.DEFAULT_COLUMNS)
    assert payload["net_amount"] == -140000
    assert ai_review.exposure([aged])["amount_needing_review"] == {"EUR": 140000}


def test_missing_key_is_reported():
    with pytest.raises(ValueError):
        ai_review.ask_model({"x": 1}, "", "m")
