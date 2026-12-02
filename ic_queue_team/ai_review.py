"""Optional AI second opinion on stage 2 findings (OpenAI API).

Only the columns the reviewer selects are sent, for at most MAX_LINES lines per
finding. The API key is passed in by the caller and never written anywhere.
The AI suggests; the reviewer records the decision.
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence, Union

import rules

DEFAULT_MODEL = "gpt-4o-mini"
MAX_LINES = 8
ASSESSMENTS = ("likely duplicate", "needs action", "likely legitimate", "unclear")
CONFIDENCE = ("low", "medium", "high")
LANGUAGES = ("Russian", "English")
# What the reviewer can record. Duplicates always stay with a person.
VERDICT_FOR_ASSESSMENT = {
    "likely duplicate": "real duplicate",
    "needs action": "action needed",
    "likely legitimate": "legitimate",
    "unclear": "unclear",
}

_yes_no = lambda value: "yes" if value else "no"  # noqa: E731

# Column label shown in the UI -> value taken from one line.
AI_COLUMNS: Dict[str, Callable[[dict], object]] = {
    "Working group": lambda l: l["working_group"],
    "ERP": lambda l: l["erp"],
    "Account description": lambda l: l["account_name"],
    "Account": lambda l: l["account"],
    "Document number": lambda l: l["doc"],
    "Document type": lambda l: l["doc_type"],
    "Amount": lambda l: l["amount"],
    "Currency": lambda l: l["currency"],
    "Local amount": lambda l: l["amount_lc"],
    "Local currency": lambda l: l["lcurr"],
    "Ageing (days)": lambda l: l["ageing_days"],
    "Past ageing limit": lambda l: _yes_no(l["aged"]),
    "Account type": lambda l: l["account_type"],
    "Posting date": lambda l: l["posting_date"],
    "Document date": lambda l: l["doc_date"],
    "Fiscal period": lambda l: f"{l['year']}/{l['period']}",
    "User type": lambda l: l["user_kind"],
    "Text": lambda l: l["text"],
    "Header text": lambda l: l["header_text"],
    "Reference": lambda l: l["reference"],
    "Assignment": lambda l: l["assignment"],
    "Cleared": lambda l: _yes_no(l["clearing_doc"]),
    "Reversal": lambda l: _yes_no(l["reversal"]),
    "Company code": lambda l: l["company"],
    "Partner": lambda l: l["partner"],
    "User name": lambda l: l["user"],
}
# Identifiers of companies, partners and people stay out unless the reviewer adds them.
DEFAULT_COLUMNS = [c for c in AI_COLUMNS if c not in ("Company code", "Partner", "User name")]

PROMPT_VERSION = "7"
SCAN_BATCH = 8
SYSTEM_PROMPT = """You explain one candidate from a balance-sheet reconciliation check. "check" names the check and "check_rule" says what it looks for: a duplicate posting, a debit and credit left open, an aged open balance, an FX valuation without reversal, a repeated extract line or a document in two files.
The field "decision" is final. Copy its assessment, needs_human_review, confidence and suggested_verdict exactly. Do not change them and do not contradict them.
Write "reason" in at most two sentences, in the terms of that check. Include at least two document numbers from "mention_documents", plus dates and amounts.
For an aged open balance, write "reason" as a draft reconciliation comment: what is open, how old, and what must happen next.
Write "suggested_action" in one sentence.
Only call lines a duplicate when the decision is "real duplicate".
Use only values present in the message."""

BRIEFING_PROMPT = """You write a briefing for a finance controller about balance-sheet reconciliation findings (duplicates, open debit/credit pairs, aged balances, FX valuations).
"rows_in_list", "verdict_counts" and "amount_needing_review" describe the WHOLE list.
"largest_items" are only the biggest rows. Do not invent amounts, currencies or ids, and do not change verdicts.
summary: exactly 3 sentences about the whole list. How many rows need a person, which currencies hold the largest amounts, and what to do this week.
do_first: the id of one largest_item to open first. Prefer the largest amount whose verdict is "real duplicate" or "action needed".
themes: at most 4 groups drawn only from largest_items. Each has a short title, the ids that belong to it, amount_note quoting amounts and currencies from those items, and one action.
Write summary, titles, amount_note and action in the requested language. Keep ids unchanged."""

SCAN_PROMPT = """You explain every item in the list. Return one output item for every input id, with that same id.
The verdict on each input item is final. Do not contradict it.
reason: at most two sentences, in the terms of the item's check. Quote the amount, currency and a document number when the item contains them. Never make up a value that is not in the item.
Only call an item a duplicate when its verdict is "real duplicate".
suggested_action: one sentence.
Use only values present in the message."""

RESPONSE_FORMAT = {
    "type": "json_schema",
    "json_schema": {
        "name": "duplicate_review",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "assessment": {"type": "string", "enum": list(ASSESSMENTS)},
                "needs_human_review": {"type": "boolean"},
                "confidence": {"type": "string", "enum": list(CONFIDENCE)},
                "suggested_verdict": {"type": "string", "enum": list(rules.VERDICTS)},
                "reason": {"type": "string"},
                "suggested_action": {"type": "string"},
            },
        "required": ["assessment", "needs_human_review", "confidence",
                     "suggested_verdict", "reason", "suggested_action"],
        },
    },
}

BRIEFING_FORMAT = {
    "type": "json_schema",
    "json_schema": {
        "name": "risk_briefing",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "summary": {"type": "string"},
                "do_first": {"type": "string"},
                "themes": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "additionalProperties": False,
                        "properties": {
                            "title": {"type": "string"},
                            "finding_ids": {"type": "array", "items": {"type": "string"}},
                            "amount_note": {"type": "string"},
                            "action": {"type": "string"},
                        },
                        "required": ["title", "finding_ids", "amount_note", "action"],
                    },
                },
            },
            "required": ["summary", "do_first", "themes"],
        },
    },
}

SCAN_FORMAT = {
    "type": "json_schema",
    "json_schema": {
        "name": "batch_explanations",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "items": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "additionalProperties": False,
                        "properties": {
                            "id": {"type": "string"},
                            "reason": {"type": "string"},
                            "suggested_action": {"type": "string"},
                        },
                        "required": ["id", "reason", "suggested_action"],
                    },
                },
            },
            "required": ["items"],
        },
    },
}


def _same_non_empty(lines: Sequence[dict], key: str) -> bool:
    """True only when every line has a value and all values are equal."""
    values = [line[key] for line in lines]
    return all(values) and len(set(values)) == 1


def _facts(lines: Sequence[dict]) -> dict:
    dates = [d for d in (rules.parse_date(line["posting_date"]) for line in lines) if d]
    return {
        "distinct_documents": len({line["doc"] for line in lines}),
        "posting_gap_days": (max(dates) - min(dates)).days if len(dates) > 1 else 0,
        "same_signed_amount": len({round(line["amount"], 2) for line in lines}) == 1,
        "identical_text": _same_non_empty(lines, "text"),
        "identical_reference": _same_non_empty(lines, "reference"),
        "cleared_lines": sum(1 for line in lines if line["clearing_doc"]),
        "reversal_lines": sum(1 for line in lines if line["reversal"]),
        "user_types": sorted({line["user_kind"] for line in lines if line["user_kind"]}),
        "distinct_periods": len({(line["year"], line["period"]) for line in lines}),
        "same_user": len({line["user"] for line in lines if line["user"]}) == 1,
    }


def comparisons(lines: Sequence[dict], focus: Sequence[str] = ()) -> dict:
    """Facts computed in code, so the model does not have to count or compare itself.

    Whole-group facts, plus the same facts for the two closest lines when they are known.
    """
    facts = _facts(lines)
    pair = [line for line in lines if line["uid"] in focus]
    if len(pair) >= 2:
        facts["closest_pair"] = _facts(pair)
    return facts


def _decide_open_item(finding: "rules.Finding") -> dict:
    """Verdicts for the reconciliation checks: open pairs, aged balances, FX valuations."""
    if not finding.needs_review:
        return {"assessment": "unclear", "suggested_verdict": "unclear",
                "needs_human_review": False, "confidence": "low"}
    if finding.kind == rules.KIND_FX:
        return {"assessment": "needs action", "suggested_verdict": "action needed",
                "needs_human_review": True, "confidence": "medium"}
    if finding.kind == rules.KIND_PAIR:
        strong = any(reason.startswith(("+2 one line is the reversal", "+2 same reference"))
                     for reason in finding.reasons)
        return {"assessment": "needs action", "suggested_verdict": "action needed",
                "needs_human_review": True, "confidence": "high" if strong else "medium"}
    nets_to_zero = finding.total is not None and abs(finding.total) < 0.01 and finding.line_count > 1
    if nets_to_zero:
        return {"assessment": "needs action", "suggested_verdict": "action needed",
                "needs_human_review": True, "confidence": "high"}
    # An aged balance needs its owner to explain it; nobody can decide it from the data alone.
    return {"assessment": "unclear", "suggested_verdict": "unclear",
            "needs_human_review": True, "confidence": "medium"}


def decide(finding: "rules.Finding") -> dict:
    """The verdict. Computed here so a wording slip by the model cannot relabel a case."""
    facts = comparisons(finding.lines, finding.focus)
    pair = facts.get("closest_pair", facts)
    if finding.kind == rules.KIND_REPEAT:
        return {"assessment": "unclear", "suggested_verdict": "data issue",
                "needs_human_review": True, "confidence": "high"}
    if finding.kind == rules.KIND_CROSS:
        if finding.needs_review:
            return {"assessment": "unclear", "suggested_verdict": "data issue",
                    "needs_human_review": True, "confidence": "medium"}
        return {"assessment": "likely legitimate", "suggested_verdict": "legitimate",
                "needs_human_review": False, "confidence": "medium"}
    if finding.kind in (rules.KIND_PAIR, rules.KIND_AGED, rules.KIND_FX):
        return _decide_open_item(finding)
    automated_monthly = facts["user_types"] == ["automated"] and facts["distinct_periods"] > 1
    reversed_or_cleared = facts["reversal_lines"] > 0 or facts["cleared_lines"] == finding.line_count
    if automated_monthly or reversed_or_cleared:
        return {"assessment": "likely legitimate", "suggested_verdict": "legitimate",
                "needs_human_review": False, "confidence": "high"}
    if facts["user_types"] == ["automated"] and facts["cleared_lines"] > 0:
        # Partly cleared robot postings are treated as routine; priority uses Transaction Risk Score.
        return {"assessment": "likely legitimate", "suggested_verdict": "legitimate",
                "needs_human_review": False, "confidence": "medium"}
    # Priority for a person comes from Transaction Risk Score in the UI, not the old rule points.
    if not pair["identical_text"] and not pair["identical_reference"]:
        return {"assessment": "unclear", "suggested_verdict": "unclear",
                "needs_human_review": True, "confidence": "medium"}
    if pair["posting_gap_days"] <= rules.CLOSE_DAYS:
        return {"assessment": "likely duplicate", "suggested_verdict": "real duplicate",
                "needs_human_review": True, "confidence": "high"}
    return {"assessment": "unclear", "suggested_verdict": "unclear",
            "needs_human_review": True, "confidence": "low"}


def exposure(findings: Sequence["rules.Finding"]) -> dict:
    """How much still needs a person, split by currency, plus the verdict counts."""
    amounts: Dict[str, float] = {}
    counts: Dict[str, int] = {}
    for finding in findings:
        decision = decide(finding)
        counts[decision["suggested_verdict"]] = counts.get(decision["suggested_verdict"], 0) + 1
        if decision["needs_human_review"]:
            amounts[finding.currency] = amounts.get(finding.currency, 0.0) + abs(finding.amount)
    ranked = sorted(amounts.items(), key=lambda item: -item[1])
    return {
        "by_verdict": counts,
        "amount_needing_review": {currency: round(amount, 2) for currency, amount in ranked},
    }


def _documents(finding: "rules.Finding", limit: int = 4) -> List[str]:
    documents: List[str] = []
    for line in finding.lines:
        if line["doc"] and line["doc"] not in documents:
            documents.append(line["doc"])
        if len(documents) == limit:
            break
    return documents


def with_documents(reason: str, documents: Sequence[str], language: str) -> str:
    """Keep the model's sentences, and add the document numbers if it skipped them."""
    if any(document and document in reason for document in documents):
        return reason
    listed = ", ".join(documents[:4])
    if not listed:
        return reason
    if language == "Russian":
        return reason.rstrip() + f" Документы: {listed}."
    return reason.rstrip() + f" Documents: {listed}."


def build_payload(finding: "rules.Finding", columns: Sequence[str],
                  max_lines: int = MAX_LINES) -> dict:
    """Exactly what is sent to the model: rule context, computed facts, selected columns."""
    unknown = [c for c in columns if c not in AI_COLUMNS]
    if unknown:
        raise ValueError(f"Unknown AI columns: {unknown}")
    focus = [line for line in finding.lines if line["uid"] in finding.focus]
    others = [line for line in finding.lines if line["uid"] not in finding.focus]
    chosen = (focus + others)[:max_lines]
    payload = {
        "check": finding.kind,
        "check_rule": finding.rule,
        "rule_score": finding.score,
        "review_threshold": rules.REVIEW_THRESHOLD,
        "rule_reasons": finding.reasons,
        "lines_in_finding": finding.line_count,
        "lines_sent": len(chosen),
        "comparisons": comparisons(finding.lines, finding.focus),
        "decision": decide(finding),
        "mention_documents": _documents(finding),
        "lines": [{c: AI_COLUMNS[c](line) for c in columns} for line in chosen],
    }
    if "Amount" in columns and finding.total is not None:
        payload["net_amount"] = round(finding.total, 2)
        payload["net_currency"] = finding.currency
    return payload


def cache_key(payload: dict, model: str, language: str, kind: str = "review") -> str:
    blob = json.dumps({"kind": kind, "prompt": PROMPT_VERSION, "model": model,
                       "language": language, "payload": payload}, sort_keys=True, ensure_ascii=False)
    return hashlib.sha1(blob.encode()).hexdigest()


def parse_response(text: str) -> dict:
    """Validate the model's JSON; anything malformed becomes an 'unclear' that needs review."""
    try:
        data = json.loads(text)
        if not isinstance(data, dict):
            raise ValueError("not an object")
    except (TypeError, ValueError):
        return {"assessment": "unclear", "needs_human_review": True, "confidence": "low",
                "reason": "The AI answer could not be read.", "suggested_action": "Review manually."}
    assessment = str(data.get("assessment", "")).strip().lower()
    confidence = str(data.get("confidence", "")).strip().lower()
    flag = data.get("needs_human_review", True)
    if isinstance(flag, str):
        flag = flag.strip().lower() not in ("false", "no", "0")
    verdict = str(data.get("suggested_verdict", "")).strip().lower()
    return {
        "assessment": assessment if assessment in ASSESSMENTS else "unclear",
        "needs_human_review": bool(flag),
        "confidence": confidence if confidence in CONFIDENCE else "low",
        "suggested_verdict": verdict if verdict in rules.VERDICTS else "",
        "reason": str(data.get("reason", "")).strip()[:600],
        "suggested_action": str(data.get("suggested_action", "")).strip()[:300],
    }


def suggested_verdict(answer: dict, kind: str = "") -> str:
    """Verdict to offer the reviewer. Falls back when an older cached answer has none."""
    verdict = answer.get("suggested_verdict", "")
    if verdict in rules.VERDICTS:
        return verdict
    if kind == rules.KIND_REPEAT and answer.get("assessment") == "likely duplicate":
        return "data issue"
    return VERDICT_FOR_ASSESSMENT.get(answer.get("assessment", ""), "unclear")


def ask_model(payload: dict, api_key: str, model: str = DEFAULT_MODEL,
              language: str = "English", client=None) -> dict:
    if client is None:
        if not api_key:
            raise ValueError("No OpenAI API key")
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=60, max_retries=2)
    system = SYSTEM_PROMPT
    if language != "English":
        system += f"\nWrite \"reason\" and \"suggested_action\" in {language}; keep the JSON keys and enum values in English."
    messages = [{"role": "system", "content": system},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
    try:
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages, response_format=RESPONSE_FORMAT)
    except Exception as exc:
        # Older models reject json_schema. A plain JSON object is the fallback.
        if type(exc).__name__ != "BadRequestError":
            raise
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages,
            response_format={"type": "json_object"})
    return parse_response(response.choices[0].message.content)


def friendly_error(exc: Exception) -> str:
    name = type(exc).__name__
    if name == "AuthenticationError":
        return "The API key was rejected. Check or replace it in the sidebar."
    if name == "NotFoundError":
        return "This model is not available for your key. Change the model name in the sidebar."
    if name == "RateLimitError":
        return "Rate limit or no credit on the OpenAI account. Wait a minute or check billing."
    if name in ("APIConnectionError", "APITimeoutError"):
        return "Could not reach the OpenAI API. Check the internet connection."
    return f"{name}: {exc}"


class AiCache:
    """Answers stored locally by payload hash, so the same question is never paid for twice."""

    def __init__(self, path: Union[str, Path]):
        self.path = Path(path)
        self.data: Dict[str, dict] = {}
        if self.path.exists():
            try:
                self.data = json.loads(self.path.read_text(encoding="utf-8"))
            except ValueError:
                self.data = {}

    def get(self, key: str) -> Optional[dict]:
        return self.data.get(key)

    def put(self, key: str, value: dict, flush: bool = True) -> None:
        self.data[key] = value
        if flush:
            self.flush()

    def flush(self) -> None:
        self.path.write_text(json.dumps(self.data, ensure_ascii=False, indent=1), encoding="utf-8")


def review(finding: "rules.Finding", columns: Sequence[str], api_key: str,
           cache: Optional[AiCache] = None, model: str = DEFAULT_MODEL,
           language: str = "English", client=None) -> dict:
    """AI opinion on one finding: cached answer if the same payload was asked before."""
    payload = build_payload(finding, columns)
    key = cache_key(payload, model, language)
    if cache is not None:
        hit = cache.get(key)
        if hit is not None:
            return hit
    result = ask_model(payload, api_key, model, language, client)
    # The wording comes from the model. The verdict comes from decide().
    result.update(decide(finding))
    result["reason"] = with_documents(result["reason"], payload["mention_documents"], language)
    result.update({"finding_id": finding.finding_id, "model": model, "payload": payload})
    if cache is not None:
        cache.put(key, result)
    return result


def explain_case(finding: "rules.Finding", columns: Sequence[str], api_key: str,
                 cache: Optional[AiCache] = None, model: str = DEFAULT_MODEL,
                 language: str = "English", client=None) -> dict:
    """Two short phrases for the case card. Calls the API only on a cache miss."""
    answer = review(finding, columns, api_key, cache, model, language, client)
    return {
        "why": (answer.get("reason") or "").strip(),
        "check": (answer.get("suggested_action") or "").strip(),
        "answer": answer,
    }


def _first_values(finding: "rules.Finding", key: str, limit: int = 2) -> List[str]:
    values: List[str] = []
    for line in finding.lines:
        value = str(line[key])[:80]
        if value and value not in values:
            values.append(value)
        if len(values) == limit:
            break
    return values


# Column chosen in the sidebar -> field of one finding in a summary or scan.
COMPACT_FIELDS: Dict[str, Callable[["rules.Finding"], object]] = {
    "Working group": lambda f: f.working_group,
    "ERP": lambda f: f.erp,
    "Account description": lambda f: f.account_name,
    "Account": lambda f: f.account,
    "Document number": lambda f: _documents(f),
    "Document type": lambda f: _first_values(f, "doc_type"),
    "Amount": lambda f: round(f.amount, 2),
    "Currency": lambda f: f.currency,
    "Posting date": lambda f: f.first_date,
    "Document date": lambda f: _first_values(f, "doc_date"),
    "Fiscal period": lambda f: sorted({f"{l['year']}/{l['period']}" for l in f.lines})[:3],
    "User type": lambda f: sorted({l["user_kind"] for l in f.lines if l["user_kind"]}),
    "Text": lambda f: _first_values(f, "text"),
    "Header text": lambda f: _first_values(f, "header_text"),
    "Reference": lambda f: _first_values(f, "reference"),
    "Assignment": lambda f: _first_values(f, "assignment"),
    "Local amount": lambda f: round(sum(l["amount_lc"] or 0 for l in f.lines), 2),
    "Local currency": lambda f: sorted({l["lcurr"] for l in f.lines if l["lcurr"]}),
    "Ageing (days)": lambda f: max((l["ageing_days"] or 0 for l in f.lines), default=0),
    "Past ageing limit": lambda f: sum(1 for l in f.lines if l["aged"]),
    "Account type": lambda f: sorted({l["account_type"] for l in f.lines if l["account_type"]}),
    "Cleared": lambda f: sum(1 for l in f.lines if l["clearing_doc"]),
    "Reversal": lambda f: sum(1 for l in f.lines if l["reversal"]),
    "Company code": lambda f: f.company,
    "Partner": lambda f: f.partner,
    "User name": lambda f: _first_values(f, "user"),
}


def _compact(finding: "rules.Finding", columns: Sequence[str] = DEFAULT_COLUMNS) -> dict:
    """One finding as sent in a summary or scan: only the selected columns, plus the verdict."""
    decision = decide(finding)
    item = {
        "id": finding.finding_id,
        "check": finding.kind,
        "lines": finding.line_count,
        "verdict": decision["suggested_verdict"],
        "needs_human_review": decision["needs_human_review"],
    }
    for column in columns:
        if column in COMPACT_FIELDS:
            item[column] = COMPACT_FIELDS[column](finding)
    return item


def parse_briefing(text: str, allowed_ids: Sequence[str]) -> dict:
    allowed = set(allowed_ids)
    try:
        data = json.loads(text)
        if not isinstance(data, dict):
            raise ValueError("not an object")
    except (TypeError, ValueError):
        return {"summary": "The briefing could not be read.", "do_first": "", "themes": []}
    themes = []
    for theme in data.get("themes") or []:
        if not isinstance(theme, dict):
            continue
        ids = [item for item in theme.get("finding_ids") or [] if item in allowed]
        if not ids:
            continue
        themes.append({
            "title": str(theme.get("title", "")).strip()[:120],
            "finding_ids": ids,
            "amount_note": str(theme.get("amount_note", "")).strip()[:200],
            "action": str(theme.get("action", "")).strip()[:300],
        })
    do_first = str(data.get("do_first", "")).strip()
    return {
        "summary": str(data.get("summary", "")).strip()[:900],
        "do_first": do_first if do_first in allowed else "",
        "themes": themes[:4],
    }


def briefing(findings: Sequence["rules.Finding"], api_key: str, cache: Optional[AiCache] = None,
             model: str = DEFAULT_MODEL, language: str = "English", client=None, limit: int = 15,
             columns: Sequence[str] = DEFAULT_COLUMNS) -> dict:
    """One controller briefing over the largest findings. Verdicts stay with decide()."""
    ranked = sorted(findings, key=lambda finding: (
        not decide(finding)["needs_human_review"], -finding.amount, finding.finding_id))[:limit]
    totals = exposure(findings)
    payload = {
        "rows_in_list": len(findings),
        "verdict_counts": totals["by_verdict"],
        "amount_needing_review": totals["amount_needing_review"],
        "largest_items": [_compact(finding, columns) for finding in ranked],
    }
    key = cache_key(payload, model, language, kind="briefing")
    if cache is not None:
        hit = cache.get(key)
        if hit is not None:
            return hit
    if client is None:
        if not api_key:
            raise ValueError("No OpenAI API key")
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=60, max_retries=2)
    system = BRIEFING_PROMPT
    if language != "English":
        system += f"\nWrite the prose in {language}. Keep ids and JSON keys in English."
    messages = [{"role": "system", "content": system},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
    try:
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages, response_format=BRIEFING_FORMAT)
    except Exception as exc:
        if type(exc).__name__ != "BadRequestError":
            raise
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages, response_format={"type": "json_object"})
    result = parse_briefing(response.choices[0].message.content,
                            [item["id"] for item in payload["largest_items"]])
    result.update({"model": model, "payload": payload})
    if cache is not None:
        cache.put(key, result)
    return result


def parse_scan(text: str) -> Dict[str, dict]:
    try:
        data = json.loads(text)
    except (TypeError, ValueError):
        return {}
    items = data.get("items") if isinstance(data, dict) else data
    parsed: Dict[str, dict] = {}
    for item in items or []:
        if isinstance(item, dict) and item.get("id"):
            parsed[str(item["id"])] = {
                "reason": str(item.get("reason") or "").strip()[:600],
                "suggested_action": str(item.get("suggested_action") or "").strip()[:300],
            }
    return parsed


def _stored_scan(finding: "rules.Finding", reason: str, action: str, language: str, model: str,
                 payload: dict) -> dict:
    """One scanned row. The verdict is decide(); the sentences are the model's, or the rule text."""
    result = dict(decide(finding))
    result.update({
        "reason": with_documents(reason or finding.explanation, _documents(finding), language)[:600],
        "suggested_action": (action or finding.suggested_action)[:300],
        "finding_id": finding.finding_id,
        "model": model,
        "payload": payload,
    })
    return result


def scan(findings: Sequence["rules.Finding"], api_key: str, cache: Optional[AiCache] = None,
         model: str = DEFAULT_MODEL, language: str = "English", client=None,
         batch_size: int = SCAN_BATCH, on_progress: Optional[Callable[[int, int], None]] = None,
         columns: Sequence[str] = DEFAULT_COLUMNS) -> List[dict]:
    """Explain every finding. Cached rows are not sent again. Verdicts stay with decide()."""
    findings = list(findings)
    pending = []
    results: List[dict] = []
    for finding in findings:
        payload = _compact(finding, columns)
        key = cache_key(payload, model, language, kind="scan")
        hit = cache.get(key) if cache is not None else None
        if hit is not None:
            results.append(hit)
        else:
            pending.append((finding, key, payload))
    total = len(findings)
    done = total - len(pending)
    if on_progress is not None:
        on_progress(done, total)
    if not pending:
        return results
    if client is None:
        if not api_key:
            raise ValueError("No OpenAI API key")
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=90, max_retries=2)
    system = SCAN_PROMPT
    if language != "English":
        system += f"\nWrite reason and suggested_action in {language}. Keep ids unchanged."
    for start in range(0, len(pending), batch_size):
        chunk = pending[start:start + batch_size]
        payload = {"items": [item for _finding, _key, item in chunk]}
        messages = [{"role": "system", "content": system},
                    {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
        try:
            response = client.chat.completions.create(
                model=model, temperature=0, messages=messages, response_format=SCAN_FORMAT)
        except Exception as exc:
            if type(exc).__name__ != "BadRequestError":
                raise
            response = client.chat.completions.create(
                model=model, temperature=0, messages=messages,
                response_format={"type": "json_object"})
        parsed = parse_scan(response.choices[0].message.content or "")
        for finding, key, sent in chunk:
            item = parsed.get(finding.finding_id, {})
            result = _stored_scan(finding, item.get("reason", ""), item.get("suggested_action", ""),
                                  language, model, sent)
            if cache is not None:
                cache.put(key, result, flush=False)
            results.append(result)
            done += 1
            if on_progress is not None:
                on_progress(done, total)
        if cache is not None:
            cache.flush()
    return results


def latest_for(cache: AiCache, finding_ids: List[str]) -> Dict[str, dict]:
    """Most recent cached answer per finding (any column selection or model)."""
    wanted = set(finding_ids)
    result: Dict[str, dict] = {}
    for value in cache.data.values():
        fid = value.get("finding_id")
        if fid in wanted:
            result[fid] = value
    return result


# ---------------------------------------------------------------- posting / queue (Transaction Risk Score)


POSTING_PROMPT = """You explain one ERP posting from a Transaction Risk Score investigation queue.
The score is a review priority from 0 to 100. It is the sum of Ageing, Amount, Manual intervention,
Repetition / correction and FX / valuation. A high score does not prove the posting is wrong.
Use only the score parts and line fields in the message. Do not invent amounts, dates or documents.
why: at most three sentences. Say why a person should look at this posting.
check: one concrete next step for the accountant."""

POSTING_FORMAT = {
    "type": "json_schema",
    "json_schema": {
        "name": "posting_explain",
        "strict": True,
        "schema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "why": {"type": "string"},
                "check": {"type": "string"},
            },
            "required": ["why", "check"],
        },
    },
}

QUEUE_ASK_PROMPT = """You help a finance controller with an Investigation Queue of ERP postings.
Each row has a Transaction Risk Score (0–100) from Ageing, Amount, Manual, Repetition and FX.
"rows_in_view" and "category_counts" describe the filtered list. "sample" shows the highest-scoring rows.
Answer the user's question using only that data. Do not invent ids, amounts or scores.
Write a short plain answer in the requested language. Prefer three to six sentences."""


def _line_fields(line: dict, columns: Sequence[str]) -> dict:
    unknown = [c for c in columns if c not in AI_COLUMNS]
    if unknown:
        raise ValueError(f"Unknown AI columns: {unknown}")
    return {c: AI_COLUMNS[c](line) for c in columns}


def posting_payload(item, columns: Sequence[str] = DEFAULT_COLUMNS) -> dict:
    """Compact Transaction Risk Score case for the model."""
    line = item.line
    return {
        "id": line["uid"],
        "score": item.score,
        "category": item.category,
        "complete": item.complete,
        "recommended_action": item.action,
        "parts": [{
            "name": part.name,
            "points": part.points,
            "ceiling": part.ceiling,
            "source": part.source,
            "needs_data": part.needs_data,
            "missing": part.missing,
        } for part in item.parts],
        "drivers": list(item.drivers),
        "line": _line_fields(line, columns),
        "document": line.get("doc") or "",
        "excel_sheet": line.get("erp") or "",
        "excel_row": line.get("row"),
    }


def parse_posting_explain(text: str) -> dict:
    try:
        data = json.loads(text)
        if not isinstance(data, dict):
            raise ValueError("not an object")
    except (TypeError, ValueError):
        return {"why": "The AI answer could not be read.", "check": "Review the posting manually."}
    return {
        "why": str(data.get("why", "")).strip()[:900],
        "check": str(data.get("check", "")).strip()[:400],
    }


def explain_posting(item, columns: Sequence[str], api_key: str,
                    cache: Optional[AiCache] = None, model: str = DEFAULT_MODEL,
                    language: str = "English", client=None) -> dict:
    """Two short phrases for one scored posting. Calls the API only on a cache miss."""
    payload = posting_payload(item, columns)
    key = cache_key(payload, model, language, kind="posting_explain")
    if cache is not None:
        hit = cache.get(key)
        if hit is not None:
            return {"why": hit.get("why", ""), "check": hit.get("check", ""), "answer": hit}
    if client is None:
        if not api_key:
            raise ValueError("No OpenAI API key")
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=60, max_retries=2)
    system = POSTING_PROMPT
    if language != "English":
        system += f"\nWrite why and check in {language}. Keep JSON keys in English."
    messages = [{"role": "system", "content": system},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
    try:
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages, response_format=POSTING_FORMAT)
    except Exception as exc:
        if type(exc).__name__ != "BadRequestError":
            raise
        response = client.chat.completions.create(
            model=model, temperature=0, messages=messages,
            response_format={"type": "json_object"})
    parsed = parse_posting_explain(response.choices[0].message.content or "")
    doc = payload.get("document") or ""
    if doc:
        parsed["why"] = with_documents(parsed["why"], [doc], language)
    result = {**parsed, "id": payload["id"], "model": model, "payload": payload}
    if cache is not None:
        cache.put(key, result)
    return {"why": result["why"], "check": result["check"], "answer": result}


def _compact_posting(item, columns: Sequence[str] = DEFAULT_COLUMNS) -> dict:
    line = item.line
    compact = {
        "id": line["uid"],
        "score": item.score,
        "category": item.category,
        "document": line.get("doc") or "",
        "amount": line.get("amount"),
        "currency": line.get("currency") or "",
        "drivers": [f"{part.name} +{part.points}" for part in item.parts if part.points > 0][:4],
    }
    for column in columns:
        if column in AI_COLUMNS:
            compact[column] = AI_COLUMNS[column](line)
    return compact


def ask_about_queue(items: Sequence, question: str, api_key: str,
                    cache: Optional[AiCache] = None, model: str = DEFAULT_MODEL,
                    language: str = "English", client=None, limit: int = 20,
                    columns: Sequence[str] = DEFAULT_COLUMNS) -> dict:
    """Answer a free-form question about the filtered Investigation Queue."""
    question = (question or "").strip()
    if not question:
        raise ValueError("Question is required")
    ranked = list(items)[:limit]
    from collections import Counter
    counts = Counter(item.category for item in items)
    payload = {
        "question": question,
        "rows_in_view": len(items),
        "category_counts": {name: counts[name] for name in ("Critical", "High", "Medium", "Low")},
        "sample": [_compact_posting(item, columns) for item in ranked],
    }
    key = cache_key(payload, model, language, kind="queue_ask")
    if cache is not None:
        hit = cache.get(key)
        if hit is not None:
            return hit
    if client is None:
        if not api_key:
            raise ValueError("No OpenAI API key")
        from openai import OpenAI
        client = OpenAI(api_key=api_key, timeout=60, max_retries=2)
    system = QUEUE_ASK_PROMPT
    if language != "English":
        system += f"\nWrite the answer in {language}."
    messages = [{"role": "system", "content": system},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]
    response = client.chat.completions.create(model=model, temperature=0, messages=messages)
    answer = (response.choices[0].message.content or "").strip()
    result = {"answer": answer, "model": model, "question": question, "rows": len(items)}
    if cache is not None:
        cache.put(key, result)
    return result
