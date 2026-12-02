"""Transaction Risk Score for one source posting.

The score is a review priority from 0 to 100. It is the sum of five components
and does not decide whether the posting is wrong. The Investigation Queue uses
this score alone; older finding-based rule points are not part of the product path.

Ageing bands, stated so the 365-day boundary is not read two ways: 0–30 → 0,
31–90 → 5, 91–180 → 10, 181–365 inclusive → 20, and only a value above 365 → 40.
A negative age is not an old balance, so it scores 0. A filled clearing document
is closed and scores 0. P10 has no clearing column; this extract treats those
rows as open, and the points follow Ageing(No of days). Above 365 days the
reason is "Open for more than 365 days".

Amount compares the absolute document-currency amount with the mean absolute
amount of postings that share company, account, ERP and document currency,
zeros included. Below 2× → 0, from 2× → 10, from 5× → 15, from 10× → 25.
Fewer than 5 comparable postings is not a normal range. A mean of 0 cannot
form a multiple. Both cases score 0 and stay incomplete.

Manual posting reuses the BOT prefix from rules.user_kind: BOT_* is automated
(0), USER_* is manual (10). A manual correction is 15 in total, not 10 plus 15.
For this demo the only confirmed correction is a manual reversal on a sheet
that has Reversal: if document A names document B, and B is found once in the
same ERP and company and was posted by USER_*, B scores 15.

Repetition keeps one level, 0, 5 or 10. Five points: two different documents in
one ERP share company, account, partner, currency, signed amount and a filled
Reference or Assignment, and their posting dates fall within rules.WINDOW_DAYS.
Reference Key is not that link. Ten points: a reversal chain A → B → C, where
B reverses A and C reverses B. A matching reference alone is not a cycle.
Plus 100 and minus 100 are not a recurring pair.

FX reuses rules.fx_role. Equal document and local currency is 0; a different
currency is 5. Significant valuation impact is 10: the absolute gap between
Valuated amount and Amount in Local Currency is at least the 90th percentile
of non-zero gaps in the same ERP and local currency, when that base has at
least 20 observations. Without that base a foreign-currency row keeps 5 and
says the effect size was not assessed.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

import rules

MIN_AMOUNT_SAMPLE = 5
MIN_FX_OBSERVATIONS = 20
AMOUNT_CEILING = 25
AGEING_CEILING = 40
MANUAL_CEILING = 15
REPETITION_CEILING = 10
FX_CEILING = 10

# Demo rules are in the score. These two still need a mentor, not a guess.
TEAM_QUESTIONS = (
    "Manual correction beyond a reversal: which DocumentType codes does Nokia treat as a "
    "manual correction, separately for each ERP? The demo awards 15 only when document A "
    "names document B in Reversal, B is found once in that ERP and company, and USER_* posted B.",
    "Significant valuation impact: the demo treats an effect as large when it is at least the "
    "90th percentile of non-zero gaps between Valuated amount and Amount in Local Currency, "
    "for the same ERP and local currency, with at least 20 observations. Confirm that this "
    "prototype threshold is what an accountant calls significant.",
)


@dataclass
class Part:
    name: str
    points: int
    ceiling: int
    complete: bool
    missing: str
    source: str

    @property
    def needs_data(self) -> bool:
        return not self.complete


@dataclass
class Assessment:
    line: dict
    score: int
    category: str
    complete: bool
    parts: List[Part]
    reasons: Tuple[str, str]
    drivers: List[str]
    action: str
    missing_fields: List[str] = field(default_factory=list)


def category_for(score: int) -> str:
    """Low 0–29, Medium 30–59, High 60–79, Critical 80–100."""
    if score >= 80:
        return "Critical"
    if score >= 60:
        return "High"
    if score >= 30:
        return "Medium"
    return "Low"


def _days_points(days: float) -> int:
    """Band for a known age. 181–365 inclusive is 20; only days above 365 are 40."""
    if days < 0:
        return 0
    if days <= 30:
        return 0
    if days <= 90:
        return 5
    if days <= 180:
        return 10
    if days <= 365:
        return 20
    return 40


def ageing_part(line: dict) -> Part:
    days = line.get("ageing_days")
    clearing = (line.get("clearing_doc") or "").strip()
    # A filled clearing document is closed. P10 has no such column; this extract
    # still treats those rows as open and scores Ageing(No of days).
    if line.get("clearing_column") and clearing:
        return Part("Ageing", 0, AGEING_CEILING, True, "", f"cleared by {clearing}")
    if days is None:
        return Part("Ageing", 0, AGEING_CEILING, False, "Ageing(No of days)",
                    "ageing days are blank")
    points = _days_points(days)
    if days < 0:
        note = f"{_num(days)} days (negative age is not an old balance)"
    elif days > 365:
        note = "Open for more than 365 days"
    else:
        note = f"{_num(days)} days"
    if not line.get("clearing_column"):
        note += " (open on this extract; the sheet has no clearing column)"
    return Part("Ageing", points, AGEING_CEILING, True, "", note)


def _amount_stats(lines: Sequence[dict]) -> Dict[tuple, Tuple[int, float]]:
    totals: Dict[tuple, List[float]] = {}
    for line in lines:
        key = (line.get("company", ""), line.get("account", ""), line.get("erp", ""), line.get("currency", ""))
        totals.setdefault(key, []).append(abs(line.get("amount") or 0.0))
    stats = {}
    for key, values in totals.items():
        stats[key] = (len(values), sum(values) / len(values))
    return stats


def amount_part(line: dict, stats: Dict[tuple, Tuple[int, float]]) -> Part:
    key = (line.get("company", ""), line.get("account", ""), line.get("erp", ""), line.get("currency", ""))
    count, mean = stats.get(key, (0, 0.0))
    amount = abs(line.get("amount") or 0.0)
    if count < MIN_AMOUNT_SAMPLE:
        return Part("Amount", 0, AMOUNT_CEILING, False, "comparable postings",
                    f"{count} posting(s) for this company, account, ERP and currency; {MIN_AMOUNT_SAMPLE} are required")
    if mean == 0:
        return Part("Amount", 0, AMOUNT_CEILING, False, "non-zero average amount",
                    "mean absolute document amount is 0")
    ratio = amount / mean
    if ratio < 2:
        points = 0
    elif ratio < 5:
        points = 10
    elif ratio < 10:
        points = 15
    else:
        points = 25
    return Part("Amount", points, AMOUNT_CEILING, True, "",
                f"{amount:,.2f} is {ratio:.2f}× the mean {mean:,.2f} ({count} postings)")


def posting_type(user: str) -> str:
    """Confirmed posting type only. Empty and non USER_/BOT_ names stay unknown.

    Automated postings reuse rules.user_kind: a name that starts with BOT.
    """
    text = (user or "").strip()
    if not text:
        return ""
    if rules.user_kind(text) == "automated":
        return "automated"
    if text.upper().startswith("USER_"):
        return "manual"
    return "unknown"


def manual_part(line: dict, correction_uids: set) -> Part:
    user = (line.get("user") or "").strip()
    kind = posting_type(user)
    if kind == "automated":
        return Part("Manual intervention", 0, MANUAL_CEILING, True, "", f"{user} · automated")
    if kind == "manual" and line.get("uid") in correction_uids:
        # 15 replaces 10. B is the document named in someone else's Reversal field.
        return Part("Manual intervention", 15, MANUAL_CEILING, True, "",
                    f"{user} · manual correction: a reversal names this document, posted by USER_*")
    if kind == "manual":
        return Part("Manual intervention", 10, MANUAL_CEILING, True, "",
                    f"{user} · manual posting")
    return Part("Manual intervention", 0, MANUAL_CEILING, False, "User Name",
                "blank" if not user else f"{user} · not BOT_* or USER_*")


def repetition_part(line: dict, level: int) -> Part:
    # One level only: a cycle is 10, a recurring pair is 5, otherwise 0.
    if level >= 10:
        return Part("Repetition / correction", 10, REPETITION_CEILING, True, "",
                    "reversal chain: B reverses A and C reverses B")
    if level >= 5:
        return Part("Repetition / correction", 5, REPETITION_CEILING, True, "",
                    "another document within 31 days shares company, account, partner, "
                    "currency, signed amount and Reference or Assignment")
    return Part("Repetition / correction", 0, REPETITION_CEILING, True, "",
                "no recurring pair and no reversal chain")


def _valuation_effect(line: dict) -> Optional[float]:
    valuated = line.get("valuated_amount")
    local_amount = line.get("amount_lc")
    if valuated is None or local_amount is None:
        return None
    return abs(valuated - local_amount)


def _percentile_90(values: Sequence[float]) -> float:
    ordered = sorted(values)
    rank = 0.9 * (len(ordered) - 1)
    low = int(rank)
    high = min(low + 1, len(ordered) - 1)
    weight = rank - low
    return ordered[low] * (1 - weight) + ordered[high] * weight


def fx_part(line: dict, thresholds: Dict[tuple, float]) -> Part:
    currency = (line.get("currency") or "").strip()
    local = (line.get("lcurr") or "").strip()
    role = line.get("fx_role") or ""
    role_text = role or "not a valuation posting"
    if not currency or not local:
        missing = "Curr." if not currency else "LCurr"
        return Part("FX / valuation", 0, FX_CEILING, False, missing,
                    f"document {currency or 'blank'}, local {local or 'blank'}, {role_text}")
    foreign = currency.upper() != local.upper()
    effect = _valuation_effect(line)
    threshold = thresholds.get((line.get("erp"), local.upper()))
    effect_text = "effect not available" if effect is None else f"effect {effect:,.2f}"
    if effect is not None and threshold is not None and effect > 0 and effect >= threshold:
        return Part("FX / valuation", 10, FX_CEILING, True, "",
                    f"{effect_text} reaches the 90th percentile {threshold:,.2f} "
                    f"({currency} vs local {local}, {role_text})")
    if foreign:
        if effect is None or threshold is None:
            return Part("FX / valuation", 5, FX_CEILING, False, "Significant valuation impact",
                        f"{currency} vs local {local}; valuation effect was not assessed ({effect_text})")
        return Part("FX / valuation", 5, FX_CEILING, True, "",
                    f"{currency} vs local {local}, {effect_text} below the 90th percentile {threshold:,.2f}")
    if threshold is None and (role or (effect is not None and effect > 0)):
        return Part("FX / valuation", 0, FX_CEILING, False, "Significant valuation impact",
                    f"local currency {local}; valuation effect was not assessed ({effect_text})")
    return Part("FX / valuation", 0, FX_CEILING, True, "",
                f"local currency {local}, {effect_text}, {role_text}")


def _num(value: float) -> str:
    if float(value).is_integer():
        return str(int(value))
    return f"{value:g}"


def _headline(part: Part) -> str:
    if part.points <= 0:
        return ""
    if part.name == "Ageing" and part.source.startswith("Open for more than 365 days"):
        return "Open for more than 365 days"
    return f"{part.name} {part.points}"


def _reasons(parts: Sequence[Part]) -> Tuple[str, str]:
    scored = [part for part in parts if part.points > 0]
    scored.sort(key=lambda part: -part.points)
    texts = [_headline(part) for part in scored]
    gaps = [part for part in parts if part.needs_data]
    for part in gaps:
        label = f"Needs more data: {part.missing}"
        if label not in texts:
            texts.append(label)
    while len(texts) < 2:
        texts.append("")
    return texts[0], texts[1]


def priority_label(item: "Assessment") -> str:
    """Confirmed points stand on their own. An open factor is marked as a floor."""
    if item.complete:
        return f"{item.category} {item.score}"
    return f"At least {item.category} · {item.score} confirmed points"


def _action(category: str, parts: Sequence[Part], missing: Sequence[str]) -> str:
    text = {
        "Low": "Normal monitoring.",
        "Medium": "Should be reviewed if resources allow.",
        "High": "Investigation recommended.",
        "Critical": "Immediate accountant review recommended.",
    }[category]
    ageing = next(part for part in parts if part.name == "Ageing")
    if ageing.points > 0:
        text += " Review supporting documentation and clearing history."
    if missing:
        text += " Needs more data: " + ", ".join(missing) + "."
    return text


def assess(line: dict, stats: Dict[tuple, Tuple[int, float]],
          fx_thresholds: Optional[Dict[tuple, float]] = None,
          correction_uids: Optional[set] = None,
          repetition_levels: Optional[Dict[str, int]] = None) -> Assessment:
    parts = [
        ageing_part(line),
        amount_part(line, stats),
        manual_part(line, correction_uids or set()),
        repetition_part(line, (repetition_levels or {}).get(line.get("uid"), 0)),
        fx_part(line, fx_thresholds or {}),
    ]
    # Confirmed points only. A missing definition contributes 0, not a guess.
    score = sum(part.points for part in parts)
    missing = [part.missing for part in parts if part.needs_data]
    drivers = [f"{part.name} {part.points} · {part.source}" for part in parts if part.points > 0]
    for part in parts:
        if part.needs_data:
            drivers.append(f"Needs more data: {part.missing}")
    return Assessment(
        line=line,
        score=score,
        category=category_for(score),
        complete=not missing,
        parts=parts,
        reasons=_reasons(parts),
        drivers=drivers,
        action=_action(category_for(score), parts, missing),
        missing_fields=missing,
    )


def _group_documents(lines: Sequence[dict]) -> Dict[tuple, List[dict]]:
    grouped: Dict[tuple, List[dict]] = {}
    for line in lines:
        doc = (line.get("doc") or "").strip()
        if not doc:
            continue
        key = (line.get("erp") or "", line.get("company") or "", doc)
        grouped.setdefault(key, []).append(line)
    return grouped


def _unique_document(rows: Optional[Sequence[dict]]) -> Optional[List[dict]]:
    """One document only. Two years with the same number are not unambiguous."""
    if not rows:
        return None
    years = {str(row.get("year") or "") for row in rows}
    if len(years) != 1:
        return None
    return list(rows)


def _reversal_target(rows: Sequence[dict]) -> str:
    values = {(row.get("reversal") or "").strip() for row in rows}
    values.discard("")
    if len(values) == 1:
        return values.pop()
    return ""


def _manual_correction_uids(lines: Sequence[dict]) -> set:
    """Document B scores 15 when A names it in Reversal and USER_* posted B."""
    grouped = _group_documents(lines)
    chosen = set()
    for rows in grouped.values():
        target = _reversal_target(rows)
        if not target:
            continue
        sample = rows[0]
        found = _unique_document(grouped.get((sample.get("erp") or "", sample.get("company") or "", target)))
        if not found:
            continue
        if all(posting_type(row.get("user") or "") == "manual" for row in found):
            chosen.update(row.get("uid") for row in found)
    return chosen


def _cycle_uids(lines: Sequence[dict]) -> set:
    """A → B → C: B reverses A and C reverses B. All three documents score 10."""
    grouped = _group_documents(lines)
    reverses = {}
    for key, rows in grouped.items():
        target = _reversal_target(rows)
        if target and _unique_document(rows):
            reverses[key] = target
    chosen = set()
    for (erp, company, doc_c), target_b in reverses.items():
        key_b = (erp, company, target_b)
        target_a = reverses.get(key_b)
        if not target_a or len({doc_c, target_b, target_a}) < 3:
            continue
        documents = [key_b, (erp, company, target_a), (erp, company, doc_c)]
        resolved = [_unique_document(grouped.get(key)) for key in documents]
        if any(rows is None for rows in resolved):
            continue
        for rows in resolved:
            chosen.update(row.get("uid") for row in rows)
    return chosen


def _recurring_uids(lines: Sequence[dict]) -> set:
    """Two different documents, same signed amount, within WINDOW_DAYS."""
    chosen = set()

    def consume(token_of):
        buckets: Dict[tuple, List[dict]] = {}
        for line in lines:
            token = token_of(line)
            if not token:
                continue
            key = (line.get("erp") or "", line.get("company") or "", line.get("account") or "",
                   line.get("partner") or "", line.get("currency") or "",
                   round(line.get("amount") or 0.0, 2), token)
            buckets.setdefault(key, []).append(line)
        for members in buckets.values():
            dated = []
            for line in members:
                if rules.parse_date(line.get("posting_date")):
                    dated.append(line)
            dated.sort(key=lambda line: (line.get("posting_date") or "", line.get("row") or 0))
            for index, left in enumerate(dated):
                for right in dated[index + 1:]:
                    gap = rules.parse_date(right.get("posting_date")) - rules.parse_date(left.get("posting_date"))
                    if gap.days > rules.WINDOW_DAYS:
                        break
                    left_doc = ((left.get("doc") or "").strip(), str(left.get("year") or ""))
                    right_doc = ((right.get("doc") or "").strip(), str(right.get("year") or ""))
                    if left_doc != right_doc:
                        chosen.add(left.get("uid"))
                        chosen.add(right.get("uid"))

    consume(lambda line: (line.get("reference") or "").strip())
    consume(lambda line: (line.get("assignment") or "").strip())
    return chosen


def _repetition_levels(lines: Sequence[dict]) -> Dict[str, int]:
    levels = {uid: 5 for uid in _recurring_uids(lines)}
    for uid in _cycle_uids(lines):
        levels[uid] = 10
    return levels


def _fx_thresholds(lines: Sequence[dict]) -> Dict[tuple, float]:
    effects: Dict[tuple, List[float]] = {}
    for line in lines:
        effect = _valuation_effect(line)
        local = (line.get("lcurr") or "").strip().upper()
        if effect is None or effect <= 0 or not local:
            continue
        effects.setdefault((line.get("erp"), local), []).append(effect)
    thresholds = {}
    for key, values in effects.items():
        if len(values) >= MIN_FX_OBSERVATIONS:
            thresholds[key] = _percentile_90(values)
    return thresholds


def score_all(lines: Sequence[dict]) -> List[Assessment]:
    """One assessment per source posting, highest Transaction Risk Score first."""
    stats = _amount_stats(lines)
    thresholds = _fx_thresholds(lines)
    corrections = _manual_correction_uids(lines)
    levels = _repetition_levels(lines)
    scored = [assess(line, stats, thresholds, corrections, levels) for line in lines]
    scored.sort(key=lambda item: (
        -item.score,
        -abs(item.line.get("amount") or 0.0),
        item.line.get("company") or "",
        item.line.get("account") or "",
        item.line.get("row") or 0,
        item.line.get("uid") or "",
    ))
    return scored
