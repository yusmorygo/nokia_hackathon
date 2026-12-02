"""Duplicate and reconciliation checks across the three hackathon workbooks.

Standard library only. Loads every ERP sheet of the Fixed Assets, Intercompany
and Payroll files into one line format, then:

  Stage 1 - lists every candidate: same amount posted again, a document line
            repeated in the extract, one document present in two files, a
            debit and credit left open, an aged open balance, an FX valuation
            that was not reversed.
  Stage 2 - scores each candidate with explainable rules and keeps the ones a
            person really has to look at.
  Risk    - a 0-100 score per company and account, and lines that do not fit
            their account's usual profile.

Nothing in this module changes accounting data; it only reads and suggests.
"""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import io
import math
import re
import zipfile
from collections import Counter, defaultdict
from zoneinfo import ZoneInfo
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, Iterator, List, Optional, Sequence, Tuple, Union
from xml.etree import ElementTree as ET

EXCEL_EPOCH = dt.date(1899, 12, 30)
HUNGARY = ZoneInfo("Europe/Budapest")
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

WORKING_GROUPS = {"fixed": "Fixed Assets", "intercompany": "Intercompany", "payroll": "Payroll"}
SKIP_SHEETS = {"summary"}

# Same meaning, different header per file. First non-empty value wins.
ALIASES = {
    "amount": ("Amount in DC", "Ammount in DC"),
    "amount_lc": ("Amount in Local Currency", "Amount in LC"),
    "lcurr": ("LCurr", "Lcurr"),
    "doc_type": ("Type", "DocumentType"),
    "item": ("Item", "ItemNo in Doc"),
    "doc_date": ("Doc. Date", "Doc Date"),
    "clearing": ("Clrng doc.", "Clrng Doc."),
    "partner": ("Tr.Prt", "Supplier", "Reprt. Customer", "Customer"),
    "ageing_days": ("Ageing(No of days)", "Current Ageing (Days)"),
    "aged_status": ("Due/Not Due Aged/Not Aged", "Due/Not Due"),
    "account_type": ("OIM/Non-OIM/Subledger", "GL Account Categories"),
}
AGED_DAYS = 365           # used only when the file has no ageing status of its own

WINDOW_DAYS = 31          # same-amount lines further apart than this are not compared
CLOSE_DAYS = 7
REVIEW_THRESHOLD = 10     # stage 2 cut-off on the rule score
LARGE_QUANTILE = 0.9      # "large amount" = top 10 % within its sheet and currency

REVERSE_GRACE_DAYS = 5   # SAPF100 reversals are posted 1-4 days after the valuation run
RECENT_DAYS = 30          # a pair younger than this may still be cleared by the normal run

KIND_DUP = "same amount posted again"
KIND_REPEAT = "line repeated in extract"
KIND_CROSS = "document in two files"
KIND_PAIR = "debit and credit left open"
KIND_AGED = "aged open balance"
KIND_FX = "FX valuation not reversed"
KINDS = (KIND_DUP, KIND_REPEAT, KIND_CROSS, KIND_PAIR, KIND_AGED, KIND_FX)
KIND_RULES = {
    KIND_DUP: (f"Same file, ERP, company, account, partner, currency and signed amount, "
               f"different documents, posted within {WINDOW_DAYS} days of each other."),
    KIND_REPEAT: "The same row, identical in every column, appears more than once in one sheet.",
    KIND_CROSS: "Same ERP, company, document number and year appears in more than one working group file.",
    KIND_PAIR: ("On an open-item (OIM or sub-ledger) account, a debit and a credit with the same company, "
                "partner, currency and absolute amount are both still open. They usually should be cleared "
                "against each other. Non-OIM accounts are skipped: they are never cleared."),
    KIND_AGED: (f"Open lines past the ageing limit, per company, account, partner and currency. The limit is "
                f"the file's own ageing status where it has one, otherwise {AGED_DAYS} days on open-item "
                f"accounts. Non-OIM accounts such as fixed assets are long-lived, so age alone is not flagged."),
    KIND_FX: (f"SAP foreign-currency valuation (SAPF100, 'FC valuation') is reversed a few days later by a "
              f"'Reverse posting'. Flags valuations with no matching reversal although the run is more than "
              f"{REVERSE_GRACE_DAYS} days before the extract date, and reversals with no valuation."),
}

VERDICTS = ("real duplicate", "action needed", "legitimate", "data issue", "unclear")

LOG_FIELDS = (
    "timestamp", "finding_id", "kind", "working_group", "erp", "company", "account",
    "amount", "currency", "rule_score", "ai_assessment", "verdict", "comment",
    "reviewer", "prepared_by",
)

Source = Union[str, Path, bytes]


# ---------------------------------------------------------------- reading xlsx

def to_float(value) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def excel_date(value) -> str:
    """Excel serial day number -> ISO date. Non-numeric text is returned unchanged."""
    number = to_float(value)
    if number is None:
        return str(value or "").strip()
    if number <= 0:
        return ""
    return (EXCEL_EPOCH + dt.timedelta(days=int(number))).isoformat()


def parse_date(value: str) -> Optional[dt.date]:
    try:
        return dt.date.fromisoformat(value[:10])
    except (TypeError, ValueError):
        return None


def _col_letters(ref: str) -> str:
    return "".join(ch for ch in ref if ch.isalpha())


def _cell_value(cell, strings: List[str]) -> str:
    kind = cell.attrib.get("t")
    value = cell.find("m:v", _NS)
    if kind == "s" and value is not None and value.text is not None:
        return strings[int(value.text)]
    if kind == "inlineStr":
        return "".join(t.text or "" for t in cell.findall(".//m:t", _NS))
    if value is not None and value.text is not None:
        return value.text
    return ""


def sheet_names(workbook: zipfile.ZipFile) -> List[str]:
    book = ET.fromstring(workbook.read("xl/workbook.xml"))
    return [s.attrib["name"] for s in book.findall("m:sheets/m:sheet", _NS)]


def read_sheet(workbook: zipfile.ZipFile, sheet_name: str) -> List[dict]:
    """Rows of one sheet as dicts keyed by the header row, plus the Excel row number."""
    strings: List[str] = []
    if "xl/sharedStrings.xml" in workbook.namelist():
        root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
        for item in root.findall("m:si", _NS):
            strings.append("".join(t.text or "" for t in item.findall(".//m:t", _NS)))

    book = ET.fromstring(workbook.read("xl/workbook.xml"))
    rels = {r.attrib["Id"]: r.attrib["Target"]
            for r in ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))}
    target = None
    for sheet in book.findall("m:sheets/m:sheet", _NS):
        if sheet.attrib.get("name") == sheet_name:
            target = rels[sheet.attrib[_REL_ID]]
            break
    if target is None:
        raise ValueError(f"Sheet '{sheet_name}' was not found in the workbook")
    target = target.lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target

    root = ET.fromstring(workbook.read(target))
    header: Optional[Dict[str, str]] = None
    records: List[dict] = []
    for row in root.findall("m:sheetData/m:row", _NS):
        cells = {_col_letters(c.attrib.get("r", "")): _cell_value(c, strings)
                 for c in row.findall("m:c", _NS)}
        if header is None:
            header = {col: name.strip() for col, name in cells.items() if name.strip()}
            continue
        record = {name: cells.get(col, "") for col, name in header.items()}
        record["row"] = int(row.attrib.get("r", len(records) + 2))
        records.append(record)
    return records


def iter_workbooks(name: str, data: Source) -> Iterator[Tuple[str, zipfile.ZipFile]]:
    """(file name, workbook) for an xlsx, or for every xlsx inside a zip."""
    if isinstance(data, (bytes, bytearray)):
        archive = zipfile.ZipFile(io.BytesIO(data))
    else:
        archive = zipfile.ZipFile(Path(data))
    if "xl/workbook.xml" in archive.namelist():
        yield name, archive
        return
    for inner in sorted(archive.namelist()):
        base = inner.rsplit("/", 1)[-1]
        if base.lower().endswith(".xlsx") and not base.startswith(("~$", "._")):
            yield base, zipfile.ZipFile(io.BytesIO(archive.read(inner)))


def working_group(file_name: str) -> str:
    lowered = file_name.lower()
    for token, label in WORKING_GROUPS.items():
        if token in lowered:
            return label
    return Path(file_name).stem


# ---------------------------------------------------------------- common line format

def _pick(record: dict, names: Sequence[str]) -> str:
    for name in names:
        value = str(record.get(name, "") or "").strip()
        if value:
            return value
    return ""


def _period(value: str) -> str:
    number = to_float(value)
    return str(int(number)) if number is not None else value


def user_kind(user: str) -> str:
    if not user:
        return ""
    return "automated" if user.upper().startswith("BOT") else "person"


def account_type(value: str) -> str:
    """OIM / Non-OIM / Sub-ledger, whatever spelling the sheet uses."""
    lowered = value.lower().replace("-", "").replace(" ", "")
    if lowered.startswith("non"):
        return "Non-OIM"
    if lowered.startswith("sub"):
        return "Sub-ledger"
    if lowered.startswith("oim"):
        return "OIM"
    return ""


def fx_role(header_text: str, text: str) -> str:
    """'valuation' or 'reverse' for SAP foreign-currency valuation postings (SAPF100), else ''."""
    header, line_text = header_text.upper(), text.upper()
    if "VALUATION ON" not in line_text:
        return ""
    if header.startswith("REVERSE POSTING"):
        return "reverse"
    if "SAPF100" in header or "FC VALUATION" in header:
        return "valuation"
    return ""


def is_aged(status: str, days: Optional[float], kind: str) -> bool:
    """Ageing policy: the file's own status when it has one; otherwise > AGED_DAYS on open-item accounts.

    Non-OIM accounts (e.g. fixed assets) are long-lived by nature, so age alone is not an issue there.
    """
    if status:
        return status.lower().startswith("aged")
    if kind == "Non-OIM" or days is None:
        return False
    return days > AGED_DAYS


def to_line(record: dict, group: str, erp: str, file_name: str) -> Optional[dict]:
    """One extract row in the shared format, or None when it has no amount or document.

    FX valuation postings carry no document-currency amount, so they are kept with amount 0
    for the valuation check and skipped by the other checks.
    """
    amount = to_float(_pick(record, ALIASES["amount"]))
    doc = str(record.get("DocumentNo", "") or "").strip()
    get = lambda col: str(record.get(col, "") or "").strip()  # noqa: E731
    role = fx_role(get("Doc.Header Text"), get("Text"))
    if not doc or amount is None or (amount == 0 and not role):
        return None
    ageing = to_float(_pick(record, ALIASES["ageing_days"]))
    kind = account_type(_pick(record, ALIASES["account_type"]))
    user = get("User Name")
    # A sheet without a clearing column (P10) is not the same as a blank clearing document.
    clearing_column = any(name in record for name in ALIASES["clearing"])
    if "Valuated amount" in record:
        valuated_amount = to_float(record.get("Valuated amount"))
    else:
        valuated_amount = None
    raw = "\x1f".join(f"{k}={str(v).strip()}" for k, v in sorted(record.items()) if k != "row")
    return {
        "uid": f"{group}|{erp}|{record.get('row')}",
        "fingerprint": hashlib.sha1(raw.encode()).hexdigest(),
        "working_group": group,
        "erp": erp,
        "file": file_name,
        "row": record.get("row"),
        "company": get("CoCd"),
        "account": get("Account"),
        "account_name": get("Description"),
        "doc": doc,
        "year": get("Year"),
        "period": _period(get("Period")),
        "item": _pick(record, ALIASES["item"]),
        "doc_type": _pick(record, ALIASES["doc_type"]),
        "amount": amount,
        "currency": get("Curr."),
        "amount_lc": to_float(_pick(record, ALIASES["amount_lc"])),
        "lcurr": _pick(record, ALIASES["lcurr"]),
        "posting_date": excel_date(get("Pstng Date")),
        "doc_date": excel_date(_pick(record, ALIASES["doc_date"])),
        "user": user,
        "user_kind": user_kind(user),
        "text": get("Text"),
        "header_text": get("Doc.Header Text"),
        "reference": get("Reference"),
        "reference_key": get("Reference Key"),
        "assignment": get("Assignment"),
        "partner": _pick(record, ALIASES["partner"]),
        "clearing_doc": _pick(record, ALIASES["clearing"]),
        "clearing_column": clearing_column,
        "valuated_amount": valuated_amount,
        "reversal": get("Reversal"),
        "account_type": kind,
        "ageing_days": ageing,
        "aged": is_aged(_pick(record, ALIASES["aged_status"]), ageing, kind),
        "fx_role": role,
    }


def load_all(sources: Iterable[Tuple[str, Source]]) -> Tuple[List[dict], List[dict]]:
    """Lines from every ERP sheet of every workbook, plus per-sheet row counts."""
    lines: List[dict] = []
    stats: List[dict] = []
    for name, data in sources:
        for file_name, workbook in iter_workbooks(name, data):
            group = working_group(file_name)
            for sheet in sheet_names(workbook):
                if sheet.strip().lower() in SKIP_SHEETS:
                    continue
                records = read_sheet(workbook, sheet)
                used = [line for line in (to_line(r, group, sheet, file_name) for r in records) if line]
                lines.extend(used)
                stats.append({"working_group": group, "erp": sheet, "file": file_name,
                              "rows": len(records), "used": len(used)})
    return lines, stats


# ---------------------------------------------------------------- findings

@dataclass
class Finding:
    finding_id: str
    kind: str
    lines: List[dict]
    score: int = 0
    reasons: List[str] = field(default_factory=list)
    explanation: str = ""
    suggested_action: str = ""
    focus: List[str] = field(default_factory=list)   # uids of the lines that drove the score
    total: Optional[float] = None    # net amount for balance-type findings (aged, FX)
    total_currency: str = ""

    @property
    def needs_review(self) -> bool:
        return self.score >= REVIEW_THRESHOLD

    @property
    def line_count(self) -> int:
        return len(self.lines)

    @property
    def working_group(self) -> str:
        return " + ".join(sorted({line["working_group"] for line in self.lines}))

    @property
    def erp(self) -> str:
        return self.lines[0]["erp"]

    @property
    def company(self) -> str:
        return self.lines[0]["company"]

    @property
    def account(self) -> str:
        return ", ".join(sorted({line["account"] for line in self.lines}))

    @property
    def account_name(self) -> str:
        return "; ".join(sorted({line["account_name"] for line in self.lines if line["account_name"]}))

    @property
    def partner(self) -> str:
        return ", ".join(sorted({line["partner"] for line in self.lines if line["partner"]}))

    @property
    def amount(self) -> float:
        if self.total is not None:
            return abs(self.total)
        return max(abs(line["amount"]) for line in self.lines)

    @property
    def currency(self) -> str:
        return self.total_currency or ", ".join(sorted({line["currency"] for line in self.lines}))

    @property
    def first_date(self) -> str:
        dates = sorted(line["posting_date"] for line in self.lines if line["posting_date"])
        return dates[0] if dates else ""

    @property
    def prepared_by(self) -> str:
        """User on the earliest line; that person may not record the verdict."""
        dated = [line for line in self.lines if line["posting_date"]] or self.lines
        earliest = min(dated, key=lambda line: (line["posting_date"], line["row"] or 0))
        return earliest["user"]

    @property
    def rule(self) -> str:
        return KIND_RULES[self.kind]


def _finding_id(prefix: str, lines: List[dict]) -> str:
    digest = hashlib.sha1("|".join(sorted(line["uid"] for line in lines)).encode()).hexdigest()
    return f"{prefix}-{digest[:8].upper()}"


def _money(value: float) -> str:
    return f"{value:,.2f}"


def _same(a: dict, b: dict, key: str) -> bool:
    return bool(a[key]) and a[key] == b[key]


def large_thresholds(lines: List[dict]) -> Dict[tuple, float]:
    """Absolute amount at the LARGE_QUANTILE per working group, ERP and currency."""
    buckets: Dict[tuple, List[float]] = defaultdict(list)
    for line in lines:
        buckets[(line["working_group"], line["erp"], line["currency"])].append(abs(line["amount"]))
    result = {}
    for key, values in buckets.items():
        values.sort()
        result[key] = values[min(len(values) - 1, int(len(values) * LARGE_QUANTILE))]
    return result


def score_pair(a: dict, b: dict, large: float) -> Tuple[int, List[str]]:
    """Rule score that two same-amount lines are one posting made twice, with reasons."""
    score, reasons = 0, []
    da, db = parse_date(a["posting_date"]), parse_date(b["posting_date"])
    gap = abs((da - db).days) if da and db else None
    if gap == 0:
        score += 3
        reasons.append("+3 posted on the same day")
    elif gap is not None and gap <= CLOSE_DAYS:
        score += 2
        reasons.append(f"+2 posted {gap} days apart")
    if _same(a, b, "text"):
        score += 2
        reasons.append(f"+2 same line text ('{a['text']}')")
    if _same(a, b, "reference"):
        score += 1
        reasons.append(f"+1 same reference ({a['reference']})")
    elif _same(a, b, "assignment"):
        score += 1
        reasons.append(f"+1 same assignment ({a['assignment']})")
    if _same(a, b, "doc_date"):
        score += 1
        reasons.append("+1 same document date")
    kinds = {a["user_kind"], b["user_kind"]}
    if "person" in kinds:
        score += 2
        reasons.append("+2 at least one manual posting by a person")
        if a["user"] == b["user"]:
            score += 1
            reasons.append("+1 the same person posted both")
    if not a["clearing_doc"] and not b["clearing_doc"]:
        score += 2
        reasons.append("+2 neither line is cleared")
    same_period = (a["year"], a["period"]) == (b["year"], b["period"])
    if same_period:
        score += 1
        reasons.append("+1 same fiscal period")
    if abs(a["amount"]) >= large:
        score += 1
        reasons.append("+1 large amount for this sheet and currency")
    if kinds == {"automated"} and not same_period:
        score -= 3
        reasons.append("-3 automated postings in different periods (looks recurring)")
    if a["reversal"] or b["reversal"]:
        score -= 3
        reasons.append("-3 a reversal is recorded on one of the lines")
    if a["clearing_doc"] and b["clearing_doc"]:
        score -= 2
        reasons.append("-2 both lines are already cleared")
    return score, reasons


def _date_clusters(lines: List[dict]) -> Iterator[List[dict]]:
    """Split same-key lines into runs where each line is within WINDOW_DAYS of the previous."""
    dated = sorted((l for l in lines if parse_date(l["posting_date"])),
                   key=lambda l: (l["posting_date"], l["row"] or 0))
    run: List[dict] = []
    for line in dated:
        if run and (parse_date(line["posting_date"]) - parse_date(run[-1]["posting_date"])).days > WINDOW_DAYS:
            yield run
            run = []
        run.append(line)
    if run:
        yield run


def _best_pair(run: List[dict], large: float) -> Tuple[int, List[str], Tuple[dict, dict]]:
    best: Optional[Tuple[int, List[str], Tuple[dict, dict]]] = None
    for i, a in enumerate(run):
        da = parse_date(a["posting_date"])
        for b in run[i + 1:]:
            if (parse_date(b["posting_date"]) - da).days > WINDOW_DAYS:
                break
            if (a["doc"], a["year"]) == (b["doc"], b["year"]):
                continue
            score, reasons = score_pair(a, b, large)
            if best is None or score > best[0]:
                best = (score, reasons, (a, b))
    assert best is not None
    return best


def find_same_amount(lines: List[dict], thresholds: Dict[tuple, float]) -> List[Finding]:
    buckets: Dict[tuple, List[dict]] = defaultdict(list)
    for line in lines:
        buckets[(line["working_group"], line["erp"], line["company"], line["account"],
                 line["partner"], line["currency"], round(line["amount"], 2))].append(line)
    findings = []
    for key, members in buckets.items():
        if len(members) < 2:
            continue
        large = thresholds.get((key[0], key[1], key[5]), float("inf"))
        for run in _date_clusters(members):
            if len({(l["doc"], l["year"]) for l in run}) < 2:
                continue
            score, reasons, (a, b) = _best_pair(run, large)
            n = len(run)
            cleared = sum(1 for l in run if l["clearing_doc"])
            side = "credit" if a["amount"] < 0 else "debit"
            docs = sorted({l["doc"] for l in run})
            explanation = (
                f"{n} lines of {_money(abs(a['amount']))} {a['currency']} ({side}) on account "
                f"{a['account']} {a['account_name']}, company {a['company']}, partner "
                f"{a['partner'] or 'none'}, posted {run[0]['posting_date']} to "
                f"{run[-1]['posting_date']} under {len(docs)} different documents. "
                f"{cleared} of {n} lines cleared. Closest pair: documents {a['doc']} and {b['doc']}.")
            if score >= REVIEW_THRESHOLD:
                action = (f"Open documents {a['doc']} and {b['doc']} in {a['erp']}. If the second one "
                          "repeats the first, reverse it; otherwise record why both are valid.")
            else:
                action = "Looks routine (recurring, cleared or reversed). No action unless the amount is unexpected."
            findings.append(Finding(_finding_id("DUP", run), KIND_DUP, run, score, reasons,
                                    explanation, action, [a["uid"], b["uid"]]))
    return findings


def find_repeated_lines(lines: List[dict]) -> List[Finding]:
    buckets: Dict[tuple, List[dict]] = defaultdict(list)
    for line in lines:
        buckets[(line["working_group"], line["erp"], line["fingerprint"])].append(line)
    findings = []
    for key, members in buckets.items():
        if len(members) < 2:
            continue
        first = members[0]
        rows = ", ".join(str(l["row"]) for l in members)
        score = REVIEW_THRESHOLD + 2
        reasons = [f"+{score} every column is identical to another row of the extract"]
        explanation = (f"Document {first['doc']} line {first['item'] or '?'} (company {first['company']}, "
                       f"year {first['year']}) appears {len(members)} times with identical values in "
                       f"{key[0]} / {key[1]}, Excel rows {rows}.")
        action = ("Check the source ERP: one document line must appear once. If the extract doubled it, "
                  "remove the copy before reconciling; if the ERP has it twice, raise a data issue.")
        findings.append(Finding(_finding_id("REP", members), KIND_REPEAT, members, score, reasons,
                                explanation, action))
    return findings


def find_cross_file(lines: List[dict]) -> List[Finding]:
    buckets: Dict[tuple, List[dict]] = defaultdict(list)
    for line in lines:
        buckets[(line["erp"], line["company"], line["doc"], line["year"])].append(line)
    findings = []
    for key, members in buckets.items():
        groups = sorted({l["working_group"] for l in members})
        if len(groups) < 2:
            continue
        score, reasons = 2, ["+2 the same document is posted to accounts of different working groups"]
        same_sign = [(a, b) for a in members for b in members
                     if a["working_group"] < b["working_group"]
                     and round(a["amount"], 2) == round(b["amount"], 2)]
        if same_sign:
            score += 6
            reasons.append("+6 the same signed amount sits in both files (a normal document "
                           "would show debit in one and credit in the other)")
        if any(l["user_kind"] == "person" for l in members):
            score += 1
            reasons.append("+1 manual posting by a person")
        if not any(l["clearing_doc"] for l in members):
            score += 1
            reasons.append("+1 none of the lines is cleared")
        accounts = "; ".join(sorted({f"{l['working_group']}: {l['account']} {l['account_name']}"
                                     for l in members}))
        explanation = (f"Document {key[2]} (company {key[1]}, {key[0]}, year {key[3]}) appears in "
                       f"{' and '.join(groups)}. Accounts: {accounts}.")
        action = ("Confirm the account pairing is intended. Same-sign equal amounts in two balance "
                  "sheet accounts usually mean the posting was booked twice or to the wrong account."
                  if same_sign else
                  "Usually a normal link between two accounts; check only if the account pairing looks odd.")
        findings.append(Finding(_finding_id("XF", members), KIND_CROSS, members, score, reasons,
                                explanation, action))
    return findings


GENERIC_TEXTS = {"", "-", ".", "n/a", "na", "none", "test", "xxx", "0"}
OPEN_ITEM_TYPES = ("OIM", "Sub-ledger")


def blank_text(line: dict) -> bool:
    """No usable explanation on the line: empty or a placeholder."""
    return line["text"].strip().lower() in GENERIC_TEXTS


def _reverses(a: dict, b: dict) -> bool:
    return bool(a["reversal"]) and a["reversal"] == b["doc"] or bool(b["reversal"]) and b["reversal"] == a["doc"]


def _gap_days(a: dict, b: dict) -> int:
    da, db = parse_date(a["posting_date"]), parse_date(b["posting_date"])
    return abs((da - db).days) if da and db else 9999


def _same_key(a: dict, b: dict) -> bool:
    return _same(a, b, "reference") or _same(a, b, "assignment")


def _match_pairs(debits: List[dict], credits: List[dict]) -> List[Tuple[dict, dict]]:
    """One-to-one debit/credit matching, best evidence first: reversal link, same reference, closest date."""
    candidates = sorted(((not _reverses(a, b), not _same_key(a, b), _gap_days(a, b), i, j)
                         for i, a in enumerate(debits) for j, b in enumerate(credits)))
    used_a, used_b, pairs = set(), set(), []
    for _rev, _key, _gap, i, j in candidates:
        if i in used_a or j in used_b:
            continue
        used_a.add(i)
        used_b.add(j)
        pairs.append((debits[i], credits[j]))
    return pairs


def find_open_pairs(lines: List[dict], thresholds: Dict[tuple, float]) -> List[Finding]:
    """Debit and credit of the same amount both open on an account that should be cleared."""
    buckets: Dict[tuple, Tuple[List[dict], List[dict]]] = defaultdict(lambda: ([], []))
    for line in lines:
        if line["account_type"] not in OPEN_ITEM_TYPES or line["clearing_doc"]:
            continue
        key = (line["working_group"], line["erp"], line["company"], line["account"],
               line["partner"], line["currency"], round(abs(line["amount"]), 2))
        buckets[key][0 if line["amount"] > 0 else 1].append(line)
    findings = []
    for key, (debits, credits) in buckets.items():
        if not debits or not credits:
            continue
        pairs = _match_pairs(debits, credits)
        a, b = pairs[0]
        members = sorted((l for pair in pairs for l in pair), key=lambda l: (l["posting_date"], l["row"] or 0))
        score, reasons = 5, ["+5 a debit and a credit of the same amount are both open on an open-item account"]
        if _reverses(a, b):
            score += 2
            reasons.append("+2 one line is the reversal of the other")
        if _same_key(a, b):
            score += 2
            reasons.append(f"+2 same reference or assignment ({a['reference'] or a['assignment']})")
        if a["aged"] or b["aged"]:
            score += 2
            reasons.append("+2 open past the ageing limit")
        ages = [l["ageing_days"] for l in (a, b) if l["ageing_days"] is not None]
        if ages and min(ages) <= RECENT_DAYS:
            score -= 2
            reasons.append(f"-2 the newer line is {int(min(ages))} days old; the normal run may still clear it")
        if abs(a["amount"]) >= thresholds.get((key[0], key[1], key[5]), float("inf")):
            score += 1
            reasons.append("+1 large amount for this sheet and currency")
        if "person" in (a["user_kind"], b["user_kind"]):
            score += 1
            reasons.append("+1 at least one manual posting by a person")
        explanation = (
            f"{len(pairs)} debit/credit pair(s) of {_money(key[6])} {key[5]} on account {a['account']} "
            f"{a['account_name']}, company {a['company']}, partner {a['partner'] or 'none'}, all open. "
            f"Best match: documents {a['doc']} ({a['posting_date']}) and {b['doc']} ({b['posting_date']}).")
        action = (f"Clear documents {a['doc']} and {b['doc']} against each other in {a['erp']} "
                  "(and the other pairs in the list), or record why they must stay open.")
        findings.append(Finding(_finding_id("PAIR", members), KIND_PAIR, members, score, reasons,
                                explanation, action, [a["uid"], b["uid"]]))
    return findings


def find_aged(lines: List[dict], thresholds: Dict[tuple, float], paired: set) -> List[Finding]:
    """Aged open balance per company, account, partner and currency."""
    buckets: Dict[tuple, List[dict]] = defaultdict(list)
    for line in lines:
        if line["aged"]:
            buckets[(line["working_group"], line["erp"], line["company"], line["account"],
                     line["partner"], line["currency"])].append(line)
    findings = []
    for key, members in buckets.items():
        members.sort(key=lambda l: (-(l["ageing_days"] or 0), l["row"] or 0))
        oldest = members[0]
        n = len(members)
        net = round(sum(l["amount"] for l in members), 2)
        largest = max(members, key=lambda l: abs(l["amount"]))
        people = sum(1 for l in members if l["user_kind"] == "person")
        blank = sum(1 for l in members if blank_text(l))
        in_pairs = sum(1 for l in members if l["uid"] in paired)
        score, reasons = 6, [f"+6 {n} open line(s) past the ageing limit"]
        if abs(net) >= thresholds.get((key[0], key[1], key[5]), float("inf")):
            score += 2
            reasons.append("+2 the net aged balance is large for this sheet and currency")
        if (oldest["ageing_days"] or 0) > 2 * AGED_DAYS:
            score += 1
            reasons.append(f"+1 oldest line is {int(oldest['ageing_days'])} days old")
        if people:
            score += 1
            reasons.append(f"+1 {people} line(s) posted manually by a person")
        if blank * 2 > n:
            score += 1
            reasons.append(f"+1 {blank} of {n} lines have no explanation text")
        if n >= 2 and abs(net) < 0.01:
            score += 2
            reasons.append("+2 the aged lines net to zero: they can be cleared together")
        elif in_pairs * 5 >= n * 4:
            score -= 2
            reasons.append("-2 most aged lines are debit/credit pairs already listed by the pair check")
        explanation = (
            f"{n} line(s) past the ageing limit on account {key[3]} {oldest['account_name']}, company {key[2]}, "
            f"partner {key[4] or 'none'}: net {_money(net)} {key[5]}. Oldest: document {oldest['doc']}, "
            f"{int(oldest['ageing_days'] or 0)} days. Largest: document {largest['doc']}, "
            f"{_money(largest['amount'])} {key[5]}. {people} manual, {blank} without text, {in_pairs} in open pairs.")
        if n >= 2 and abs(net) < 0.01:
            action = "Clear the offsetting lines against each other; nothing is really outstanding."
        else:
            action = (f"Ask the owner of company {key[2]} for each large line: when it will be paid or cleared, "
                      "or whether it needs a correction (RAI). Write the answer as the reconciliation comment.")
        findings.append(Finding(_finding_id("AGE", members), KIND_AGED, members, score, reasons,
                                explanation, action, [oldest["uid"], largest["uid"]],
                                total=net, total_currency=key[5]))
    return findings


def _valuation_text(text: str) -> str:
    return re.sub(r"\s*Reversl?\.?\s*$", "", text, flags=re.IGNORECASE).strip()


def find_fx_unreversed(lines: List[dict]) -> List[Finding]:
    """SAPF100 valuations with no reversal (past the grace period), and reversals with no valuation."""
    extract_dates: Dict[tuple, dt.date] = {}
    for line in lines:
        date = parse_date(line["posting_date"])
        sheet = (line["working_group"], line["erp"])
        if date and (sheet not in extract_dates or date > extract_dates[sheet]):
            extract_dates[sheet] = date
    open_items: Dict[tuple, Dict[str, List[dict]]] = defaultdict(lambda: {"valuation": [], "reverse": []})
    for line in lines:
        if not line["fx_role"] or not line["amount_lc"]:
            continue
        lc = round(line["amount_lc"], 2)
        key = (line["working_group"], line["erp"], line["company"], line["account"], line["currency"],
               line["lcurr"], _valuation_text(line["text"]), lc if line["fx_role"] == "valuation" else -lc)
        open_items[key][line["fx_role"]].append(line)
    problems: Dict[tuple, List[dict]] = defaultdict(list)
    for key, sides in open_items.items():
        matched = min(len(sides["valuation"]), len(sides["reverse"]))
        cutoff = extract_dates[key[:2]] - dt.timedelta(days=REVERSE_GRACE_DAYS)
        for line in sides["valuation"][matched:]:
            date = parse_date(line["posting_date"])
            if date and date < cutoff:
                problems[key[:4] + (key[5], "valuation")].append(line)
        for line in sides["reverse"][matched:]:
            problems[key[:4] + (key[5], "reverse")].append(line)
    findings = []
    for (group, erp, company, account, lcurr, side), members in problems.items():
        members.sort(key=lambda l: (l["posting_date"], l["row"] or 0))
        total = round(sum(l["amount_lc"] for l in members), 2)
        runs = sorted({l["posting_date"] for l in members})
        first = members[0]
        if side == "valuation":
            score = REVIEW_THRESHOLD + (1 if len(runs) > 3 else 0)
            reasons = [f"+{REVIEW_THRESHOLD} {len(members)} valuation line(s) have no reverse posting "
                       f"although the reversal was due"]
            explanation = (f"{len(members)} FX valuation line(s) on account {account} {first['account_name']}, "
                           f"company {company}, from {runs[0]} to {runs[-1]} ({len(runs)} run(s)), have no "
                           f"matching 'Reverse posting'. Net effect left in the balance: {_money(total)} {lcurr}.")
            action = ("Check whether the valuation reversal (SAPF100 with reversal) ran for these periods. "
                      "If it did not, reverse the valuations or confirm that this account uses delta valuation.")
        else:
            score = REVIEW_THRESHOLD
            reasons = [f"+{REVIEW_THRESHOLD} {len(members)} reverse posting(s) have no matching valuation"]
            explanation = (f"{len(members)} FX reverse posting(s) on account {account} {first['account_name']}, "
                           f"company {company}, from {runs[0]} to {runs[-1]}, have no matching valuation "
                           f"line. Net effect: {_money(total)} {lcurr}.")
            action = "Find the valuation each reversal belongs to; if it was cleared or deleted, clear the reversal too."
        if any(l["aged"] for l in members):
            score += 1
            reasons.append("+1 open past the ageing limit")
        findings.append(Finding(_finding_id("FX", members), KIND_FX, members, score, reasons,
                                explanation, action, [members[0]["uid"], members[-1]["uid"]],
                                total=total, total_currency=lcurr))
    return findings


def find_all(lines: List[dict]) -> List[Finding]:
    """Stage 1: every candidate, highest rule score first."""
    regular = [line for line in lines if not line["fx_role"]]
    thresholds = large_thresholds(regular)
    pairs = find_open_pairs(regular, thresholds)
    paired = {line["uid"] for finding in pairs for line in finding.lines}
    findings = (find_same_amount(regular, thresholds)
                + find_repeated_lines(regular)
                + find_cross_file(regular)
                + pairs
                + find_aged(regular, thresholds, paired)
                + find_fx_unreversed(lines))
    findings.sort(key=lambda f: (-f.score, -f.amount, f.finding_id))
    return findings


# ---------------------------------------------------------------- unusual lines and risk per account

UNUSUAL_Z = 3.5           # robust z-score on log10(amount) above which a line is unusual
MIN_PROFILE_LINES = 20    # fewer lines than this on an account: no profile, no anomaly call
RARE_TYPE_SHARE = 0.01    # a document type used on less than 1 % of the account's lines is rare

RISK_WEIGHTS = {          # sums to 100; each factor is a share between 0 and 1
    "aged": 30, "stage2": 15, "manual": 15, "no text": 15, "large": 15, "unusual": 10,
}


def unusual_lines(lines: List[dict]) -> Dict[str, Tuple[float, List[str]]]:
    """uid -> (anomaly score, reasons) for lines far from their account's normal profile.

    Profile = company, account and currency within one sheet. Robust z-score on the log of the
    amount (median and MAD, so a few huge lines do not hide each other), plus document types that
    the account almost never uses.
    """
    groups: Dict[tuple, List[dict]] = defaultdict(list)
    for line in lines:
        if line["amount"]:
            groups[(line["working_group"], line["erp"], line["company"], line["account"],
                    line["currency"])].append(line)
    result: Dict[str, Tuple[float, List[str]]] = {}
    for members in groups.values():
        if len(members) < MIN_PROFILE_LINES:
            continue
        logs = sorted(math.log10(abs(l["amount"])) for l in members)
        median = logs[len(logs) // 2]
        mad = sorted(abs(x - median) for x in logs)[len(logs) // 2] or 0.05
        types = Counter(l["doc_type"] for l in members)
        typical = 10 ** median
        for line in members:
            z = 0.6745 * (math.log10(abs(line["amount"])) - median) / mad
            reasons, score = [], 0.0
            if z > UNUSUAL_Z:
                score = z
                reasons.append(f"amount is {abs(line['amount']) / typical:,.0f}x the typical "
                               f"{_money(typical)} {line['currency']} on this account")
            share = types[line["doc_type"]] / len(members)
            if line["doc_type"] and share < RARE_TYPE_SHARE:
                score += 2
                reasons.append(f"document type {line['doc_type']} is used on {types[line['doc_type']]} "
                               f"of {len(members)} lines of this account")
            if reasons:
                result[line["uid"]] = (round(score, 1), reasons)
    return result


def account_risk(lines: List[dict], findings: List[Finding],
                 unusual: Optional[Dict[str, Tuple[float, List[str]]]] = None) -> List[dict]:
    """Risk score 0-100 per sheet, company and account, with the factors that drove it.

    Weighted shares (RISK_WEIGHTS): lines past the ageing limit, stage 2 findings (10 or more
    = full weight), manual postings, lines without text, large lines, unusual lines.
    """
    regular = [line for line in lines if line["amount"]]
    unusual = unusual if unusual is not None else unusual_lines(regular)
    large = large_thresholds(regular)
    stage2: Counter = Counter()
    for finding in findings:
        if finding.needs_review:
            for key in {(l["working_group"], l["erp"], l["company"], l["account"]) for l in finding.lines}:
                stage2[key] += 1
    groups: Dict[tuple, List[dict]] = defaultdict(list)
    for line in regular:
        groups[(line["working_group"], line["erp"], line["company"], line["account"])].append(line)
    rows = []
    for key, members in groups.items():
        n = len(members)
        smooth = n + 3   # pulls accounts with only a few lines toward zero
        shares = {
            "aged": sum(l["aged"] for l in members) / smooth,
            "stage2": min(1.0, stage2[key] / 10),
            "manual": sum(l["user_kind"] == "person" for l in members) / smooth,
            "no text": sum(blank_text(l) for l in members) / smooth,
            "large": sum(abs(l["amount"]) >= large.get((l["working_group"], l["erp"], l["currency"]), float("inf"))
                         for l in members) / smooth,
            "unusual": min(1.0, 10 * sum(l["uid"] in unusual for l in members) / smooth),
        }
        points = {name: RISK_WEIGHTS[name] * share for name, share in shares.items()}
        factors = sorted(((p, name) for name, p in points.items() if p >= 1), reverse=True)
        labels = {"aged": f"{shares['aged']:.0%} aged", "stage2": f"{stage2[key]} stage 2 finding(s)",
                  "manual": f"{shares['manual']:.0%} manual", "no text": f"{shares['no text']:.0%} without text",
                  "large": f"{shares['large']:.0%} large lines",
                  "unusual": f"{sum(l['uid'] in unusual for l in members)} unusual line(s)"}
        rows.append({
            "Working group": key[0], "ERP": key[1], "Company": key[2], "Account": key[3],
            "Account description": members[0]["account_name"], "Open lines": n,
            "Risk score": round(sum(points.values())),
            "Contributing factors": ", ".join(f"{labels[name]} (+{p:.0f})" for p, name in factors),
        })
    rows.sort(key=lambda r: (-r["Risk score"], -r["Open lines"]))
    return rows


def needs_review(findings: List[Finding]) -> List[Finding]:
    """Stage 2: candidates whose rule score reaches REVIEW_THRESHOLD."""
    return [f for f in findings if f.needs_review]


def summarize(findings: List[Finding]) -> List[dict]:
    rows: Dict[tuple, Counter] = defaultdict(Counter)
    for f in findings:
        counter = rows[(f.working_group, f.kind)]
        counter["stage 1"] += 1
        counter["stage 2"] += int(f.needs_review)
        counter["lines"] += f.line_count
    return [{"Working group": wg, "Check": kind, "Stage 1 candidates": c["stage 1"],
             "Stage 2 need review": c["stage 2"], "Lines involved": c["lines"]}
            for (wg, kind), c in sorted(rows.items())]


# ---------------------------------------------------------------- decision log

KIND_TX = "Transaction risk"


def can_record(finding: Finding, reviewer: str) -> bool:
    """Segregation of duties: the preparer of a finding cannot record its verdict."""
    preparer = finding.prepared_by
    if not preparer:
        return True
    return reviewer.strip().casefold() != preparer.strip().casefold()


def can_record_line(line: dict, reviewer: str) -> bool:
    """Segregation of duties: the posting user cannot record its verdict."""
    preparer = (line.get("user") or "").strip()
    if not preparer:
        return True
    return reviewer.strip().casefold() != preparer.casefold()


def read_decisions(path: Union[str, Path]) -> List[dict]:
    path = Path(path)
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def latest_verdicts(decisions: List[dict]) -> Dict[str, dict]:
    latest: Dict[str, dict] = {}
    for record in decisions:
        latest[record["finding_id"]] = record
    return latest


def budapest_now() -> dt.datetime:
    """Current time in Hungary, as a wall clock with no timezone suffix."""
    return dt.datetime.now(HUNGARY).replace(microsecond=0, tzinfo=None)


def write_decisions(path: Union[str, Path], records: List[dict]) -> None:
    """Replace the log. An empty list deletes the file."""
    path = Path(path)
    if not records:
        path.unlink(missing_ok=True)
        return
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=LOG_FIELDS, extrasaction="ignore")
        writer.writeheader()
        for record in records:
            writer.writerow({name: record.get(name, "") for name in LOG_FIELDS})


def delete_decisions(path: Union[str, Path], finding_ids: Optional[Iterable[str]] = None) -> int:
    """Remove saved decisions. No ids removes the whole log."""
    saved = read_decisions(path)
    if finding_ids is None:
        write_decisions(path, [])
        return len(saved)
    drop = {str(item) for item in finding_ids}
    kept = [row for row in saved if row.get("finding_id") not in drop]
    removed = len(saved) - len(kept)
    if removed:
        write_decisions(path, kept)
    return removed


def _write_decision_row(path: Union[str, Path], record: dict) -> dict:
    path = Path(path)
    new_file = not path.exists()
    # BOM only on the first write, so Excel on Windows reads Cyrillic correctly.
    encoding = "utf-8-sig" if new_file else "utf-8"
    with path.open("a", encoding=encoding, newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=LOG_FIELDS)
        if new_file:
            writer.writeheader()
        writer.writerow({name: record.get(name, "") for name in LOG_FIELDS})
    return record


def append_decision(path: Union[str, Path], finding: Finding, verdict: str, comment: str,
                    reviewer: str, ai_assessment: str = "",
                    now: Optional[dt.datetime] = None) -> dict:
    """Append one verdict for a finding. The log is append-only."""
    reviewer = reviewer.strip()
    if verdict not in VERDICTS:
        raise ValueError(f"Unknown verdict {verdict!r}")
    if not reviewer:
        raise ValueError("Reviewer name is required")
    if not can_record(finding, reviewer):
        raise PermissionError(
            f"{reviewer} prepared {finding.finding_id} and cannot record its verdict")

    when = budapest_now() if now is None else now
    if when.tzinfo is not None:
        when = when.astimezone(HUNGARY).replace(microsecond=0, tzinfo=None)
    return _write_decision_row(path, {
        "timestamp": when.replace(microsecond=0).isoformat(timespec="seconds"),
        "finding_id": finding.finding_id,
        "kind": finding.kind,
        "working_group": finding.working_group,
        "erp": finding.erp,
        "company": finding.company,
        "account": finding.account,
        "amount": f"{finding.amount:.2f}",
        "currency": finding.currency,
        "rule_score": finding.score,
        "ai_assessment": ai_assessment,
        "verdict": verdict,
        "comment": comment.strip(),
        "reviewer": reviewer,
        "prepared_by": finding.prepared_by,
    })


def append_line_decision(path: Union[str, Path], line: dict, verdict: str, comment: str,
                         reviewer: str, risk_score: int = 0, ai_assessment: str = "",
                         now: Optional[dt.datetime] = None) -> dict:
    """Append one verdict for a source posting. Id in the log is the posting uid."""
    reviewer = reviewer.strip()
    if verdict not in VERDICTS:
        raise ValueError(f"Unknown verdict {verdict!r}")
    if not reviewer:
        raise ValueError("Reviewer name is required")
    if not can_record_line(line, reviewer):
        raise PermissionError(
            f"{reviewer} posted {line['uid']} and cannot record its verdict")

    when = budapest_now() if now is None else now
    if when.tzinfo is not None:
        when = when.astimezone(HUNGARY).replace(microsecond=0, tzinfo=None)
    amount = line.get("amount")
    return _write_decision_row(path, {
        "timestamp": when.replace(microsecond=0).isoformat(timespec="seconds"),
        "finding_id": line["uid"],
        "kind": KIND_TX,
        "working_group": line.get("working_group") or "",
        "erp": line.get("erp") or "",
        "company": line.get("company") or "",
        "account": line.get("account") or "",
        "amount": f"{amount:.2f}" if amount is not None else "",
        "currency": line.get("currency") or "",
        "rule_score": risk_score,
        "ai_assessment": ai_assessment,
        "verdict": verdict,
        "comment": comment.strip(),
        "reviewer": reviewer,
        "prepared_by": line.get("user") or "",
    })
