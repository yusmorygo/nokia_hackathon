#!/usr/bin/env python3
"""Synthetic 1000-line SAP-style test workbook with planted, labelled issues.

Stdlib only. Every company, partner, person, text and amount here is invented.
Writes:
  test_data/Hackathon_Intercompany_TEST_1000.xlsx  (sheet P20, same headers as the real file)
  test_data/answer_key.csv                         (what was planted and what should be flagged)

Run:  python3 make_test_table.py
"""

from __future__ import annotations

import csv
import datetime as dt
import random
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
OUT_DIR = HERE / "test_data"
XLSX_NAME = "Hackathon_Intercompany_TEST_1000.xlsx"
KEY_NAME = "answer_key.csv"
TOTAL_ROWS = 1000
SEED = 20261115
START = dt.date(2026, 1, 1)
DAY_RANGE = 270                      # January to end of September 2026

HEADERS = [
    "CoCd", "Account", "Description", "DocumentNo", "Type", "Year", "Period", "Amount in DC",
    "Curr.", "Amount in Local Currency", "LCurr", "Pstng Date", "User Name", "Text",
    "Doc.Header Text", "Profit Ctr", "Assignment", "Doc. Date", "Clrng doc.", "Entry Date",
    "Reference", "WBS elem.", "Tr.Prt", "PK", "Quantity", "Supplier", "Vendor name",
    "Reference Key", "Net due dt", "Item", "Valuated amount", "OIM/Non-OIM/Subledger",
    "OIM category", "Ageing(No of days)", "Ageing category/Range", "Vendor/Customer Type",
]
ACCOUNTS = {
    "239001": "AP Inventory Related, Group Internal",
    "179005": "Withholding Tax Sales, IC",
    "119001": "Measuring & Test Equip, Acc Acq Cost Man",
    "34900020": "Accrued Liabilities - Inter-RU",
}
COMPANIES = ["C157", "C199", "C218", "C174", "C203", "C238"]
PARTNERS = [f"NC{n:03d}" for n in range(111, 161)]
PERSONS = [f"USER_{n:03d}" for n in range(101, 221)]
BOT = "BOT_BATCH_002"
NOISE_TEXTS = ["Goods receipt accrual", "Invoice posting", "FX revaluation", "Service accrual",
               "Payment clearing", "Manual adjustment", "Recharge posting"]


def serial(day: dt.date) -> int:
    return (day - dt.date(1899, 12, 30)).days


class Book:
    """Builds rows and records which documents belong to which planted case."""

    def __init__(self, seed: int = SEED):
        self.rng = random.Random(seed)
        self.rows: list = []
        self.cases: list = []      # (documents, label, expected_stage2, note)
        self._doc = 2340000000
        self._ref = 0

    def new_doc(self) -> str:
        self._doc += 1
        return str(self._doc)

    def new_ref(self, prefix: str) -> str:
        self._ref += 1
        return f"{prefix}-{self._ref:05d}"

    def add(self, company, account, amount, day, user, text="", ref="", assign="",
            cleared="", partner="", curr="EUR", doc=None, item="001") -> dict:
        doc = self.new_doc() if doc is None else doc
        when = START + dt.timedelta(days=day)
        rate = 1.0 if curr == "EUR" else 0.92
        row = {
            "CoCd": company, "Account": account, "Description": ACCOUNTS[account],
            "DocumentNo": doc, "Type": "DQ", "Year": str(when.year), "Period": str(when.month),
            "Amount in DC": round(amount, 2), "Curr.": curr,
            "Amount in Local Currency": round(amount * rate, 2), "LCurr": "EUR",
            "Pstng Date": serial(when), "User Name": user, "Text": text,
            "Doc.Header Text": text[:25], "Profit Ctr": "PC00030", "Assignment": assign,
            "Doc. Date": serial(when), "Clrng doc.": cleared,
            "Entry Date": serial(when + dt.timedelta(days=1)), "Reference": ref,
            "Tr.Prt": partner, "Supplier": partner, "Item": item,
        }
        self.rows.append(row)
        return row

    def _pick(self):
        rng = self.rng
        return rng.choice(COMPANIES), rng.choice(list(ACCOUNTS)), rng.choice(PARTNERS)

    # ------------------------------------------------------------ normal business

    def closed_pairs(self, n: int) -> None:
        """Charge booked and then cleared by its reverse entry. Correctly closed, not flagged."""
        rng = self.rng
        for _ in range(n):
            company, account, partner = self._pick()
            amount = round(rng.uniform(100, 60000), 2)
            curr = rng.choice(["EUR", "EUR", "USD"])
            ref = self.new_ref("IC")
            day = rng.randrange(DAY_RANGE)
            d1, d2 = self.new_doc(), self.new_doc()
            text = f"Intercompany charge {ref}"
            self.add(company, account, amount, day, rng.choice(PERSONS), text, ref,
                     cleared=f"CL{d2}", partner=partner, curr=curr, doc=d1)
            self.add(company, account, -amount, day + rng.randrange(0, 20), rng.choice(PERSONS),
                     text, ref, cleared=f"CL{d1}", partner=partner, curr=curr, doc=d2)

    def recurring(self, contracts: int) -> None:
        """Robot books the same monthly recharge every month. Expected: not flagged."""
        rng = self.rng
        for number in range(contracts):
            company, account, partner = self._pick()
            amount = round(rng.uniform(500, 5000), 2)
            ref = f"CTR-{number:03d}"
            docs = []
            for month in range(1, 7):
                day = (dt.date(2026, month, 5) - START).days
                docs.append(self.add(company, account, amount, day, BOT, f"Monthly recharge {ref}",
                                     ref, partner=partner)["DocumentNo"])
            self.cases.append((docs, "recurring robot posting", "no",
                               "same amount each month, booked by a robot"))

    def near_misses(self, n: int) -> None:
        """Same invoice text and amount, but posted 45-90 days apart. Outside the 31-day window."""
        rng = self.rng
        for _ in range(n):
            company, account, partner = self._pick()
            amount = round(rng.uniform(800, 40000), 2)
            ref = self.new_ref("NM")
            day = rng.randrange(DAY_RANGE - 100)
            a = self.add(company, account, amount, day, rng.choice(PERSONS), f"Service {ref}", ref,
                         partner=partner)
            b = self.add(company, account, amount, day + rng.randrange(45, 91), rng.choice(PERSONS),
                         f"Service {ref}", ref, partner=partner)
            self.cases.append(([a["DocumentNo"], b["DocumentNo"]], "same amount, 45-90 days apart",
                               "no", "outside the 31-day window"))

    # ------------------------------------------------------------ planted errors

    def real_duplicates(self, n: int) -> None:
        """Invoice booked twice: same amount, text and reference, 0-3 days apart, not cleared."""
        rng = self.rng
        for i in range(n):
            company, _, partner = self._pick()
            amount = round(rng.uniform(1000, 90000), 2)
            ref = self.new_ref("INV")
            text = f"Invoice {ref} consulting services"
            day = rng.randrange(DAY_RANGE - 5)
            gap = [0, 1, 2, 3][i % 4]
            same_user = i % 2 == 0
            user = rng.choice(PERSONS)
            user2 = user if same_user else rng.choice(PERSONS)
            a = self.add(company, "239001", amount, day, user, text, ref, partner=partner)
            b = self.add(company, "239001", amount, day + gap, user2, text, ref, partner=partner)
            self.cases.append(([a["DocumentNo"], b["DocumentNo"]], "real duplicate", "yes",
                               f"same amount, text and reference, {gap} day(s) apart, "
                               f"{'same' if same_user else 'different'} user"))

    def ambiguous(self, n: int) -> None:
        """Same amount, different texts and users, same window. Not labelled; we just observe."""
        rng = self.rng
        for _ in range(n):
            company, account, partner = self._pick()
            amount = round(rng.uniform(500, 30000), 2)
            day = rng.randrange(DAY_RANGE - 25)
            a = self.add(company, account, amount, day, rng.choice(PERSONS),
                         "Accrual Q1 adjustment", partner=partner)
            b = self.add(company, account, amount, day + rng.randrange(0, 21), rng.choice(PERSONS),
                         "Reclass to 239001", partner=partner)
            self.cases.append(([a["DocumentNo"], b["DocumentNo"]], "ambiguous", "not labelled",
                               "same amount, different text and users"))

    def extract_repeats(self) -> None:
        """Same row present two or more times in the extract (copy-paste or export error)."""
        rng = self.rng
        for copies in (2, 1, 1):
            company, account, partner = self._pick()
            base = self.add(company, account, round(rng.uniform(200, 9000), 2),
                            rng.randrange(DAY_RANGE), rng.choice(PERSONS),
                            "Freight recharge", self.new_ref("FR"), partner=partner)
            for _ in range(copies):
                self.rows.append(dict(base))
            self.cases.append(([base["DocumentNo"]], "extract repeat", "yes",
                               f"identical row appears {copies + 1} times"))

    def dropped_rows(self) -> None:
        """Rows the tool must skip: zero amount in document currency, or no document number."""
        rng = self.rng
        company, account, partner = self._pick()
        for _ in range(12):
            row = self.add(company, account, 0.0, rng.randrange(DAY_RANGE), BOT,
                           f"{account} - Valuation on 2026", partner=partner)
            row["Amount in Local Currency"] = round(rng.uniform(-900, 900), 2)
        for _ in range(6):
            self.add(company, account, round(rng.uniform(10, 500), 2), rng.randrange(DAY_RANGE),
                     rng.choice(PERSONS), "Totals line", doc="", partner=partner)

    def noise(self, n: int) -> None:
        """Ordinary single postings with no partner match. Open items that nobody needs to touch."""
        rng = self.rng
        for _ in range(n):
            company, account, partner = self._pick()
            sign = rng.choice([1, -1])
            amount = sign * round(rng.uniform(10, 50000), 2)
            cleared = f"CL{rng.randrange(10**7)}" if rng.random() < 0.4 else ""
            self.add(company, account, amount, rng.randrange(DAY_RANGE),
                     rng.choice(PERSONS + [BOT]), rng.choice(NOISE_TEXTS),
                     self.new_ref("OI") if rng.random() < 0.5 else "", cleared=cleared,
                     partner=partner, curr=rng.choice(["EUR", "EUR", "USD"]))


def build(seed: int = SEED) -> Book:
    book = Book(seed)
    book.closed_pairs(150)                 # 300 rows
    book.recurring(20)                     # 120 rows
    book.real_duplicates(12)               # 24 rows
    book.ambiguous(10)                     # 20 rows
    book.near_misses(10)                   # 20 rows
    book.extract_repeats()                 # 7 rows
    book.dropped_rows()                    # 18 rows
    book.noise(TOTAL_ROWS - len(book.rows))
    assert len(book.rows) == TOTAL_ROWS, len(book.rows)
    book.rng.shuffle(book.rows)
    return book


# ---------------------------------------------------------------- writing

def _column(index: int) -> str:
    name, index = "", index + 1
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def _cell(ref: str, value) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"><v>{value}</v></c>'
    return f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'


def write_xlsx(path: Path, sheet_name: str, headers: list, rows: list) -> None:
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xml_rows = []
    for r, values in enumerate([headers] + [[row.get(h, "") for h in headers] for row in rows], start=1):
        cells = "".join(_cell(f"{_column(i)}{r}", v) for i, v in enumerate(values))
        xml_rows.append(f'<row r="{r}">{cells}</row>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml",
                      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                      '<Default Extension="xml" ContentType="application/xml"/>'
                      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                      '</Types>')
        book.writestr("_rels/.rels",
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/>'
                      '</Relationships>')
        book.writestr("xl/workbook.xml",
                      f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>'
                      f'<sheet name="{sheet_name}" sheetId="1" r:id="rId1"/></sheets></workbook>')
        book.writestr("xl/_rels/workbook.xml.rels",
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      f'<Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/>'
                      '</Relationships>')
        book.writestr("xl/worksheets/sheet1.xml",
                      f'<worksheet xmlns="{main}"><sheetData>{"".join(xml_rows)}</sheetData></worksheet>')


def write_key(path: Path, book: Book) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle, delimiter=";")
        writer.writerow(["case_no", "documents", "label", "expected_stage2", "note"])
        for number, (docs, label, expected, note) in enumerate(book.cases, start=1):
            writer.writerow([number, " | ".join(d for d in docs if d), label, expected, note])


def write_all(book: Book, out_dir: Path = OUT_DIR) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx = out_dir / XLSX_NAME
    write_xlsx(xlsx, "P20", HEADERS, book.rows)
    write_key(out_dir / KEY_NAME, book)
    return xlsx


if __name__ == "__main__":
    book = build()
    path = write_all(book)
    counts = {}
    for _, label, _, _ in book.cases:
        counts[label] = counts.get(label, 0) + 1
    print(f"Wrote {path} with {len(book.rows)} rows")
    print(f"Answer key: {OUT_DIR / KEY_NAME}")
    for label, count in counts.items():
        print(f"  {count:3d} x {label}")
