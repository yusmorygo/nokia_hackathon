"""Checks the detector against the synthetic 1000-line table with a known answer key.

Labels come from make_test_table.py. Ambiguous cases are reported but not asserted.
"""

import pytest

import make_test_table as gen
import rules


@pytest.fixture(scope="module")
def run(tmp_path_factory):
    book = gen.build()
    path = gen.write_all(book, tmp_path_factory.mktemp("synthetic"))
    lines, stats = rules.load_all([(gen.XLSX_NAME, path)])
    findings = rules.find_all(lines)
    return book, lines, stats, findings


def docs_of(finding):
    return {line["doc"] for line in finding.lines}


def test_table_shape(run):
    book, lines, stats, _ = run
    assert len(book.rows) == gen.TOTAL_ROWS == 1000
    assert stats[0]["rows"] == 1000
    assert stats[0]["used"] == 982          # 12 zero-amount + 6 blank-document rows dropped
    assert {l["erp"] for l in lines} == {"P20"}


def test_every_planted_duplicate_reaches_stage2(run):
    book, _, _, findings = run
    wanted = [c for c in book.cases if c[2] == "yes"]
    assert len(wanted) == 15
    for docs, label, _, note in wanted:
        hits = [f for f in findings if set(docs) <= docs_of(f) and f.needs_review]
        assert hits, f"missed {label}: {note} {docs}"


def test_routine_postings_stay_out_of_stage2(run):
    book, _, _, findings = run
    routine = [c for c in book.cases if c[2] == "no"]
    assert len(routine) == 30               # 20 robot recharges + 10 near misses
    for docs, label, _, note in routine:
        flagged = [f for f in findings if set(docs) & docs_of(f) and f.needs_review]
        assert not flagged, f"false alarm on {label}: {note} {docs}"


def test_cleared_opposite_pairs_are_never_candidates(run):
    """Charge and its clearing reverse have opposite signs, so they must never be grouped."""
    _, _, _, findings = run
    for finding in findings:
        if finding.kind == rules.KIND_DUP:
            signs = {line["amount"] > 0 for line in finding.lines}
            assert len(signs) == 1
            assert len({round(abs(line["amount"]), 2) for line in finding.lines}) == 1
