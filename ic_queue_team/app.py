"""Duplicate check across the Fixed Assets, Intercompany and Payroll workbooks (Streamlit UI).

Run:  streamlit run app.py
"""

from __future__ import annotations

import hashlib
import json
import os
import zipfile
from collections import Counter
from pathlib import Path

import streamlit as st

import ai_review
import review_export
import rules
import transaction_risk

APP_DIR = Path(__file__).resolve().parent
# Beside this file, not the shell's current directory: `streamlit run` works from any folder and on Streamlit Cloud.
DEFAULT_SOURCE = APP_DIR / "data" / "Hackathon_Intercompany_Nokia.xlsx"
TRAINING_SOURCE = APP_DIR / "test_data" / "Hackathon_Intercompany_TEST_1000.xlsx"
DECISIONS_PATH = APP_DIR / "decisions.csv"
AI_CACHE_PATH = APP_DIR / "ai_cache.json"
MONEY = "accounting"   # thousands separators, 2 decimals, negatives in brackets

# Demo first screen: duplicates / repeats / cross-file. Full reconciliation adds open pairs, aged and FX.
SCOPE_DUP = "Duplicates & discrepancies"
SCOPE_ALL = "All reconciliation checks"
SCOPE_OPTIONS = (SCOPE_DUP, SCOPE_ALL)
DEMO_KINDS = (rules.KIND_DUP, rules.KIND_REPEAT, rules.KIND_CROSS)

st.set_page_config(page_title="Reconciliation board", layout="wide")

# PDF style on the existing Streamlit shell: light canvas, Nokia blue, Inter when the browser can load it.
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, [class*="css"] { font-family: Inter, "Segoe UI", sans-serif; }
[data-testid="stAppViewContainer"] { background: #F5F7FA; color: #1F2937; }
[data-testid="stHeader"] { background: #FFFFFF; }
[data-testid="stSidebar"] { background: #FFFFFF; }
div[data-testid="stMetric"] {
    background: #FFFFFF; border-radius: 16px; padding: 12px 16px;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
}
</style>
""", unsafe_allow_html=True)


# Part of every cache key: after rules.py or the transaction score changes, old results are not reused.
CODE_STAMP = Path(rules.__file__).stat().st_mtime
TX_STAMP = Path(transaction_risk.__file__).stat().st_mtime


@st.cache_resource(show_spinner="Reading the workbooks and running the checks...")
def load_from_path(path: str, modified: float, code_stamp: float):
    # `modified` is part of the cache key: editing the file on disk forces a reload.
    lines, stats = rules.load_all([(Path(path).name, Path(path))])
    return lines, stats, rules.find_all(lines)


@st.cache_resource(show_spinner="Reading the uploaded files and running the checks...")
def load_from_uploads(files: tuple, code_stamp: float):
    lines, stats = rules.load_all(files)
    return lines, stats, rules.find_all(lines)


def describe_loaded(stats):
    """Active workbook name and the sheet names rules.load_all actually read."""
    files = list(dict.fromkeys(row["file"] for row in stats))
    if len(files) <= 1:
        sheets = list(dict.fromkeys(row["erp"] for row in stats))
    else:
        sheets = [f"{row['file']} / {row['erp']}" for row in stats]
    name = ", ".join(files) if files else "—"
    sheet_list = ", ".join(sheets) if sheets else "none"
    return name, sheet_list


def stop_for_source(message: str):
    """Leave the source picker on screen when the chosen workbook cannot be opened."""
    st.title("Reconciliation board")
    st.error(message)
    st.caption("Use Change data source in the sidebar to upload other workbooks or open the training example.")
    st.stop()


@st.cache_resource(show_spinner="Profiling every account...")
def risk_tables(_lines, _findings, cache_key: str):
    # Underscored arguments are not hashed by Streamlit; cache_key identifies the data instead.
    unusual = rules.unusual_lines([line for line in _lines if line["amount"]])
    return rules.account_risk(_lines, _findings, unusual), unusual


@st.cache_resource(show_spinner="Scoring every posting...")
def investigation_queue(_lines, cache_key: str):
    # cache_key identifies the workbook; the lines themselves are not hashed.
    return transaction_risk.score_all(_lines)


def in_stage2(finding) -> bool:
    """Rule score over the threshold, and the check verdict says a person is needed."""
    return review_export.in_review_queue(finding, checks)


VERDICT_ORDER = {"real duplicate": 0, "data issue": 1, "action needed": 2, "unclear": 3, "legitimate": 4}


def review_order(finding):
    """Clear errors first, then the cases needing judgement; within each, strongest evidence first."""
    return (VERDICT_ORDER.get(checks[finding.finding_id]["suggested_verdict"], 9),
            -finding.score, -finding.amount, finding.finding_id)


def short_reason(finding) -> str:
    """One-line why this case exists, from the rules that actually scored."""
    fired = []
    for reason in finding.reasons:
        text = reason.strip()
        if text.startswith("-"):
            continue
        if text[:1] in "+-" and len(text) > 1 and text[1].isdigit():
            text = text.split(" ", 1)[1] if " " in text else text
        if text and text not in fired:
            fired.append(text)
    return f"{finding.kind} — {'; '.join(fired)}" if fired else finding.kind


def compare_rows(finding):
    """Source rows for side-by-side review; focus lines first when present."""
    focus = set(finding.focus)
    ordered = sorted(
        finding.lines,
        key=lambda line: (0 if line["uid"] in focus else 1, line["erp"], line["row"] or 0))
    return [{
        "Excel sheet": line["erp"],
        "Excel row": line["row"],
        "Document": line["doc"],
        "Date": line["posting_date"],
        "Amount": line["amount"],
        "Currency": line["currency"],
        "Description": line["text"] or line["account_name"] or line["header_text"],
    } for line in ordered]


def selectable_table(rows, key, height=None):
    """Multi-row selectable table; returns (selected indexes, index clicked most recently)."""
    options = {}
    if height is not None:
        options["height"] = height
    event = st.dataframe(
        rows, hide_index=True,
        column_config={"Amount": st.column_config.NumberColumn(format=MONEY)},
        on_select="rerun", selection_mode="multi-row", key=key, **options,
    )
    picked = list(event.selection.rows) if event is not None else []
    previous = st.session_state.get(f"{key}-previous", [])
    st.session_state[f"{key}-previous"] = picked
    added = [i for i in picked if i not in previous]
    return picked, (added[-1] if added else None)


def openai_key_from_server() -> str:
    """OPENAI_API_KEY from Streamlit Secrets, else the environment."""
    try:
        secrets = st.secrets
    except Exception:
        secrets = None
    if secrets is not None:
        for name in ("OPENAI_API_KEY", "openai_api_key"):
            try:
                value = secrets[name]
            except Exception:
                continue
            if value:
                return str(value).strip()
    return os.environ.get("OPENAI_API_KEY", "").strip()


def ai_settings_ready() -> bool:
    return bool(ai_on and api_key and ai_columns)


def explain_ready() -> bool:
    """Case-card explain works with a server key; no checkbox required."""
    return bool(api_key and ai_columns)


AI_ACTIONS = (
    "Summary of the whole list",
    "Scan every row",
    "Summary and scan",
    "Record the check verdict for every row",
    "Summary, scan and record",
)
AI_SCOPES = ("Reviewer Queue (Stage 2), current filters", "Potential matches (Stage 1), current filters")


def ask_ai(findings, label):
    """Ask the model about several findings, reusing cached answers."""
    if not ai_settings_ready():
        st.error("Turn on AI in the sidebar, enter the API key and pick at least one column.")
        return
    progress = st.progress(0.0, text=label)
    for number, finding in enumerate(findings, start=1):
        try:
            ai_review.review(finding, ai_columns, api_key, ai_cache, ai_model, ai_language)
        except Exception as exc:  # the API can fail in many ways; show it and stop the batch
            # A flash message survives the rerun; st.error here would be wiped by it.
            st.session_state["flash"] = [
                ("error", f"AI stopped at {finding.finding_id}: {ai_review.friendly_error(exc)}")]
            break
        progress.progress(number / len(findings), text=f"{label}: {number}/{len(findings)}")
    st.rerun()


def record_verdicts(findings, verdict, comment):
    if not reviewer.strip():
        st.error("Enter your reviewer name in the sidebar first.")
        return
    saved, blocked = 0, []
    for finding in findings:
        if not rules.can_record(finding, reviewer):
            blocked.append(finding.finding_id)
            continue
        ai_answer = ai_answers.get(finding.finding_id, {}).get("assessment", "")
        rules.append_decision(DECISIONS_PATH, finding, verdict, comment, reviewer, ai_answer)
        saved += 1
    messages = []
    if saved:
        messages.append(("success", f"Saved '{verdict}' for {saved} finding(s)."))
    if blocked:
        messages.append(("warning", "Segregation of duties: you prepared these, so they were skipped: "
                         + ", ".join(blocked)))
    st.session_state["flash"] = messages
    st.rerun()


def render_queue(findings, tab_key, report_findings=None):
    """Table, bulk decision and detail for one stage.

    report_findings is the Excel population. On the reviewer queue that is the
    list before the Show control, so "Not decided yet" still exports cases that
    already have a saved decision. Sidebar filters are already applied to it.
    """
    if report_findings is None:
        report_findings = findings
    if not findings and not report_findings:
        st.info("Nothing matches the current filters.")
        return
    toolbar = st.columns([5, 2], vertical_alignment="center")
    if findings:
        toolbar[0].caption("Each case groups the source rows you should check together.")
    else:
        toolbar[0].caption("Nothing is listed in this view. The Excel file still includes "
                           "every case in the current filters, including reviewed ones.")
    def build_review_workbook():
        # Runs on click, so "Downloaded at" is this computer's clock at that moment.
        return review_export.to_xlsx(review_export.report_rows(
            report_findings, latest, ai_answers, checks))

    toolbar[1].download_button(
        review_export.BUTTON_LABEL,
        data=build_review_workbook,
        file_name=review_export.XLSX_NAME,
        mime=review_export.XLSX_MIME,
        help="Built when you click. Downloaded at is the current time in Hungary. "
             "Uses the current working group, ERP and check filters, and keeps decided cases.",
        key=f"review-xlsx-{tab_key}",
    )
    if not findings:
        return
    # The selection is a list of row positions. Keying the table by its content resets the
    # selection whenever the rows change, so a position never points at a different finding.
    content = hashlib.sha1("|".join(f.finding_id for f in findings).encode()).hexdigest()[:10]
    picked, clicked = selectable_table(
        review_export.finding_rows(findings, latest, ai_answers, checks),
        key=f"table-{tab_key}-{content}")
    selected = [findings[i] for i in picked if i < len(findings)]
    st.caption("Tick rows to select them. The last ticked row opens below; "
               "selected rows can get one decision together.")

    if selected:
        with st.form(key=f"bulk-{tab_key}", clear_on_submit=True):
            st.markdown(f"**One decision for the {len(selected)} selected finding(s)**")
            verdict = st.radio("Decision", rules.VERDICTS, horizontal=True, index=None,
                               key=f"bulk-verdict-{tab_key}")
            comment = st.text_input("Comment (same for all)", key=f"bulk-comment-{tab_key}")
            if st.form_submit_button("Save decision"):
                if verdict is None:
                    st.error("Pick a decision first.")
                else:
                    record_verdicts(selected, verdict, comment)

    st.divider()
    by_id = {f.finding_id: f for f in findings}
    choice_key = f"choice-{tab_key}"
    if clicked is not None and clicked < len(findings):
        st.session_state[choice_key] = findings[clicked].finding_id
    if st.session_state.get(choice_key) not in by_id:
        st.session_state[choice_key] = findings[0].finding_id
    finding_id = st.selectbox(
        "Finding (tick a row above or pick here)", list(by_id), key=choice_key,
        format_func=lambda fid: (f"{fid} · {by_id[fid].kind} · {by_id[fid].working_group} · "
                                 f"{by_id[fid].amount:,.2f} {by_id[fid].currency} · score {by_id[fid].score}"))
    render_detail(by_id[finding_id], tab_key)


def render_comment_form(targets, form_key):
    """Decision and comment for the open case. Shown without ticking a row first."""
    st.markdown("**Comment**")
    st.caption("Write it here. Your name is the Reviewer name field on the left. "
               "Save decision stores the comment; it then appears in the Excel report.")
    if not targets:
        st.info("This posting is not part of a reconciliation case, so a comment is not stored for it. "
                "Open Reviewer Queue or Potential matches and pick a case.")
        return
    with st.form(key=form_key):
        if len(targets) == 1:
            chosen_id = targets[0].finding_id
            st.caption(f"Case {chosen_id}")
        else:
            chosen_id = st.selectbox("Case", [item.finding_id for item in targets])
        verdict = st.radio("Decision", rules.VERDICTS, horizontal=True, index=None,
                           key=f"{form_key}-verdict")
        comment = st.text_area("Comment", placeholder="Сверено с документом", key=f"{form_key}-text")
        if st.form_submit_button("Save decision"):
            chosen = next(item for item in targets if item.finding_id == chosen_id)
            if verdict is None:
                st.error("Pick a decision first.")
            else:
                record_verdicts([chosen], verdict, comment)


def render_detail(finding, tab_key):
    st.markdown(f"### {finding.finding_id}")
    st.markdown(f"**{short_reason(finding)}**")
    st.dataframe(compare_rows(finding), hide_index=True,
                 column_config={"Amount": st.column_config.NumberColumn(format=MONEY)})

    with st.expander(f"Why this case was flagged · {finding.score} points", expanded=False):
        st.caption(f"A score of {rules.REVIEW_THRESHOLD} or more sets the priority for manual review.")
        st.markdown("\n".join(f"- {reason}" for reason in finding.reasons))
    st.caption(f"**User:** `{finding.prepared_by or 'unknown'}`")
    render_comment_form([finding], f"comment-{tab_key}-{finding.finding_id}")
    saved = latest.get(finding.finding_id) or {}
    if saved.get("verdict"):
        st.markdown(f"**Saved decision:** {saved.get('verdict', '')} · "
                    f"{saved.get('reviewer', '')} · {saved.get('timestamp', '')}")
        if saved.get("comment"):
            st.text(saved["comment"])
        if st.button("Delete saved decision", key=f"delete-{tab_key}-{finding.finding_id}"):
            rules.delete_decisions(DECISIONS_PATH, [finding.finding_id])
            st.session_state["flash"] = [
                ("success", f"Deleted the saved decision for {finding.finding_id}.")]
            st.rerun()

    # API only here: opening the page, changing filters or picking another case must not call OpenAI.
    if st.button("Explain this case", key=f"ask-one-{tab_key}-{finding.finding_id}",
                 disabled=not explain_ready()):
        if not api_key:
            st.error("Set OPENAI_API_KEY in Streamlit Secrets or the environment.")
        else:
            try:
                phrases = ai_review.explain_case(
                    finding, ai_columns, api_key, ai_cache, ai_model, ai_language)
                st.session_state.setdefault("case_explanations", {})[finding.finding_id] = phrases
            except Exception as exc:
                st.error(ai_review.friendly_error(exc))

    explained = st.session_state.get("case_explanations", {}).get(finding.finding_id)
    if explained:
        if explained.get("why"):
            st.markdown(explained["why"])
        if explained.get("check"):
            st.markdown(explained["check"])


# ---------------------------------------------------------------- sidebar

st.sidebar.header("Data")
startup_missing = not DEFAULT_SOURCE.exists()
with st.sidebar.expander("Change data source", expanded=startup_missing):
    st.caption("Hackathon_Intercompany_Nokia.xlsx opens on its own. Upload other workbooks to compare them, "
               "or open the training example.")
    uploads = st.file_uploader(
        "Upload other workbooks",
        type=["xlsx", "zip"],
        accept_multiple_files=True,
        key="other-workbooks",
        help="Pick several workbooks, or a zip of them, to compare them in one run.") or []
    upload_sig = tuple((item.name, item.size) for item in uploads)
    if st.button("Open the training example", key="use-training"):
        st.session_state["data_source"] = "training"
        st.session_state["ignored_upload"] = upload_sig
    training_rel = f"test_data/{TRAINING_SOURCE.name}"
    if TRAINING_SOURCE.exists():
        st.caption(f"Training example: {training_rel}")
    else:
        st.caption(f"Training example not found. Expected file: {training_rel}")
    if st.button("Open the Nokia workbook", key="use-bundled"):
        st.session_state["data_source"] = "bundled"
        st.session_state["ignored_upload"] = upload_sig
    if upload_sig and upload_sig != st.session_state.get("ignored_upload"):
        st.session_state["data_source"] = "upload"
    if startup_missing:
        st.warning(f"Expected startup file: data/{DEFAULT_SOURCE.name}")

source_mode = st.session_state.get("data_source", "bundled")
if source_mode == "upload" and not uploads:
    source_mode = "bundled"
source = TRAINING_SOURCE if source_mode == "training" else DEFAULT_SOURCE
if source_mode != "upload" and not source.exists():
    if source_mode == "training":
        stop_for_source(
            f"Training example not found: {TRAINING_SOURCE.name}. Expected file: {training_rel}")
    stop_for_source(
        f"Startup workbook not found: {DEFAULT_SOURCE.name}. "
        f"Expected file: data/{DEFAULT_SOURCE.name}")

try:
    if source_mode == "upload":
        lines, stats, all_findings = load_from_uploads(
            tuple((item.name, item.getvalue()) for item in uploads), CODE_STAMP)
        data_key = "|".join(f"{item.name}:{item.size}" for item in uploads) + f"|{CODE_STAMP}"
    else:
        lines, stats, all_findings = load_from_path(str(source), source.stat().st_mtime, CODE_STAMP)
        data_key = f"{source}:{source.stat().st_mtime}|{CODE_STAMP}"
except (ValueError, KeyError, zipfile.BadZipFile) as exc:
    stop_for_source(f"Could not read the workbooks: {exc}")

st.sidebar.header("Review")
check_scope = st.sidebar.radio(
    "Check scope",
    SCOPE_OPTIONS,
    index=0,
    help="Duplicates & discrepancies keeps same-amount repeats, identical extract rows and "
         "documents that appear in two files. All reconciliation checks also includes open "
         "debit/credit pairs, aged balances and FX valuations without reversal.")
scope_kinds = DEMO_KINDS if check_scope == SCOPE_DUP else rules.KINDS
reviewer = st.sidebar.text_input(
    "Reviewer name",
    help="Written to the decision log. You cannot record a verdict on a finding you prepared.")
groups = sorted({g for f in all_findings for g in f.working_group.split(" + ")
                 if f.kind in scope_kinds})
erps = sorted({f.erp for f in all_findings if f.kind in scope_kinds})
pick_groups = st.sidebar.multiselect("Working group", groups, default=groups,
                                     key=f"groups-{check_scope}")
pick_erps = st.sidebar.multiselect("ERP", erps, default=erps, key=f"erps-{check_scope}")
pick_kinds = st.sidebar.multiselect(
    "Check", list(scope_kinds), default=list(scope_kinds), key=f"kinds-{check_scope}")

st.sidebar.header("AI (optional)")
server_key = openai_key_from_server()
ai_on = st.sidebar.checkbox(
    "Use AI for stage 2",
    value=False,
    help="Only needed for the batch AI job below. Explain this case works with a server key alone.")
typed_key = ""
if server_key:
    st.sidebar.caption("Using OPENAI_API_KEY from Streamlit Secrets or the environment. "
                       "Explain this case does not need a checkbox.")
else:
    typed_key = st.sidebar.text_input(
        "OpenAI API key", type="password",
        help="Kept only in this browser session; never written to disk. "
             "Prefer OPENAI_API_KEY in Streamlit Secrets or the environment.")
api_key = typed_key.strip() or server_key
ai_model = (st.sidebar.text_input("Model", os.environ.get("OPENAI_MODEL", ai_review.DEFAULT_MODEL)).strip()
            or ai_review.DEFAULT_MODEL)
ai_language = st.sidebar.selectbox("AI answer language", ai_review.LANGUAGES)
ai_columns = st.sidebar.multiselect(
    "Columns sent to the AI", list(ai_review.AI_COLUMNS), default=ai_review.DEFAULT_COLUMNS,
    help="Company, partner and user codes are left out by default.")
st.sidebar.caption("Hackathon data: confirm with the mentor before sending it to an external AI.")

ai_cache = ai_review.AiCache(AI_CACHE_PATH)
decisions = rules.read_decisions(DECISIONS_PATH)
latest = rules.latest_verdicts(decisions)

findings = review_export.cases_matching_filters(
    all_findings,
    kinds=[kind for kind in pick_kinds if kind in scope_kinds],
    erps=pick_erps,
    groups=pick_groups,
)
# One check verdict per finding, computed once per page run and used by every table and button.
checks = {f.finding_id: ai_review.decide(f) for f in findings}
stage2 = sorted((f for f in findings if in_stage2(f)), key=review_order)
open_items = [f for f in stage2 if f.finding_id not in latest]
# A cached answer may predate a rule change; its verdict fields always follow the current checks.
ai_answers = {fid: {**answer, **checks[fid]}
              for fid, answer in ai_review.latest_for(ai_cache, list(checks)).items()}

# ---------------------------------------------------------------- investigation queue

CATEGORY_COLORS = {
    "Low": ("#DCFCE7", "#166534"),
    "Medium": ("#FFEDD5", "#C2410C"),
    "High": ("#FEF3C7", "#92400E"),
    "Critical": ("#FEE2E2", "#B91C1C"),
}


def queue_table(items):
    """Short list: priority, who and where, amount, and the two strongest reasons."""
    rows = []
    for item in items:
        line = item.line
        rows.append({
            "Priority": transaction_risk.priority_label(item),
            "Company / account": f"{line['company']} · {line['account']}",
            "Amount / currency": f"{line['amount']:,.2f} {line['currency']}",
            "Reason 1": item.reasons[0],
            "Reason 2": item.reasons[1],
        })
    return rows


def render_transaction(item):
    """Full specification fields, Excel source, and the five component scores."""
    line = item.line
    background, foreground = CATEGORY_COLORS[item.category]
    label = transaction_risk.priority_label(item)
    st.markdown(
        f"<span style='background:{background};color:{foreground};border-radius:999px;"
        f"padding:4px 12px;font-weight:600;'>{label}</span>",
        unsafe_allow_html=True,
    )
    if item.missing_fields:
        st.caption("Confirmed points are shown above. These factors can still raise the score: "
                   + ", ".join(item.missing_fields))
    cases = [finding for finding in all_findings
             if any(row["uid"] == line["uid"] for row in finding.lines)]
    render_comment_form(cases, f"comment-tx-{line['uid']}")
    left, right = st.columns(2)
    ageing = "—" if line.get("ageing_days") is None else f"{line['ageing_days']:g}"
    valuated = "—" if line.get("valuated_amount") is None else f"{line['valuated_amount']:,.2f}"
    left.markdown(
        f"**Risk Score:** {item.score} / 100  \n"
        f"**CoCd:** {line['company']}  \n"
        f"**Account:** {line['account']} {line.get('account_name', '')}  \n"
        f"**Amount:** {line['amount']:,.2f}  \n"
        f"**Currency:** {line['currency'] or '—'}  \n"
        f"**Valuated amount:** {valuated}  \n"
        f"**Ageing:** {ageing}")
    right.markdown(
        f"**User Name:** {line.get('user') or '—'}  \n"
        f"**Reference Key:** {line.get('reference_key') or '—'}  \n"
        f"**Reference:** {line.get('reference') or '—'}  \n"
        f"**Text Description:** {line.get('text') or line.get('header_text') or '—'}  \n"
        f"**Excel file:** {line.get('file') or '—'}  \n"
        f"**Excel sheet:** {line.get('erp') or '—'}  \n"
        f"**Excel row:** {line.get('row') or '—'}")
    st.markdown("**Risk Drivers**")
    for driver in item.drivers:
        st.markdown(f"- {driver}")
    st.markdown("**Score breakdown**")
    st.dataframe([{
        "Component": part.name,
        "Points": f"{part.points} / {part.ceiling}",
        "Source value": part.source,
        "Status": f"Needs more data: {part.missing}" if part.needs_data else "Confirmed",
    } for part in item.parts], hide_index=True)
    st.markdown(f"**Recommended Action:** {item.action}")


def render_investigation(items):
    """Category filter and the priority list. The first row opens until another is chosen."""
    counts = Counter(item.category for item in items)
    incomplete = sum(1 for item in items if not item.complete)
    choice = st.radio("Category", ("All", "Critical", "High", "Medium", "Low"),
                      horizontal=True, key="tx-category")
    shown = items if choice == "All" else [item for item in items if item.category == choice]
    st.caption(
        f"{len(shown):,} postings, highest Transaction Risk Score first. "
        + ", ".join(f"{name} {counts[name]:,}" for name in ("Critical", "High", "Medium", "Low"))
        + f". Needs more data on {incomplete:,} posting(s). "
        f"Amount uses a mean only when at least {transaction_risk.MIN_AMOUNT_SAMPLE} comparable postings exist.")
    if not shown:
        st.info("Nothing matches the current filters.")
        return
    content = hashlib.sha1("|".join(item.line["uid"] for item in shown).encode()).hexdigest()[:10]
    _picked, clicked = selectable_table(queue_table(shown), key=f"tx-{choice}-{content}", height=360)
    choice_key = f"tx-open-{choice}"
    if clicked is not None and clicked < len(shown):
        st.session_state[choice_key] = clicked
    index = st.session_state.get(choice_key, 0)
    if not isinstance(index, int) or index >= len(shown):
        index = 0
    render_transaction(shown[index])
    with st.expander("Criteria the team still needs to confirm"):
        st.caption("These components stay at the confirmed points only. The score is marked incomplete "
                   "where a definition or a field is missing.")
        for question in transaction_risk.TEAM_QUESTIONS:
            st.markdown(f"- {question}")


# ---------------------------------------------------------------- summary

book_name, sheet_list = describe_loaded(stats)
st.title("Reconciliation board")
st.markdown(f"**Active workbook:** {book_name}")
st.markdown(f"**Sheets read:** {sheet_list}")
st.caption("The Nokia workbook opens on its own: data/Hackathon_Intercompany_Nokia.xlsx.")
for level, text in st.session_state.pop("flash", []):
    getattr(st, level)(text)

counts = st.columns(4)
counts[0].metric("Lines checked", f"{len(lines):,}")
counts[1].metric("Potential matches (Stage 1)", f"{len(findings):,}")
counts[2].metric("Reviewer Queue (Stage 2)", f"{len(stage2):,}")
counts[3].metric("Decided", f"{sum(1 for f in stage2 if f.finding_id in latest):,} / {len(stage2):,}")

def record_check_verdicts(targets, answers):
    """Write the check verdict for every row that does not have one yet.

    Unclear rows are left open: writing "unclear" would mark them decided without anyone looking.
    """
    saved, blocked, skipped, left = 0, [], 0, 0
    for finding in targets:
        if latest.get(finding.finding_id, {}).get("verdict"):
            skipped += 1
            continue
        decision = checks[finding.finding_id]
        if decision["suggested_verdict"] == "unclear":
            left += 1
            continue
        if not rules.can_record(finding, reviewer):
            blocked.append(finding.finding_id)
            continue
        comment = answers.get(finding.finding_id, {}).get("reason") or finding.explanation
        rules.append_decision(DECISIONS_PATH, finding, decision["suggested_verdict"],
                              comment, reviewer, decision["assessment"])
        saved += 1
    return saved, blocked, skipped, left


def run_ai_job(action, targets):
    """One button. The chosen action is the only thing that runs."""
    if not targets:
        st.warning("No rows in this selection.")
        return
    wants_summary = action in ("Summary of the whole list", "Summary and scan", "Summary, scan and record")
    wants_scan = action in ("Scan every row", "Summary and scan", "Summary, scan and record")
    wants_record = action in ("Record the check verdict for every row", "Summary, scan and record")
    if (wants_summary or wants_scan) and not ai_settings_ready():
        st.error("Turn on AI in the sidebar and enter the API key.")
        return
    if wants_record and not reviewer.strip():
        st.error("Enter your reviewer name in the sidebar first.")
        return
    progress = st.progress(0.0, text="Starting")
    try:
        if wants_summary:
            summary = ai_review.briefing(targets, api_key, ai_cache, ai_model, ai_language,
                                         columns=ai_columns)
            summary["scope"] = f"{ai_scope} · {len(targets):,} rows"
            st.session_state["briefing"] = summary
            progress.progress(0.08, text="Summary ready")
        if wants_scan:
            def on_progress(done, total):
                fraction = done / total if total else 1
                progress.progress(min(0.95, 0.08 + 0.87 * fraction), text=f"Scanned {done} of {total}")
            ai_review.scan(targets, api_key, ai_cache, ai_model, ai_language,
                           on_progress=on_progress, columns=ai_columns)
            st.session_state.setdefault("flash", []).append(
                ("success", f"Scanned {len(targets):,} row(s). Open a row to read its explanation."))
        if wants_record:
            answers = ai_review.latest_for(ai_cache, [finding.finding_id for finding in targets])
            saved, blocked, skipped, left = record_check_verdicts(targets, answers)
            messages = [("success", f"Recorded {saved} verdict(s). Already had a verdict: {skipped}. "
                                    f"Left for a person (unclear): {left}.")]
            if blocked:
                messages.append(("warning", "Skipped because you prepared them: " + ", ".join(blocked[:12])))
            st.session_state.setdefault("flash", []).extend(messages)
    except Exception as exc:
        # Rows finished before the error are already cached, so a rerun of the job continues from there.
        st.error(f"{ai_review.friendly_error(exc)} Finished rows are saved; press Run again to continue.")
        return
    st.rerun()


VIEWS = (
    "Investigation Queue",
    "Reviewer Queue (Stage 2)",
    "Potential matches (Stage 1)",
    "Risk by account",
    "Decision log",
)
# A keyed control instead of st.tabs: tabs jump back to the first tab when the page reruns
# (ticking a row, saving a decision), and they build every tab on each run.
view = st.segmented_control("View", VIEWS, default=VIEWS[0], key="view", label_visibility="collapsed")
if view is None:   # clicking the selected option again clears it
    view = VIEWS[0]

if view == VIEWS[0]:
    queue_lines = [line for line in lines
                   if line["working_group"] in pick_groups and line["erp"] in pick_erps]
    render_investigation(investigation_queue(queue_lines, f"{data_key}|{TX_STAMP}"))

if view == VIEWS[2]:
    st.caption(f"{len(findings):,} potential matches in the current scope, highest rule score first.")
    render_queue(findings, "all")

if view == VIEWS[1]:
    show = st.radio("Show", ("Not decided yet", "All", "Decided", "AI not asked yet"), horizontal=True,
                    key="needs-review-show")
    shown = {
        "Not decided yet": open_items,
        "All": stage2,
        "Decided": [f for f in stage2 if f.finding_id in latest],
        "AI not asked yet": [f for f in stage2 if f.finding_id not in ai_answers],
    }[show]
    counts = Counter(checks[f.finding_id]["suggested_verdict"] for f in shown)
    st.caption(f"{len(shown):,} shown, {len(open_items):,} of {len(stage2):,} still open. Order: "
               + ", ".join(f"{v} ({counts[v]})" for v in sorted(counts, key=lambda v: VERDICT_ORDER.get(v, 9)))
               + "; within each, highest rule score first.")
    # Show ("Not decided yet" and the other modes) only changes the table.
    # The workbook keeps every queue case in the current data and check filters.
    render_queue(shown, "needs", report_findings=stage2)

if view == VIEWS[3]:
    risk_rows, unusual = risk_tables(lines, all_findings, data_key)
    shown_risk = [r for r in risk_rows if r["Working group"] in pick_groups and r["ERP"] in pick_erps]
    st.caption("Risk score 0-100 per company and account. Weights: "
               + ", ".join(f"{name} {weight}" for name, weight in rules.RISK_WEIGHTS.items())
               + ". Each weight is multiplied by the share of the account's lines with that trait; accounts "
                 "with only a few lines are pulled toward zero. Start the review from the top.")
    st.dataframe(shown_risk, hide_index=True,
                 column_config={"Risk score": st.column_config.ProgressColumn(
                     min_value=0, max_value=100, format="%d")})
    st.markdown("**Lines that do not fit their account's usual profile**")
    st.caption(f"Robust z-score on the size of the amount (median and MAD per company, account and "
               f"currency, at least {rules.MIN_PROFILE_LINES} lines), and document types used on under "
               f"{rules.RARE_TYPE_SHARE:.0%} of the account's lines. Unusual is not wrong; it is where to look.")
    by_uid = {line["uid"]: line for line in lines}
    unusual_rows = []
    for uid, (score, why) in sorted(unusual.items(), key=lambda item: -item[1][0]):
        line = by_uid[uid]
        if line["working_group"] in pick_groups and line["erp"] in pick_erps:
            unusual_rows.append({
                "Anomaly score": score, "Working group": line["working_group"], "ERP": line["erp"],
                "Company": line["company"], "Account": line["account"], "Document": line["doc"],
                "Posting date": line["posting_date"], "Amount": line["amount"], "Curr.": line["currency"],
                "Text": line["text"], "Why": "; ".join(why)})
    st.dataframe(unusual_rows, hide_index=True,
                 column_config={"Amount": st.column_config.NumberColumn(format=MONEY)})

if view == VIEWS[4]:
    st.caption(f"Saved in {DECISIONS_PATH}. Deleting a decision removes its comment from the Excel report.")
    if decisions:
        st.dataframe(decisions, hide_index=True)
        st.download_button("Download decisions.csv", DECISIONS_PATH.read_bytes(),
                           file_name="decisions.csv", mime="text/csv")
        case_ids = list(dict.fromkeys(row["finding_id"] for row in decisions))
        remove_case = st.selectbox("Saved decision to remove", case_ids, key="delete-case")
        remove_one, remove_all = st.columns(2)
        if remove_one.button("Delete this decision", key="delete-one-log"):
            rules.delete_decisions(DECISIONS_PATH, [remove_case])
            st.session_state["flash"] = [
                ("success", f"Deleted the saved decision for {remove_case}.")]
            st.rerun()
        if remove_all.button("Delete all saved decisions", key="delete-all-log"):
            rules.delete_decisions(DECISIONS_PATH)
            st.session_state["flash"] = [("success", "Deleted all saved decisions.")]
            st.rerun()
    else:
        st.caption("No decisions yet.")

money = ai_review.exposure(open_items)
with st.expander("Currency distribution"):
    st.caption("Reviewer Queue findings without a decision yet, summed by currency. Duplicates and open pairs "
               "count the line amount; aged balances and FX valuations count the size of their net balance. "
               "This is what a person still has to check, not an account balance.")
    if money["amount_needing_review"]:
        st.dataframe(
            [{"Currency": currency, "Amount still to check": amount}
             for currency, amount in money["amount_needing_review"].items()],
            hide_index=True,
            column_config={"Amount still to check": st.column_config.NumberColumn(format=MONEY)})
    else:
        st.caption("Nothing left to check in the current filters.")
    verdicts = ", ".join(f"{name}: {count}" for name, count in sorted(money["by_verdict"].items()))
    st.caption("Check decisions: " + (verdicts or "none") + ". The checks set these before any AI call.")

with st.expander("Reconciliation totals"):
    st.caption(f"Check scope: **{check_scope}**. Potential matches list every candidate in that scope. "
               "Reviewer Queue keeps the ones a person really has to check. "
               "The Investigation Queue above is a separate priority score per posting.")
    st.dataframe([{**s, "dropped": s["rows"] - s["used"]} for s in stats], hide_index=True)
    st.caption("Dropped rows have no amount in document currency or no document number (for example a "
               "totals row). FX valuation postings (SAPF100) have no document-currency amount but are kept "
               "for the valuation check only.")
    st.dataframe(rules.summarize(findings), hide_index=True)
    for kind in scope_kinds:
        st.markdown(f"- **{kind}**: {rules.KIND_RULES[kind]}")
    st.markdown(f"- **Reviewer Queue (Stage 2)**: rule score {rules.REVIEW_THRESHOLD} or more, and the check "
                "decision still asks for a person. Each finding lists the points that made up its score.")

with st.expander("AI Assistant"):
    st.caption("Nothing is sent until you press Run. Summary covers the whole selection and asks the model "
               "which large case to open first. Scan writes an explanation for every selected row. "
               "Record saves the confident check decisions into the decision log under your name; "
               "unclear rows stay open for a person. Explain this case on a finding stays a separate button. "
               "Summary and scan send only the columns chosen in the sidebar.")
    job_action, job_scope, job_run = st.columns([2, 2, 1])
    ai_action = job_action.selectbox("What should the AI do", AI_ACTIONS)
    ai_scope = job_scope.selectbox("Which rows", AI_SCOPES)
    job_targets = stage2 if ai_scope == AI_SCOPES[0] else findings
    needs_model = ai_action != "Record the check verdict for every row"
    job_run.caption(f"{len(job_targets):,} rows")
    if job_run.button("Run", disabled=needs_model and not ai_settings_ready()):
        run_ai_job(ai_action, job_targets)
    if needs_model and not ai_settings_ready():
        st.caption("Turn on AI in the sidebar to run a summary or a scan. Recording decisions works without it.")
    briefing = st.session_state.get("briefing")
    if briefing:
        st.info(briefing.get("summary", ""))
        if briefing.get("do_first"):
            st.markdown(f"**Open first:** `{briefing['do_first']}`")
        for theme in briefing.get("themes", []):
            st.markdown(f"**{theme['title']}** — {theme['amount_note']}\n\n"
                        f"{theme['action']}\n\n`{', '.join(theme['finding_ids'])}`")
        st.caption(f"Model: {briefing.get('model', '')}. Made for: {briefing.get('scope', 'earlier selection')}. "
                   "Decisions stay with the checks.")
