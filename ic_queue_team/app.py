"""Transaction Risk Score investigation board (Streamlit UI).

Run:  streamlit run app.py
"""

from __future__ import annotations

import hashlib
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
DEFAULT_SOURCE = APP_DIR / "data" / "Hackathon_Intercompany_Nokia.xlsx"
TRAINING_SOURCE = APP_DIR / "test_data" / "Hackathon_Intercompany_TEST_1000.xlsx"
DECISIONS_PATH = APP_DIR / "decisions.csv"
AI_CACHE_PATH = APP_DIR / "ai_cache.json"
MONEY = "accounting"

st.set_page_config(page_title="Investigation Queue", layout="wide")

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

TX_STAMP = Path(transaction_risk.__file__).stat().st_mtime
CODE_STAMP = Path(rules.__file__).stat().st_mtime

CATEGORY_COLORS = {
    "Low": ("#DCFCE7", "#166534"),
    "Medium": ("#FFEDD5", "#C2410C"),
    "High": ("#FEF3C7", "#92400E"),
    "Critical": ("#FEE2E2", "#B91C1C"),
}


@st.cache_resource(show_spinner="Reading the workbooks...")
def load_from_path(path: str, modified: float, code_stamp: float):
    lines, stats = rules.load_all([(Path(path).name, Path(path))])
    return lines, stats


@st.cache_resource(show_spinner="Reading the uploaded files...")
def load_from_uploads(files: tuple, code_stamp: float):
    return rules.load_all(files)


@st.cache_resource(show_spinner="Scoring every posting...")
def investigation_queue(_lines, cache_key: str):
    return transaction_risk.score_all(_lines)


def describe_loaded(stats):
    files = list(dict.fromkeys(row["file"] for row in stats))
    if len(files) <= 1:
        sheets = list(dict.fromkeys(row["erp"] for row in stats))
    else:
        sheets = [f"{row['file']} / {row['erp']}" for row in stats]
    name = ", ".join(files) if files else "—"
    sheet_list = ", ".join(sheets) if sheets else "none"
    return name, sheet_list


def stop_for_source(message: str):
    st.title("Investigation Queue")
    st.error(message)
    st.caption("Use Change data source in the sidebar to upload other workbooks or open the training example.")
    st.stop()


def openai_key_from_server() -> str:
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


def selectable_table(rows, key, height=None):
    options = {}
    if height is not None:
        options["height"] = height
    event = st.dataframe(
        rows, hide_index=True,
        column_config={
            "Amount": st.column_config.NumberColumn(format=MONEY),
            "Valuated amount": st.column_config.NumberColumn(format=MONEY),
            "Score": st.column_config.NumberColumn(format="%d"),
        },
        on_select="rerun", selection_mode="multi-row", key=key, **options,
    )
    picked = list(event.selection.rows) if event is not None else []
    previous = st.session_state.get(f"{key}-previous", [])
    st.session_state[f"{key}-previous"] = picked
    added = [i for i in picked if i not in previous]
    return picked, (added[-1] if added else None)


def queue_table(items, latest):
    """Excel-style source columns first; score and decision stay at the edges."""
    rows = []
    for item in items:
        line = item.line
        uid = line["uid"]
        saved = latest.get(uid) or {}
        rows.append({
            "Score": item.score,
            "Category": item.category,
            "Sheet": line.get("erp") or "",
            "Excel row": line.get("row"),
            "CoCd": line.get("company") or "",
            "Account": line.get("account") or "",
            "Description": line.get("account_name") or "",
            "DocumentNo": line.get("doc") or "",
            "Year": line.get("year") or "",
            "Period": line.get("period") or "",
            "Amount": line.get("amount"),
            "Curr.": line.get("currency") or "",
            "Pstng Date": line.get("posting_date") or "",
            "Text": line.get("text") or "",
            "Doc.Header Text": line.get("header_text") or "",
            "Reference": line.get("reference") or "",
            "Reference Key": line.get("reference_key") or "",
            "Assignment": line.get("assignment") or "",
            "User Name": line.get("user") or "",
            "Ageing(No of days)": line.get("ageing_days"),
            "Valuated amount": line.get("valuated_amount"),
            "Reversal": line.get("reversal") or "",
            "Clearing doc": line.get("clearing_doc") or "",
            "Decision": saved.get("verdict", ""),
        })
    return rows


def why_human_review(item) -> list[str]:
    """Plain-language bullets: which score parts pushed this posting up."""
    bullets = []
    for part in item.parts:
        if part.points > 0:
            bullets.append(f"**{part.name}** (+{part.points}/{part.ceiling}): {part.source}")
        elif part.needs_data:
            bullets.append(f"**{part.name}**: still needs {part.missing} (0 points so far)")
    if item.score >= review_export.ATTENTION_SCORE:
        bullets.insert(
            0,
            f"**Priority {item.category} · {item.score}/100** — Medium or higher, so a person "
            f"should look at this posting.")
    else:
        bullets.insert(0, f"**Priority {item.category} · {item.score}/100** — below the attention threshold.")
    return bullets


def save_decision(item, verdict, comment):
    if not reviewer.strip():
        st.error("Enter your reviewer name in the sidebar first.")
        return
    line = item.line
    if not rules.can_record_line(line, reviewer):
        st.session_state["flash"] = [
            ("warning", f"Segregation of duties: you posted {line['uid']}, so the decision was not saved.")]
        st.rerun()
        return
    rules.append_line_decision(
        DECISIONS_PATH, line, verdict, comment, reviewer, risk_score=item.score)
    st.session_state["flash"] = [("success", f"Saved '{verdict}' for {line['uid']}.")]
    st.rerun()


def render_transaction(item, latest):
    line = item.line
    background, foreground = CATEGORY_COLORS[item.category]
    label = transaction_risk.priority_label(item)
    st.markdown(
        f"<span style='background:{background};color:{foreground};border-radius:999px;"
        f"padding:4px 12px;font-weight:600;'>{label}</span>",
        unsafe_allow_html=True,
    )

    st.markdown("### Why this posting is in the queue")
    for bullet in why_human_review(item):
        st.markdown(f"- {bullet}")
    st.markdown(f"**Recommended action:** {item.action}")

    with st.expander("Score breakdown", expanded=False):
        st.dataframe([{
            "Component": part.name,
            "Points": f"{part.points} / {part.ceiling}",
            "What was used": part.source,
            "Status": f"Needs more data: {part.missing}" if part.needs_data else "Confirmed",
        } for part in item.parts], hide_index=True)

    st.markdown("### Source row (as in Excel)")
    st.dataframe([{
        "Sheet": line.get("erp") or "",
        "Excel row": line.get("row"),
        "CoCd": line.get("company") or "",
        "Account": line.get("account") or "",
        "Description": line.get("account_name") or "",
        "DocumentNo": line.get("doc") or "",
        "Year": line.get("year") or "",
        "Period": line.get("period") or "",
        "Amount": line.get("amount"),
        "Curr.": line.get("currency") or "",
        "Pstng Date": line.get("posting_date") or "",
        "Text": line.get("text") or "",
        "Doc.Header Text": line.get("header_text") or "",
        "Reference": line.get("reference") or "",
        "Reference Key": line.get("reference_key") or "",
        "Assignment": line.get("assignment") or "",
        "User Name": line.get("user") or "",
        "Ageing(No of days)": line.get("ageing_days"),
        "Valuated amount": line.get("valuated_amount"),
        "Reversal": line.get("reversal") or "",
        "Clearing doc": line.get("clearing_doc") or "",
        "Working group": line.get("working_group") or "",
        "File": line.get("file") or "",
    }], hide_index=True, column_config={
        "Amount": st.column_config.NumberColumn(format=MONEY),
        "Valuated amount": st.column_config.NumberColumn(format=MONEY),
    })

    explain_col, _ = st.columns([2, 3])
    if explain_col.button("Explain why a person should check this",
                          key=f"ask-one-{line['uid']}",
                          disabled=not explain_ready()):
        if not api_key:
            st.error("Set OPENAI_API_KEY in Streamlit Secrets or the environment.")
        else:
            try:
                phrases = ai_review.explain_posting(
                    item, ai_columns, api_key, ai_cache, ai_model, ai_language)
                st.session_state.setdefault("case_explanations", {})[line["uid"]] = phrases
            except Exception as exc:
                st.error(ai_review.friendly_error(exc))

    explained = st.session_state.get("case_explanations", {}).get(line["uid"])
    if explained:
        st.info(explained.get("why") or "")
        if explained.get("check"):
            st.markdown(f"**What to check:** {explained['check']}")
    elif not explain_ready():
        st.caption("Set an OpenAI API key in the sidebar to get an AI explanation for this posting.")

    st.markdown("### Comment")
    st.caption("Your name is Reviewer name on the left. The decision is stored on this Excel row.")
    with st.form(key=f"comment-{line['uid']}"):
        verdict = st.radio("Decision", rules.VERDICTS, horizontal=True, index=None,
                           key=f"verdict-{line['uid']}")
        comment = st.text_area("Comment", placeholder="Checked against supporting document",
                               key=f"text-{line['uid']}")
        if st.form_submit_button("Save decision"):
            if verdict is None:
                st.error("Pick a decision first.")
            else:
                save_decision(item, verdict, comment)

    saved = latest.get(line["uid"]) or {}
    if saved.get("verdict"):
        st.markdown(f"**Saved decision:** {saved.get('verdict', '')} · "
                    f"{saved.get('reviewer', '')} · {saved.get('timestamp', '')}")
        if saved.get("comment"):
            st.text(saved["comment"])
        if st.button("Delete saved decision", key=f"delete-{line['uid']}"):
            rules.delete_decisions(DECISIONS_PATH, [line["uid"]])
            st.session_state["flash"] = [
                ("success", f"Deleted the saved decision for {line['uid']}.")]
            st.rerun()


def render_queue_ai(shown):
    """Ask the model about the filtered table currently on screen."""
    st.markdown("### Ask AI about this table")
    st.caption("Uses the filtered rows above (highest scores first, up to 20 in the sample). "
               "Nothing is sent until you press a button.")
    question = st.text_area(
        "Your question",
        placeholder="Which Critical postings should we open first this week, and why?",
        key="queue-ai-question",
        height=80,
    )
    ask, summarize = st.columns(2)
    ask_clicked = ask.button("Ask about this table", disabled=not explain_ready(),
                             key="queue-ai-ask")
    sum_clicked = summarize.button("Summarize this table", disabled=not explain_ready(),
                                   key="queue-ai-sum")
    if not explain_ready():
        st.caption("Set an OpenAI API key in the sidebar to ask about the table.")
        return
    prompt = question.strip()
    if sum_clicked and not prompt:
        prompt = ("Summarize this Investigation Queue for a controller: how many rows by category, "
                  "which currencies and accounts look most urgent, and what to do first.")
    if ask_clicked or sum_clicked:
        if not prompt:
            st.error("Write a question first, or press Summarize this table.")
        else:
            try:
                result = ai_review.ask_about_queue(
                    shown, prompt, api_key, ai_cache, ai_model, ai_language,
                    columns=ai_columns)
                st.session_state["queue_ai_answer"] = result
            except Exception as exc:
                st.error(ai_review.friendly_error(exc))
    answer = st.session_state.get("queue_ai_answer")
    if answer:
        st.info(answer.get("answer") or "")
        st.caption(f"Model: {answer.get('model', '')}. Based on {answer.get('rows', 0):,} filtered row(s).")


def render_investigation(items, latest):
    counts = Counter(item.category for item in items)
    incomplete = sum(1 for item in items if not item.complete)
    attention = [item for item in items if item.score >= review_export.ATTENTION_SCORE]
    open_attention = [item for item in attention if item.line["uid"] not in latest]

    toolbar = st.columns([5, 2], vertical_alignment="center")
    toolbar[0].caption(
        "Table shows the Excel columns. Tick a row to open it below — there you see why it was "
        "flagged, can ask the AI, and save a comment.")

    def build_review_workbook():
        return review_export.to_xlsx(review_export.report_rows(attention, latest))

    toolbar[1].download_button(
        review_export.BUTTON_LABEL,
        data=build_review_workbook,
        file_name=review_export.XLSX_NAME,
        mime=review_export.XLSX_MIME,
        help="Exports Medium+ postings in the current filters, with saved decisions. "
             "Downloaded at is the current time in Hungary.",
        key="review-xlsx-queue",
    )

    choice = st.radio("Category", ("All", "Critical", "High", "Medium", "Low"),
                      horizontal=True, key="tx-category")
    show_mode = st.radio("Show", ("All", "Needs attention", "Not decided yet", "Decided"),
                         horizontal=True, key="tx-show")
    shown = items if choice == "All" else [item for item in items if item.category == choice]
    if show_mode == "Needs attention":
        shown = [item for item in shown if item.score >= review_export.ATTENTION_SCORE]
    elif show_mode == "Not decided yet":
        shown = [item for item in shown if item.line["uid"] not in latest]
    elif show_mode == "Decided":
        shown = [item for item in shown if item.line["uid"] in latest]

    st.markdown(
        f"**{len(shown):,}** postings in this view · "
        f"Critical **{counts['Critical']:,}** · High **{counts['High']:,}** · "
        f"Medium **{counts['Medium']:,}** · Low **{counts['Low']:,}**  \n"
        f"Needs attention still open: **{len(open_attention):,}** of **{len(attention):,}** · "
        f"Incomplete score data: **{incomplete:,}**")
    if not shown:
        st.info("Nothing matches the current filters.")
        return

    content = hashlib.sha1("|".join(item.line["uid"] for item in shown).encode()).hexdigest()[:10]
    _picked, clicked = selectable_table(
        queue_table(shown, latest), key=f"tx-{choice}-{show_mode}-{content}", height=420)
    choice_key = f"tx-open-{choice}-{show_mode}"
    if clicked is not None and clicked < len(shown):
        st.session_state[choice_key] = clicked
    index = st.session_state.get(choice_key, 0)
    if not isinstance(index, int) or index >= len(shown):
        index = 0
    st.divider()
    render_transaction(shown[index], latest)
    st.divider()
    render_queue_ai(shown)

    with st.expander("Criteria the team still needs to confirm"):
        for question in transaction_risk.TEAM_QUESTIONS:
            st.markdown(f"- {question}")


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
        lines, stats = load_from_uploads(
            tuple((item.name, item.getvalue()) for item in uploads), CODE_STAMP)
        data_key = "|".join(f"{item.name}:{item.size}" for item in uploads) + f"|{CODE_STAMP}"
    else:
        lines, stats = load_from_path(str(source), source.stat().st_mtime, CODE_STAMP)
        data_key = f"{source}:{source.stat().st_mtime}|{CODE_STAMP}"
except (ValueError, KeyError, zipfile.BadZipFile) as exc:
    stop_for_source(f"Could not read the workbooks: {exc}")

st.sidebar.header("Review")
reviewer = st.sidebar.text_input(
    "Reviewer name",
    help="Written to the decision log. You cannot record a verdict on a posting you created.")
groups = sorted({line["working_group"] for line in lines if line.get("working_group")})
erps = sorted({line["erp"] for line in lines if line.get("erp")})
pick_groups = st.sidebar.multiselect("Working group", groups, default=groups)
pick_erps = st.sidebar.multiselect("ERP", erps, default=erps)

st.sidebar.header("AI (optional)")
server_key = openai_key_from_server()
typed_key = ""
if server_key:
    st.sidebar.caption("Using OPENAI_API_KEY from Streamlit Secrets or the environment.")
else:
    typed_key = st.sidebar.text_input(
        "OpenAI API key", type="password",
        help="Kept only in this browser session. Prefer OPENAI_API_KEY in Streamlit Secrets.")
api_key = typed_key.strip() or server_key
ai_model = (st.sidebar.text_input("Model", os.environ.get("OPENAI_MODEL", ai_review.DEFAULT_MODEL)).strip()
            or ai_review.DEFAULT_MODEL)
ai_language = "English"
ai_columns = st.sidebar.multiselect(
    "Columns sent to the AI", list(ai_review.AI_COLUMNS), default=ai_review.DEFAULT_COLUMNS,
    help="Company, partner and user codes are left out by default.")
st.sidebar.caption("AI answers in English. Hackathon data: confirm with the mentor before sending it "
                   "to an external AI.")


def explain_ready() -> bool:
    return bool(api_key and ai_columns)


ai_cache = ai_review.AiCache(AI_CACHE_PATH)
decisions = rules.read_decisions(DECISIONS_PATH)
latest = rules.latest_verdicts(decisions)

queue_lines = [line for line in lines
               if line["working_group"] in pick_groups and line["erp"] in pick_erps]
tx_items = investigation_queue(queue_lines, f"{data_key}|{TX_STAMP}")
attention_count = sum(1 for item in tx_items if item.score >= review_export.ATTENTION_SCORE)
decided_attention = sum(
    1 for item in tx_items
    if item.score >= review_export.ATTENTION_SCORE and item.line["uid"] in latest)
by_category = Counter(item.category for item in tx_items)

# ---------------------------------------------------------------- page

book_name, sheet_list = describe_loaded(stats)
st.title("Investigation Queue")
st.markdown(f"**Active workbook:** {book_name}")
st.markdown(f"**Sheets read:** {sheet_list}")
st.caption("One Transaction Risk Score per Excel posting. Open a row to see why it needs a person.")
for level, text in st.session_state.pop("flash", []):
    getattr(st, level)(text)

counts = st.columns(4)
counts[0].metric("Lines scored", f"{len(tx_items):,}")
counts[1].metric("Needs attention (30+)", f"{attention_count:,}")
counts[2].metric("Critical / High",
                  f"{by_category['Critical'] + by_category['High']:,}")
counts[3].metric("Decided (attention)", f"{decided_attention:,} / {attention_count:,}")

VIEWS = ("Investigation Queue", "Decision log")
view = st.segmented_control("View", VIEWS, default=VIEWS[0], key="view", label_visibility="collapsed")
if view is None:
    view = VIEWS[0]

if view == VIEWS[0]:
    render_investigation(tx_items, latest)

if view == VIEWS[1]:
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

with st.expander("Workbook totals"):
    st.caption("Rows read from each sheet. Dropped rows have no amount in document currency "
               "or no document number (for example a totals row).")
    st.dataframe([{**s, "dropped": s["rows"] - s["used"]} for s in stats], hide_index=True)
    st.markdown(
        "- **Transaction Risk Score** = Ageing (0–40) + Amount (0–25) + Manual (0–15) "
        "+ Repetition (0–10) + FX (0–10).\n"
        "- **Needs attention** = score ≥ 30 (Medium / High / Critical).\n"
        "- Comments and decisions are stored per posting uid.")
