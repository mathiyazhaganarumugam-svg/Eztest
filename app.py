import streamlit as st
from docx import Document
import pandas as pd
import io
import re
import html
import zipfile
from difflib import SequenceMatcher, ndiff
from openpyxl.styles import Font, PatternFill, Alignment

st.set_page_config(page_title="EZTest Full QA Validator", layout="wide")
st.title("EZTest: DOCX vs ZIP/TP4 Complete Content QA Validator")

st.write(
    "Input `.docx` file matrum Output `.zip` (or `.tp4`) file upload pannunga. "
    "Question, Options, Answer, Feedback content-la **missing/additional content & space** check panni, "
    "ella MCQ questions-kum **`order` value=`\"scrambled\"`** compulsory irukka nu validate panni Excel Report tharum."
)

col1, col2 = st.columns(2)
with col1:
    docx_file = st.file_uploader("Upload Input DOCX File", type=["docx"])
with col2:
    output_file = st.file_uploader("Upload Output ZIP / TP4 File", type=["zip", "tp4", "xml", "txt"])

match_threshold = st.slider(
    "Question Matching Sensitivity (Similarity Threshold)",
    min_value=0.45,
    max_value=0.95,
    value=0.65,
    step=0.05,
    help="Question text konjam edit aagiyirunthalum match aaga 0.65 best."
)


# ----------------------------
# Extract TP4 from ZIP or Direct Upload
# ----------------------------
def read_output_tp4_bytes(uploaded_file):
    file_name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.read()

    if file_name.endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            tp4_entries = [name for name in zf.namelist() if name.lower().endswith(".tp4")]
            if not tp4_entries:
                raise ValueError(f"ZIP file-la entha .tp4 file-um kidaikkala. Found files: {zf.namelist()}")
            chosen_entry = tp4_entries[0]
            return zf.read(chosen_entry), chosen_entry

    return raw_bytes, uploaded_file.name


# ----------------------------
# Text Cleaning & Diff Helpers
# ----------------------------
def clean_html_to_text(s: str) -> str:
    if not s:
        return ""
    s = html.unescape(s)
    s = s.replace("\xa0", " ")
    s = re.sub(r"<br\s*/?>", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"</?(?:p|strong|em|b|i|u|span|div)[^>]*>", "", s, flags=re.IGNORECASE)
    return s.strip("\r\n")


def normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def normalize_for_match(s: str) -> str:
    s = normalize_ws(clean_html_to_text(s)).lower()
    s = re.sub(r"[^a-z0-9\s]", "", s)
    return normalize_ws(s)


def find_diff_summary(expected: str, actual: str, max_len: int = 180) -> str:
    e_words = expected.split()
    a_words = actual.split()
    missing = []
    extra = []
    for token in ndiff(e_words, a_words):
        if token.startswith("- "):
            missing.append(token[2:])
        elif token.startswith("+ "):
            extra.append(token[2:])
    parts = []
    if missing:
        parts.append(f"Missing: '{' '.join(missing)[:max_len]}'")
    if extra:
        parts.append(f"Additional: '{' '.join(extra)[:max_len]}'")
    return " | ".join(parts) if parts else "Text mismatch (check punctuation/casing)."


def compare_field(q_id: str, tp4_id: str, field_name: str, expected: str, actual: str):
    exp = (expected or "").replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
    act = (actual or "").replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")

    exp_s = exp.strip("\n")
    act_s = act.strip("\n")

    if exp_s == act_s:
        return None

    exp_norm = normalize_ws(exp_s)
    act_norm = normalize_ws(act_s)

    if exp_norm and not act_norm:
        return {
            "DOCX Q#": q_id,
            "TP4 ID": tp4_id,
            "Field": field_name,
            "Issue Type": "Missing Content",
            "Severity": "ERROR",
            "Details": "TP4-la intha content complete-ah missing.",
            "DOCX Content": exp_norm[:300],
            "TP4 Content": ""
        }
    if not exp_norm and act_norm:
        return {
            "DOCX Q#": q_id,
            "TP4 ID": tp4_id,
            "Field": field_name,
            "Issue Type": "Additional Content",
            "Severity": "WARNING",
            "Details": "DOCX-la illatha extra content TP4-la irukku.",
            "DOCX Content": "",
            "TP4 Content": act_norm[:300]
        }

    if exp_norm == act_norm:
        if len(act_s) > len(exp_s):
            issue_type = "Additional Space"
            detail = f"Extra space / newline in TP4 (DOCX len={len(exp_s)}, TP4 len={len(act_s)})."
        elif len(act_s) < len(exp_s):
            issue_type = "Missing Space"
            detail = f"Missing space / newline in TP4 (DOCX len={len(exp_s)}, TP4 len={len(act_s)})."
        else:
            issue_type = "Space / Linebreak Difference"
            detail = "Space or newline formatting difference between DOCX and TP4."
        return {
            "DOCX Q#": q_id,
            "TP4 ID": tp4_id,
            "Field": field_name,
            "Issue Type": issue_type,
            "Severity": "WARNING",
            "Details": detail,
            "DOCX Content": repr(exp_s[:200]),
            "TP4 Content": repr(act_s[:200])
        }

    diff_msg = find_diff_summary(exp_norm, act_norm)
    return {
        "DOCX Q#": q_id,
        "TP4 ID": tp4_id,
        "Field": field_name,
        "Issue Type": "Content Mismatch",
        "Severity": "ERROR",
        "Details": diff_msg,
        "DOCX Content": exp_norm[:300],
        "TP4 Content": act_norm[:300]
    }


# ----------------------------
# Excel Report Builder Helper
# ----------------------------
def style_excel_sheet(ws):
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 55)


def build_excel_report(df_summary: pd.DataFrame, df_issues: pd.DataFrame = None) -> bytes:
    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        df_summary.to_excel(writer, index=False, sheet_name="Summary")
        style_excel_sheet(writer.sheets["Summary"])
        if df_issues is not None and not df_issues.empty:
            df_issues.to_excel(writer, index=False, sheet_name="Detailed Issues")
            style_excel_sheet(writer.sheets["Detailed Issues"])
    return excel_buffer.getvalue()


# ----------------------------
# DOCX Parser
# ----------------------------
def split_question_and_options(cell_text: str):
    text = (cell_text or "").replace("\r\n", "\n").replace("\r", "\n").strip("\n")
    pattern = re.compile(r"(?:^|\n)\s*([A-E])[\.\)]\s+", flags=re.MULTILINE)
    matches = list(pattern.finditer(text))
    if not matches:
        return text, {}

    stem = text[:matches[0].start()].strip("\n")
    options = {}
    for i, m in enumerate(matches):
        label = m.group(1).upper()
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        options[label] = text[start:end].strip("\n")
    return stem, options


def parse_docx(file):
    doc = Document(file)
    questions = []
    for t_idx, table in enumerate(doc.tables, start=1):
        if len(table.rows) < 2:
            continue
        headers = [normalize_ws(c.text).lower() for c in table.rows[0].cells]
        num_cols = len(headers)

        is_mcq_table = any("option" in h for h in headers) or num_cols >= 5

        for row in table.rows[1:]:
            cells = [c.text for c in row.cells]
            if not any(normalize_ws(c) for c in cells):
                continue

            q_num = normalize_ws(cells[0]) if len(cells) > 0 else ""
            raw_q = cells[1] if len(cells) > 1 else ""
            ref = cells[2] if len(cells) > 2 else ""
            ans = cells[3] if len(cells) > 3 else ""
            feedback = cells[4] if len(cells) > 4 else ""

            stem, options = split_question_and_options(raw_q)
            q_type = "MCQ/TF" if (options or is_mcq_table) else "Essay/SA"

            questions.append({
                "table_index": t_idx,
                "q_num": q_num,
                "type": q_type,
                "question": stem,
                "options": options,
                "reference": ref,
                "ans": ans.strip(),
                "feedback": feedback.strip()
            })
    return questions


# ----------------------------
# TP4 Parser (EZTest Format)
# ----------------------------
def parse_tp4(file_bytes: bytes):
    raw = file_bytes.decode("latin-1", errors="ignore")
    blocks = re.split(r"(<\?xml[^>]*\?>\s*<questionProperties>.*?</questionProperties>)", raw, flags=re.DOTALL)

    records = []
    for i in range(0, len(blocks) - 1, 2):
        body = blocks[i]
        props_xml = blocks[i + 1]

        tb_matches = list(re.finditer(r"TB\s*\d{2}-\d+", body))
        if not tb_matches:
            continue
        tb_match = tb_matches[-1]
        tb_id = tb_match.group(0)

        pre_slice = body[max(0, tb_match.start() - 1200):tb_match.start()]
        post_slice = body[tb_match.end():]

        stem_matches = re.findall(r"<p>(.*)</p>", pre_slice, flags=re.IGNORECASE | re.DOTALL)
        stem_raw = stem_matches[-1] if stem_matches else ""
        stem_clean = clean_html_to_text(stem_raw)

        fb_m = re.search(
            r'<property\s+name="commonFeedback"\s+type="string"\s+value="([^"]*)"',
            props_xml
        )
        feedback_clean = clean_html_to_text(fb_m.group(1)) if fb_m else ""

        # Extract order property (for MCQ scrambled check)
        order_m = re.search(
            r'<property\s+name="order"\s+type="string"\s+value="([^"]*)"',
            props_xml
        )
        order_value = order_m.group(1).strip() if order_m else None

        p_options = re.findall(r"<p>(.*?)</p>", post_slice, flags=re.IGNORECASE | re.DOTALL)
        flag_match = re.search(r"(\b[01]\b(?:\s+\b[01]\b){1,4})", post_slice)

        ans_letter = ""
        essay_ans = ""
        options_list = []

        is_essay = 'name="fieldWidth"' in props_xml
        # True/False questions have followupTag / includeNotApplicable and no layout="vertical"
        is_tf = 'name="includeNotApplicable"' in props_xml and 'name="layout"' not in props_xml
        is_mcq = (not is_essay) and (not is_tf) and ('name="layout"' in props_xml or len(p_options) >= 3)

        if is_essay:
            if p_options:
                essay_ans = clean_html_to_text(p_options[0])
        else:
            options_list = [clean_html_to_text(opt) for opt in p_options[:5]]
            if flag_match:
                bits = flag_match.group(1).split()
                if "1" in bits:
                    idx = bits.index("1")
                    letters = ["A", "B", "C", "D", "E"]
                    if idx < len(letters):
                        ans_letter = letters[idx]

        records.append({
            "tp4_id": tb_id,
            "question": stem_clean,
            "options": options_list,
            "ans_letter": ans_letter,
            "essay_ans": essay_ans,
            "feedback": feedback_clean,
            "order_value": order_value,
            "is_essay": is_essay,
            "is_tf": is_tf,
            "is_mcq": is_mcq
        })

    return records


def match_docx_to_tp4(docx_q, tp4_records, threshold=0.65):
    target = normalize_for_match(docx_q["question"])
    best_rec = None
    best_score = 0.0
    for rec in tp4_records:
        cand = normalize_for_match(rec["question"])
        if not cand or not target:
            continue
        score = SequenceMatcher(None, target, cand).ratio()
        if score > best_score:
            best_score = score
            best_rec = rec
    if best_score >= threshold:
        return best_rec, best_score
    return None, best_score


# ----------------------------
# Main UI Logic
# ----------------------------
if docx_file and output_file:
    if st.button("Run Complete QA Check", type="primary"):
        try:
            docx_questions = parse_docx(docx_file)
            tp4_bytes, extracted_name = read_output_tp4_bytes(output_file)
            st.info(f"Checking extracted TP4 file: `{extracted_name}`")

            tp4_records = parse_tp4(tp4_bytes)

            issues = []
            matched_count = 0

            # 1. Validate EVERY MCQ in TP4 for compulsory order="scrambled"
            mcq_total = 0
            mcq_scrambled_issues = 0
            for rec in tp4_records:
                if rec["is_mcq"]:
                    mcq_total += 1
                    ov = rec["order_value"]
                    if ov is None:
                        mcq_scrambled_issues += 1
                        issues.append({
                            "DOCX Q#": "-",
                            "TP4 ID": rec["tp4_id"],
                            "Field": "Order Property (MCQ)",
                            "Issue Type": "Missing Scrambled Setting",
                            "Severity": "ERROR",
                            "Details": 'TP4 MCQ question-la <property name="order" value="scrambled" /> tag missing.',
                            "DOCX Content": 'Expected: value="scrambled"',
                            "TP4 Content": "Property 'order' NOT FOUND"
                        })
                    elif ov.lower() != "scrambled":
                        mcq_scrambled_issues += 1
                        issues.append({
                            "DOCX Q#": "-",
                            "TP4 ID": rec["tp4_id"],
                            "Field": "Order Property (MCQ)",
                            "Issue Type": "Order Mismatch (Not Scrambled)",
                            "Severity": "ERROR",
                            "Details": f'MCQ order value must be "scrambled", aana TP4-la value="{ov}" nu irukku.',
                            "DOCX Content": 'Expected: value="scrambled"',
                            "TP4 Content": f'Found: value="{ov}"'
                        })

            # 2. Compare DOCX Questions vs TP4 Content
            for dq in docx_questions:
                q_id = dq["q_num"]
                rec, score = match_docx_to_tp4(dq, tp4_records, threshold=match_threshold)

                if not rec:
                    issues.append({
                        "DOCX Q#": q_id,
                        "TP4 ID": "NOT FOUND",
                        "Field": "Question",
                        "Issue Type": "Missing Question in TP4",
                        "Severity": "ERROR",
                        "Details": f"Closest match similarity: {score:.2f} (threshold: {match_threshold})",
                        "DOCX Content": normalize_ws(dq["question"])[:300],
                        "TP4 Content": ""
                    })
                    continue

                matched_count += 1
                tp4_id = rec["tp4_id"]

                # Question Content
                q_issue = compare_field(q_id, tp4_id, "Question", dq["question"], rec["question"])
                if q_issue:
                    issues.append(q_issue)

                # Options & Answer Content
                if dq["type"] == "MCQ/TF":
                    for idx, (label, opt_text) in enumerate(dq["options"].items()):
                        tp4_opt = rec["options"][idx] if idx < len(rec["options"]) else ""
                        opt_issue = compare_field(q_id, tp4_id, f"Option {label}", opt_text, tp4_opt)
                        if opt_issue:
                            issues.append(opt_issue)

                    if len(rec["options"]) > len(dq["options"]) and dq["options"]:
                        issues.append({
                            "DOCX Q#": q_id,
                            "TP4 ID": tp4_id,
                            "Field": "Options",
                            "Issue Type": "Additional Content",
                            "Severity": "WARNING",
                            "Details": f"TP4-la {len(rec['options'])} options irukku, DOCX-la {len(dq['options'])} options irukku.",
                            "DOCX Content": str(list(dq["options"].values()))[:200],
                            "TP4 Content": str(rec["options"])[:200]
                        })

                    ans_issue = compare_field(q_id, tp4_id, "Answer", dq["ans"].upper(), rec["ans_letter"].upper())
                    if ans_issue:
                        issues.append(ans_issue)
                else:
                    ea_issue = compare_field(q_id, tp4_id, "Answer (Essay/SA)", dq["ans"], rec["essay_ans"])
                    if ea_issue:
                        issues.append(ea_issue)

                # Feedback Content
                fb_issue = compare_field(q_id, tp4_id, "Feedback", dq["feedback"], rec["feedback"])
                if fb_issue:
                    issues.append(fb_issue)

            st.subheader("QA Summary")
            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("DOCX Questions", len(docx_questions))
            c2.metric("TP4 Matched", matched_count)
            c3.metric("TP4 MCQ Checked", mcq_total)
            c4.metric("Scrambled Issues", mcq_scrambled_issues)
            c5.metric("Total Issues Found", len(issues))

            if not issues:
                st.success('Super! Ella Question, Option, Answer, Feedback content matrum MCQ value="scrambled" exact-ah match aaguthu!')
                pass_summary = pd.DataFrame([{
                    "Status": "PASS",
                    "Extracted File": extracted_name,
                    "DOCX Questions": len(docx_questions),
                    "Matched Questions": matched_count,
                    "TP4 MCQ Checked": mcq_total,
                    "Scrambled Issues": 0,
                    "Total Issues": 0,
                    "Message": 'No issues found. All content matches and all MCQs have value="scrambled".'
                }])
                excel_bytes = build_excel_report(pass_summary)
                st.download_button(
                    label="Download QA Pass Report (Excel)",
                    data=excel_bytes,
                    file_name="eztest_qa_pass_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                df_issues = pd.DataFrame(issues)
                st.error(f"Total {len(issues)} issue(s) kandupidikkappattathu!")
                st.dataframe(df_issues, use_container_width=True)

                df_summary = (
                    df_issues.groupby(["Field", "Issue Type", "Severity"])
                    .size()
                    .reset_index(name="Count")
                )

                excel_bytes = build_excel_report(df_summary, df_issues)
                st.download_button(
                    label="Download Detailed Error Report (Excel)",
                    data=excel_bytes,
                    file_name="eztest_qa_error_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with st.expander("View Parsed DOCX Questions (Debug)"):
                st.json(docx_questions[:5])

        except Exception as e:
            st.error(f"Error processing files: {e}")
