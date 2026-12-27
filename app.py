import streamlit as st
from docx import Document
import xml.etree.ElementTree as ET
import pandas as pd
import io
import re

st.set_page_config(page_title="EZTest Table Header Checker", layout="wide")
st.title("EZTest: DOCX Table Header vs XML Validator")

# Screenshot-la irukka expected headers
DEFAULT_HEADERS = ["Q#", "Question & Answer Options", "Reference", "Ans", "Feedback"]

st.write("Input `.docx` table-la irukka header row matrum Output `.xml` file-a compare panni Excel Error Report edukkalam.")

expected_input = st.text_input(
    "Expected Table Headers (comma separated):",
    value=", ".join(DEFAULT_HEADERS)
)
expected_headers = [h.strip() for h in expected_input.split(",") if h.strip()]

col1, col2 = st.columns(2)
with col1:
    docx_file = st.file_uploader("Upload Input DOCX File", type=["docx"])
with col2:
    xml_file = st.file_uploader("Upload Output XML File", type=["xml"])


def normalize_text(text):
    """Extra spaces/newlines remove panni clean-a compare panna help pannum."""
    return re.sub(r"\s+", " ", text or "").strip()


def extract_docx_table_headers(file):
    doc = Document(file)
    all_table_headers = []
    for t_idx, table in enumerate(doc.tables, start=1):
        if len(table.rows) > 0:
            row_cells = [normalize_text(cell.text) for cell in table.rows[0].cells]
            all_table_headers.append({
                "table_index": t_idx,
                "headers": row_cells
            })
    return all_table_headers


def check_xml_for_headers(xml_bytes, headers_to_check):
    """XML-la header text (case-insensitive) irukka illa tag name-la irukka nu check pannum."""
    xml_text = xml_bytes.decode("utf-8", errors="ignore")
    norm_xml_text = normalize_text(xml_text).lower()

    tree = ET.ElementTree(ET.fromstring(xml_bytes))
    root = tree.getroot()

    xml_tags = set()
    xml_values = set()
    for elem in root.iter():
        clean_tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
        xml_tags.add(clean_tag.lower())
        if elem.text and elem.text.strip():
            xml_values.add(normalize_text(elem.text).lower())

    results = {}
    for h in headers_to_check:
        h_lower = normalize_text(h).lower()
        found_exact_text = h_lower in xml_values
        found_partial_text = h_lower in norm_xml_text
        found_as_tag = any(
            h_lower.replace("#", "").replace("&", "").replace(" ", "") in tag
            for tag in xml_tags
        )
        results[h] = {
            "found": found_exact_text or found_partial_text,
            "found_exact_text": found_exact_text,
            "found_partial_text": found_partial_text,
            "found_as_tag": found_as_tag,
        }
    return results


if docx_file and xml_file:
    if st.button("Validate Headers"):
        try:
            tables_info = extract_docx_table_headers(docx_file)
            xml_bytes = xml_file.read()
            xml_check = check_xml_for_headers(xml_bytes, expected_headers)

            errors = []

            # 1. Check DOCX Table Header row
            if not tables_info:
                errors.append({
                    "Source": "DOCX",
                    "Table": "-",
                    "Header": "ALL",
                    "Status": "ERROR",
                    "Details": "DOCX file-la entha table-um kidaikkala."
                })
            else:
                for tbl in tables_info:
                    t_idx = tbl["table_index"]
                    actual_headers = tbl["headers"]
                    for exp_h in expected_headers:
                        if not any(normalize_text(exp_h).lower() == ah.lower() for ah in actual_headers):
                            errors.append({
                                "Source": "DOCX",
                                "Table": f"Table {t_idx}",
                                "Header": exp_h,
                                "Status": "ERROR",
                                "Details": f"DOCX Table {t_idx} header row-la '{exp_h}' illa (Found: {actual_headers})"
                            })

            # 2. Check Output XML
            for exp_h in expected_headers:
                info = xml_check[exp_h]
                if not info["found"]:
                    note = "XML-la header text kidaikkala."
                    if info["found_as_tag"]:
                        note += " (Aana similar XML tag name irukku — mapping verify pannunga.)"
                    errors.append({
                        "Source": "XML",
                        "Table": "-",
                        "Header": exp_h,
                        "Status": "ERROR",
                        "Details": note
                    })

            # Summary Metrics
            st.subheader("Validation Summary")
            c1, c2, c3 = st.columns(3)
            c1.metric("DOCX Tables Found", len(tables_info))
            c2.metric("Expected Headers", len(expected_headers))
            c3.metric("Total Errors", len(errors))

            if not errors:
                st.success("Ella expected headers-um DOCX table matrum Output XML-la correct-ah irukku!")
            else:
                st.error(f"{len(errors)} error(s) kandupidikkappattathu! Keela check pannunga:")
                df_errors = pd.DataFrame(errors)
                st.dataframe(df_errors, use_container_width=True)

                # Excel (.xlsx) Error Report Download
                excel_buffer = io.BytesIO()
                with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
                    df_errors.to_excel(writer, index=False, sheet_name="Error Report")
                    # Column widths auto-adjust
                    worksheet = writer.sheets["Error Report"]
                    for col in worksheet.columns:
                        max_len = max(len(str(cell.value or "")) for cell in col)
                        worksheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

                st.download_button(
                    label="Download Error Report (Excel)",
                    data=excel_buffer.getvalue(),
                    file_name="eztest_header_error_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with st.expander("View Debug Details (DOCX Tables & XML Match)"):
                st.write("**Extracted DOCX Table Headers:**")
                st.json(tables_info)
                st.write("**XML Header Match Status:**")
                st.json(xml_check)

        except Exception as e:
            st.error(f"Error processing files: {e}")
