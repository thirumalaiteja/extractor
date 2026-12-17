import base64
import io
import json
import os
import re
import zipfile
from copy import copy
from datetime import datetime

import openpyxl
import pandas as pd
import pypdf
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image

st.set_page_config(page_title="GO Folder Accumulator", page_icon="📁", layout="wide")

# Equipment columns matching 'IOM' sheet in format.xlsx (Columns J to S -> indices 10 to 19)
EQUIPMENT_COLS = {
    "FCU": 10,
    "AHU": 11,
    "FAHU": 12,
    "FAHU+ODU": 13,
    "MAHU": 14,
    "ERV": 15,
    "VRF": 16,
    "ECOLOGY": 17,
    "CAC": 18,
    "HIWALL": 19,
}

# Regex for GO references like MGO2610977, RGO220273, KGO2610058
GO_PATTERN = re.compile(r"\b([A-Z]{1,3}GO\d{5,10})\b", re.IGNORECASE)

# Initialize session state for accumulating rows across multiple folder selections
if "extracted_rows" not in st.session_state:
    st.session_state.extracted_rows = []
if "seen_go_numbers" not in st.session_state:
    st.session_state.seen_go_numbers = set()
if "skipped_log" not in st.session_state:
    st.session_state.skipped_log = []
if "processed_batches" not in st.session_state:
    st.session_state.processed_batches = 0


def extract_text_from_bytes(filename: str, file_bytes: bytes) -> str:
    """Extracts text from PDF, Excel, or text files inside a selected folder."""
    ext = os.path.splitext(filename)[1].lower()
    text_chunks = []

    try:
        if ext == ".pdf":
            reader = pypdf.PdfReader(io.BytesIO(file_bytes))
            for page in reader.pages:
                txt = page.extract_text()
                if txt:
                    text_chunks.append(txt)
        elif ext in [".xlsx", ".xls"]:
            xls = pd.ExcelFile(io.BytesIO(file_bytes))
            for sheet in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet, header=None)
                text_chunks.append(df.dropna(how="all").to_string())
        elif ext in [".txt", ".csv", ".md"]:
            text_chunks.append(file_bytes.decode("utf-8", errors="ignore"))
    except Exception:
        pass

    return "\n".join(text_chunks)


def parse_folder_metadata(folder_name: str, combined_text: str) -> dict:
    """Extracts GO Reference, Project Name, Consultant Name, Contractor Name, and Unit Quantities."""
    search_pool = f"{folder_name}\n{combined_text}"

    go_matches = list(dict.fromkeys([m.upper() for m in GO_PATTERN.findall(search_pool)]))
    go_number = " ".join(go_matches) if go_matches else ""

    clean_folder = GO_PATTERN.sub("", folder_name).strip(" -_")
    parts = [p.strip() for p in re.split(r"\s+-\s+|_", clean_folder) if p.strip()]

    project_name = parts[0] if len(parts) >= 1 else clean_folder
    contractor_name = parts[1] if len(parts) >= 2 else ""
    consultant_name = ""

    proj_match = re.search(r"(?:Project\s*Name|Project)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if proj_match:
        project_name = proj_match.group(1).strip().splitlines()[0]

    cont_match = re.search(r"(?:Contractor\s*Name|Contractor)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if cont_match:
        contractor_name = cont_match.group(1).strip().splitlines()[0]

    cons_match = re.search(r"(?:Consultant\s*Name|Consultant)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if cons_match:
        consultant_name = cons_match.group(1).strip().splitlines()[0]

    quantities = {eq: None for eq in EQUIPMENT_COLS}
    for eq in EQUIPMENT_COLS:
        escaped_eq = re.escape(eq)
        patterns = [
            rf"\b{escaped_eq}\b\s*(?:Qty|Quantity|Nos\.?)?\s*[:\-=]?\s*(\d+)",
            rf"(\d+)\s*(?:Nos\.?|Units?)?\s*\b{escaped_eq}\b",
        ]
        total_qty = 0
        found = False
        for pat in patterns:
            for match in re.findall(pat, search_pool, re.IGNORECASE):
                total_qty += int(match)
                found = True
            if found:
                break
        if found and total_qty > 0:
            quantities[eq] = total_qty

    return {
        "go_number": go_number,
        "project_name": project_name,
        "consultant_name": consultant_name,
        "contractor_name": contractor_name,
        "quantities": quantities,
    }


def ingest_folder_files(files_payload: list[dict]):
    """
    Processes files from a selected folder, skips duplicate GO references,
    and appends unique rows to st.session_state.extracted_rows.
    """
    if not files_payload:
        return

    # Group files by their top-level selected folder name
    grouped_folders: dict[str, list[tuple[str, bytes]]] = {}
    for item in files_payload:
        rel_path = item.get("relPath", "")
        fname = item.get("name", "file")
        b64_data = item.get("dataBase64", "")
        if not b64_data:
            continue

        parts = [p for p in rel_path.split("/") if p and not p.startswith("__MACOSX")]
        if fname.startswith("."):
            continue

        folder_name = parts[0] if parts else "Selected_Folder"
        file_bytes = base64.b64decode(b64_data)
        grouped_folders.setdefault(folder_name, []).append((fname, file_bytes))

    added_count = 0
    for folder_name, files in sorted(grouped_folders.items()):
        combined_text = ""
        for fname, fbytes in files:
            combined_text += f"\n--- {fname} ---\n" + extract_text_from_bytes(fname, fbytes)

        record = parse_folder_metadata(folder_name, combined_text)
        record["source_folder"] = folder_name
        go_ref = record["go_number"]

        if not go_ref:
            st.session_state.skipped_log.append({
                "Folder": folder_name,
                "GO Reference": "N/A",
                "Reason": "No GO Reference found",
            })
            continue

        if go_ref in st.session_state.seen_go_numbers:
            st.session_state.skipped_log.append({
                "Folder": folder_name,
                "GO Reference": go_ref,
                "Reason": "Duplicate GO Reference skipped",
            })
            continue

        st.session_state.seen_go_numbers.add(go_ref)
        st.session_state.extracted_rows.append(record)
        added_count += 1

    st.session_state.processed_batches += 1
    st.success(f"Processed folder batch #{st.session_state.processed_batches}: added {added_count} unique GO row(s).")


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 22):
    for col in range(1, max_col + 1):
        src_cell = ws.cell(src_row, col)
        dst_cell = ws.cell(dst_row, col)
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format


def build_excel_from_template(records: list[dict], engineer_name: str, template_path: str = "format.xlsx") -> bytes:
    wb = openpyxl.load_workbook(template_path)
    ws = wb["IOM"]

    if engineer_name.strip():
        ws["A5"] = f"Chennai Engineer Name : {engineer_name.strip()}"

    start_row = 7
    for r in range(start_row, 113):
        for c in range(1, 23):
            ws.cell(r, c).value = None

    today = datetime.today()

    for idx, rec in enumerate(records, start=1):
        row_num = start_row + idx - 1
        if row_num > start_row:
            copy_row_style(ws, start_row, row_num)

        ws.cell(row_num, 1, idx)                    # Col A: IOM No
        ws.cell(row_num, 2, rec["go_number"])       # Col B: GO Number No
        ws.cell(row_num, 4, rec["project_name"])    # Col D: Project Name
        ws.cell(row_num, 5, rec["consultant_name"]) # Col E: Consultant Name
        ws.cell(row_num, 6, rec["contractor_name"]) # Col F: Contractor Name
        ws.cell(row_num, 7, today)                  # Col G: Request Received Date
        ws.cell(row_num, 9, today)                  # Col I: Actual Submission Date

        for eq_name, col_idx in EQUIPMENT_COLS.items():
            qty = rec["quantities"].get(eq_name)
            if qty:
                ws.cell(row_num, col_idx, qty)

    if ws.cell(115, 1).value == "PJT Qty":
        ws.cell(116, 1, len(records))

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


st.title("📁 GO Folder Extractor (Folder-by-Folder List)")
st.markdown(
    "Select a **folder** to extract its GO number and details into the list below. "
    "You can **select another folder next** to keep appending unique GO rows until you download the Excel file."
)

with st.sidebar:
    st.header("Settings")
    engineer_name = st.text_input("Engineer Name", value="SAHUBAR SATHICK")
    if st.button("Clear All Accumulated Rows", type="secondary"):
        st.session_state.extracted_rows = []
        st.session_state.seen_go_numbers = set()
        st.session_state.skipped_log = []
        st.session_state.processed_batches = 0
        st.rerun()

# HTML folder picker using webkitdirectory (no file-uploader size cap)
folder_picker_html = """
<div style="padding: 12px; border: 1px dashed #666; border-radius: 8px;">
  <label style="font-weight: 600; display: block; margin-bottom: 8px;">
    Select a Folder (no size limit enforced by picker):
  </label>
  <input id="folderInput" type="file" webkitdirectory directory multiple />
  <div id="statusMsg" style="margin-top: 8px; font-size: 0.9rem; color: #aaa;"></div>
</div>
<script>
const input = document.getElementById("folderInput");
const statusMsg = document.getElementById("statusMsg");

function sendToStreamlit(payload) {
  window.parent.postMessage({
    isStreamlitMessage: true,
    type: "streamlit:setComponentValue",
    value: payload
  }, "*");
}

input.addEventListener("change", async (event) => {
  const files = Array.from(event.target.files || []);
  if (!files.length) return;
  statusMsg.textContent = `Reading ${files.length} file(s) from selected folder...`;

  const encoded = [];
  for (const file of files) {
    const buffer = await file.arrayBuffer();
    const bytes = new Uint8Array(buffer);
    let binary = "";
    const chunkSize = 0x8000;
    for (let i = 0; i < bytes.length; i += chunkSize) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
    }
    encoded.push({
      name: file.name,
      relPath: file.webkitRelativePath || file.name,
      dataBase64: btoa(binary)
    });
  }

  statusMsg.textContent = `Sending ${encoded.length} file(s) to app...`;
  sendToStreamlit({ batchId: Date.now() + "_" + Math.random(), files: encoded });
});
</script>
"""

picker_value = components.html(folder_picker_html, height=120)

# Prevent re-ingesting the same component payload on unrelated reruns
if isinstance(picker_value, dict) and picker_value.get("batchId"):
    last_batch = st.session_state.get("_last_batch_id")
    if picker_value["batchId"] != last_batch:
        st.session_state["_last_batch_id"] = picker_value["batchId"]
        ingest_folder_files(picker_value.get("files", []))
        st.rerun()

col1, col2, col3 = st.columns(3)
col1.metric("Folders Added", st.session_state.processed_batches)
col2.metric("Accumulated GO Rows", len(st.session_state.extracted_rows))
col3.metric("Duplicates / Skipped", len(st.session_state.skipped_log))

if st.session_state.extracted_rows:
    st.subheader("Accumulated GO List (Select another folder above to keep adding)")
    preview_data = [
        {
            "Source Folder": r.get("source_folder", ""),
            "GO Number": r["go_number"],
            "Project Name": r["project_name"],
            "Consultant Name": r["consultant_name"],
            "Contractor Name": r["contractor_name"],
            **{k: (v if v is not None else 0) for k, v in r["quantities"].items()},
        }
        for r in st.session_state.extracted_rows
    ]

    edited_df = st.data_editor(pd.DataFrame(preview_data), use_container_width=True, num_rows="dynamic")

    final_records = [
        {
            "go_number": str(row["GO Number"]).strip(),
            "project_name": str(row["Project Name"]).strip(),
            "consultant_name": str(row["Consultant Name"]).strip(),
            "contractor_name": str(row["Contractor Name"]).strip(),
            "quantities": {
                eq: (int(row[eq]) if pd.notna(row[eq]) and int(row[eq]) > 0 else None)
                for eq in EQUIPMENT_COLS
            },
        }
        for _, row in edited_df.iterrows()
    ]

    if os.path.exists("format.xlsx"):
        excel_bytes = build_excel_from_template(final_records, engineer_name)
        st.download_button(
            label="⬇️ Download Excel File",
            data=excel_bytes,
            file_name=f"GO_List_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    else:
        st.error("Template file `format.xlsx` not found in the repository root.")

if st.session_state.skipped_log:
    with st.expander("View Skipped Folders & Duplicate GO References"):
        st.dataframe(pd.DataFrame(st.session_state.skipped_log), use_container_width=True)
