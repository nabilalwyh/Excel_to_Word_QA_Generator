import io
import re
import hashlib
from pathlib import Path
from collections import defaultdict

import streamlit as st
from openpyxl import load_workbook
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

APP_TITLE = "Excel to SIT Word Generator"
TEMPLATE_PATH = Path(__file__).parent / "template_sit.docx"

def clean(value):
    return "" if value is None else str(value).strip()

def norm(value):
    return re.sub(r"[^a-z0-9]+", " ", clean(value).lower()).strip()

def find_header_row(ws, preferred=1):
    aliases = {
        "no": {"no", "nomor"},
        "features": {"features", "feature"},
        "test_case": {"test case", "testcase", "test script"},
        "test_type": {"test type", "jenis test", "jenis tes"},
        "expected": {"expected result", "hasil yang diharapkan"},
        "status": {"test status", "status", "pass fail"},
        "date": {"tanggal test", "test date"},
        "notes": {"keterangan", "noted", "notes"},
    }
    for row_num in [preferred] + [r for r in range(1, min(ws.max_row, 30) + 1) if r != preferred]:
        vals = {norm(ws.cell(row_num, c).value) for c in range(1, ws.max_column + 1)}
        if any(x in vals for x in aliases["test_case"]) and any(x in vals for x in aliases["test_type"]):
            return row_num
    raise ValueError("Header tidak ditemukan. Pastikan Excel memiliki kolom Test Case dan Test Type.")

def header_map(ws, header_row):
    result = {}
    aliases = {
        "id": {"no", "nomor"},
        "features": {"features", "feature"},
        "title": {"test case", "testcase", "test script"},
        "test_type": {"test type", "jenis test", "jenis tes"},
        "expected": {"expected result", "hasil yang diharapkan"},
        "status": {"test status", "status", "pass fail"},
        "date": {"tanggal test", "test date"},
        "notes": {"keterangan", "noted", "notes"},
    }
    for col in range(1, ws.max_column + 1):
        key = norm(ws.cell(header_row, col).value)
        for field, names in aliases.items():
            if key in names:
                result[field] = col
    if "title" not in result or "test_type" not in result:
        raise ValueError("Kolom Test Case dan Test Type wajib tersedia.")
    return result

def is_section_row(values):
    joined = " ".join(norm(v) for v in values if v is not None)
    return ("positive test" in joined or "negative test" in joined) and not any(
        norm(v) in {"positive case", "negative case"} for v in values if v is not None
    )

def get_cases(ws, header_row, cols):
    cases = []
    row_to_case = {}
    for r in range(header_row + 1, ws.max_row + 1):
        raw = {k: clean(ws.cell(r, c).value) for k, c in cols.items()}
        title = raw.get("title", "")
        test_type = raw.get("test_type", "")
        if not title or norm(title) in {"positive test", "negative test", "positive case", "negative case"}:
            continue
        # Ignore non-test rows without a type, while retaining cases whose ID is blank.
        if not test_type:
            continue
        case = {
            "excel_row": r,
            "id": raw.get("id", ""),
            "features": raw.get("features", ""),
            "title": title,
            "test_type": test_type,
            "expected": raw.get("expected", ""),
            "status": raw.get("status", ""),
            "date": raw.get("date", ""),
            "notes": raw.get("notes", ""),
        }
        cases.append(case)
        row_to_case[r] = case
    if not cases:
        raise ValueError("Tidak ada test case yang berhasil dibaca dari worksheet ini.")
    return cases, row_to_case

def image_bytes(img):
    try:
        return img._data()
    except Exception:
        return None

def extract_evidence(ws, row_to_case):
    evidence = defaultdict(list)
    # Images are associated with the test case on their anchor row. If the
    # anchor falls in a merged/blank row, associate with the nearest prior case.
    for img in getattr(ws, "_images", []):
        anchor = img.anchor
        row = anchor._from.row + 1
        candidates = [r for r in row_to_case if r <= row]
        if not candidates:
            continue
        case_row = max(candidates)
        data = image_bytes(img)
        if data:
            col_off = getattr(anchor._from, "colOff", 0)
            col = getattr(anchor._from, "col", 0)
            evidence[case_row].append((col, col_off, data))
    for row in evidence:
        evidence[row].sort(key=lambda x: (x[0], x[1]))
        evidence[row] = [item[2] for item in evidence[row]]
    return evidence

def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:fill"), fill)

def set_cell_text(cell, text, bold=False, size=8):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(clean(text))
    run.bold = bold
    run.font.size = Pt(size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)

def set_table_borders(table, color="000000", sz="6"):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), sz)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)

def remove_table_rows(table):
    for row in list(table.rows)[1:]:
        table._tbl.remove(row._tr)

def populate_test_script(doc, old_table, cases):
    # Build the requested six-column Test Script table and replace the old one.
    headers = ["No", "Features", "Test Script", "Test Type", "Expected Result", "Status"]
    table = doc.add_table(rows=1, cols=6)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(0.8), Cm(2.5), Cm(5.0), Cm(2.0), Cm(4.0), Cm(1.5)]
    for idx, (cell, header) in enumerate(zip(table.rows[0].cells, headers)):
        cell.width = widths[idx]
        set_cell_text(cell, header, bold=True, size=8)
        set_cell_shading(cell, "1F4E78")
        for run in cell.paragraphs[0].runs:
            run.font.color.rgb = __import__("docx").shared.RGBColor(255, 255, 255)
    set_repeat_table_header(table.rows[0])

    groups = [
        ("Positive", [c for c in cases if "positive" in norm(c["test_type"])]),
        ("Negative", [c for c in cases if "negative" in norm(c["test_type"])]),
        ("Other", [c for c in cases if "positive" not in norm(c["test_type"]) and "negative" not in norm(c["test_type"])]),
    ]
    for label, subset in groups:
        if not subset:
            continue
        section = table.add_row()
        merged = section.cells[0]
        for cell in section.cells[1:]:
            merged = merged.merge(cell)
        set_cell_text(merged, "Positive Case" if label == "Positive" else "Negative Case" if label == "Negative" else "Other Case", bold=True, size=8)
        set_cell_shading(merged, "D9EAF7")
        for case in subset:
            row = table.add_row()
            values = [case["id"], case["features"], case["title"], case["test_type"], case["expected"], case["status"]]
            for idx, (cell, value) in enumerate(zip(row.cells, values)):
                cell.width = widths[idx]
                set_cell_text(cell, value, size=8)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    old_table._tbl.addprevious(table._tbl)
    old_table._tbl.getparent().remove(old_table._tbl)
    return table

def remove_after_second_table(doc):
    # Retain metadata table and Test Script table; remove old appendix tables.
    tables = list(doc.tables)
    for table in tables[2:]:
        table._element.getparent().remove(table._element)
    # Remove existing appendix content and keep only intro/title material before it.
    for p in list(doc.paragraphs):
        if norm(p.text) == "lampiran":
            # Remove Lampiran heading; regenerated below.
            p._element.getparent().remove(p._element)
    # Remove old trailing page content after the "Catatan" paragraph, if present.
    body = doc._element.body
    seen_note = False
    for child in list(body):
        if child.tag == qn("w:p"):
            txt = "".join(child.itertext()).lower()
            if "catatan" in txt and "jumlah baris" in txt:
                seen_note = True
                continue
            if seen_note:
                # Remove old appendix heading/blank paragraphs after note.
                body.remove(child)
        elif child.tag == qn("w:tbl") and seen_note:
            body.remove(child)

def add_case_appendix(doc, case, images):
    # A compact 4-row table mirroring the supplied SIT appendix structure.
    table = doc.add_table(rows=4, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(7.5)
    table.columns[1].width = Cm(8.5)
    set_table_borders(table)
    title_cell = table.rows[0].cells[0].merge(table.rows[0].cells[1])
    title = f'{case["id"]}. {case["title"]}' if case["id"] else case["title"]
    set_cell_text(title_cell, title, bold=True, size=9)
    for row_idx, label, value in [(1, "Jenis Test", case["test_type"]), (2, "Status", case["status"])]:
        set_cell_text(table.rows[row_idx].cells[0], label, size=9)
        set_cell_text(table.rows[row_idx].cells[1], value, size=9)
    evidence_cell = table.rows[3].cells[0].merge(table.rows[3].cells[1])
    evidence_cell.text = ""
    p = evidence_cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    if not images:
        p.add_run(" ").font.size = Pt(8)
    else:
        portrait_count_in_row = 0
        current_row_has_content = False

        for blob in images:
            try:
                with Image.open(io.BytesIO(blob)) as image:
                    image_width, image_height = image.size

                is_portrait = image_height > image_width

                # Landscape: one image per row, width 12 cm.
                if not is_portrait:
                    p = evidence_cell.add_paragraph()
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(4)
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.add_run().add_picture(io.BytesIO(blob), width=Cm(12))
                    portrait_count_in_row = 0
                    current_row_has_content = False
                    continue

                # Portrait: height 8 cm, up to four images per row.
                if not current_row_has_content or portrait_count_in_row >= 4:
                    p = evidence_cell.add_paragraph()
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(4)
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    portrait_count_in_row = 0
                    current_row_has_content = True
                else:
                    p.add_run("  ")

                p.add_run().add_picture(io.BytesIO(blob), height=Cm(8))
                portrait_count_in_row += 1

            except Exception:
                error_p = evidence_cell.add_paragraph()
                error_p.add_run("[Evidence tidak dapat dibaca]").font.size = Pt(8)
                portrait_count_in_row = 0
                current_row_has_content = False
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return table

def generate_docx(template_bytes, cases, evidence_by_row, progress_callback=None):
    """Generate SIT document and report progress after each major step/case."""
    def report(percent, message):
        if progress_callback:
            progress_callback(percent, message)

    report(3, "Membuka template Word...")
    doc = Document(io.BytesIO(template_bytes))
    if len(doc.tables) < 2:
        raise ValueError("Template SIT harus memiliki tabel metadata dan tabel Test Script.")

    report(8, "Menyusun tabel Test Script...")
    test_table = doc.tables[1]
    populate_test_script(doc, test_table, cases)
    remove_after_second_table(doc)

    heading = doc.add_paragraph()
    heading.paragraph_format.space_before = Pt(12)
    heading.paragraph_format.space_after = Pt(8)
    r = heading.add_run("Lampiran")
    r.bold = True
    r.font.size = Pt(12)

    grouped = [
        ("Positive", [c for c in cases if "positive" in norm(c["test_type"])]),
        ("Negative", [c for c in cases if "negative" in norm(c["test_type"])]),
        ("Other", [c for c in cases if "positive" not in norm(c["test_type"]) and "negative" not in norm(c["test_type"])]),
    ]
    total_cases = max(1, sum(len(subset) for _, subset in grouped))
    processed = 0
    for label, subset in grouped:
        if not subset:
            continue
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(6)
        rr = h.add_run("Positif Case" if label == "Positive" else "Negatif Case" if label == "Negative" else "Other Case")
        rr.bold = True
        rr.font.size = Pt(11)
        for case in subset:
            add_case_appendix(doc, case, evidence_by_row.get(case["excel_row"], []))
            processed += 1
            percent = 10 + int((processed / total_cases) * 78)
            report(percent, f"Membuat appendix {processed:,} dari {total_cases:,}: {case['title'][:70]}")

    report(92, "Menyimpan dokumen Word...")
    out = io.BytesIO()
    doc.save(out)
    report(100, "Dokumen Word selesai dibuat.")
    return out.getvalue()

def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="📝", layout="wide")
    st.title("📝 Excel to SIT Word Generator")
    st.write("Upload satu file Excel yang sudah berisi test case dan evidence. Aplikasi akan membuat dokumen SIT Word menggunakan template yang sudah disediakan.")

    with st.expander("Aturan pembentukan dokumen", expanded=True):
        st.markdown("""
        - Excel harus berformat **.xlsx** dan memiliki kolom **No, Test Case, Test Type, Expected Result, Test Status**.
        - Evidence harus berupa gambar yang **tertanam (embedded)** di worksheet yang sama dengan test case.
        - Gambar dipasangkan ke test case berdasarkan posisi/anchor baris gambar di Excel.
        - Tabel Test Script Word mengambil No, Test Case, Expected Result, Test Status, dan Keterangan dari Excel.
        - Positive Case dan Negative Case dipisahkan dengan heading.
        - Appendix berisi judul test case, Jenis Test, Status, dan evidence.
        - Evidence portrait ditampilkan dengan tinggi **8 cm**, maksimal **4 gambar per baris**.
        - Evidence landscape ditampilkan dengan lebar **12 cm**, maksimal **1 gambar per baris**.
        - Template Word SIT sudah tertanam di aplikasi; tidak perlu upload file Word.
        """)

    excel_file = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
    if not excel_file:
        st.info("Silakan upload file Excel untuk memulai.")
        return

    try:
        raw = excel_file.getvalue()
        wb = load_workbook(io.BytesIO(raw), data_only=True)
        preferred = "Sprint 4 IOS" if "Sprint 4 IOS" in wb.sheetnames else wb.sheetnames[0]
        sheet = st.selectbox("Pilih worksheet", wb.sheetnames, index=wb.sheetnames.index(preferred))
        ws = wb[sheet]
        header_row = find_header_row(ws)
        cols = header_map(ws, header_row)
        cases, row_to_case = get_cases(ws, header_row, cols)
        evidence = extract_evidence(ws, row_to_case)
        total_images = sum(len(v) for v in evidence.values())

        c1, c2, c3 = st.columns(3)
        c1.metric("Test case ditemukan", len(cases))
        c2.metric("Evidence ditemukan", total_images)
        c3.metric("Worksheet", sheet)
        st.caption(f"Header terdeteksi pada baris {header_row}.")
        with st.expander("Preview data test case", expanded=False):
            st.dataframe([{
                "No": c["id"], "Features": c["features"], "Test Case": c["title"],
                "Test Type": c["test_type"], "Status": c["status"],
                "Evidence": len(evidence.get(c["excel_row"], []))
            } for c in cases], use_container_width=True)

        if st.button("Generate Dokumen Word", type="primary", use_container_width=True):
            try:
                progress_bar = st.progress(0, text="Menyiapkan proses generate...")
                progress_status = st.empty()

                def update_progress(percent, message):
                    progress_bar.progress(percent, text=f"{percent}%")
                    progress_status.caption(message)

                with st.spinner("Sedang membuat dokumen SIT Word. Jangan tutup atau refresh halaman..."):
                    template_bytes = TEMPLATE_PATH.read_bytes()
                    output = generate_docx(
                        template_bytes,
                        cases,
                        evidence,
                        progress_callback=update_progress,
                    )

                st.session_state["generated_docx"] = output
                st.session_state["generated_name"] = Path(excel_file.name).stem + "_SIT.docx"
                st.session_state["generated_signature"] = hashlib.sha256(raw + sheet.encode()).hexdigest()
                progress_status.success("Generate selesai. Dokumen siap di-download.")
                st.success("Dokumen Word berhasil dibuat.")
            except Exception as exc:
                st.error(f"Gagal membuat dokumen Word: {exc}")

        if st.session_state.get("generated_docx"):
            st.download_button(
                "Download Dokumen Word",
                data=st.session_state["generated_docx"],
                file_name=st.session_state.get("generated_name", "SIT_Generated.docx"),
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
    except Exception as exc:
        st.error(f"Gagal membaca Excel: {exc}")

if __name__ == "__main__":
    main()
