#!/usr/bin/env python3
"""
GUI web lokal untuk mengonversi file Word quiz pilihan ganda (.docx)
menjadi file Excel (.xlsx) sesuai template.

Cara menjalankan:
  pip install streamlit python-docx openpyxl
  streamlit run quiz_converter_gui_web.py

Fitur:
- Pilih lokasi file template Excel dari GUI.
- Pilih file input Word dengan 3 mode:
  1) Drag-and-drop/upload satu/banyak file .docx dari browser.
  2) Masukkan path/pola wildcard, contoh: C:/quiz/*.docx atau ./input/**/*.docx.
  3) Pilih folder lokal untuk diproses batch.
- Tentukan lokasi folder output hasil konversi dengan input manual atau tombol Browse.
- Progress bar per file dan progress total.
- Log detail per file.
- Validasi konflik file hasil memakai panel konfirmasi kompatibel untuk berbagai versi Streamlit.
- Pilihan konflik nama file: overwrite atau buat nama baru berindeks.
- 1 file Word menghasilkan 1 file Excel.
- Kolom choices disesuaikan dengan jumlah pilihan jawaban.
- Jumlah baris sesuai jumlah soal.
- Wrap text dimatikan.
- Jawaban diambil dari pilihan yang teksnya berwarna merah; baris "Jawaban: b" juga didukung.
"""
from __future__ import annotations

import glob
import io
import re
import tempfile
import zipfile
from copy import copy
from pathlib import Path

import streamlit as st
from docx import Document
from openpyxl import load_workbook
from openpyxl.styles import Alignment


CHOICE_RE = re.compile(r"^\s*([a-zA-Z])[\.)]\s*(.+?)\s*$")
NUMBERED_Q_RE = re.compile(r"^\s*(\d+)[\.)]\s*(.+?)\s*$")
SOAL_RE = re.compile(r"^\s*Soal\s+(\d+)\s*$", re.I)
JAWABAN_RE = re.compile(r"^\s*Jawaban\s*:\s*([a-zA-Z0-9, ]+)", re.I)


def is_red_color(rgb) -> bool:
    if not rgb:
        return False
    value = str(rgb).upper()
    if value in {"FF0000", "C00000", "E60000"}:
        return True
    if len(value) == 6:
        r, g, b = int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)
        return r > 180 and g < 80 and b < 80
    return False


def no_wrap_alignment(alignment: Alignment) -> Alignment:
    return Alignment(
        horizontal=alignment.horizontal,
        vertical=alignment.vertical or "top",
        text_rotation=alignment.text_rotation,
        wrap_text=False,
        shrink_to_fit=alignment.shrink_to_fit,
        indent=alignment.indent,
        relativeIndent=alignment.relativeIndent,
        justifyLastLine=alignment.justifyLastLine,
        readingOrder=alignment.readingOrder,
    )


def paragraph_colored_lines(paragraph):
    chars = []
    for run in paragraph.runs:
        color = run.font.color.rgb if run.font.color and run.font.color.rgb else None
        red = is_red_color(color)
        for ch in run.text or "":
            chars.append((ch, red))

    if not chars:
        return []

    lines = []
    current = []
    for ch, red in chars:
        if ch == "\n":
            text = "".join(c for c, _ in current).strip()
            if text:
                lines.append((text, any(flag for _, flag in current)))
            current = []
        else:
            current.append((ch, red))

    text = "".join(c for c, _ in current).strip()
    if text:
        lines.append((text, any(flag for _, flag in current)))

    return lines


def parse_docx(docx_path: Path):
    doc = Document(str(docx_path))
    raw_lines = []

    for paragraph in doc.paragraphs:
        lines = paragraph_colored_lines(paragraph)
        if not lines and paragraph.text.strip():
            lines = [(paragraph.text.strip(), False)]
        for line, is_red in lines:
            line = line.strip()
            if line:
                raw_lines.append((line, is_red))

    questions = []
    current = None
    title_buffer = []

    def finish_question():
        nonlocal current, title_buffer
        if not current:
            return

        if title_buffer and not current.get("title"):
            current["title"] = " ".join(title_buffer).strip()

        if not current.get("answer"):
            red_indexes = [i + 1 for i, choice in enumerate(current["choices"]) if choice.get("red")]
            if red_indexes:
                current["answer"] = ",".join(str(i) for i in red_indexes)

        current["question_type"] = "MULTIPLE CORRECT" if "," in str(current.get("answer", "")) else "SINGLE CORRECT"
        current["choices"] = [choice["text"] for choice in current["choices"]]
        questions.append(current)

        current = None
        title_buffer = []

    for line, is_red in raw_lines:
        answer_match = JAWABAN_RE.match(line)
        if answer_match and current:
            tokens = [x.strip().lower() for x in re.split(r"[, ]+", answer_match.group(1)) if x.strip()]
            indexes = []
            for token in tokens:
                if token.isdigit():
                    indexes.append(int(token))
                elif len(token) == 1 and token.isalpha():
                    indexes.append(ord(token) - 96)
            current["answer"] = ",".join(str(i) for i in indexes)
            continue

        soal_match = SOAL_RE.match(line)
        if soal_match:
            finish_question()
            current = {"no": int(soal_match.group(1)), "title": "", "choices": [], "answer": ""}
            title_buffer = []
            continue

        choice_match = CHOICE_RE.match(line)
        numbered_match = NUMBERED_Q_RE.match(line)

        if numbered_match and not choice_match:
            finish_question()
            current = {
                "no": int(numbered_match.group(1)),
                "title": numbered_match.group(2).strip(),
                "choices": [],
                "answer": "",
            }
            title_buffer = []
            continue

        if choice_match:
            if not current:
                current = {
                    "no": len(questions) + 1,
                    "title": " ".join(title_buffer).strip(),
                    "choices": [],
                    "answer": "",
                }
                title_buffer = []
            current["choices"].append(
                {"letter": choice_match.group(1).lower(), "text": choice_match.group(2).strip(), "red": is_red}
            )
            continue

        if current and not current["choices"]:
            title_buffer.append(line)
            current["title"] = " ".join(title_buffer).strip()
        elif current and current["choices"]:
            current["choices"][-1]["text"] += " " + line
            current["choices"][-1]["red"] = current["choices"][-1]["red"] or is_red

    finish_question()

    for index, question in enumerate(questions, start=1):
        question["no"] = index

    return questions


def convert_one(
    docx_path: Path,
    template_path: Path,
    output_dir: Path,
    conflict_mode: str,
    log_callback=None,
    progress_callback=None,
) -> Path:
    def log(message: str) -> None:
        if log_callback:
            log_callback(message)

    def step(value: int, message: str) -> None:
        log(message)
        if progress_callback:
            progress_callback(value, message)

    step(5, "Membaca file Word...")
    questions = parse_docx(docx_path)
    if not questions:
        raise ValueError(f"Tidak ada soal yang berhasil dibaca dari {docx_path.name}")

    max_choices = max(len(question["choices"]) for question in questions)
    needed_cols = 4 + max_choices
    log(f"Berhasil membaca {len(questions)} soal dengan maksimal {max_choices} pilihan jawaban.")

    step(30, "Membuka template Excel...")
    workbook = load_workbook(template_path)
    sheet = workbook.active

    step(45, "Menyesuaikan kolom pilihan jawaban...")
    if sheet.max_column > needed_cols:
        sheet.delete_cols(needed_cols + 1, sheet.max_column - needed_cols)
    elif sheet.max_column < needed_cols:
        for _ in range(needed_cols - sheet.max_column):
            sheet.insert_cols(sheet.max_column + 1)
            src_col = sheet.max_column - 1
            dst_col = sheet.max_column
            for row in range(1, sheet.max_row + 1):
                sheet.cell(row, dst_col)._style = copy(sheet.cell(row, src_col)._style)

    headers = ["No", "title", "question_type", "answer"] + [f"choices{i}" for i in range(1, max_choices + 1)]
    for col, header in enumerate(headers, start=1):
        sheet.cell(1, col).value = header

    row2_styles = [copy(sheet.cell(2, col)._style) for col in range(1, needed_cols + 1)]
    row2_alignments = [copy(sheet.cell(2, col).alignment) for col in range(1, needed_cols + 1)]
    row2_number_formats = [sheet.cell(2, col).number_format for col in range(1, needed_cols + 1)]

    if sheet.max_row >= 2:
        sheet.delete_rows(2, sheet.max_row - 1)

    step(65, "Menulis data soal ke Excel...")
    for row_idx, question in enumerate(questions, start=2):
        row = [
            question["no"],
            question["title"],
            question["question_type"],
            question["answer"],
            *question["choices"],
        ]
        row += [None] * (needed_cols - len(row))

        for col_idx, value in enumerate(row, start=1):
            cell = sheet.cell(row_idx, col_idx)
            cell.value = value
            cell._style = copy(row2_styles[col_idx - 1])
            cell.alignment = no_wrap_alignment(row2_alignments[col_idx - 1])
            cell.number_format = row2_number_formats[col_idx - 1]

    for col in range(1, needed_cols + 1):
        sheet.cell(1, col).alignment = no_wrap_alignment(sheet.cell(1, col).alignment)

    widths = {1: 8, 2: 80, 3: 20, 4: 12}
    for col in range(1, needed_cols + 1):
        column_letter = sheet.cell(1, col).column_letter
        sheet.column_dimensions[column_letter].width = widths.get(col, 35)
        for row in range(1, len(questions) + 2):
            sheet.cell(row, col).alignment = no_wrap_alignment(sheet.cell(row, col).alignment)

    for row in range(1, len(questions) + 2):
        sheet.row_dimensions[row].height = 18

    step(90, "Menyimpan file hasil...")
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = resolve_output_path(output_dir, f"{docx_path.stem}.xlsx", conflict_mode)
    workbook.save(output_path)
    step(100, f"Selesai: {output_path.name}")
    return output_path


def expand_input_patterns(input_patterns: list[str], recursive: bool = False) -> list[Path]:
    results: list[Path] = []
    seen: set[Path] = set()

    for pattern in input_patterns:
        matches = glob.glob(pattern, recursive=recursive)
        if not matches:
            matches = [pattern]

        for match in matches:
            path = Path(match)
            if path.is_file() and path.suffix.lower() == ".docx" and not path.name.startswith("~$"):
                resolved = path.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    results.append(path)

    return results


def make_zip_bytes(paths: list[Path]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in paths:
            zf.write(path, arcname=path.name)
    buffer.seek(0)
    return buffer.getvalue()


def save_uploaded_file(uploaded_file, destination: Path) -> Path:
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_bytes(uploaded_file.getbuffer())
    return destination


def has_existing_files(folder: Path) -> bool:
    return folder.exists() and folder.is_dir() and any(item.is_file() for item in folder.iterdir())


def resolve_output_path(output_dir: Path, filename: str, conflict_mode: str) -> Path:
    output_path = output_dir / filename

    if conflict_mode == "Overwrite file lama" or not output_path.exists():
        return output_path

    stem = output_path.stem
    suffix = output_path.suffix
    index = 1
    while True:
        candidate = output_dir / f"{stem}_{index}{suffix}"
        if not candidate.exists():
            return candidate
        index += 1



def browse_output_folder(initial_dir: str | None = None) -> str | None:
    """Open a native folder picker for local Streamlit usage.

    Catatan: dialog native ini berjalan pada komputer yang menjalankan Streamlit.
    Jika aplikasi dijalankan di server/headless environment, fungsi ini bisa gagal.
    """
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askdirectory(
            title="Pilih folder output",
            initialdir=initial_dir if initial_dir and Path(initial_dir).exists() else str(Path.cwd()),
        )
        root.destroy()
        return selected or None
    except Exception:
        return None


def browse_input_folder(initial_dir: str | None = None) -> str | None:
    """Open a native folder picker untuk memilih folder input lokal."""
    return browse_output_folder(initial_dir)


def collect_docx_from_folder(folder: Path, recursive: bool = True) -> list[Path]:
    pattern = "**/*.docx" if recursive else "*.docx"
    return sorted(
        path for path in folder.glob(pattern)
        if path.is_file() and path.suffix.lower() == ".docx" and not path.name.startswith("~$")
    )


def find_conflicting_outputs(docx_paths: list[Path], output_dir: Path) -> list[Path]:
    conflicts = []
    for docx_path in docx_paths:
        candidate = output_dir / f"{docx_path.stem}.xlsx"
        if candidate.exists():
            conflicts.append(candidate)
    return conflicts


def reset_conversion_state() -> None:
    st.session_state["pending_conversion"] = None
    st.session_state["conflict_decision"] = None


def main():
    st.set_page_config(page_title="Quiz DOCX to XLSX Converter", page_icon="📄", layout="wide")
    st.title("Quiz DOCX → XLSX Converter")
    st.caption("GUI web lokal untuk mengonversi soal pilihan ganda Word ke Excel template.")

    if "output_dir_text" not in st.session_state:
        st.session_state["output_dir_text"] = str(Path.cwd() / "hasil_konversi")
    if "input_folder_text" not in st.session_state:
        st.session_state["input_folder_text"] = str(Path.cwd())
    if "pending_conversion" not in st.session_state:
        st.session_state["pending_conversion"] = None
    if "conflict_decision" not in st.session_state:
        st.session_state["conflict_decision"] = None

    with st.sidebar:
        st.header("Pengaturan")
        input_mode = st.radio(
            "Mode input Word",
            ["Drag & drop file .docx", "Path / wildcard lokal", "Folder lokal"],
            help="Drag & drop mendukung banyak file. Untuk folder, pilih mode Folder lokal atau gunakan wildcard folder/**/*.docx.",
            on_change=reset_conversion_state,
        )
        recursive = st.checkbox("Recursive untuk wildcard **", value=True, on_change=reset_conversion_state)

    st.subheader("1. Template Excel")
    template_mode = st.radio(
        "Pilih cara menentukan template",
        ["Upload template", "Path template lokal"],
        horizontal=True,
        on_change=reset_conversion_state,
    )

    template_upload = None
    template_path_text = ""
    if template_mode == "Upload template":
        template_upload = st.file_uploader(
            "Upload file template .xlsx", type=["xlsx"], key="template_upload", on_change=reset_conversion_state
        )
    else:
        template_path_text = st.text_input(
            "Lokasi template .xlsx",
            placeholder="Contoh: C:/quiz/Quiz_Question_Template.xlsx",
            on_change=reset_conversion_state,
        )

    st.subheader("2. File Word input")
    uploaded_docx_files = []
    input_patterns_text = ""
    input_folder_text = ""
    if input_mode == "Drag & drop file .docx":
        uploaded_docx_files = st.file_uploader(
            "Drag & drop satu atau beberapa file Word ke area ini",
            type=["docx"],
            accept_multiple_files=True,
            on_change=reset_conversion_state,
            help="Streamlit/browser mendukung drag-and-drop file. Drag-and-drop folder langsung tidak selalu didukung oleh browser; gunakan mode Folder lokal untuk folder.",
        )
    elif input_mode == "Path / wildcard lokal":
        input_patterns_text = st.text_area(
            "Lokasi file / wildcard input",
            placeholder="Contoh:\n*.docx\nC:/quiz/input/*.docx\nC:/quiz/input/**/*.docx",
            height=110,
            on_change=reset_conversion_state,
        )
    else:
        col_input_folder, col_input_browse = st.columns([5, 1])
        with col_input_folder:
            input_folder_text = st.text_input(
                "Lokasi folder input",
                key="input_folder_text",
                on_change=reset_conversion_state,
            )
        with col_input_browse:
            st.write("")
            st.write("")
            if st.button("Browse input", use_container_width=True):
                selected = browse_input_folder(st.session_state.get("input_folder_text"))
                if selected:
                    st.session_state["input_folder_text"] = selected
                    reset_conversion_state()
                    st.rerun()
                else:
                    st.warning("Folder picker tidak tersedia di environment ini. Isi lokasi folder input secara manual.")

        folder_preview = Path(st.session_state.get("input_folder_text", "")).expanduser()
        if folder_preview.exists() and folder_preview.is_dir():
            count = len(collect_docx_from_folder(folder_preview, recursive=recursive))
            st.info(f"Ditemukan {count} file .docx di folder input." + (" Termasuk subfolder." if recursive else ""))

    st.subheader("3. Folder output")
    col_output, col_browse = st.columns([5, 1])
    with col_output:
        output_dir_text = st.text_input(
            "Lokasi folder output",
            key="output_dir_text",
            on_change=reset_conversion_state,
        )
    with col_browse:
        st.write("")
        st.write("")
        if st.button("Browse", use_container_width=True):
            selected = browse_output_folder(st.session_state.get("output_dir_text"))
            if selected:
                st.session_state["output_dir_text"] = selected
                reset_conversion_state()
                st.rerun()
            else:
                st.warning(
                    "Folder picker tidak tersedia di environment ini. Isi lokasi folder output secara manual."
                )

    output_dir_preview = Path(output_dir_text).expanduser() if output_dir_text.strip() else None
    if output_dir_preview and has_existing_files(output_dir_preview):
        file_count = sum(1 for item in output_dir_preview.iterdir() if item.is_file())
        st.info(f"Folder output saat ini sudah berisi {file_count} file.")

    def prepare_conversion_payload() -> dict | None:
        output_dir = Path(st.session_state["output_dir_text"]).expanduser()
        if not st.session_state["output_dir_text"].strip():
            st.error("Folder output wajib diisi.")
            return None

        tmpdir = Path(tempfile.mkdtemp(prefix="quiz_converter_"))

        if template_mode == "Upload template":
            if template_upload is None:
                st.error("Silakan upload template Excel terlebih dahulu.")
                return None
            template_path = save_uploaded_file(template_upload, tmpdir / template_upload.name)
        else:
            template_path = Path(template_path_text).expanduser()
            if not template_path.is_file():
                st.error(f"Template tidak ditemukan: {template_path}")
                return None

        docx_paths: list[Path] = []
        if input_mode == "Drag & drop file .docx":
            if not uploaded_docx_files:
                st.error("Silakan drag & drop/upload minimal satu file Word.")
                return None
            upload_input_dir = tmpdir / "input_docx"
            for uploaded in uploaded_docx_files:
                docx_paths.append(save_uploaded_file(uploaded, upload_input_dir / uploaded.name))
        elif input_mode == "Path / wildcard lokal":
            patterns = [line.strip() for line in input_patterns_text.splitlines() if line.strip()]
            if not patterns:
                st.error("Masukkan minimal satu path atau wildcard input.")
                return None
            docx_paths = expand_input_patterns(patterns, recursive=recursive)
            if not docx_paths:
                st.error("Tidak ada file .docx yang ditemukan dari input yang diberikan.")
                return None
        else:
            folder = Path(st.session_state.get("input_folder_text", "")).expanduser()
            if not folder.exists() or not folder.is_dir():
                st.error(f"Folder input tidak ditemukan: {folder}")
                return None
            docx_paths = collect_docx_from_folder(folder, recursive=recursive)
            if not docx_paths:
                st.error("Tidak ada file .docx yang ditemukan di folder input.")
                return None

        return {"template_path": template_path, "docx_paths": docx_paths, "output_dir": output_dir}

    def conflict_panel(conflicts: list[Path]):
        st.warning("File output dengan nama yang sama sudah ada di folder output.")
        with st.container(border=True):
            st.subheader("Konfirmasi konflik file")
            st.write(
                "Beberapa file hasil konversi sudah ada di folder output. "
                "Pilih tindakan sebelum melanjutkan."
            )
            st.dataframe(
                [{"File yang sudah ada": str(path)} for path in conflicts],
                use_container_width=True,
                hide_index=True,
            )
            col1, col2, col3 = st.columns(3)
            with col1:
                if st.button("Overwrite file lama", type="primary", use_container_width=True):
                    st.session_state["conflict_decision"] = "Overwrite file lama"
                    st.rerun()
            with col2:
                if st.button("Rename output files", use_container_width=True):
                    st.session_state["conflict_decision"] = "Buat nama baru dengan indeks"
                    st.rerun()
            with col3:
                if st.button("Batal", use_container_width=True):
                    reset_conversion_state()
                    st.rerun()

    convert_clicked = st.button("Convert", type="primary", use_container_width=True)

    if convert_clicked:
        payload = prepare_conversion_payload()
        if payload is None:
            return
        st.session_state["pending_conversion"] = payload
        st.session_state["conflict_decision"] = None

    payload = st.session_state.get("pending_conversion")
    if not payload:
        st.info("Isi template, input Word, dan folder output, lalu klik Convert.")
        return

    conflicts = find_conflicting_outputs(payload["docx_paths"], payload["output_dir"])
    if conflicts and st.session_state.get("conflict_decision") is None:
        conflict_panel(conflicts)
        st.stop()

    conflict_mode = st.session_state.get("conflict_decision") or "Buat nama baru dengan indeks"

    try:
        docx_paths = payload["docx_paths"]
        template_path = payload["template_path"]
        output_dir = payload["output_dir"]

        st.write(f"Ditemukan **{len(docx_paths)}** file Word.")
        st.write(f"Mode konflik file: **{conflict_mode}**")

        total_progress = st.progress(0, text="Progress total: 0%")
        results = []
        errors = []
        log_rows = []

        st.subheader("Progress per file")
        for idx, docx_path in enumerate(docx_paths, start=1):
            file_label = f"{idx}/{len(docx_paths)} - {docx_path.name}"
            file_progress = st.progress(0, text=f"{file_label}: menunggu...")
            file_logs: list[str] = []

            def add_log(message: str, *, _name=docx_path.name, _logs=file_logs):
                _logs.append(message)
                log_rows.append({"File": _name, "Log": message})

            def update_file_progress(value: int, message: str, *, _label=file_label, _progress=file_progress):
                _progress.progress(value, text=f"{_label}: {message}")

            with st.expander(f"Log: {docx_path.name}", expanded=False):
                log_placeholder = st.empty()
                try:
                    output_path = convert_one(
                        docx_path,
                        template_path,
                        output_dir,
                        conflict_mode,
                        log_callback=add_log,
                        progress_callback=update_file_progress,
                    )
                    results.append(output_path)
                    add_log(f"OUTPUT: {output_path}")
                    file_progress.progress(100, text=f"{file_label}: selesai")
                except Exception as exc:
                    error_message = str(exc)
                    errors.append((docx_path.name, error_message))
                    add_log(f"ERROR: {error_message}")
                    file_progress.progress(100, text=f"{file_label}: gagal")
                log_placeholder.code("\n".join(file_logs) if file_logs else "Belum ada log.")

            total_progress.progress(idx / len(docx_paths), text=f"Progress total: {idx}/{len(docx_paths)} file")

        if results:
            st.success(f"Berhasil mengonversi {len(results)} file.")
            st.dataframe(
                [{"File hasil": str(path), "Nama file": path.name} for path in results],
                use_container_width=True,
                hide_index=True,
            )
            zip_bytes = make_zip_bytes(results)
            st.download_button(
                "Download semua hasil sebagai ZIP",
                data=zip_bytes,
                file_name="hasil_konversi_quiz_excel.zip",
                mime="application/zip",
                use_container_width=True,
            )

        if errors:
            st.error(f"Ada {len(errors)} file yang gagal dikonversi.")
            st.dataframe(
                [{"File": name, "Error": err} for name, err in errors],
                use_container_width=True,
                hide_index=True,
            )

        if log_rows:
            st.subheader("Log semua file")
            st.dataframe(log_rows, use_container_width=True, hide_index=True)

        reset_conversion_state()

    except Exception as exc:
        st.exception(exc)
        reset_conversion_state()


if __name__ == "__main__":
    main()
