from __future__ import annotations

from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

import gradio as gr
from docx import Document

from book_translator import (
    evaluate_pdf_ocr_health,
    extract_pdf_title_author,
    prepare_archive_english_source,
    qa_proofread_docx,
    read_pdf_page_blocks,
    translate_book,
)

MODE_UPLOAD = "Upload PDF/DOCX"
MODE_LOOKUP = "Book name + author"
UI_BASIC = "Basic"
UI_ADVANCED = "Advanced"


def _build_preview_from_source(
    source_path: Path,
    use_ocr: bool,
    tesseract_cmd: str,
    poppler_path: str,
    ocr_profile: str,
    start_page: int,
    max_pages: int | None,
) -> str:
    suffix = source_path.suffix.lower()
    if suffix == ".docx":
        doc = Document(str(source_path))
        lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()][:14]
        return "\n\n".join(lines) if lines else "(No previewable paragraphs found.)"
    if suffix == ".pdf":
        blocks = read_pdf_page_blocks(
            input_path=source_path,
            use_ocr=use_ocr,
            tesseract_cmd=tesseract_cmd or None,
            poppler_path=poppler_path or None,
            ocr_profile=ocr_profile,
            start_page=start_page,
            max_pages=max_pages if max_pages is not None else 2,
        )
        pieces: list[str] = []
        for page_number, paragraphs in blocks[:2]:
            pieces.append(f"[PDF Page {page_number}]")
            pieces.extend(paragraphs[:4])
        return "\n\n".join(pieces) if pieces else "(No previewable paragraphs found.)"
    return "(Unsupported preview format.)"


def _stamp() -> str:
    return datetime.now().strftime("%H:%M:%S")


def _append_activity(activity_log: str, message: str) -> str:
    prev = (activity_log or "").strip()
    line = f"[{_stamp()}] {message}"
    return f"{prev}\n{line}".strip() if prev else line


def _history_to_markdown(entries: list[str]) -> str:
    if not entries:
        return "_No actions yet._"
    return "\n".join(f"- {entry}" for entry in entries[-12:])


def _resolve_source_for_workflow(
    source_mode: str,
    uploaded_file: str,
    book_title: str,
    book_author: str,
    ia_identifier: str,
    use_ocr: bool,
    force_archive_lookup: bool,
    tesseract_cmd: str,
    poppler_path: str,
    ocr_profile: str,
    start_page_value: int,
    max_pages_value: int | None,
) -> tuple[Path, str]:
    title = (book_title or "").strip()
    author = (book_author or "").strip()
    identifier = (ia_identifier or "").strip() or None

    if source_mode == "Book name + author":
        if not title:
            raise gr.Error("Please enter a book title.")
        prepared = prepare_archive_english_source(
            title=title,
            author=author,
            ia_identifier=identifier,
            start_page=start_page_value,
            max_pages=max_pages_value,
        )
        source_path = Path(prepared["docx_path"])
        source_tag = str(prepared.get("identifier", ""))
        source_label = "Project Gutenberg fallback" if source_tag.startswith("gutenberg:") else "Internet Archive"
        status = (
            f"English source fetched from {source_label} (`{prepared['identifier']}`), "
            f"saved as `{source_path}`."
        )
        return source_path, status

    if not uploaded_file:
        raise gr.Error("Please upload a PDF or DOCX file first.")
    uploaded_path = Path(uploaded_file)
    suffix = uploaded_path.suffix.lower()
    if suffix == ".docx":
        return uploaded_path, f"Using uploaded DOCX source: `{uploaded_path}`."
    if suffix != ".pdf":
        raise gr.Error("Upload mode supports only PDF or DOCX files.")

    if force_archive_lookup:
        inferred_title, inferred_author = extract_pdf_title_author(uploaded_path)
        resolved_title = title or inferred_title
        resolved_author = author or inferred_author
        prepared = prepare_archive_english_source(
            title=resolved_title,
            author=resolved_author,
            ia_identifier=identifier,
            start_page=start_page_value,
            max_pages=max_pages_value,
        )
        source_path = Path(prepared["docx_path"])
        status = (
            "Skipped OCR quality gate by user option.\n"
            f"Fetched `{prepared['identifier']}` and saved English source as `{source_path}`."
        )
        return source_path, status

    if not use_ocr:
        return uploaded_path, "Using uploaded PDF directly (OCR fallback disabled)."

    fallback_to_archive, ocr_reason = evaluate_pdf_ocr_health(
        input_path=uploaded_path,
        tesseract_cmd=tesseract_cmd or None,
        poppler_path=poppler_path or None,
        ocr_profile=ocr_profile,
        start_page=start_page_value,
        sample_pages=3,
    )
    if not fallback_to_archive:
        return uploaded_path, f"Using uploaded PDF directly. {ocr_reason}"

    inferred_title, inferred_author = extract_pdf_title_author(uploaded_path)
    resolved_title = title or inferred_title
    resolved_author = author or inferred_author
    prepared = prepare_archive_english_source(
        title=resolved_title,
        author=resolved_author,
        ia_identifier=identifier,
        start_page=start_page_value,
        max_pages=max_pages_value,
    )
    source_path = Path(prepared["docx_path"])
    status = (
        f"OCR quality gate triggered archive fallback ({ocr_reason})\n"
        f"Fetched `{prepared['identifier']}` and saved English source as `{source_path}`."
    )
    return source_path, status


def run_preview(
    source_mode: str,
    uploaded_file: str,
    book_title: str,
    book_author: str,
    ia_identifier: str,
    use_ocr: bool,
    force_archive_lookup: bool,
    tesseract_cmd: str,
    poppler_path: str,
    ocr_profile: str,
    start_page: float,
    max_pages: float,
    activity_log: str,
    history_items: list[str],
    progress=gr.Progress(track_tqdm=False),
) -> tuple[str, str, str, str, str, list[str], str]:
    progress(0.05, desc="Preparing source")
    tesseract_cmd = (tesseract_cmd or "").strip()
    poppler_path = (poppler_path or "").strip()
    start_page_value = int(start_page) if start_page and start_page > 0 else 1
    max_pages_value = int(max_pages) if max_pages and max_pages > 0 else None
    try:
        source_path, status = _resolve_source_for_workflow(
            source_mode=source_mode,
            uploaded_file=uploaded_file,
            book_title=book_title,
            book_author=book_author,
            ia_identifier=ia_identifier,
            use_ocr=use_ocr,
            force_archive_lookup=force_archive_lookup,
            tesseract_cmd=tesseract_cmd,
            poppler_path=poppler_path,
            ocr_profile=ocr_profile,
            start_page_value=start_page_value,
            max_pages_value=max_pages_value,
        )
        progress(0.6, desc="Building preview")
        preview_text = _build_preview_from_source(
            source_path=source_path,
            use_ocr=use_ocr,
            tesseract_cmd=tesseract_cmd,
            poppler_path=poppler_path,
            ocr_profile=ocr_profile,
            start_page=start_page_value,
            max_pages=max_pages_value,
        )
        source_path_str = str(source_path)
        updated_activity = _append_activity(activity_log, f"Preview prepared from `{source_path.name}`")
        updated_history = list(history_items or [])
        updated_history.append(f"{_stamp()} Preview prepared ({source_mode})")
        progress(1.0, desc="Preview ready")
        return (
            status,
            preview_text,
            source_path_str,
            source_path_str,
            updated_activity,
            updated_history,
            _history_to_markdown(updated_history),
        )
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"Preview failed: {exc}") from exc


def on_mode_change(source_mode: str):
    is_upload = source_mode == MODE_UPLOAD
    helper = (
        "Upload mode: provide a PDF/DOCX. PDF runs OCR quality gate and may auto-fallback to archive."
        if is_upload
        else "Lookup mode: enter title/author, fetch clean English from Internet Archive, then translate."
    )
    return (
        gr.update(visible=is_upload),
        gr.update(visible=not is_upload),
        gr.update(value=helper),
    )


def on_ui_level_change(level: str):
    is_advanced = level == UI_ADVANCED
    return (
        gr.update(visible=is_advanced),
        gr.update(visible=is_advanced),
    )


def run_translation(
    source_mode: str,
    uploaded_file: str,
    book_title: str,
    book_author: str,
    ia_identifier: str,
    use_ocr: bool,
    force_archive_lookup: bool,
    tesseract_cmd: str,
    poppler_path: str,
    ocr_profile: str,
    start_page: float,
    max_pages: float,
    translator_backend: str,
    openai_model: str,
    openai_api_key: str,
    run_agents: bool,
    style_polish: bool,
    polish_profile: str,
    auto_mt_guidance: bool,
    prepared_source_path: str,
    activity_log: str,
    history_items: list[str],
    progress=gr.Progress(track_tqdm=False),
) -> tuple[str, str, str, list[str], str]:
    progress(0.02, desc="Resolving source")
    tesseract_cmd = (tesseract_cmd or "").strip() or None
    poppler_path = (poppler_path or "").strip() or None
    start_page_value = int(start_page) if start_page and start_page > 0 else 1
    max_pages_value = int(max_pages) if max_pages and max_pages > 0 else None

    try:
        if prepared_source_path and Path(prepared_source_path).exists():
            source_path = Path(prepared_source_path)
            source_status = f"Using prepared source: `{source_path}`."
        else:
            source_path, source_status = _resolve_source_for_workflow(
                source_mode=source_mode,
                uploaded_file=uploaded_file,
                book_title=book_title,
                book_author=book_author,
                ia_identifier=ia_identifier,
                use_ocr=use_ocr,
                force_archive_lookup=force_archive_lookup,
                tesseract_cmd=tesseract_cmd or "",
                poppler_path=poppler_path or "",
                ocr_profile=ocr_profile,
                start_page_value=start_page_value,
                max_pages_value=max_pages_value,
            )

        progress(0.15, desc="Translating")
        with TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / f"{source_path.stem}_tr.docx"
            translate_book(
                source_path,
                out_path,
                use_ocr=use_ocr,
                tesseract_cmd=tesseract_cmd,
                poppler_path=poppler_path,
                ocr_profile=ocr_profile,
                start_page=start_page_value,
                max_pages=max_pages_value,
                translator_backend=translator_backend,
                openai_model=(openai_model or "").strip() or "gpt-5.1",
                openai_api_key=(openai_api_key or "").strip() or None,
                run_agents=run_agents,
                style_polish=style_polish,
                polish_profile=polish_profile,
                book_title=(book_title or "").strip() or source_path.stem,
                book_author=(book_author or "").strip(),
                auto_mt_guidance=auto_mt_guidance,
                # Upload-PDF path uses OCR gate + explicit fallback logic above.
                # Avoid implicit IA-first path here to match selected system design.
                prefer_ia_text=False if source_path.suffix.lower() == ".pdf" else True,
            )
            progress(0.95, desc="Preparing export file")
            final_path = Path.cwd() / out_path.name
            final_path.write_bytes(out_path.read_bytes())

            # Copy optional sidecar artifacts generated by backend into working directory.
            sidecar_names = [
                f"{out_path.stem}_mt_guidance.txt",
                f"{out_path.stem}_runtime_glossary_en_tr.txt",
                f"{out_path.stem}_quality_report.txt",
            ]
            copied_sidecars: list[str] = []
            for sidecar_name in sidecar_names:
                src_sidecar = out_path.with_name(sidecar_name)
                if src_sidecar.exists():
                    dst_sidecar = Path.cwd() / sidecar_name
                    dst_sidecar.write_bytes(src_sidecar.read_bytes())
                    copied_sidecars.append(dst_sidecar.name)

        if copied_sidecars:
            status = (
                f"{source_status}\nTranslation completed and exported.\n"
                f"Artifacts: {', '.join(copied_sidecars)}"
            )
        else:
            status = f"{source_status}\nTranslation completed and exported."
        updated_activity = _append_activity(activity_log, f"Translation completed: `{final_path.name}`")
        updated_history = list(history_items or [])
        updated_history.append(f"{_stamp()} Translation exported ({final_path.name})")
        progress(1.0, desc="Done")
        return str(final_path), status, updated_activity, updated_history, _history_to_markdown(updated_history)
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"Translation failed: {exc}") from exc


def run_qa_proofread_only(
    uploaded_file: str,
    run_agents: bool,
    style_polish: bool,
    polish_profile: str,
    activity_log: str,
    history_items: list[str],
    progress=gr.Progress(track_tqdm=False),
) -> tuple[str, str, str, list[str], str]:
    if not uploaded_file:
        raise gr.Error("Please upload a DOCX file first.")
    source_path = Path(uploaded_file)
    if source_path.suffix.lower() != ".docx":
        raise gr.Error("QA + Proofread mode supports only DOCX input.")

    progress(0.08, desc="Reading DOCX")
    try:
        with TemporaryDirectory() as tmpdir:
            out_path = Path(tmpdir) / f"{source_path.stem}_qa_proofread_tr.docx"
            qa_proofread_docx(
                source_path,
                out_path,
                run_agents=run_agents,
                style_polish=style_polish,
                polish_profile=polish_profile,
            )
            progress(0.95, desc="Preparing export file")
            final_path = Path.cwd() / out_path.name
            final_path.write_bytes(out_path.read_bytes())

            copied_sidecars: list[str] = []
            report_name = f"{out_path.stem}_quality_report.txt"
            src_report = out_path.with_name(report_name)
            if src_report.exists():
                dst_report = Path.cwd() / report_name
                dst_report.write_bytes(src_report.read_bytes())
                copied_sidecars.append(dst_report.name)

        if copied_sidecars:
            status = (
                f"QA + proofread completed for `{source_path.name}`.\n"
                f"Artifacts: {', '.join(copied_sidecars)}"
            )
        else:
            status = f"QA + proofread completed for `{source_path.name}`."
        updated_activity = _append_activity(activity_log, f"QA/proofread completed: `{final_path.name}`")
        updated_history = list(history_items or [])
        updated_history.append(f"{_stamp()} QA/proofread exported ({final_path.name})")
        progress(1.0, desc="Done")
        return str(final_path), status, updated_activity, updated_history, _history_to_markdown(updated_history)
    except gr.Error:
        raise
    except Exception as exc:
        raise gr.Error(f"QA + proofread failed: {exc}") from exc


with gr.Blocks(title="Book Translator EN->TR") as demo:
    gr.Markdown("# Book Translator (English -> Turkish)")
    gr.Markdown(
        "Choose upload or book lookup mode, preview source text, then export translated `.docx`."
    )
    gr.Markdown(
        "**Legal notice:** Use only with public-domain, licensed, or otherwise authorized texts. "
        "Do not process/distribute copyrighted books without permission. "
        "Software is provided as-is; user is responsible for legal compliance."
    )
    mode_hint = gr.Markdown(
        "Upload mode: provide a PDF/DOCX. PDF runs OCR quality gate and may auto-fallback to archive."
    )
    source_mode = gr.Radio(
        label="Input mode",
        choices=[MODE_UPLOAD, MODE_LOOKUP],
        value=MODE_UPLOAD,
    )
    ui_level = gr.Radio(
        label="UI level",
        choices=[UI_BASIC, UI_ADVANCED],
        value=UI_BASIC,
    )
    with gr.Row():
        with gr.Column(visible=True) as upload_inputs:
            book_file = gr.File(
                label="Upload Book",
                file_types=[".pdf", ".docx"],
                type="filepath",
            )
        with gr.Column(visible=False) as lookup_inputs:
            book_title = gr.Textbox(
                label="Book title",
                placeholder="The Happy Prince and Other Tales",
            )
            book_author = gr.Textbox(
                label="Author (optional but recommended)",
                placeholder="Oscar Wilde",
            )
            ia_identifier = gr.Textbox(
                label="Optional: Internet Archive identifier override",
                placeholder="happyprinceother00wild3",
            )

    with gr.Accordion("Extraction settings", open=False, visible=True) as extraction_accordion:
        use_ocr = gr.Checkbox(
            label="Enable OCR fallback for scanned PDF pages",
            value=True,
        )
        force_archive_lookup = gr.Checkbox(
            label="Skip OCR and fetch English source from Internet Archive directly (PDF upload mode)",
            value=False,
        )
        with gr.Row():
            start_page = gr.Number(
                label="Start page (PDF, 1-based)",
                value=1,
                precision=0,
            )
            max_pages = gr.Number(
                label="Optional: Process first N pages only (PDF)",
                value=0,
                precision=0,
            )
        ocr_profile = gr.Dropdown(
            label="OCR profile",
            choices=["auto", "clean", "balanced", "noisy"],
            value="auto",
        )
        tesseract_cmd = gr.Textbox(
            label="Optional: Tesseract executable path",
            placeholder=r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        )
        poppler_path = gr.Textbox(
            label="Optional: Poppler bin path",
            placeholder=r"C:\Program Files\poppler\Library\bin",
        )

    with gr.Accordion("Translation settings", open=False, visible=True) as translation_accordion:
        translator_backend = gr.Dropdown(
            label="Translation backend",
            choices=["auto", "argos", "opusmt", "gpt"],
            value="gpt",
        )
        openai_model = gr.Textbox(
            label="OpenAI model (used when backend=gpt)",
            value="gpt-5.1",
            placeholder="gpt-5.1",
        )
        openai_api_key = gr.Textbox(
            label="OpenAI API key (per user, used when backend=gpt)",
            type="password",
            placeholder="sk-...",
        )
        run_agents = gr.Checkbox(
            label="Run quality agents (OCR check + Turkish format check + editor)",
            value=True,
        )
        style_polish = gr.Checkbox(
            label="Run literary Turkish style-polish pass (2nd pass)",
            value=True,
        )
        polish_profile = gr.Dropdown(
            label="Style-polish profile",
            choices=["fast", "balanced", "quality"],
            value="balanced",
        )
        auto_mt_guidance = gr.Checkbox(
            label="Auto MT guidance (build EN->TR glossary + tone profile)",
            value=True,
        )

    with gr.Row():
        preview_button = gr.Button("1) Prepare source + Preview", variant="secondary")
        run_button = gr.Button("2) Translate + Export DOCX", variant="primary")
        qa_button = gr.Button("DOCX: QA + Proofread only", variant="secondary")

    preview_status = gr.Markdown()
    preview_text = gr.Textbox(label="Source preview", lines=16)
    prepared_source_file = gr.File(label="Prepared English source file")
    prepared_source_path = gr.State("")
    history_state = gr.State([])
    output_file = gr.File(label="Translated DOCX (download)")
    translation_status = gr.Markdown()
    activity_log = gr.Textbox(label="Activity log", lines=8, interactive=False)
    history_md = gr.Markdown("_No actions yet._")
    source_mode.change(
        fn=on_mode_change,
        inputs=[source_mode],
        outputs=[upload_inputs, lookup_inputs, mode_hint],
    )
    preview_button.click(
        fn=run_preview,
        inputs=[
            source_mode,
            book_file,
            book_title,
            book_author,
            ia_identifier,
            use_ocr,
            force_archive_lookup,
            tesseract_cmd,
            poppler_path,
            ocr_profile,
            start_page,
            max_pages,
            activity_log,
            history_state,
        ],
        outputs=[
            preview_status,
            preview_text,
            prepared_source_path,
            prepared_source_file,
            activity_log,
            history_state,
            history_md,
        ],
    )
    run_button.click(
        fn=run_translation,
        inputs=[
            source_mode,
            book_file,
            book_title,
            book_author,
            ia_identifier,
            use_ocr,
            force_archive_lookup,
            tesseract_cmd,
            poppler_path,
            ocr_profile,
            start_page,
            max_pages,
            translator_backend,
            openai_model,
            openai_api_key,
            run_agents,
            style_polish,
            polish_profile,
            auto_mt_guidance,
            prepared_source_path,
            activity_log,
            history_state,
        ],
        outputs=[output_file, translation_status, activity_log, history_state, history_md],
    )
    qa_button.click(
        fn=run_qa_proofread_only,
        inputs=[
            book_file,
            run_agents,
            style_polish,
            polish_profile,
            activity_log,
            history_state,
        ],
        outputs=[output_file, translation_status, activity_log, history_state, history_md],
    )


if __name__ == "__main__":
    demo.queue(default_concurrency_limit=1, max_size=32).launch()
