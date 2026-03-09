from __future__ import annotations

import tempfile
from pathlib import Path
import sys

from docx import Document

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from book_translator import qa_proofread_docx, read_docx_paragraphs


def run() -> None:
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        src = tmp / "smoke_input.docx"
        out = tmp / "smoke_output.docx"

        doc = Document()
        doc.add_paragraph("Mutlu Prens bir heykeldir.")
        doc.add_paragraph('"Burada ne yapıyorsun?" dedi Dev.')
        doc.save(str(src))

        paragraphs = read_docx_paragraphs(src)
        assert len(paragraphs) == 2, "Failed to read source paragraphs"

        qa_proofread_docx(
            input_path=src,
            output_path=out,
            run_agents=True,
            style_polish=False,
        )
        assert out.exists(), "QA/proofread output docx not generated"

    print("Smoke test passed.")


if __name__ == "__main__":
    run()
