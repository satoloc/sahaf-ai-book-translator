from __future__ import annotations

import re
import urllib.request
from pathlib import Path

from docx import Document

from book_translator import read_internet_archive_page_blocks, write_docx


def fetch_text(url: str) -> str:
    with urllib.request.urlopen(url, timeout=45) as resp:
        return resp.read().decode("utf-8", "ignore")


def extract_happy_prince_story(gutenberg_text: str) -> str:
    text = gutenberg_text.replace("\r\n", "\n")
    start_markers = [
        "THE HAPPY PRINCE\n\nHIGH above the city",
        "The Happy Prince.\n\nHIGH above the city",
    ]
    start = -1
    for marker in start_markers:
        start = text.find(marker)
        if start != -1:
            break
    if start == -1:
        start = text.find("HIGH above the city")
        if start == -1:
            return text.strip()

    end_candidates = [
        "\n\nTHE NIGHTINGALE AND THE ROSE",
        "\n\nThe Nightingale and the Rose",
        "\n\n*** END OF THE PROJECT GUTENBERG",
    ]
    end = -1
    for marker in end_candidates:
        idx = text.find(marker, start + 100)
        if idx != -1:
            end = idx
            break
    if end == -1:
        end = len(text)
    return text[start:end].strip()


def text_to_docx(text: str, output_path: Path) -> None:
    doc = Document()
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    for p in paragraphs:
        doc.add_paragraph(p)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> None:
    root = Path(__file__).resolve().parent
    out_dir = root / "trusted_sources"
    out_dir.mkdir(parents=True, exist_ok=True)

    gutenberg_url = "https://www.gutenberg.org/files/902/902-0.txt"
    gutenberg_full = fetch_text(gutenberg_url)
    (out_dir / "happy_prince_gutenberg_full_en.txt").write_text(
        gutenberg_full,
        encoding="utf-8",
    )

    story_only = extract_happy_prince_story(gutenberg_full)
    (out_dir / "happy_prince_gutenberg_story_en.txt").write_text(
        story_only,
        encoding="utf-8",
    )
    text_to_docx(story_only, out_dir / "happy_prince_gutenberg_story_en.docx")

    # Page-aligned English source for comparing PDF pages 20-40.
    page_blocks = read_internet_archive_page_blocks(
        identifier="happyprinceother00wild3",
        start_page=20,
        max_pages=21,
    )
    write_docx(
        paragraphs=[],
        output_path=out_dir / "happy_prince_ia_pages20_40_en.docx",
        page_blocks=page_blocks,
    )

    # Wikisource canonical page link for reference.
    wikisource_url = (
        "https://en.wikisource.org/wiki/"
        "The_Happy_Prince_and_Other_Tales/The_Happy_Prince"
    )
    (out_dir / "sources_used.txt").write_text(
        "Trusted sources used:\n"
        f"- Project Gutenberg: {gutenberg_url}\n"
        f"- Wikisource: {wikisource_url}\n"
        "- Internet Archive item metadata/text: "
        "https://archive.org/details/happyprinceother00wild3\n",
        encoding="utf-8",
    )

    print("Trusted English files generated under:", out_dir)


if __name__ == "__main__":
    main()
