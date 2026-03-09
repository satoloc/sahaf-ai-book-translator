from __future__ import annotations

import argparse
import ctypes
import gzip
import json
import os
import re
import shutil
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

from docx import Document
from docx.enum.text import WD_BREAK
from pypdf import PdfReader
from tqdm import tqdm

import argostranslate.package
import argostranslate.translate
from quality_agents import (
    OCRSuccessAgent,
    TurkishEditorAgent,
    TurkishFormatAgent,
    build_quality_report,
    finalize_turkish_book_text,
    normalize_source_text,
)

try:
    import pytesseract
    from pdf2image import convert_from_path
    from PIL import ImageFilter, ImageOps
except ImportError:
    pytesseract = None
    convert_from_path = None

try:
    from transformers import AutoModelForSeq2SeqLM, AutoTokenizer, pipeline
except ImportError:
    AutoModelForSeq2SeqLM = None
    AutoTokenizer = None
    pipeline = None
try:
    import torch
except ImportError:
    torch = None
try:
    from openai import OpenAI
except ImportError:
    OpenAI = None


MAX_CHARS_PER_CHUNK = 240
OCR_PROFILE_SETTINGS = {
    "clean": {"psm": 6, "oem": 3, "min_conf": 35, "threshold": 150, "min_letters": 8},
    "balanced": {
        "psm": 6,
        "oem": 3,
        "min_conf": 45,
        "threshold": 160,
        "min_letters": 10,
    },
    "noisy": {"psm": 4, "oem": 3, "min_conf": 55, "threshold": 175, "min_letters": 12},
}
COMMON_EN_WORDS = {
    "the",
    "and",
    "of",
    "to",
    "in",
    "a",
    "is",
    "that",
    "for",
    "with",
    "as",
    "was",
    "on",
    "at",
    "by",
    "it",
    "from",
}
EN_STOPWORDS = COMMON_EN_WORDS | {
    "an",
    "or",
    "be",
    "been",
    "being",
    "were",
    "are",
    "am",
    "this",
    "these",
    "those",
    "which",
    "who",
    "whom",
    "whose",
    "into",
    "about",
    "over",
    "under",
    "than",
    "then",
    "them",
    "they",
    "their",
    "there",
    "here",
    "what",
    "when",
    "where",
    "would",
    "should",
    "could",
    "have",
    "has",
    "had",
    "not",
    "but",
    "you",
    "your",
    "our",
    "his",
    "her",
    "its",
    "he",
    "she",
    "we",
    "i",
    "me",
    "my",
    "mine",
    "us",
    "do",
    "did",
    "does",
}
NOISE_MARKERS = (
    "NY PUBLIC LIBRARY",
    "THE BRANCH LIBRARIES",
    "REFERENCEA",
    "INTERNET ARCHIVE",
    "ARCHIVE.ORG",
    "COLOUR PLATES",
    "HAPPY PRINCE AND OTHER TALES BY",
    "ILLUSTRATED BY",
    "NEWYORK: BRENTANO",
    "THE PALACE OF SANS-SOUCI",
    "SANS-SOUCI PALACE",
    "EN LOVELIEST OF THE JUEEN'S MAIDS ONUR",
    "THE HAPPY PRINCE",
)
RUNNING_HEADER_PATTERNS = (
    re.compile(r"\bTHE\s+HAPPY\s+PRINCE\b"),
    re.compile(r"\bHAPPY\s+PRINCE\s+AND\s+OTHER\s+TALES\b"),
    re.compile(r"\bOSCAR\s+WILDE\b"),
)
_OPUS_TRANSLATOR = None
_OPUS_TRANSLATOR_MODEL = None
_OPUS_LOAD_ERROR = ""
_POLISH_REWRITER = None
_POLISH_REWRITER_MODEL = None
_POLISH_LOAD_ERROR = ""
_OPENAI_CLIENT = None
DEFAULT_OPUS_MODEL = "Helsinki-NLP/opus-mt-tc-big-en-tr"
DEFAULT_OPENAI_MODEL = "gpt-5.1"
OPENAI_REQUEST_TIMEOUT_SECONDS = 90
OPENAI_MAX_RETRIES = 3
OPENAI_RETRY_BACKOFF_SECONDS = 2.0
OPUS_MODEL_CANDIDATES = [
    "Helsinki-NLP/opus-mt-tc-big-en-tr",
    "Helsinki-NLP/opus-mt-en-trk",
    "Helsinki-NLP/opus-mt-en-tr",
]
DEFAULT_POLISH_MODEL = "google/mt5-small"
POLISH_MODEL_CANDIDATES = [
    "google/mt5-base",
    "google/mt5-small",
]
DEFAULT_POLISH_STRENGTH = "strong"
DEFAULT_POLISH_CONTEXT_WINDOW = 1
DEFAULT_POLISH_SEGMENT_SIZE = 4
DEFAULT_POLISH_PROFILE = "balanced"
POLISH_PROFILE_SETTINGS = {
    "fast": {
        "model": "google/mt5-small",
        "strength": "medium",
        "context_window": 1,
        "segment_size": 3,
        "num_beams": 3,
        "decode_max_length": 280,
        "no_repeat_ngram_size": 2,
    },
    "balanced": {
        "model": "google/mt5-small",
        "strength": "strong",
        "context_window": 1,
        "segment_size": 4,
        "num_beams": 4,
        "decode_max_length": 360,
        "no_repeat_ngram_size": 3,
    },
    "quality": {
        "model": "google/mt5-base",
        "strength": "strong",
        "context_window": 2,
        "segment_size": 5,
        "num_beams": 5,
        "decode_max_length": 420,
        "no_repeat_ngram_size": 3,
    },
}


def detect_system_ram_gb() -> Optional[float]:
    try:
        if hasattr(ctypes, "windll"):
            class MEMORYSTATUSEX(ctypes.Structure):
                _fields_ = [
                    ("dwLength", ctypes.c_ulong),
                    ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong),
                    ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong),
                    ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                ]

            stat = MEMORYSTATUSEX()
            stat.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
                return stat.ullTotalPhys / (1024**3)
    except Exception:
        pass
    return None


def detect_cuda_vram_gb() -> Optional[float]:
    try:
        if torch is None or not torch.cuda.is_available():
            return None
        device_idx = torch.cuda.current_device()
        props = torch.cuda.get_device_properties(device_idx)
        return float(props.total_memory) / (1024**3)
    except Exception:
        return None


def adapt_polish_profile_for_hardware(
    requested_profile: str,
    auto_hardware_profile: bool = True,
) -> tuple[str, str]:
    if not auto_hardware_profile:
        return requested_profile, "hardware auto-tuning disabled"

    ram_gb = detect_system_ram_gb()
    vram_gb = detect_cuda_vram_gb()

    if requested_profile == "quality":
        if vram_gb is not None:
            if vram_gb < 5.0:
                return "fast", f"quality downgraded: low VRAM ({vram_gb:.1f} GB)"
            if vram_gb < 8.0:
                return "balanced", f"quality downgraded: moderate VRAM ({vram_gb:.1f} GB)"
            return "quality", f"quality kept: VRAM {vram_gb:.1f} GB"
        if ram_gb is not None:
            if ram_gb < 8.0:
                return "fast", f"quality downgraded: low RAM ({ram_gb:.1f} GB)"
            if ram_gb < 14.0:
                return "balanced", f"quality downgraded: moderate RAM ({ram_gb:.1f} GB)"
            return "quality", f"quality kept: RAM {ram_gb:.1f} GB"
        return "balanced", "quality downgraded: hardware metrics unavailable"

    if requested_profile == "balanced":
        if vram_gb is not None and vram_gb < 4.0:
            return "fast", f"balanced downgraded: low VRAM ({vram_gb:.1f} GB)"
        if ram_gb is not None and ram_gb < 6.0:
            return "fast", f"balanced downgraded: low RAM ({ram_gb:.1f} GB)"
        return "balanced", "balanced kept"

    return "fast", "fast kept"


def _first_existing_path(candidates: List[Path]) -> Optional[str]:
    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    return None


def detect_tesseract_cmd() -> Optional[str]:
    path_from_env = shutil.which("tesseract")
    if path_from_env:
        return path_from_env

    common_windows_paths = [
        Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
        Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
        Path.home() / r"AppData\Local\Programs\Tesseract-OCR\tesseract.exe",
    ]
    return _first_existing_path(common_windows_paths)


def detect_poppler_path() -> Optional[str]:
    pdftoppm_path = shutil.which("pdftoppm")
    if pdftoppm_path:
        return None

    winget_poppler_root = (
        Path.home()
        / r"AppData\Local\Microsoft\WinGet\Packages\oschwartz10612.Poppler_Microsoft.Winget.Source_8wekyb3d8bbwe"
    )
    winget_candidates: List[Path] = []
    if winget_poppler_root.exists():
        winget_candidates = list(winget_poppler_root.glob(r"poppler-*\Library\bin"))

    common_windows_paths = [
        Path(r"C:\Program Files\poppler\Library\bin"),
        Path(r"C:\Program Files (x86)\poppler\Library\bin"),
        Path.home() / r"AppData\Local\Programs\poppler\Library\bin",
        *winget_candidates,
    ]
    for candidate in common_windows_paths:
        if (candidate / "pdftoppm.exe").exists():
            return str(candidate)
    return None


def resolve_ocr_paths(
    tesseract_cmd: Optional[str],
    poppler_path: Optional[str],
) -> tuple[Optional[str], Optional[str]]:
    resolved_tesseract = tesseract_cmd.strip() if tesseract_cmd else detect_tesseract_cmd()
    resolved_poppler = poppler_path.strip() if poppler_path else detect_poppler_path()
    return resolved_tesseract or None, resolved_poppler or None


def ensure_en_to_tr_model() -> None:
    """Download/install the English->Turkish Argos model if missing."""
    installed_languages = argostranslate.translate.get_installed_languages()
    en_lang = next((lang for lang in installed_languages if lang.code == "en"), None)
    tr_lang = next((lang for lang in installed_languages if lang.code == "tr"), None)
    if en_lang and tr_lang:
        return

    print("English->Turkish model is not installed. Downloading now...")
    argostranslate.package.update_package_index()
    available_packages = argostranslate.package.get_available_packages()
    package = next(
        (
            pkg
            for pkg in available_packages
            if pkg.from_code == "en" and pkg.to_code == "tr"
        ),
        None,
    )
    if package is None:
        raise RuntimeError("Could not find English->Turkish model package.")

    download_path = package.download()
    argostranslate.package.install_from_path(download_path)
    print("Model installed successfully.")


def extract_paragraphs_from_text(text: str) -> List[str]:
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    if not paragraphs and text.strip():
        paragraphs = [line.strip() for line in text.splitlines() if line.strip()]
    return paragraphs


def preprocess_image_for_ocr(image, threshold: int = 160, aggressive: bool = False):
    """Improve contrast/sharpness to reduce OCR noise from scans."""
    working = image
    if aggressive:
        # Upscale first to recover small serif text in old scans.
        width, height = image.size
        working = image.resize((int(width * 1.5), int(height * 1.5)))
    grayscale = ImageOps.grayscale(working)
    autocontrast = ImageOps.autocontrast(grayscale, cutoff=2 if aggressive else 0)
    if aggressive:
        autocontrast = autocontrast.filter(ImageFilter.MedianFilter(size=3))
    sharpened = autocontrast.filter(ImageFilter.SHARPEN)
    # Fixed threshold suppresses background texture/noise.
    bw = sharpened.point(lambda px: 255 if px > threshold else 0)
    return bw


def extract_text_only_from_image(
    image,
    ocr_lang: str,
    ocr_psm: int,
    ocr_oem: int,
    ocr_min_conf: int,
) -> str:
    """
    Extract text tokens only (ignore non-text/noisy OCR regions).
    This avoids pulling random artifacts from illustrations.
    """
    if pytesseract is None:
        return ""

    config = f"--oem {ocr_oem} --psm {ocr_psm}"
    data = pytesseract.image_to_data(
        image,
        lang=ocr_lang,
        config=config,
        output_type=pytesseract.Output.DICT,
    )

    page_width, page_height = image.size
    lines: List[str] = []
    current_line_id = None
    current_words: List[str] = []
    current_conf_sum = 0.0
    current_conf_count = 0
    current_has_common_word = False

    block_line_map: dict[int, List[str]] = {}

    def flush_line(block_id: Optional[int]) -> None:
        nonlocal current_words, current_conf_sum, current_conf_count, current_has_common_word
        if not current_words or block_id is None:
            current_words = []
            current_conf_sum = 0.0
            current_conf_count = 0
            current_has_common_word = False
            return

        line_text = " ".join(current_words).strip()
        alpha_tokens = re.findall(r"[A-Za-z]+", line_text)
        avg_conf = (current_conf_sum / current_conf_count) if current_conf_count else 0.0
        long_single_token = len(alpha_tokens) == 1 and len(alpha_tokens[0]) >= 16
        keep_line = (
            len(alpha_tokens) >= 2
            or len(line_text) >= 12
            or long_single_token
            or current_has_common_word
        ) and avg_conf >= max(ocr_min_conf - 20, 15)

        if keep_line:
            block_line_map.setdefault(block_id, []).append(line_text)
            lines.append(line_text)

        current_words = []
        current_conf_sum = 0.0
        current_conf_count = 0
        current_has_common_word = False
    n = len(data.get("text", []))
    for i in range(n):
        text = (data["text"][i] or "").strip()
        conf_raw = str(data["conf"][i]).strip()
        try:
            conf = int(float(conf_raw))
        except ValueError:
            conf = -1

        block = data["block_num"][i]
        par = data["par_num"][i]
        line = data["line_num"][i]
        line_id = (block, par, line)

        if current_line_id is None:
            current_line_id = line_id
        if line_id != current_line_id:
            flush_line(current_line_id[0] if current_line_id else None)
            current_line_id = line_id

        try:
            left = int(data["left"][i])
            top = int(data["top"][i])
            width = int(data["width"][i])
            height = int(data["height"][i])
        except (ValueError, TypeError):
            left = top = width = height = 0

        # Drop improbable text regions (too tiny/huge or outside page).
        if width <= 0 or height <= 0:
            continue
        if left < 0 or top < 0 or left + width > page_width + 2 or top + height > page_height + 2:
            continue
        if height > int(page_height * 0.11):
            continue
        if width < 8 and height < 8:
            continue

        has_letters = bool(re.search(r"[A-Za-z]", text))
        if text and conf >= ocr_min_conf and has_letters:
            current_words.append(text)
            current_conf_sum += conf
            current_conf_count += 1
            if text.lower() in COMMON_EN_WORDS:
                current_has_common_word = True

    flush_line(current_line_id[0] if current_line_id else None)

    # Keep blocks that likely contain readable prose.
    # The previous threshold was too strict and dropped short dialog lines.
    filtered_lines: List[str] = []
    for block_id, block_lines in block_line_map.items():
        joined = " ".join(block_lines)
        alpha = re.findall(r"[A-Za-z]+", joined)
        if len(alpha) >= 6 or (len(block_lines) >= 2 and len(alpha) >= 4):
            filtered_lines.extend(block_lines)

    if not filtered_lines:
        filtered_lines = lines
    return "\n".join(filtered_lines).strip()


def score_ocr_text_quality(text: str) -> float:
    words = re.findall(r"[A-Za-z]+", text)
    if not words:
        return -999.0
    long_tokens = len([w for w in words if len(w) >= 18])
    avg_len = sum(len(w) for w in words) / len(words)
    symbol_count = len(re.findall(r"[^A-Za-z0-9\s.,;:!?'\-()]", text))
    return (len(words) * 1.2) - (long_tokens * 6.0) - abs(avg_len - 5.2) - (symbol_count * 0.2)


def score_paragraph_list_quality(paragraphs: List[str]) -> float:
    if not paragraphs:
        return -999.0
    joined = " ".join(paragraphs).strip()
    if not joined:
        return -999.0
    words = re.findall(r"[A-Za-z]+", joined)
    if not words:
        return -999.0
    repeated_runs = len(re.findall(r"(.)\1{6,}", joined))
    very_short_tokens = len([w for w in words if len(w) <= 1])
    long_tokens = len([w for w in words if len(w) >= 18])
    return (
        score_ocr_text_quality(joined)
        - (repeated_runs * 8.0)
        - (very_short_tokens * 0.5)
        - (long_tokens * 2.0)
    )


def score_english_likeness(paragraphs: List[str]) -> float:
    joined = " ".join(paragraphs).strip()
    words = re.findall(r"[A-Za-z]+", joined)
    if len(words) < 20:
        return -999.0
    lower_words = [w.lower() for w in words]
    common_hits = sum(1 for w in lower_words if w in COMMON_EN_WORDS)
    common_ratio = common_hits / max(len(lower_words), 1)
    letters = "".join(lower_words)
    vowels = sum(1 for ch in letters if ch in "aeiou")
    vowel_ratio = vowels / max(len(letters), 1)
    long_tokens = sum(1 for w in lower_words if len(w) >= 18)
    repeated_runs = len(re.findall(r"(.)\1{6,}", joined.lower()))
    return (
        (common_ratio * 100.0)
        + (len(words) / 80.0)
        - (abs(vowel_ratio - 0.38) * 60.0)
        - (long_tokens * 1.8)
        - (repeated_runs * 5.0)
    )


def ensure_source_looks_english(paragraphs: List[str], context: str) -> None:
    sample = [p for p in paragraphs if p.strip()][:180]
    joined = " ".join(sample)
    latin_words = re.findall(r"[A-Za-z]{2,}", joined)
    latin_letters = re.findall(r"[A-Za-z]", joined)
    non_ascii_letters = re.findall(r"[^\x00-\x7F]", joined)
    if len(non_ascii_letters) > max(60, int(len(latin_letters) * 0.65)):
        raise RuntimeError(
            "Extracted source contains high non-Latin script content "
            f"(source={context})."
        )
    if len(latin_words) < 24:
        raise RuntimeError(
            "Extracted source does not contain enough English word content "
            f"(source={context})."
        )
    score = score_english_likeness(sample)
    if score < 6.0:
        raise RuntimeError(
            "Extracted source text does not look like clean English body text "
            f"(score={score:.2f}, source={context}). "
            "Try a different Internet Archive identifier or disable IA fallback."
        )
    # Detect OCR letter-splitting noise such as "T he", "C L A S S I C".
    split_word_hits = len(re.findall(r"\b[A-Za-z]\s+[a-z]{2,}\b", joined))
    split_caps_runs = len(re.findall(r"\b(?:[A-Z]\s+){3,}[A-Z]\b", joined))
    alpha_words = re.findall(r"[A-Za-z]+", joined)
    single_char_ratio = (
        sum(1 for w in alpha_words if len(w) == 1) / max(len(alpha_words), 1)
    )
    is_archive_source = context.lower().startswith("archive:")
    if split_caps_runs >= 2:
        raise RuntimeError(
            "Extracted source appears to be OCR-noisy English "
            f"(split_hits={split_word_hits}, split_caps={split_caps_runs}, "
            f"single_char_ratio={single_char_ratio:.2f}, source={context})."
        )
    # Be strict for IA OCR candidates, but lenient for Gutenberg where token
    # patterns like "I am" can resemble split-word noise.
    if is_archive_source and (split_word_hits >= 24 or single_char_ratio > 0.22):
        raise RuntimeError(
            "Extracted source appears to be OCR-noisy English "
            f"(split_hits={split_word_hits}, split_caps={split_caps_runs}, "
            f"single_char_ratio={single_char_ratio:.2f}, source={context})."
        )


def is_noise_paragraph(text: str) -> bool:
    cleaned = text.strip()
    if not cleaned:
        return True

    uppercase = cleaned.upper()
    if any(marker in uppercase for marker in NOISE_MARKERS):
        return True

    words = re.findall(r"[A-Za-z]+", cleaned)
    if not words:
        return True
    if len(words) == 1 and len(words[0]) <= 1:
        return True

    one_char_count = sum(1 for w in words if len(w) == 1)
    if len(words) >= 10 and (one_char_count / len(words)) > 0.55:
        return True

    letters = "".join(words).lower()
    if letters:
        vowels = sum(1 for ch in letters if ch in "aeiou")
        vowel_ratio = vowels / len(letters)
        if len(words) >= 10 and vowel_ratio < 0.22:
            return True

    uppercase_letters = re.findall(r"[A-Z]", cleaned)
    all_letters = re.findall(r"[A-Za-z]", cleaned)
    upper_ratio = (len(uppercase_letters) / len(all_letters)) if all_letters else 0.0
    if upper_ratio > 0.95 and len(words) < 8:
        return True
    # Drop short all-caps/caption-like lines from scanned books.
    if (
        len(words) <= 10
        and upper_ratio > 0.78
        and not re.search(r"[.!?]", cleaned)
        and len(re.findall(r"[A-Z][A-Z\-']+", cleaned)) >= 2
    ):
        return True

    digits = re.findall(r"\d", cleaned)
    if len(digits) >= 8 and len(words) < 8:
        return True
    if re.search(r"(.)\1{8,}", cleaned):
        return True
    return False


def strip_running_headers(text: str) -> str:
    """
    Remove common running headers/footers from OCR text while keeping body content.
    Only strips known all-caps header phrases and isolated page numbers.
    """
    cleaned = text
    for pattern in RUNNING_HEADER_PATTERNS:
        cleaned = pattern.sub(" ", cleaned)
    cleaned = re.sub(r"\bPAGE\s+\d+\b", " ", cleaned)
    cleaned = re.sub(r"^\s*\d{1,3}\s*$", " ", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip()
    return cleaned


def clean_page_paragraphs(paragraphs: List[str]) -> List[str]:
    cleaned: List[str] = []
    for paragraph in paragraphs:
        normalized = normalize_source_text(strip_running_headers(paragraph))
        if not is_noise_paragraph(normalized):
            cleaned.append(normalized)
    return cleaned


def is_reasonable_rescue_paragraph(text: str) -> bool:
    words = re.findall(r"[A-Za-z]+", text)
    if len(words) < 3:
        return False
    long_enough = [w for w in words if len(w) >= 2]
    if len(long_enough) < 3:
        return False
    one_char_ratio = (len(words) - len(long_enough)) / len(words)
    if one_char_ratio > 0.35:
        return False
    avg_len = sum(len(w) for w in words) / len(words)
    if avg_len < 3.1:
        return False
    return True


def get_opus_translator(opus_model: str = DEFAULT_OPUS_MODEL):
    global _OPUS_TRANSLATOR, _OPUS_TRANSLATOR_MODEL, _OPUS_LOAD_ERROR
    if _OPUS_TRANSLATOR is not None and _OPUS_TRANSLATOR_MODEL == opus_model:
        return _OPUS_TRANSLATOR
    if pipeline is None or AutoTokenizer is None or AutoModelForSeq2SeqLM is None:
        _OPUS_LOAD_ERROR = "transformers is not installed with model/tokenizer support."
        return None

    candidates = [opus_model] + [m for m in OPUS_MODEL_CANDIDATES if m != opus_model]
    errors: List[str] = []
    for candidate in candidates:
        try:
            tokenizer = AutoTokenizer.from_pretrained(candidate)
            model = AutoModelForSeq2SeqLM.from_pretrained(candidate)
            if torch is not None:
                model.eval()

            def _translate_with_model(text: str, _m=model, _t=tokenizer) -> str:
                cleaned = text.strip()
                if not cleaned:
                    return ""
                encoded = _t(
                    [cleaned],
                    return_tensors="pt",
                    truncation=True,
                    max_length=512,
                )
                if torch is not None:
                    with torch.no_grad():
                        generated = _m.generate(**encoded, max_length=1024, num_beams=4)
                else:
                    generated = _m.generate(**encoded, max_length=1024, num_beams=4)
                decoded = _t.batch_decode(generated, skip_special_tokens=True)
                return decoded[0].strip() if decoded else ""

            _OPUS_TRANSLATOR = _translate_with_model
            _OPUS_TRANSLATOR_MODEL = candidate
            _OPUS_LOAD_ERROR = ""
            if candidate != opus_model:
                print(f"OPUS-MT loaded with fallback model: {candidate}")
            return _OPUS_TRANSLATOR
        except Exception as exc:
            errors.append(f"{candidate}: {exc}")

    _OPUS_LOAD_ERROR = " | ".join(errors[-3:]) if errors else "Unknown OPUS-MT load error"
    print(f"OPUS-MT unavailable, fallback may be used: {_OPUS_LOAD_ERROR}")
    _OPUS_TRANSLATOR = None
    _OPUS_TRANSLATOR_MODEL = None
    return _OPUS_TRANSLATOR


def get_turkish_polish_rewriter(polish_model: str = DEFAULT_POLISH_MODEL):
    global _POLISH_REWRITER, _POLISH_REWRITER_MODEL, _POLISH_LOAD_ERROR
    if _POLISH_REWRITER is not None and _POLISH_REWRITER_MODEL == polish_model:
        return _POLISH_REWRITER
    if AutoTokenizer is None or AutoModelForSeq2SeqLM is None:
        _POLISH_LOAD_ERROR = "transformers is not installed with model/tokenizer support."
        return None

    candidates = [polish_model] + [m for m in POLISH_MODEL_CANDIDATES if m != polish_model]
    errors: List[str] = []
    for candidate in candidates:
        try:
            tokenizer = AutoTokenizer.from_pretrained(candidate)
            model = AutoModelForSeq2SeqLM.from_pretrained(candidate)
            if torch is not None:
                model.eval()

            def _rewrite_turkish(
                text: str,
                previous: str = "",
                following: str = "",
                strength: str = DEFAULT_POLISH_STRENGTH,
                source_paragraphs: Optional[List[str]] = None,
                draft_paragraphs: Optional[List[str]] = None,
                num_beams: int = 4,
                decode_max_length: int = 360,
                no_repeat_ngram_size: int = 3,
                _m=model,
                _t=tokenizer,
            ) -> str:
                src = text.strip()
                has_segment_mode = bool(source_paragraphs and draft_paragraphs)
                if not src and not has_segment_mode:
                    return ""
                prev_clean = previous.strip()[:420]
                next_clean = following.strip()[:420]
                if strength == "strong":
                    style_line = (
                        "Roman uslubunu guclendir: cumle akisini iyilestir, gecisleri yumusat, "
                        "duygu ve anlatim dogalligi ekle; fakat olgu ekleme."
                    )
                elif strength == "medium":
                    style_line = "Roman uslubuna yaklastir, akiciligi artir, anlami koru."
                else:
                    style_line = "Hafif duzeltme yap; anlami bire bir koru."
                if has_segment_mode:
                    pairs: List[str] = []
                    for idx, (src_par, tr_par) in enumerate(
                        zip(source_paragraphs or [], draft_paragraphs or []), start=1
                    ):
                        src_par_clean = src_par.strip()[:420]
                        tr_par_clean = tr_par.strip()[:420]
                        pairs.append(
                            f"[P{idx}]\n"
                            f"SOURCE_EN: {src_par_clean}\n"
                            f"TR_DRAFT: {tr_par_clean}\n"
                            f"[/P{idx}]"
                        )
                    blocks = "\n\n".join(pairs)
                    prompt = (
                        "Asagidaki metin bir romandan alinmistir. "
                        "Her bir TR_DRAFT paragrafini, SOURCE_EN anlamina sadik kalarak yeniden yaz.\n"
                        f"{style_line}\n"
                        "Kurallar: Yeni bilgi ekleme; karakter adlarini koru; olay sirasini bozma.\n"
                        "CIKTI formati zorunlu: sadece [P1]...[/P1], [P2]...[/P2] ... etiketleri ile don.\n\n"
                        f"[ONCEKI_BAGLAM]\n{prev_clean}\n\n"
                        f"[SEGMENT]\n{blocks}\n\n"
                        f"[SONRAKI_BAGLAM]\n{next_clean}\n\n"
                        "[CIKTI]"
                    )
                else:
                    prompt = (
                        "Asagidaki metin bir romandan alinmistir. "
                        "Sadece [HEDEF] paragrafini yeniden yaz.\n"
                        f"{style_line}\n"
                        "Kurallar: Yeni bilgi ekleme; karakter adlarini koru; icerik sirasini bozma; "
                        "yalnizca HEDEF paragrafini dondur.\n\n"
                        f"[ONCEKI BAGLAM]\n{prev_clean}\n\n"
                        f"[HEDEF]\n{src}\n\n"
                        f"[SONRAKI BAGLAM]\n{next_clean}\n\n"
                        "[CIKTI]"
                    )
                encoded = _t(
                    [prompt],
                    return_tensors="pt",
                    truncation=True,
                    max_length=512,
                )
                if torch is not None:
                    with torch.no_grad():
                        generated = _m.generate(
                            **encoded,
                            max_length=decode_max_length,
                            num_beams=num_beams,
                            no_repeat_ngram_size=no_repeat_ngram_size,
                        )
                else:
                    generated = _m.generate(
                        **encoded,
                        max_length=decode_max_length,
                        num_beams=num_beams,
                        no_repeat_ngram_size=no_repeat_ngram_size,
                    )
                decoded = _t.batch_decode(generated, skip_special_tokens=True)
                if not decoded:
                    return ""
                raw = decoded[0].strip()
                cleaned = raw
                cleaned = re.sub(r"^\s*\[?CIKTI\]?\s*:?", "", cleaned, flags=re.IGNORECASE).strip()
                cleaned = re.sub(r"^\s*\[?HEDEF\]?\s*:?", "", cleaned, flags=re.IGNORECASE).strip()
                cleaned = re.sub(r"^\s*Yeniden yazim\s*:?", "", cleaned, flags=re.IGNORECASE).strip()
                return cleaned

            _POLISH_REWRITER = _rewrite_turkish
            _POLISH_REWRITER_MODEL = candidate
            _POLISH_LOAD_ERROR = ""
            if candidate != polish_model:
                print(f"Turkish polish model loaded with fallback: {candidate}")
            return _POLISH_REWRITER
        except Exception as exc:
            errors.append(f"{candidate}: {exc}")

    _POLISH_LOAD_ERROR = " | ".join(errors[-3:]) if errors else "Unknown polish model load error"
    print(f"Turkish polish model unavailable, style pass will be skipped: {_POLISH_LOAD_ERROR}")
    _POLISH_REWRITER = None
    _POLISH_REWRITER_MODEL = None
    return _POLISH_REWRITER


def _turkish_char_ratio(text: str) -> float:
    letters = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]", text)
    tr_chars = re.findall(r"[çğıöşüÇĞİÖŞÜ]", text)
    return (len(tr_chars) / len(letters)) if letters else 0.0


def _english_token_ratio(text: str) -> float:
    words = re.findall(r"[A-Za-z]+", text)
    if not words:
        return 0.0
    english_like = 0
    for w in words:
        lw = w.lower()
        if lw in COMMON_EN_WORDS:
            english_like += 1
        elif not re.search(r"[çğıöşüÇĞİÖŞÜ]", w) and len(w) >= 4:
            english_like += 1
    return english_like / len(words)


def _is_polish_output_better(
    original: str,
    candidate: str,
    polish_strength: str = DEFAULT_POLISH_STRENGTH,
) -> bool:
    src = original.strip()
    out = candidate.strip()
    if not src or not out:
        return False
    if polish_strength == "strong":
        min_len_ratio = 0.55
        max_len_ratio = 1.75
        max_english_delta = 0.12
    elif polish_strength == "medium":
        min_len_ratio = 0.60
        max_len_ratio = 1.55
        max_english_delta = 0.10
    else:
        min_len_ratio = 0.68
        max_len_ratio = 1.35
        max_english_delta = 0.07
    if len(out) < int(len(src) * min_len_ratio) or len(out) > int(len(src) * max_len_ratio):
        return False
    if _english_token_ratio(out) > (_english_token_ratio(src) + max_english_delta):
        return False
    if _turkish_char_ratio(out) + 0.015 < _turkish_char_ratio(src):
        return False
    return True


def _extract_tagged_polish_output(text: str, expected_count: int) -> Optional[List[str]]:
    matches = re.findall(r"\[P(\d+)\](.*?)\[/P\1\]", text, flags=re.DOTALL | re.IGNORECASE)
    if not matches:
        return None
    collected = {
        int(idx): re.sub(r"\s+", " ", content.strip())
        for idx, content in matches
    }
    if any(i not in collected for i in range(1, expected_count + 1)):
        return None
    return [collected[i] for i in range(1, expected_count + 1)]


def resolve_polish_settings(
    polish_profile: str,
    polish_model: Optional[str],
    polish_strength: Optional[str],
    polish_context_window: Optional[int],
    polish_segment_size: Optional[int],
    auto_hardware_profile: bool = True,
) -> dict:
    if polish_profile not in POLISH_PROFILE_SETTINGS:
        raise ValueError(f"Unknown polish profile: {polish_profile}")
    effective_profile, hardware_note = adapt_polish_profile_for_hardware(
        requested_profile=polish_profile,
        auto_hardware_profile=auto_hardware_profile,
    )
    resolved = POLISH_PROFILE_SETTINGS[effective_profile].copy()
    if polish_model:
        resolved["model"] = polish_model
    if polish_strength:
        resolved["strength"] = polish_strength
    if polish_context_window is not None and polish_context_window >= 0:
        resolved["context_window"] = polish_context_window
    if polish_segment_size is not None and polish_segment_size > 0:
        resolved["segment_size"] = polish_segment_size
    resolved["requested_profile"] = polish_profile
    resolved["effective_profile"] = effective_profile
    resolved["hardware_note"] = hardware_note
    return resolved


def polish_turkish_paragraphs(
    paragraphs: List[str],
    polish_model: str = DEFAULT_POLISH_MODEL,
    polish_strength: str = DEFAULT_POLISH_STRENGTH,
    context_window: int = DEFAULT_POLISH_CONTEXT_WINDOW,
    num_beams: int = 4,
    decode_max_length: int = 360,
    no_repeat_ngram_size: int = 3,
) -> List[str]:
    rewriter = get_turkish_polish_rewriter(polish_model=polish_model)
    if rewriter is None:
        print(
            "Turkish style-polish pass skipped because model is unavailable. "
            f"Reason: {_POLISH_LOAD_ERROR or 'unknown'}"
        )
        return paragraphs

    polished = list(paragraphs)
    page_indices = [i for i, p in enumerate(paragraphs) if p.strip().startswith("[PDF Page ")]

    def _rewrite_range(start: int, end: int) -> None:
        for i in range(start, end):
            paragraph = polished[i]
            text = paragraph.strip()
            if not text or len(text) < 24:
                continue
            if text.startswith("[PDF Page "):
                continue
            prev_chunks: List[str] = []
            next_chunks: List[str] = []
            for back in range(1, context_window + 1):
                j = i - back
                if j < start:
                    break
                prev_text = polished[j].strip()
                if prev_text and not prev_text.startswith("[PDF Page "):
                    prev_chunks.insert(0, prev_text)
            for fwd in range(1, context_window + 1):
                j = i + fwd
                if j >= end:
                    break
                next_text = polished[j].strip()
                if next_text and not next_text.startswith("[PDF Page "):
                    next_chunks.append(next_text)
            previous = " ".join(prev_chunks)
            following = " ".join(next_chunks)
            try:
                rewritten = rewriter(
                    text,
                    previous=previous,
                    following=following,
                    strength=polish_strength,
                    num_beams=num_beams,
                    decode_max_length=decode_max_length,
                    no_repeat_ngram_size=no_repeat_ngram_size,
                )
            except Exception:
                continue
            if _is_polish_output_better(text, rewritten, polish_strength=polish_strength):
                polished[i] = rewritten

    if page_indices:
        boundaries = page_indices + [len(paragraphs)]
        for idx in tqdm(range(len(page_indices)), desc="Polishing Turkish style"):
            start = boundaries[idx] + 1
            end = boundaries[idx + 1]
            if start < end:
                _rewrite_range(start, end)
    else:
        for i in tqdm(range(len(paragraphs)), desc="Polishing Turkish style"):
            _rewrite_range(i, i + 1)

    return polished


def polish_turkish_page_blocks(
    source_page_paragraphs: List[List[str]],
    translated_page_paragraphs: List[List[str]],
    polish_model: str = DEFAULT_POLISH_MODEL,
    polish_strength: str = DEFAULT_POLISH_STRENGTH,
    context_window: int = DEFAULT_POLISH_CONTEXT_WINDOW,
    segment_size: int = DEFAULT_POLISH_SEGMENT_SIZE,
    num_beams: int = 4,
    decode_max_length: int = 360,
    no_repeat_ngram_size: int = 3,
) -> List[List[str]]:
    rewriter = get_turkish_polish_rewriter(polish_model=polish_model)
    if rewriter is None:
        print(
            "Turkish page-level style polish skipped because model is unavailable. "
            f"Reason: {_POLISH_LOAD_ERROR or 'unknown'}"
        )
        return translated_page_paragraphs

    polished_pages: List[List[str]] = []
    page_count = min(len(source_page_paragraphs), len(translated_page_paragraphs))
    seg_size = max(1, segment_size)
    ctx = max(0, context_window)

    for page_idx in tqdm(range(page_count), desc="Polishing Turkish style (page batches)"):
        src_page = source_page_paragraphs[page_idx]
        tr_page = list(translated_page_paragraphs[page_idx])
        if not src_page or not tr_page:
            polished_pages.append(tr_page)
            continue

        prev_ctx_parts: List[str] = []
        next_ctx_parts: List[str] = []
        for back in range(1, ctx + 1):
            j = page_idx - back
            if j < 0:
                break
            if translated_page_paragraphs[j]:
                prev_ctx_parts.insert(0, " ".join(translated_page_paragraphs[j][-2:]))
        for fwd in range(1, ctx + 1):
            j = page_idx + fwd
            if j >= page_count:
                break
            if translated_page_paragraphs[j]:
                next_ctx_parts.append(" ".join(translated_page_paragraphs[j][:2]))
        prev_ctx = " ".join(prev_ctx_parts)[:420]
        next_ctx = " ".join(next_ctx_parts)[:420]

        out_page: List[str] = []
        pair_count = min(len(src_page), len(tr_page))
        for start in range(0, pair_count, seg_size):
            end = min(start + seg_size, pair_count)
            src_seg = src_page[start:end]
            tr_seg = tr_page[start:end]
            if not tr_seg:
                continue
            try:
                rewritten = rewriter(
                    "",
                    previous=prev_ctx,
                    following=next_ctx,
                    strength=polish_strength,
                    source_paragraphs=src_seg,
                    draft_paragraphs=tr_seg,
                    num_beams=num_beams,
                    decode_max_length=decode_max_length,
                    no_repeat_ngram_size=no_repeat_ngram_size,
                )
                parsed = _extract_tagged_polish_output(rewritten, expected_count=len(tr_seg))
            except Exception:
                parsed = None
            if not parsed:
                out_page.extend(tr_seg)
                continue
            for old_par, new_par in zip(tr_seg, parsed):
                if _is_polish_output_better(old_par, new_par, polish_strength=polish_strength):
                    out_page.append(new_par)
                else:
                    out_page.append(old_par)
        # Keep any tail that could not be aligned.
        if len(tr_page) > pair_count:
            out_page.extend(tr_page[pair_count:])
        polished_pages.append(out_page)

    if len(translated_page_paragraphs) > page_count:
        polished_pages.extend(translated_page_paragraphs[page_count:])
    return polished_pages


def resolve_ocr_settings(
    ocr_profile: str,
    ocr_psm: int,
    ocr_oem: int,
    ocr_min_conf: int,
) -> dict:
    if ocr_profile not in OCR_PROFILE_SETTINGS:
        raise ValueError(f"Unknown OCR profile: {ocr_profile}")
    base = OCR_PROFILE_SETTINGS[ocr_profile].copy()
    base["psm"] = ocr_psm if ocr_psm >= 0 else base["psm"]
    base["oem"] = ocr_oem if ocr_oem >= 0 else base["oem"]
    base["min_conf"] = ocr_min_conf if ocr_min_conf >= 0 else base["min_conf"]
    return base


def ocr_pdf_page(
    input_path: Path,
    page_number: int,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    ocr_lang: str = "eng",
    ocr_psm: int = 6,
    ocr_oem: int = 3,
    ocr_min_conf: int = 45,
    ocr_threshold: int = 160,
    ocr_min_letters: int = 10,
    aggressive_ocr: bool = False,
) -> str:
    if pytesseract is None or convert_from_path is None:
        raise RuntimeError(
            "OCR libraries are not installed. Run: pip install -r requirements.txt"
        )
    if tesseract_cmd:
        pytesseract.pytesseract.tesseract_cmd = tesseract_cmd

    try:
        images = convert_from_path(
            str(input_path),
            dpi=300,
            first_page=page_number,
            last_page=page_number,
            poppler_path=poppler_path,
        )
    except Exception as exc:
        raise RuntimeError(
            "OCR failed while rasterizing PDF page. Ensure Poppler is installed "
            "or pass --poppler-path."
        ) from exc
    if not images:
        return ""
    base_image = images[0]
    variant_inputs = [
        (preprocess_image_for_ocr(base_image, threshold=ocr_threshold), ocr_psm, ocr_min_conf),
    ]
    if aggressive_ocr:
        variant_inputs.extend(
            [
                (
                    preprocess_image_for_ocr(
                        base_image,
                        threshold=max(120, ocr_threshold - 18),
                        aggressive=True,
                    ),
                    4,
                    max(ocr_min_conf - 10, 22),
                ),
                (
                    preprocess_image_for_ocr(
                        base_image,
                        threshold=min(210, ocr_threshold + 14),
                        aggressive=True,
                    ),
                    6,
                    max(ocr_min_conf - 8, 22),
                ),
            ]
        )

    best_text = ""
    best_score = -999.0
    for processed_image, variant_psm, variant_min_conf in variant_inputs:
        candidate_text = extract_text_only_from_image(
            processed_image,
            ocr_lang=ocr_lang,
            ocr_psm=variant_psm,
            ocr_oem=ocr_oem,
            ocr_min_conf=variant_min_conf,
        )
        candidate_score = score_ocr_text_quality(candidate_text)
        if candidate_score > best_score:
            best_score = candidate_score
            best_text = candidate_text
    text = best_text
    # Skip pages that likely contain only drawings/ornaments.
    if len(re.findall(r"[A-Za-z]", text)) < ocr_min_letters:
        return ""
    return text


def read_pdf_paragraphs(
    input_path: Path,
    use_ocr: bool = False,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    ocr_lang: str = "eng",
    ocr_psm: int = 6,
    ocr_oem: int = 3,
    ocr_min_conf: int = 45,
    ocr_profile: str = "auto",
    start_page: int = 1,
    min_text_chars_before_ocr: int = 15,
    max_pages: Optional[int] = None,
    aggressive_ocr: bool = False,
) -> List[str]:
    page_blocks = read_pdf_page_blocks(
        input_path=input_path,
        use_ocr=use_ocr,
        tesseract_cmd=tesseract_cmd,
        poppler_path=poppler_path,
        ocr_lang=ocr_lang,
        ocr_psm=ocr_psm,
        ocr_oem=ocr_oem,
        ocr_min_conf=ocr_min_conf,
        ocr_profile=ocr_profile,
        start_page=start_page,
        min_text_chars_before_ocr=min_text_chars_before_ocr,
        max_pages=max_pages,
        aggressive_ocr=aggressive_ocr,
    )
    flat: List[str] = []
    for _, paragraphs in page_blocks:
        flat.extend(paragraphs)
    return flat


def read_pdf_page_blocks(
    input_path: Path,
    use_ocr: bool = False,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    ocr_lang: str = "eng",
    ocr_psm: int = 6,
    ocr_oem: int = 3,
    ocr_min_conf: int = 45,
    ocr_profile: str = "auto",
    start_page: int = 1,
    min_text_chars_before_ocr: int = 15,
    max_pages: Optional[int] = None,
    aggressive_ocr: bool = False,
) -> List[Tuple[int, List[str]]]:
    if use_ocr:
        tesseract_cmd, poppler_path = resolve_ocr_paths(tesseract_cmd, poppler_path)
        if not tesseract_cmd:
            raise RuntimeError(
                "Could not locate Tesseract automatically. Install it or pass --tesseract-cmd."
            )

    selected_profile = ocr_profile
    profile_settings = None

    reader = PdfReader(str(input_path))
    page_blocks: List[Tuple[int, List[str]]] = []
    processed_pages = 0
    for page_number, page in enumerate(reader.pages, start=1):
        if page_number < start_page:
            continue
        if max_pages is not None and processed_pages >= max_pages:
            break
        text = page.extract_text() or ""
        page_paragraphs = extract_paragraphs_from_text(text)
        direct_page_paragraphs = list(page_paragraphs)
        raw_page_paragraphs = list(page_paragraphs)
        text_len = len(" ".join(page_paragraphs))
        direct_score = score_paragraph_list_quality(direct_page_paragraphs)
        should_try_ocr = text_len < min_text_chars_before_ocr or direct_score < 8.0
        if use_ocr and should_try_ocr:
            if profile_settings is None:
                if selected_profile == "auto":
                    probe_balanced = resolve_ocr_settings(
                        "balanced", ocr_psm, ocr_oem, ocr_min_conf
                    )
                    probe_noisy = resolve_ocr_settings(
                        "noisy", ocr_psm, ocr_oem, ocr_min_conf
                    )
                    balanced_text = ocr_pdf_page(
                        input_path=input_path,
                        page_number=page_number,
                        tesseract_cmd=tesseract_cmd,
                        poppler_path=poppler_path,
                        ocr_lang=ocr_lang,
                        ocr_psm=probe_balanced["psm"],
                        ocr_oem=probe_balanced["oem"],
                        ocr_min_conf=probe_balanced["min_conf"],
                        ocr_threshold=probe_balanced["threshold"],
                        ocr_min_letters=probe_balanced["min_letters"],
                        aggressive_ocr=aggressive_ocr,
                    )
                    noisy_text = ocr_pdf_page(
                        input_path=input_path,
                        page_number=page_number,
                        tesseract_cmd=tesseract_cmd,
                        poppler_path=poppler_path,
                        ocr_lang=ocr_lang,
                        ocr_psm=probe_noisy["psm"],
                        ocr_oem=probe_noisy["oem"],
                        ocr_min_conf=probe_noisy["min_conf"],
                        ocr_threshold=probe_noisy["threshold"],
                        ocr_min_letters=probe_noisy["min_letters"],
                        aggressive_ocr=aggressive_ocr,
                    )
                    selected_profile = (
                        "balanced"
                        if score_ocr_text_quality(balanced_text)
                        >= score_ocr_text_quality(noisy_text)
                        else "noisy"
                    )
                    profile_settings = resolve_ocr_settings(
                        selected_profile, ocr_psm, ocr_oem, ocr_min_conf
                    )
                    ocr_text = balanced_text if selected_profile == "balanced" else noisy_text
                else:
                    profile_settings = resolve_ocr_settings(
                        selected_profile, ocr_psm, ocr_oem, ocr_min_conf
                    )
                    ocr_text = ocr_pdf_page(
                        input_path=input_path,
                        page_number=page_number,
                        tesseract_cmd=tesseract_cmd,
                        poppler_path=poppler_path,
                        ocr_lang=ocr_lang,
                        ocr_psm=profile_settings["psm"],
                        ocr_oem=profile_settings["oem"],
                        ocr_min_conf=profile_settings["min_conf"],
                        ocr_threshold=profile_settings["threshold"],
                        ocr_min_letters=profile_settings["min_letters"],
                        aggressive_ocr=aggressive_ocr,
                    )
            else:
                ocr_text = ocr_pdf_page(
                    input_path=input_path,
                    page_number=page_number,
                    tesseract_cmd=tesseract_cmd,
                    poppler_path=poppler_path,
                    ocr_lang=ocr_lang,
                    ocr_psm=profile_settings["psm"],
                    ocr_oem=profile_settings["oem"],
                    ocr_min_conf=profile_settings["min_conf"],
                    ocr_threshold=profile_settings["threshold"],
                    ocr_min_letters=profile_settings["min_letters"],
                    aggressive_ocr=aggressive_ocr,
                )
            ocr_paragraphs = extract_paragraphs_from_text(ocr_text)
            if ocr_paragraphs:
                ocr_score = score_paragraph_list_quality(ocr_paragraphs)
                # Prefer OCR only when it is clearly better than embedded PDF text.
                if ocr_score > (direct_score + 1.0):
                    page_paragraphs = ocr_paragraphs
                    raw_page_paragraphs = list(ocr_paragraphs)
                else:
                    page_paragraphs = direct_page_paragraphs
                    raw_page_paragraphs = list(direct_page_paragraphs)
        page_paragraphs = clean_page_paragraphs(page_paragraphs)
        if not page_paragraphs and raw_page_paragraphs:
            rescued: List[str] = []
            for paragraph in raw_page_paragraphs:
                normalized = normalize_source_text(paragraph)
                if len(re.findall(r"[A-Za-z]", normalized)) >= 8 and is_reasonable_rescue_paragraph(
                    normalized
                ):
                    rescued.append(normalized)
            # Keep some text on pages where aggressive denoising removed everything.
            page_paragraphs = rescued[:3]
        # Preserve page boundaries even when OCR/text extraction yields no paragraph.
        page_blocks.append((page_number, page_paragraphs))
        processed_pages += 1
    return page_blocks


def read_docx_paragraphs(input_path: Path) -> List[str]:
    doc = Document(str(input_path))
    return [p.text.strip() for p in doc.paragraphs if p.text.strip()]


def extract_pdf_title_author(input_path: Path) -> tuple[str, str]:
    try:
        reader = PdfReader(str(input_path))
        metadata = reader.metadata or {}
        title = str(getattr(metadata, "title", "") or metadata.get("/Title", "") or "").strip()
        author = str(getattr(metadata, "author", "") or metadata.get("/Author", "") or "").strip()
    except Exception:
        title = ""
        author = ""
    if not title:
        title = input_path.stem.replace("_", " ").replace("-", " ").strip()
    return title, author


def evaluate_pdf_ocr_health(
    input_path: Path,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    ocr_lang: str = "eng",
    ocr_psm: int = 6,
    ocr_oem: int = 3,
    ocr_min_conf: int = 45,
    ocr_profile: str = "auto",
    start_page: int = 1,
    sample_pages: int = 3,
    aggressive_ocr: bool = False,
) -> tuple[bool, str]:
    sample_blocks = read_pdf_page_blocks(
        input_path=input_path,
        use_ocr=True,
        tesseract_cmd=tesseract_cmd,
        poppler_path=poppler_path,
        ocr_lang=ocr_lang,
        ocr_psm=ocr_psm,
        ocr_oem=ocr_oem,
        ocr_min_conf=ocr_min_conf,
        ocr_profile=ocr_profile,
        start_page=start_page,
        max_pages=max(1, sample_pages),
        aggressive_ocr=aggressive_ocr,
    )
    sample_paragraphs = [p for _, paragraphs in sample_blocks for p in paragraphs if p.strip()]
    if len(sample_paragraphs) < 6:
        return True, f"Low OCR sample text volume ({len(sample_paragraphs)} paragraphs)."
    ocr_result = OCRSuccessAgent().evaluate(sample_paragraphs)
    if not ocr_result.ocr_successful or ocr_result.suspicious_paragraphs >= 2:
        return (
            True,
            "OCR sample quality is weak "
            f"(suspicious={ocr_result.suspicious_paragraphs}/{ocr_result.total_paragraphs}).",
        )
    return (
        False,
        "OCR sample quality looks usable "
        f"(suspicious={ocr_result.suspicious_paragraphs}/{ocr_result.total_paragraphs}).",
    )


def _normalize_search_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").lower()).strip()


def search_internet_archive_identifier(title: str, author: str = "", rows: int = 20) -> str:
    identifiers = search_internet_archive_identifiers(title=title, author=author, rows=rows)
    if not identifiers:
        raise RuntimeError("No Internet Archive text item found for this book query.")
    return identifiers[0]


def search_internet_archive_identifiers(title: str, author: str = "", rows: int = 30) -> List[str]:
    normalized_title = _normalize_search_text(title)
    normalized_author = _normalize_search_text(author)
    if not normalized_title:
        raise RuntimeError("Book title is required for Internet Archive search.")

    query_parts = [
        f'title:("{title}")',
        "mediatype:texts",
        "(language:eng OR language:en OR language:english)",
    ]
    if author.strip():
        query_parts.append(f'(creator:("{author}") OR author:("{author}"))')
    query = " AND ".join(query_parts)
    params = {
        "q": query,
        "fl[]": ["identifier", "title", "creator", "language", "mediatype"],
        "sort[]": "downloads desc",
        "rows": str(max(5, rows)),
        "page": "1",
        "output": "json",
    }
    encoded = urllib.parse.urlencode(params, doseq=True)
    url = f"https://archive.org/advancedsearch.php?{encoded}"
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            payload = json.loads(resp.read().decode("utf-8", "ignore"))
    except urllib.error.URLError as exc:
        raise RuntimeError("Could not search Internet Archive.") from exc

    docs = payload.get("response", {}).get("docs", [])

    def _score(doc: dict) -> float:
        score = 0.0
        doc_title = _normalize_search_text(str(doc.get("title", "")))
        doc_identifier = _normalize_search_text(str(doc.get("identifier", "")))
        creator_value = doc.get("creator", "")
        if isinstance(creator_value, list):
            creator_text = " ".join(str(x) for x in creator_value)
        else:
            creator_text = str(creator_value)
        doc_creator = _normalize_search_text(creator_text)
        doc_lang = _normalize_search_text(str(doc.get("language", "")))
        if normalized_title and normalized_title in doc_title:
            score += 5.0
        title_terms = [t for t in re.findall(r"[a-z0-9]+", normalized_title) if len(t) >= 3]
        if title_terms:
            score += min(3.0, sum(1.0 for term in title_terms if term in doc_title) * 0.5)
        if normalized_author and normalized_author in doc_creator:
            score += 4.0
        if "english" in doc_lang or doc_lang in {"eng", "en"}:
            score += 1.0
        if "hindi" in doc_lang or doc_lang in {"hin", "hi"}:
            score -= 8.0
        if any(k in doc_title for k in ("telugu", "hindi", "tamil", "bengali", "marathi", "malayalam")):
            score -= 8.0
        if any(k in doc_identifier for k in ("telugu", "hindi", "tamil", "bengali", "marathi", "malayalam")):
            score -= 10.0
        if str(doc.get("mediatype", "")).lower() == "texts":
            score += 0.5
        return score

    ranked = sorted(docs, key=_score, reverse=True)
    out: List[str] = []
    for doc in ranked:
        if _score(doc) < -1.0:
            continue
        identifier = str(doc.get("identifier", "")).strip()
        if not identifier:
            continue
        if identifier not in out:
            out.append(identifier)
    return out


def fetch_ia_metadata(identifier: str) -> dict:
    url = f"https://archive.org/metadata/{identifier}"
    try:
        with urllib.request.urlopen(url, timeout=30) as resp:
            return json.loads(resp.read().decode("utf-8", "ignore"))
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Could not fetch Internet Archive metadata: {identifier}") from exc


def search_gutenberg_text_url(title: str, author: str = "") -> tuple[str, str]:
    query_candidates = []
    clean_title = re.sub(r"^\s*the\s+", "", title.strip(), flags=re.IGNORECASE)
    query_candidates.append(f"{title} {author}".strip())
    if clean_title and clean_title.lower() != title.strip().lower():
        query_candidates.append(f"{clean_title} {author}".strip())
    query_candidates.append(title.strip())
    if clean_title:
        query_candidates.append(clean_title)

    results: List[dict] = []
    for query in [q for q in query_candidates if q]:
        params = urllib.parse.urlencode({"search": query})
        url = f"https://gutendex.com/books/?{params}"
        try:
            with urllib.request.urlopen(url, timeout=30) as resp:
                payload = json.loads(resp.read().decode("utf-8", "ignore"))
        except urllib.error.URLError:
            continue
        found = payload.get("results", []) or []
        if found:
            results = found
            break
    if not results:
        raise RuntimeError("No Gutenberg match found for this title/author.")

    def _score(item: dict) -> float:
        score = 0.0
        title_norm = _normalize_search_text(str(item.get("title", "")))
        author_names = " ".join(
            _normalize_search_text(str(a.get("name", ""))) for a in (item.get("authors") or [])
        )
        query_title = _normalize_search_text(title)
        query_author = _normalize_search_text(author)
        if query_title and query_title in title_norm:
            score += 4.0
        if query_author and query_author in author_names:
            score += 3.0
        langs = [str(x).lower() for x in (item.get("languages") or [])]
        if "en" in langs:
            score += 2.0
        score += min(2.0, float(item.get("download_count") or 0) / 10000.0)
        return score

    ranked = sorted(results, key=_score, reverse=True)
    for item in ranked:
        formats = item.get("formats") or {}
        txt_url = (
            formats.get("text/plain; charset=utf-8")
            or formats.get("text/plain")
            or formats.get("text/plain; charset=us-ascii")
        )
        if not txt_url:
            continue
        return str(item.get("title", "")).strip(), str(txt_url)
    raise RuntimeError("Gutenberg match found, but no plain text format is available.")


def _trim_gutenberg_boilerplate(raw_text: str) -> str:
    text = raw_text.replace("\r\n", "\n")
    start_markers = [
        "*** START OF THE PROJECT GUTENBERG EBOOK",
        "*** START OF THIS PROJECT GUTENBERG EBOOK",
    ]
    end_markers = [
        "*** END OF THE PROJECT GUTENBERG EBOOK",
        "*** END OF THIS PROJECT GUTENBERG EBOOK",
    ]
    start = -1
    for m in start_markers:
        idx = text.find(m)
        if idx != -1:
            start = text.find("\n", idx)
            break
    end = -1
    for m in end_markers:
        idx = text.find(m)
        if idx != -1:
            end = idx
            break
    if start != -1:
        text = text[start + 1 :]
    if end != -1:
        text = text[:end]
    return text.strip()


def _extract_story_by_title(raw_text: str, story_title: str) -> str:
    text = _trim_gutenberg_boilerplate(raw_text)
    if not story_title.strip():
        return text
    normalized = text.replace("\r\n", "\n")

    def _norm(s: str) -> str:
        s = s.upper().replace("&", " AND ")
        s = re.sub(r"[^A-Z0-9\\s]", " ", s)
        s = re.sub(r"\\s+", " ", s).strip()
        return s

    target = _norm(story_title)
    lines = normalized.split("\n")
    start_idx = -1
    # Pass 1: exact heading match.
    for i, line in enumerate(lines):
        ln = _norm(line)
        if ln == target:
            start_idx = i
            break
    # Pass 2: relaxed match if exact heading is unavailable.
    if start_idx == -1:
        for i, line in enumerate(lines):
            ln = _norm(line)
            if not ln:
                continue
            # Avoid TOC-like lines with trailing page numbers.
            if re.search(r"\b\d+\b", ln):
                continue
            if ln.startswith(target) or target in ln:
                start_idx = i
                break
    if start_idx == -1:
        return text

    end_idx = len(lines)
    for j in range(start_idx + 1, len(lines)):
        ln = _norm(lines[j])
        if not ln:
            continue
        # Likely next story heading in collection.
        if len(ln) >= 6 and len(ln.split()) <= 8 and re.fullmatch(r"[A-Z0-9\\s]+", ln):
            if ln != target:
                end_idx = j
                break
    body = "\n".join(lines[start_idx + 1 : end_idx]).strip()
    return body if len(body) > 250 else "\n".join(lines[start_idx:]).strip()


def list_ia_text_filenames(metadata: dict) -> List[str]:
    file_names = [f.get("name", "") for f in metadata.get("files", [])]
    allowed_suffixes = (
        "_djvu.xml",
        "_djvu.txt",
        "_hocr_searchtext.txt.gz",
    )
    out: List[str] = []
    for suffix in allowed_suffixes:
        out.extend([name for name in file_names if name.endswith(suffix)])
    return out


def download_ia_file_text(identifier: str, filename: str) -> str:
    url = f"https://archive.org/download/{identifier}/{filename}"
    try:
        with urllib.request.urlopen(url, timeout=45) as resp:
            raw = resp.read()
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Could not download IA file: {filename}") from exc

    if filename.endswith(".gz"):
        raw = gzip.decompress(raw)
    return raw.decode("utf-8", "ignore")


def parse_ia_djvu_xml_page_blocks(xml_text: str) -> List[Tuple[int, List[str]]]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        raise RuntimeError("Internet Archive djvu.xml parse failed") from exc

    page_blocks: List[Tuple[int, List[str]]] = []
    objects = root.findall(".//OBJECT")
    for page_index, obj in enumerate(objects, start=1):
        page_paragraphs: List[str] = []
        paragraph_nodes = obj.findall(".//HIDDENTEXT//PARAGRAPH")
        for paragraph in paragraph_nodes:
            line_texts: List[str] = []
            for line in paragraph.findall(".//LINE"):
                words = []
                for word in line.findall(".//WORD"):
                    token = (word.text or "").strip()
                    if token:
                        words.append(token)
                joined_line = " ".join(words).strip()
                if joined_line:
                    line_texts.append(joined_line)
            paragraph_text = " ".join(line_texts).strip()
            if paragraph_text:
                page_paragraphs.append(paragraph_text)

        cleaned = clean_page_paragraphs(page_paragraphs)
        if not cleaned and page_paragraphs:
            cleaned = page_paragraphs[:3]
        page_blocks.append((page_index, cleaned))
    return page_blocks


def parse_ia_text_page_blocks(text: str) -> List[Tuple[int, List[str]]]:
    # IA plain text commonly uses form-feed as page split.
    raw_pages = text.replace("\r\n", "\n").split("\f")
    page_blocks: List[Tuple[int, List[str]]] = []
    for page_index, raw_page in enumerate(raw_pages, start=1):
        page_paragraphs = extract_paragraphs_from_text(raw_page)
        cleaned = clean_page_paragraphs(page_paragraphs)
        if not cleaned and page_paragraphs:
            cleaned = page_paragraphs[:3]
        page_blocks.append((page_index, cleaned))
    return page_blocks


def select_best_ia_text_source(identifier: str, metadata: dict) -> Tuple[str, List[Tuple[int, List[str]]]]:
    candidates = list_ia_text_filenames(metadata)
    if not candidates:
        raise RuntimeError(
            f"No IA OCR text file found for item '{identifier}' (.djvu.xml/.djvu.txt)."
        )

    best_filename = ""
    best_blocks: List[Tuple[int, List[str]]] = []
    best_score = -9999.0
    fallback_filename = ""
    fallback_blocks: List[Tuple[int, List[str]]] = []
    fallback_score = -9999.0

    # Slight preference toward XML because of page-aware structure.
    suffix_bonus = {
        "_djvu.xml": 0.6,
        "_djvu.txt": 0.4,
        "_hocr_searchtext.txt.gz": 0.2,
    }

    for filename in candidates:
        try:
            ia_text = download_ia_file_text(identifier, filename)
            if filename.endswith("_djvu.xml"):
                blocks = parse_ia_djvu_xml_page_blocks(ia_text)
            else:
                blocks = parse_ia_text_page_blocks(ia_text)
        except Exception:
            continue

        sample_paragraphs: List[str] = []
        for _, paragraphs in blocks[:30]:
            sample_paragraphs.extend(paragraphs[:4])
        sample_score = score_paragraph_list_quality(sample_paragraphs)
        english_score = score_english_likeness(sample_paragraphs)
        joined_sample = " ".join(sample_paragraphs)
        split_word_hits = len(re.findall(r"\b[A-Za-z]\s+[a-z]{2,}\b", joined_sample))
        split_caps_runs = len(re.findall(r"\b(?:[A-Z]\s+){3,}[A-Z]\b", joined_sample))
        alpha_words = re.findall(r"[A-Za-z]+", joined_sample)
        single_char_ratio = (
            sum(1 for w in alpha_words if len(w) == 1) / max(len(alpha_words), 1)
        )
        noise_penalty = (
            (split_word_hits * 0.8)
            + (split_caps_runs * 4.0)
            + (max(0.0, single_char_ratio - 0.12) * 80.0)
        )
        bonus = 0.0
        for suffix, value in suffix_bonus.items():
            if filename.endswith(suffix):
                bonus = value
                break
        # Prefer sources that look like actual English narrative text.
        total_score = sample_score + bonus + (english_score * 1.4) - noise_penalty
        if total_score > fallback_score:
            fallback_score = total_score
            fallback_filename = filename
            fallback_blocks = blocks

        # Ignore pseudo single-page text dumps for page-range workflows.
        if len(blocks) < 10:
            continue
        if english_score < 2.0:
            continue
        if total_score > best_score:
            best_score = total_score
            best_filename = filename
            best_blocks = blocks

    if not best_filename or not best_blocks:
        if fallback_filename and fallback_blocks:
            fallback_sample: List[str] = []
            for _, paragraphs in fallback_blocks[:30]:
                fallback_sample.extend(paragraphs[:4])
            if score_english_likeness(fallback_sample) < 2.0:
                raise RuntimeError(
                    f"IA candidates for '{identifier}' do not look like English narrative text."
                )
            print(
                "IA candidate with stable page boundaries not found; "
                f"using fallback text source: {fallback_filename}"
            )
            return fallback_filename, fallback_blocks
        raise RuntimeError(f"Could not parse IA text candidates for item '{identifier}'.")

    print(f"IA text candidate selected: {best_filename} (score={best_score:.2f})")
    return best_filename, best_blocks


def read_internet_archive_page_blocks(
    identifier: str,
    start_page: int = 1,
    max_pages: Optional[int] = None,
) -> List[Tuple[int, List[str]]]:
    metadata = fetch_ia_metadata(identifier)
    _, page_blocks = select_best_ia_text_source(identifier, metadata)

    selected: List[Tuple[int, List[str]]] = []
    for page_number, page_paragraphs in page_blocks:
        if page_number < start_page:
            continue
        if max_pages is not None and len(selected) >= max_pages:
            break
        selected.append((page_number, page_paragraphs))
    if not selected:
        raise RuntimeError(
            "IA text source did not provide requested page range; fallback to local extraction is needed."
        )
    return selected


def prepare_archive_english_source(
    title: str,
    author: str = "",
    output_dir: Optional[Path] = None,
    ia_identifier: Optional[str] = None,
    start_page: int = 1,
    max_pages: Optional[int] = None,
) -> dict:
    identifier = (ia_identifier or "").strip()
    attempted_identifiers: List[str] = []
    if identifier:
        candidate_identifiers = [identifier]
    else:
        candidate_identifiers = search_internet_archive_identifiers(title=title, author=author, rows=35)
    if not candidate_identifiers:
        raise RuntimeError("No Internet Archive candidates found for this title/author.")

    selected_identifier = ""
    selected_blocks: List[Tuple[int, List[str]]] = []
    paragraphs: List[str] = []

    for candidate in candidate_identifiers:
        attempted_identifiers.append(candidate)
        try:
            blocks = read_internet_archive_page_blocks(
                identifier=candidate,
                start_page=start_page,
                max_pages=max_pages,
            )
            candidate_paragraphs = [p for _, page in blocks for p in page if p.strip()]
            ensure_source_looks_english(candidate_paragraphs, context=f"archive:{candidate}")
            selected_identifier = candidate
            selected_blocks = blocks
            paragraphs = candidate_paragraphs
            break
        except Exception:
            continue

    if not selected_identifier or not selected_blocks or not paragraphs:
        # Fallback to Gutenberg plain text when IA does not provide clean English.
        try:
            gutenberg_title, gutenberg_url = search_gutenberg_text_url(title=title, author=author)
        except Exception:
            # Known reliable fallback for Oscar Wilde tales collection.
            if "oscar wilde" in _normalize_search_text(author):
                gutenberg_title = "The Happy Prince and Other Tales"
                gutenberg_url = "https://www.gutenberg.org/files/902/902-0.txt"
            else:
                raise
        try:
            with urllib.request.urlopen(gutenberg_url, timeout=45) as resp:
                raw_text = resp.read().decode("utf-8", "ignore")
        except urllib.error.URLError as exc:
            raise RuntimeError(
                "Could not fetch a clean English source from Internet Archive, and Gutenberg fallback failed. "
                f"Tried IA: {', '.join(attempted_identifiers[:8])}"
            ) from exc
        extracted = _extract_story_by_title(raw_text, story_title=title)
        paragraphs = extract_paragraphs_from_text(extracted)
        ensure_source_looks_english(paragraphs, context=f"gutenberg:{gutenberg_title}")
        out_dir = output_dir or (Path(__file__).resolve().parent / "trusted_sources")
        out_dir.mkdir(parents=True, exist_ok=True)
        base_slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", title).strip("_") or "gutenberg_source"
        docx_path = out_dir / f"{base_slug}_gutenberg_en_source.docx"
        txt_path = out_dir / f"{base_slug}_gutenberg_en_source.txt"
        write_docx(paragraphs, docx_path, page_blocks=None)
        txt_path.write_text("\n\n".join(paragraphs), encoding="utf-8")
        return {
            "identifier": f"gutenberg:{gutenberg_title}",
            "docx_path": docx_path,
            "txt_path": txt_path,
            "page_count": 0,
            "paragraph_count": len(paragraphs),
        }

    identifier = selected_identifier
    page_blocks = selected_blocks
    if not paragraphs:
        # Some page ranges may contain only title/caption pages after denoising.
        # Retry with a wider slice to secure usable body text.
        expanded_blocks = read_internet_archive_page_blocks(
            identifier=identifier,
            start_page=1,
            max_pages=40,
        )
        paragraphs = [p for _, page in expanded_blocks for p in page if p.strip()]
        if paragraphs:
            page_blocks = expanded_blocks
    if not paragraphs:
        raise RuntimeError("Internet Archive source did not provide usable English text.")

    out_dir = output_dir or (Path(__file__).resolve().parent / "trusted_sources")
    out_dir.mkdir(parents=True, exist_ok=True)
    base_slug = re.sub(r"[^a-zA-Z0-9_-]+", "_", identifier).strip("_") or "archive_source"
    docx_path = out_dir / f"{base_slug}_en_source.docx"
    txt_path = out_dir / f"{base_slug}_en_source.txt"

    write_docx(paragraphs, docx_path, page_blocks=None)
    txt_path.write_text("\n\n".join(paragraphs), encoding="utf-8")
    return {
        "identifier": identifier,
        "docx_path": docx_path,
        "txt_path": txt_path,
        "page_count": len(page_blocks),
        "paragraph_count": len(paragraphs),
    }


def split_long_text(text: str, max_chars: int = MAX_CHARS_PER_CHUNK) -> List[str]:
    if len(text) <= max_chars:
        return [text]

    chunks: List[str] = []
    sentences = re.split(r"(?<=[.!?])\s+", text)
    current = ""
    for sentence in sentences:
        sentence = sentence.strip()
        if not sentence:
            continue
        candidate = f"{current} {sentence}".strip()
        if len(candidate) <= max_chars:
            current = candidate
        else:
            if current:
                chunks.append(current)
            if len(sentence) <= max_chars:
                current = sentence
            else:
                words = sentence.split()
                word_chunk = ""
                for word in words:
                    word_candidate = f"{word_chunk} {word}".strip()
                    if len(word_candidate) <= max_chars:
                        word_chunk = word_candidate
                    else:
                        if word_chunk:
                            chunks.append(word_chunk)
                        word_chunk = word
                if word_chunk:
                    current = word_chunk
                else:
                    current = ""
    if current:
        chunks.append(current)
    return chunks


def _title_case_or_upper_phrase_candidates(paragraphs: List[str], max_items: int = 30) -> List[str]:
    counts: Counter[str] = Counter()
    for paragraph in paragraphs:
        for match in re.finditer(r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,3})\b", paragraph):
            phrase = match.group(1).strip()
            # Ignore likely sentence-start determiners.
            if phrase.lower() in {"the", "a", "an", "and", "but", "or"}:
                continue
            if len(phrase) < 3:
                continue
            counts[phrase] += 1
    ranked = [term for term, _ in counts.most_common(max_items)]
    # Prefer recurrent terms first.
    return [t for t in ranked if counts[t] >= 2][:max_items]


def _frequent_content_word_candidates(paragraphs: List[str], max_items: int = 30) -> List[str]:
    counts: Counter[str] = Counter()
    for paragraph in paragraphs:
        words = re.findall(r"[A-Za-z][A-Za-z'-]{2,}", paragraph)
        for w in words:
            lw = w.lower()
            if lw in EN_STOPWORDS:
                continue
            if not re.search(r"[a-z]", lw):
                continue
            counts[lw] += 1
    return [w for w, c in counts.most_common(max_items) if c >= 3][:max_items]


def detect_turkish_book_tone(paragraphs: List[str], author: str = "") -> str:
    author_l = (author or "").lower()
    author_hint_map = {
        "oscar wilde": "edebi, masalsi, ritmik ve zarif; diyaloglarda akici ve dogal",
        "charles dickens": "hikaye anlatimi guclu, sicak ve detayli",
        "jane austen": "olculu, ince mizahli ve nezaket odakli",
        "arthur conan doyle": "temiz, acik, dedektif anlatimi net",
        "mark twain": "dogal, konusma dili guclu, mizahi",
    }
    for key, tone in author_hint_map.items():
        if key in author_l:
            return tone

    joined = " ".join(paragraphs[:250]).strip()
    if not joined:
        return "dengeli, dogal, okunakli roman uslubu"
    dialogue_count = len(re.findall(r"[\"“”']", joined))
    sentence_count = max(1, len(re.findall(r"[.!?]", joined)))
    fairy_markers = len(
        re.findall(
            r"\b(prince|princess|giant|swallow|palace|fairy|king|queen|nightingale)\b",
            joined.lower(),
        )
    )
    dialogue_ratio = dialogue_count / sentence_count
    if fairy_markers >= 5:
        return "masalsi, lirik ve sicak; cocuk-klasik edebiyat tonu"
    if dialogue_ratio > 0.8:
        return "diyalog odakli, akici ve dogal anlatim"
    return "edebi ama sade, akici ve tutarli roman tonu"


def build_auto_mt_prompt(
    title: str,
    author: str,
    tone_instruction: str,
    glossary_pairs: List[Tuple[str, str]],
) -> str:
    title_line = title.strip() or "Unknown title"
    author_line = author.strip() or "Unknown author"
    glossary_text = "\n".join([f"- {src} => {trg}" for src, trg in glossary_pairs[:24]])
    if not glossary_text:
        glossary_text = "- (No enforced terms extracted)"
    return (
        "AUTO MT GUIDANCE PROMPT\n"
        "-----------------------\n"
        f"Book: {title_line}\n"
        f"Author: {author_line}\n"
        f"Target tone (TR): {tone_instruction}\n\n"
        "Translation rules:\n"
        "- Keep meaning and event order exactly.\n"
        "- Keep proper nouns and recurring terms consistent.\n"
        "- Produce fluent Turkish prose suitable for book translation.\n"
        "- Do not omit content.\n\n"
        "Runtime EN->TR glossary:\n"
        f"{glossary_text}\n"
    )


def create_runtime_glossary(
    source_paragraphs: List[str],
    translate_fn,
    max_terms: int = 24,
) -> List[Tuple[str, str]]:
    proper_terms = _title_case_or_upper_phrase_candidates(source_paragraphs, max_items=40)
    content_terms = _frequent_content_word_candidates(source_paragraphs, max_items=40)
    merged_terms: List[str] = []
    seen_lower: set[str] = set()
    for term in proper_terms + content_terms:
        key = term.lower()
        if key in seen_lower:
            continue
        seen_lower.add(key)
        merged_terms.append(term)
        if len(merged_terms) >= max_terms:
            break

    glossary: List[Tuple[str, str]] = []
    for term in merged_terms:
        try:
            translated = (translate_fn(term) or "").strip()
        except Exception:
            translated = ""
        if not translated:
            continue
        if translated.lower() == term.lower():
            continue
        glossary.append((term, translated))
        if len(glossary) >= max_terms:
            break
    return glossary


def apply_glossary_placeholders_to_source(
    paragraphs: List[str], glossary_pairs: List[Tuple[str, str]]
) -> tuple[List[str], dict[str, str]]:
    out = list(paragraphs)
    placeholder_to_target: dict[str, str] = {}
    # Long terms first to avoid partial overlaps.
    ordered = sorted(glossary_pairs, key=lambda x: len(x[0]), reverse=True)
    for idx, (src_term, trg_term) in enumerate(ordered, start=1):
        placeholder = f"__TERM_{idx}__"
        placeholder_to_target[placeholder] = trg_term
        pattern = re.compile(rf"(?<!\w){re.escape(src_term)}(?!\w)", flags=re.IGNORECASE)
        out = [pattern.sub(placeholder, p) for p in out]
    return out, placeholder_to_target


def restore_glossary_placeholders_in_target(
    paragraphs: List[str], placeholder_to_target: dict[str, str]
) -> List[str]:
    restored = list(paragraphs)
    for placeholder, target in placeholder_to_target.items():
        restored = [p.replace(placeholder, target) for p in restored]
    return restored


def translate_text_argos(text: str) -> str:
    installed_languages = argostranslate.translate.get_installed_languages()
    en_lang = next((lang for lang in installed_languages if lang.code == "en"), None)
    tr_lang = next((lang for lang in installed_languages if lang.code == "tr"), None)
    if en_lang is None or tr_lang is None:
        raise RuntimeError("English or Turkish language model is not installed.")
    translation = en_lang.get_translation(tr_lang)
    return translation.translate(text)


def translate_text_opus(text: str, opus_model: str = DEFAULT_OPUS_MODEL) -> str:
    translator = get_opus_translator(opus_model=opus_model)
    if translator is None:
        raise RuntimeError("OPUS-MT translator could not be initialized.")
    if callable(translator):
        return translator(text)
    result = translator(text, max_length=1024)
    if not result:
        return ""
    first = result[0]
    return first.get("translation_text") or first.get("generated_text") or ""


def get_openai_client(openai_api_key: Optional[str] = None):
    global _OPENAI_CLIENT
    if OpenAI is None:
        raise RuntimeError("openai package is not installed. Run: pip install openai")
    api_key = (openai_api_key or "").strip() or (os.getenv("OPENAI_API_KEY") or "").strip()
    if not api_key:
        raise RuntimeError(
            "OpenAI API key is missing. Provide it in the app UI or set OPENAI_API_KEY."
        )
    # For multi-user app use, never cache user-provided keys globally.
    if openai_api_key:
        return OpenAI(api_key=api_key)
    if _OPENAI_CLIENT is not None:
        return _OPENAI_CLIENT
    _OPENAI_CLIENT = OpenAI(api_key=api_key)
    return _OPENAI_CLIENT


def translate_text_openai(
    text: str,
    openai_model: str = DEFAULT_OPENAI_MODEL,
    guidance_prompt: str = "",
    openai_api_key: Optional[str] = None,
) -> str:
    cleaned = (text or "").strip()
    if not cleaned:
        return ""
    client = get_openai_client(openai_api_key=openai_api_key)
    system_prompt = (
        "You are a professional English-to-Turkish literary translator. "
        "Translate faithfully while preserving names, chronology, and meaning. "
        "Return only Turkish translation text with natural flow. "
        "Do not leave any English words untranslated unless they are proper nouns. "
        "Avoid literal awkward possessive repetition; prefer natural Turkish phrasing."
    )
    if guidance_prompt.strip():
        system_prompt = f"{system_prompt}\n\n{guidance_prompt.strip()[:6000]}"
    user_prompt = (
        "Translate the following English text into Turkish.\n"
        "Rules: output only the Turkish translation, no notes, no explanations.\n\n"
        f"{cleaned}"
    )
    last_error: Optional[Exception] = None
    for attempt in range(1, OPENAI_MAX_RETRIES + 1):
        try:
            response = client.chat.completions.create(
                model=openai_model,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.2,
                timeout=OPENAI_REQUEST_TIMEOUT_SECONDS,
            )
            if not response.choices:
                return cleaned
            translated = (response.choices[0].message.content or "").strip()
            return translated or cleaned
        except Exception as exc:
            last_error = exc
            if attempt < OPENAI_MAX_RETRIES:
                wait_seconds = OPENAI_RETRY_BACKOFF_SECONDS * attempt
                print(
                    f"OpenAI request failed (attempt {attempt}/{OPENAI_MAX_RETRIES}): {exc}. "
                    f"Retrying in {wait_seconds:.1f}s..."
                )
                time.sleep(wait_seconds)
                continue
            print(
                "OpenAI request failed after retries; keeping source chunk unchanged. "
                f"Last error: {last_error}"
            )
            return cleaned
    return cleaned


def get_translate_fn(
    translator_backend: str,
    opus_model: str = DEFAULT_OPUS_MODEL,
    openai_model: str = DEFAULT_OPENAI_MODEL,
    openai_api_key: Optional[str] = None,
    guidance_holder: Optional[dict] = None,
):
    backend = translator_backend.lower()
    if backend == "argos":
        ensure_en_to_tr_model()
        return translate_text_argos, "argos"
    if backend == "opusmt":
        translator = get_opus_translator(opus_model=opus_model)
        if translator is None:
            raise RuntimeError(
                "OPUS-MT is unavailable. Details: "
                f"{_OPUS_LOAD_ERROR or 'model could not be loaded'}"
            )
        return lambda text: translate_text_opus(text, opus_model=opus_model), "opusmt"
    if backend == "auto":
        translator = get_opus_translator(opus_model=opus_model)
        if translator is not None:
            return lambda text: translate_text_opus(text, opus_model=opus_model), "opusmt"
        print(
            "OPUS-MT auto backend unavailable, falling back to Argos. "
            f"Reason: {_OPUS_LOAD_ERROR or 'unknown'}"
        )
        ensure_en_to_tr_model()
        return translate_text_argos, "argos"
    if backend == "gpt":
        return (
            lambda text: translate_text_openai(
                text,
                openai_model=openai_model,
                guidance_prompt=(guidance_holder or {}).get("prompt", ""),
                openai_api_key=openai_api_key,
            ),
            "gpt",
        )
    raise ValueError("translator_backend must be one of: auto, argos, opusmt, gpt")


def translate_paragraphs(paragraphs: Iterable[str], translate_fn) -> List[str]:
    translated: List[str] = []
    for paragraph in tqdm(list(paragraphs), desc="Translating paragraphs"):
        paragraph_chunks = split_long_text(paragraph)
        translated_chunks = [translate_fn(chunk) for chunk in paragraph_chunks]
        translated.append(" ".join(translated_chunks).strip())
    return translated


def maybe_clean_source_paragraphs(paragraphs: Iterable[str]) -> List[str]:
    cleaned: List[str] = []
    for paragraph in paragraphs:
        cleaned.append(normalize_source_text(paragraph))
    return cleaned


def write_docx(
    paragraphs: Iterable[str],
    output_path: Path,
    page_blocks: Optional[List[Tuple[int, List[str]]]] = None,
) -> None:
    doc = Document()
    if page_blocks is not None:
        for idx, (page_number, page_paragraphs) in enumerate(page_blocks):
            doc.add_paragraph(f"[PDF Page {page_number}]")
            for paragraph in page_paragraphs:
                doc.add_paragraph(paragraph)
            if idx < len(page_blocks) - 1:
                doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    else:
        for paragraph in paragraphs:
            doc.add_paragraph(paragraph)
    doc.save(str(output_path))


def translate_book(
    input_path: Path,
    output_path: Path,
    use_ocr: bool = False,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
    ocr_lang: str = "eng",
    ocr_psm: int = 6,
    ocr_oem: int = 3,
    ocr_min_conf: int = 45,
    ocr_profile: str = "auto",
    start_page: int = 1,
    max_pages: Optional[int] = None,
    translator_backend: str = "auto",
    opus_model: str = DEFAULT_OPUS_MODEL,
    openai_model: str = DEFAULT_OPENAI_MODEL,
    openai_api_key: Optional[str] = None,
    run_agents: bool = True,
    aggressive_ocr: bool = False,
    ia_identifier: Optional[str] = None,
    prefer_ia_text: bool = True,
    style_polish: bool = True,
    polish_profile: str = DEFAULT_POLISH_PROFILE,
    polish_model: Optional[str] = None,
    polish_strength: Optional[str] = None,
    polish_context_window: Optional[int] = None,
    polish_segment_size: Optional[int] = None,
    polish_auto_profile: bool = True,
    book_title: Optional[str] = None,
    book_author: Optional[str] = None,
    auto_mt_guidance: bool = True,
) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    suffix = input_path.suffix.lower()
    translated_page_blocks: Optional[List[Tuple[int, List[str]]]] = None
    if suffix == ".pdf":
        page_blocks: List[Tuple[int, List[str]]]
        if prefer_ia_text:
            resolved_identifier = ia_identifier or input_path.stem
            try:
                print(f"Trying Internet Archive OCR text source: {resolved_identifier}")
                page_blocks = read_internet_archive_page_blocks(
                    identifier=resolved_identifier,
                    start_page=start_page,
                    max_pages=max_pages,
                )
                print("Internet Archive OCR text source selected.")
            except Exception as exc:
                print(
                    "Internet Archive text source unavailable, falling back to local PDF/OCR extraction. "
                    f"Reason: {exc}"
                )
                page_blocks = read_pdf_page_blocks(
                    input_path=input_path,
                    use_ocr=use_ocr,
                    tesseract_cmd=tesseract_cmd,
                    poppler_path=poppler_path,
                    ocr_lang=ocr_lang,
                    ocr_psm=ocr_psm,
                    ocr_oem=ocr_oem,
                    ocr_min_conf=ocr_min_conf,
                    ocr_profile=ocr_profile,
                    start_page=start_page,
                    max_pages=max_pages,
                    aggressive_ocr=aggressive_ocr,
                )
        else:
            page_blocks = read_pdf_page_blocks(
                input_path=input_path,
                use_ocr=use_ocr,
                tesseract_cmd=tesseract_cmd,
                poppler_path=poppler_path,
                ocr_lang=ocr_lang,
                ocr_psm=ocr_psm,
                ocr_oem=ocr_oem,
                ocr_min_conf=ocr_min_conf,
                ocr_profile=ocr_profile,
                start_page=start_page,
                max_pages=max_pages,
                aggressive_ocr=aggressive_ocr,
            )
        page_numbers = [page_number for page_number, _ in page_blocks]
        source_page_paragraphs = [pars for _, pars in page_blocks]
        paragraphs = [p for page in source_page_paragraphs for p in page]
    elif suffix == ".docx":
        paragraphs = read_docx_paragraphs(input_path)
    else:
        raise ValueError("Only .pdf and .docx are supported right now.")

    if not paragraphs:
        raise RuntimeError("No text could be extracted from the input file.")
    ensure_source_looks_english(paragraphs, context=str(input_path))

    guidance_holder = {"prompt": ""}
    translate_fn, selected_backend = get_translate_fn(
        translator_backend,
        opus_model=opus_model,
        openai_model=openai_model,
        openai_api_key=openai_api_key,
        guidance_holder=guidance_holder,
    )
    print(f"Using translator backend: {selected_backend}")
    if suffix == ".pdf":
        source_for_translation_pages = [
            maybe_clean_source_paragraphs(page_paragraphs)
            for page_paragraphs in source_page_paragraphs
        ]
        source_for_translation = [p for page in source_for_translation_pages for p in page]
    else:
        source_for_translation = maybe_clean_source_paragraphs(paragraphs)
    runtime_glossary: List[Tuple[str, str]] = []
    auto_prompt_text = ""
    placeholder_to_target: dict[str, str] = {}
    source_for_mt = source_for_translation
    if auto_mt_guidance:
        runtime_glossary = create_runtime_glossary(source_for_translation, translate_fn=translate_fn)
        tone_instruction = detect_turkish_book_tone(source_for_translation, author=book_author or "")
        auto_prompt_text = build_auto_mt_prompt(
            title=book_title or input_path.stem,
            author=book_author or "",
            tone_instruction=tone_instruction,
            glossary_pairs=runtime_glossary,
        )
        print("Auto MT guidance generated.")
        guidance_holder["prompt"] = auto_prompt_text
        # Placeholder enforcement works for deterministic local MT.
        # For GPT-style backends, placeholders can be rewritten and leak into output.
        if runtime_glossary and selected_backend != "gpt":
            source_for_mt, placeholder_to_target = apply_glossary_placeholders_to_source(
                source_for_translation,
                runtime_glossary,
            )
    translated = translate_paragraphs(source_for_mt, translate_fn=translate_fn)
    if placeholder_to_target:
        translated = restore_glossary_placeholders_in_target(translated, placeholder_to_target)

    if run_agents:
        print("Running quality agents...")
        ocr_agent = OCRSuccessAgent()
        tr_format_agent = TurkishFormatAgent()
        tr_editor_agent = TurkishEditorAgent(translate_fn=translate_fn)

        ocr_result = ocr_agent.evaluate(paragraphs)
        editor_result = tr_editor_agent.edit(paragraphs, translated)
        final_paragraphs = editor_result.edited_paragraphs
        tr_format_result = tr_format_agent.evaluate(final_paragraphs)
        report_text = build_quality_report(
            ocr_result=ocr_result,
            turkish_result=tr_format_result,
            editor_result=editor_result,
        )
        print("Quality agents completed.")
    else:
        final_paragraphs = translated
        report_text = ""
    if style_polish:
        polish_cfg = resolve_polish_settings(
            polish_profile=polish_profile,
            polish_model=polish_model,
            polish_strength=polish_strength,
            polish_context_window=polish_context_window,
            polish_segment_size=polish_segment_size,
            auto_hardware_profile=polish_auto_profile,
        )
        print(
            "Using style-polish profile: "
            f"{polish_cfg['effective_profile']} (requested={polish_cfg['requested_profile']}, "
            f"model={polish_cfg['model']}, strength={polish_cfg['strength']})"
        )
        print(f"Style-polish hardware decision: {polish_cfg['hardware_note']}")
        if suffix == ".pdf":
            current_pages: List[List[str]] = []
            cursor = 0
            for source_page in source_page_paragraphs:
                page_len = len(source_page)
                current_pages.append(final_paragraphs[cursor : cursor + page_len])
                cursor += page_len
            polished_pages = polish_turkish_page_blocks(
                source_page_paragraphs=source_for_translation_pages,
                translated_page_paragraphs=current_pages,
                polish_model=polish_cfg["model"],
                polish_strength=polish_cfg["strength"],
                context_window=max(0, polish_cfg["context_window"]),
                segment_size=max(1, polish_cfg["segment_size"]),
                num_beams=int(polish_cfg["num_beams"]),
                decode_max_length=int(polish_cfg["decode_max_length"]),
                no_repeat_ngram_size=int(polish_cfg["no_repeat_ngram_size"]),
            )
            final_paragraphs = [p for page in polished_pages for p in page]
        else:
            final_paragraphs = polish_turkish_paragraphs(
                final_paragraphs,
                polish_model=polish_cfg["model"],
                polish_strength=polish_cfg["strength"],
                context_window=max(0, polish_cfg["context_window"]),
                num_beams=int(polish_cfg["num_beams"]),
                decode_max_length=int(polish_cfg["decode_max_length"]),
                no_repeat_ngram_size=int(polish_cfg["no_repeat_ngram_size"]),
            )
    # Final pass: enforce book glossary, proper nouns, dialogue normalization, and TDK punctuation rules.
    # v5 sentence-aligned rescue is expensive for long DOCX books.
    # Keep it for PDF/OCR-heavy flows; for DOCX, enable on short books for better EN/TR mixed-fragment cleanup.
    finalize_translate_fn = None
    if suffix == ".pdf":
        finalize_translate_fn = translate_fn
    elif len(source_for_translation) <= 220:
        finalize_translate_fn = translate_fn
    print("Running final Turkish normalization pass...")
    final_paragraphs = finalize_turkish_book_text(
        source_for_translation,
        final_paragraphs,
        translate_fn=finalize_translate_fn,
    )
    print("Final Turkish normalization completed.")

    if suffix == ".pdf":
        translated_page_blocks = []
        cursor = 0
        for page_number, source_page in zip(page_numbers, source_page_paragraphs):
            page_len = len(source_page)
            page_translated = final_paragraphs[cursor : cursor + page_len]
            translated_page_blocks.append((page_number, page_translated))
            cursor += page_len

    output_path.parent.mkdir(parents=True, exist_ok=True)
    print("Writing output DOCX...")
    write_docx(final_paragraphs, output_path, page_blocks=translated_page_blocks)
    print(f"Output written: {output_path}")
    if report_text:
        report_path = output_path.with_name(f"{output_path.stem}_quality_report.txt")
        report_path.write_text(report_text, encoding="utf-8")
    if auto_prompt_text:
        prompt_path = output_path.with_name(f"{output_path.stem}_mt_guidance.txt")
        prompt_path.write_text(auto_prompt_text, encoding="utf-8")
    if runtime_glossary:
        glossary_path = output_path.with_name(f"{output_path.stem}_runtime_glossary_en_tr.txt")
        glossary_lines = [f"{src}\t=>\t{trg}" for src, trg in runtime_glossary]
        glossary_path.write_text("\n".join(glossary_lines), encoding="utf-8")


def qa_proofread_docx(
    input_path: Path,
    output_path: Path,
    run_agents: bool = True,
    style_polish: bool = True,
    polish_profile: str = DEFAULT_POLISH_PROFILE,
    polish_model: Optional[str] = None,
    polish_strength: Optional[str] = None,
    polish_context_window: Optional[int] = None,
    polish_segment_size: Optional[int] = None,
    polish_auto_profile: bool = True,
) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    if input_path.suffix.lower() != ".docx":
        raise ValueError("QA+proofread mode currently supports only .docx input.")

    paragraphs = read_docx_paragraphs(input_path)
    if not paragraphs:
        raise RuntimeError("No text could be extracted from the input DOCX.")

    # In QA-only mode we do not re-translate; keep this as identity.
    identity_translate_fn = lambda text: text

    if run_agents:
        print("Running QA/proofread agents...")
        ocr_agent = OCRSuccessAgent()
        tr_format_agent = TurkishFormatAgent()
        tr_editor_agent = TurkishEditorAgent(translate_fn=identity_translate_fn)

        ocr_result = ocr_agent.evaluate(paragraphs)
        editor_result = tr_editor_agent.edit(paragraphs, paragraphs)
        final_paragraphs = editor_result.edited_paragraphs
        tr_format_result = tr_format_agent.evaluate(final_paragraphs)
        report_text = build_quality_report(
            ocr_result=ocr_result,
            turkish_result=tr_format_result,
            editor_result=editor_result,
        )
    else:
        final_paragraphs = paragraphs
        report_text = ""

    if style_polish:
        polish_cfg = resolve_polish_settings(
            polish_profile=polish_profile,
            polish_model=polish_model,
            polish_strength=polish_strength,
            polish_context_window=polish_context_window,
            polish_segment_size=polish_segment_size,
            auto_hardware_profile=polish_auto_profile,
        )
        print(
            "Using style-polish profile: "
            f"{polish_cfg['effective_profile']} (requested={polish_cfg['requested_profile']}, "
            f"model={polish_cfg['model']}, strength={polish_cfg['strength']})"
        )
        print(f"Style-polish hardware decision: {polish_cfg['hardware_note']}")
        final_paragraphs = polish_turkish_paragraphs(
            final_paragraphs,
            polish_model=polish_cfg["model"],
            polish_strength=polish_cfg["strength"],
            context_window=max(0, polish_cfg["context_window"]),
            num_beams=int(polish_cfg["num_beams"]),
            decode_max_length=int(polish_cfg["decode_max_length"]),
            no_repeat_ngram_size=int(polish_cfg["no_repeat_ngram_size"]),
        )

    print("Running final Turkish normalization pass...")
    final_paragraphs = finalize_turkish_book_text(
        final_paragraphs,
        final_paragraphs,
        translate_fn=None,
    )
    print("Final Turkish normalization completed.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    print("Writing QA/proofread output DOCX...")
    write_docx(final_paragraphs, output_path, page_blocks=None)
    print(f"Output written: {output_path}")

    if report_text:
        report_path = output_path.with_name(f"{output_path.stem}_quality_report.txt")
        report_path.write_text(report_text, encoding="utf-8")


def build_cli_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Translate a PDF or DOCX book from English to Turkish and export DOCX."
    )
    parser.add_argument(
        "input_file",
        type=Path,
        help="Path to source book (.pdf or .docx).",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("translated_book_tr.docx"),
        help="Path to output DOCX file.",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="Enable OCR fallback for scanned/low-text PDF pages.",
    )
    parser.add_argument(
        "--tesseract-cmd",
        type=str,
        default=None,
        help="Optional full path to tesseract executable.",
    )
    parser.add_argument(
        "--poppler-path",
        type=str,
        default=None,
        help="Optional path to Poppler bin folder for PDF rasterization.",
    )
    parser.add_argument(
        "--ocr-lang",
        type=str,
        default="eng",
        help="OCR language code for Tesseract, default is 'eng'.",
    )
    parser.add_argument(
        "--ocr-profile",
        type=str,
        default="auto",
        choices=["auto", "clean", "balanced", "noisy"],
        help="OCR profile preset (default: auto).",
    )
    parser.add_argument(
        "--translator",
        type=str,
        default="auto",
        choices=["auto", "argos", "opusmt", "gpt"],
        help="Translation backend (default: auto).",
    )
    parser.add_argument(
        "--opus-model",
        type=str,
        default=DEFAULT_OPUS_MODEL,
        help="Hugging Face model id for OPUS-MT backend.",
    )
    parser.add_argument(
        "--openai-model",
        type=str,
        default=DEFAULT_OPENAI_MODEL,
        help="OpenAI model id for GPT backend.",
    )
    parser.add_argument(
        "--openai-api-key",
        type=str,
        default=None,
        help="Optional OpenAI API key. If omitted, OPENAI_API_KEY env var is used.",
    )
    parser.add_argument(
        "--start-page",
        type=int,
        default=1,
        help="Start processing from this PDF page number (1-based).",
    )
    parser.add_argument(
        "--max-pages",
        type=int,
        default=None,
        help="Process only first N pages (PDF only).",
    )
    parser.add_argument(
        "--ocr-psm",
        type=int,
        default=-1,
        help="Tesseract page segmentation mode override (default: profile preset).",
    )
    parser.add_argument(
        "--ocr-oem",
        type=int,
        default=-1,
        help="Tesseract OCR engine mode override (default: profile preset).",
    )
    parser.add_argument(
        "--ocr-min-conf",
        type=int,
        default=-1,
        help="Minimum OCR word confidence (0-100) override (default: profile preset).",
    )
    parser.add_argument(
        "--aggressive-ocr",
        action="store_true",
        help="Run multi-pass OCR with stronger denoise/upscale for difficult scanned pages.",
    )
    parser.add_argument(
        "--prefer-ia-text",
        action="store_true",
        help="For PDF input, use Internet Archive OCR text source instead of local PDF/OCR extraction.",
    )
    parser.add_argument(
        "--no-ia-text",
        action="store_true",
        help="Disable Internet Archive OCR text source and always use local PDF/OCR extraction.",
    )
    parser.add_argument(
        "--ia-identifier",
        type=str,
        default=None,
        help="Internet Archive item identifier (default: inferred from input filename stem).",
    )
    parser.add_argument(
        "--no-agents",
        action="store_true",
        help="Disable OCR/format/editor quality agents.",
    )
    parser.add_argument(
        "--polish-profile",
        type=str,
        default=DEFAULT_POLISH_PROFILE,
        choices=["fast", "balanced", "quality"],
        help="Style-polish model profile (default: balanced).",
    )
    parser.add_argument(
        "--no-polish-hw-auto",
        action="store_true",
        help="Disable automatic polish-profile downgrade based on RAM/VRAM.",
    )
    parser.add_argument(
        "--no-style-polish",
        action="store_true",
        help="Disable second-pass literary Turkish style rewriting.",
    )
    parser.add_argument(
        "--polish-model",
        type=str,
        default=None,
        help="Optional override Hugging Face model id for Turkish style-polish pass.",
    )
    parser.add_argument(
        "--polish-strength",
        type=str,
        default=None,
        choices=["light", "medium", "strong"],
        help="Optional override for literary style polish strength.",
    )
    parser.add_argument(
        "--polish-context-window",
        type=int,
        default=None,
        help="Optional override: previous/next context paragraphs for polish.",
    )
    parser.add_argument(
        "--polish-segment-size",
        type=int,
        default=None,
        help="Optional override: paragraph batch size for source-linked page polish.",
    )
    parser.add_argument(
        "--book-title",
        type=str,
        default=None,
        help="Optional book title hint for auto glossary/tone guidance.",
    )
    parser.add_argument(
        "--book-author",
        type=str,
        default=None,
        help="Optional author hint for tone guidance.",
    )
    parser.add_argument(
        "--no-auto-mt-guidance",
        action="store_true",
        help="Disable automatic runtime glossary + tone guidance generation.",
    )
    return parser


def main() -> None:
    parser = build_cli_parser()
    args = parser.parse_args()
    translate_book(
        args.input_file,
        args.output,
        use_ocr=args.ocr,
        tesseract_cmd=args.tesseract_cmd,
        poppler_path=args.poppler_path,
        ocr_lang=args.ocr_lang,
        ocr_psm=args.ocr_psm,
        ocr_oem=args.ocr_oem,
        ocr_min_conf=args.ocr_min_conf,
        ocr_profile=args.ocr_profile,
        start_page=args.start_page,
        max_pages=args.max_pages,
        translator_backend=args.translator,
        opus_model=args.opus_model,
        openai_model=args.openai_model,
        openai_api_key=args.openai_api_key,
        run_agents=not args.no_agents,
        aggressive_ocr=args.aggressive_ocr,
        ia_identifier=args.ia_identifier,
        prefer_ia_text=(args.prefer_ia_text or not args.no_ia_text),
        style_polish=not args.no_style_polish,
        polish_profile=args.polish_profile,
        polish_model=args.polish_model,
        polish_strength=args.polish_strength,
        polish_context_window=args.polish_context_window,
        polish_segment_size=args.polish_segment_size,
        polish_auto_profile=not args.no_polish_hw_auto,
        book_title=args.book_title,
        book_author=args.book_author,
        auto_mt_guidance=not args.no_auto_mt_guidance,
    )
    print(f"Done. Translated file saved: {args.output}")


if __name__ == "__main__":
    main()
