from __future__ import annotations

import re
import json
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Callable, Iterable, List, Optional, Sequence

try:
    import wordninja
except ImportError:
    wordninja = None


LONG_TOKEN_PATTERN = re.compile(r"[A-Za-z]{18,}")
GLUED_TOKEN_PATTERN = re.compile(r"[A-Za-z]{8,}")
TURKISH_CHAR_PATTERN = re.compile(r"[çğıöşüÇĞİÖŞÜ]")
DIGIT_PATTERN = re.compile(r"\d+")
ENGLISHISH_WORD_PATTERN = re.compile(r"[A-Za-z]+")
REPEATED_CHAR_RUN_PATTERN = re.compile(r"(.)\1{6,}")
COMMON_ENGLISH_WORDS = {
    "the",
    "and",
    "of",
    "to",
    "in",
    "for",
    "with",
    "on",
    "that",
    "this",
    "was",
    "were",
    "you",
    "said",
    "little",
    "swallow",
    "prince",
    "night",
    "mother",
    "boy",
    "girl",
}
LEFTOVER_GLOSSARY = {
    "Swallow": "Kırlangıç",
    "swallow": "kırlangıç",
    "Prince": "Prens",
    "prince": "prens",
    "Reed": "Saz",
    "reed": "saz",
    "Town Councillor": "Belediye meclis üyesi",
    "Town Councillors": "Belediye meclis üyeleri",
    "Great Hall": "Büyük Salon",
    "Mutlu İlke": "Mutlu Prens",
    "MUTLU İLKE": "MUTLU PRENS",
}
BOOK_GLOSSARY_PATTERNS = [
    (re.compile(r"\bweathercock\b", flags=re.IGNORECASE), "hava fırıldağı"),
    (re.compile(r"\bTown\s+Councillors?\b", flags=re.IGNORECASE), "belediye meclisi üyesi"),
    (re.compile(r"\bCourt[-\s]?ball\b", flags=re.IGNORECASE), "saray balosu"),
    (re.compile(r"\bCharity\s+Children\b", flags=re.IGNORECASE), "Hayırsever Çocuklar"),
    (re.compile(r"\bMathematical\s+Master\b", flags=re.IGNORECASE), "Matematik Öğretmeni"),
    (re.compile(r"\bSANS[-\s]?SOUCI\b", flags=re.IGNORECASE), "Sans-Souci"),
    (re.compile(r"\bGreat\s+Hall\b", flags=re.IGNORECASE), "Büyük Salon"),
    (re.compile(r"\bState[-\s]?ball\b", flags=re.IGNORECASE), "devlet balosu"),
]
PROPER_NOUN_LOCKS = [
    ("Happy Prince", "Mutlu Prens"),
    ("Swallow", "Kırlangıç"),
    ("Reed", "Saz"),
    ("Nile", "Nil"),
    ("Egypt", "Mısır"),
    ("Baalbec", "Baalbek"),
    ("Memnon", "Memnon"),
    ("Ghetto", "Getto"),
    ("Sans Souci", "Sans-Souci"),
    ("Queen", "Kraliçe"),
]
CONTEXTUAL_REWRITE_RULES = [
    (re.compile(r"\bBir hava durumu kuşu kadar güzel\b", flags=re.IGNORECASE), "Bir rüzgar gülü kadar güzel"),
    (re.compile(r"\bcoquette\b", flags=re.IGNORECASE), "cilveli"),
    (re.compile(r"\btweetledi\b", flags=re.IGNORECASE), "cıvıldadı"),
    (re.compile(r"\bgarret\b", flags=re.IGNORECASE), "çatı katı"),
    (re.compile(r"\bstate[- ]?ball\b", flags=re.IGNORECASE), "devlet balosu"),
    (re.compile(r"\bReeds'le\b", flags=re.IGNORECASE), "Sazlarla"),
]


@lru_cache(maxsize=1)
def _load_book_glossary_data() -> dict:
    path = Path(__file__).resolve().parent / "book_glossary_happy_prince.json"
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


@lru_cache(maxsize=1)
def _compiled_book_patterns() -> List[tuple[re.Pattern, str]]:
    compiled: List[tuple[re.Pattern, str]] = []
    data = _load_book_glossary_data()
    for item in data.get("source_term_map", []):
        pattern = item.get("source_pattern")
        target = item.get("target")
        if not pattern or not target:
            continue
        try:
            compiled.append((re.compile(pattern, flags=re.IGNORECASE), str(target)))
        except re.error:
            continue
    return compiled


@lru_cache(maxsize=1)
def _book_proper_noun_locks() -> List[tuple[str, str]]:
    out: List[tuple[str, str]] = []
    data = _load_book_glossary_data()
    for pair in data.get("proper_noun_locks", []):
        if isinstance(pair, list) and len(pair) == 2:
            src_name = str(pair[0]).strip()
            tr_name = str(pair[1]).strip()
            if src_name and tr_name:
                out.append((src_name, tr_name))
    return out


@lru_cache(maxsize=1)
def _book_contextual_fixes() -> List[dict]:
    data = _load_book_glossary_data()
    fixes: List[dict] = []
    for item in data.get("contextual_fixes", []):
        src_contains = str(item.get("source_contains", "")).strip().lower()
        pattern = str(item.get("target_pattern", "")).strip()
        replacement = str(item.get("replacement", "")).strip()
        if src_contains and pattern and replacement:
            fixes.append(
                {
                    "source_contains": src_contains,
                    "pattern": pattern,
                    "replacement": replacement,
                }
            )
    return fixes


def normalize_spacing(text: str) -> str:
    cleaned = text.replace("\u00A0", " ")
    cleaned = cleaned.replace("“", '"').replace("”", '"').replace("’", "'")
    # Drop OCR garbage runs like "ÜÜÜÜÜÜ" that pollute translation quality.
    cleaned = REPEATED_CHAR_RUN_PATTERN.sub(" ", cleaned)
    cleaned = re.sub(r"([A-Za-z])-\s+([A-Za-z])", r"\1\2", cleaned)
    cleaned = re.sub(r"([a-z])([A-Z])", r"\1 \2", cleaned)
    cleaned = re.sub(r"([A-Za-z])(\d)", r"\1 \2", cleaned)
    cleaned = re.sub(r"(\d)([A-Za-z])", r"\1 \2", cleaned)
    cleaned = re.sub(r"[^\w\s.,;:!?()'\"/\-]+", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    cleaned = cleaned.replace(" .", ".").replace(" ,", ",")
    cleaned = cleaned.replace(" ;", ";").replace(" :", ":")
    cleaned = re.sub(r"\s+([,.;:!?])", r"\1", cleaned)
    cleaned = re.sub(r"([,.;:!?])([^\s\"')\]])", r"\1 \2", cleaned)
    cleaned = re.sub(r"\(\s+", "(", cleaned)
    cleaned = re.sub(r"\s+\)", ")", cleaned)
    return cleaned.strip()


def normalize_turkish_style(text: str) -> str:
    out = normalize_spacing(text)
    out = re.sub(r"\bve\s+ve\b", "ve", out, flags=re.IGNORECASE)
    out = re.sub(r"\bAma\s+\.", "Ama", out)
    out = re.sub(r"\bO zaman\.\s*\.\s*\.\b", "O zaman", out, flags=re.IGNORECASE)
    # Fix quote spacing noise from OCR/MT.
    out = re.sub(r'"\s+', '"', out)
    out = re.sub(r"\s+'", "'", out)
    out = re.sub(r"'\s+", "' ", out)
    out = re.sub(r'"\s*([,.;:!?])', r'"\1', out)
    out = re.sub(r'([,.;:!?])"', r'\1 "', out)
    return normalize_spacing(out)


def normalize_dialogue_turkish(text: str) -> str:
    out = normalize_spacing(text)
    # Normalize quoted dialogue spacing and reporting verbs.
    out = re.sub(r'"\s*([^"]+?)\s*"\s*(dedi|diye|diye sordu|diye cevap verdi)', r'"\1" \2', out, flags=re.IGNORECASE)
    out = re.sub(r'"\s*([^"]+?)\s*,\s*"\s*(dedi|diye)', r'"\1," \2', out, flags=re.IGNORECASE)
    # Merge broken repeated vocatives like: "Kırlangıç"Kırlangıç Küçük Kırlangıç,
    out = re.sub(
        r'"Kırlangıç"\s*Kırlangıç\s*Küçük\s*Kırlangıç,?',
        '"Kırlangıç, Kırlangıç, küçük Kırlangıç,"',
        out,
        flags=re.IGNORECASE,
    )
    out = re.sub(
        r'"Kırlangıç,?\s*Kırlangıç,?\s*küçük\s*Kırlangıç',
        '"Kırlangıç, Kırlangıç, küçük Kırlangıç',
        out,
        flags=re.IGNORECASE,
    )
    # Normalize quote edges around punctuation.
    out = re.sub(r'"\s*([,.;:!?])', r'"\1', out)
    out = re.sub(r'([,.;:!?])"', r'\1 "', out)
    out = re.sub(r'"\s*([A-Za-zÇĞİÖŞÜçğıöşü])', r'"\1', out)
    out = re.sub(r'([A-Za-zÇĞİÖŞÜçğıöşü])\s*"', r'\1"', out)
    out = re.sub(r"\s+([,.;:!?])", r"\1", out)
    out = re.sub(r"([,.;:!?])([^\s\"')\]])", r"\1 \2", out)
    # Keep speaker tag readable in Turkish prose.
    out = re.sub(r"\b(dedi|diye sordu|diye cevap verdi)\s+([a-zçğıöşü])", lambda m: f"{m.group(1)} {m.group(2)}", out, flags=re.IGNORECASE)
    # Promote conjunctions starting a new sentence.
    out = re.sub(r"(?<=[.!?])\s+ve\b", " Ve", out, flags=re.IGNORECASE)
    out = re.sub(r"(?<=[.!?])\s+ama\b", " Ama", out, flags=re.IGNORECASE)
    return normalize_spacing(out)


def normalize_tdk_rules(text: str) -> str:
    out = normalize_spacing(text)
    # TDK-like punctuation spacing.
    out = re.sub(r"\s+([,.;:!?])", r"\1", out)
    out = re.sub(r"([,.;:!?])([^\s\"')\]])", r"\1 \2", out)
    # Remove repeated punctuation artifacts.
    out = re.sub(r"([.!?]){2,}", r"\1", out)
    out = re.sub(r",\s*,+", ",", out)
    # Normalize apostrophe around proper noun suffixes.
    out = re.sub(r"\b([A-ZÇĞİÖŞÜ][a-zçğıöşü]+)\s*'\s*([a-zçğıöşü]{1,4})\b", r"\1'\2", out)
    return normalize_spacing(out)


def apply_book_specific_glossary(source: str, text: str) -> str:
    out = text
    all_patterns = BOOK_GLOSSARY_PATTERNS + _compiled_book_patterns()
    for pattern, replacement in all_patterns:
        if pattern.search(source):
            out = pattern.sub(replacement, out)
    # Also fix leftover English terms if they leak directly into TR output.
    for pattern, replacement in all_patterns:
        out = pattern.sub(replacement, out)
    return out


def lock_proper_nouns(source: str, text: str) -> str:
    out = text
    src_lower = source.lower()
    all_locks = PROPER_NOUN_LOCKS + _book_proper_noun_locks()
    for src_name, tr_name in all_locks:
        if src_name.lower() in src_lower:
            out = re.sub(rf"\b{re.escape(src_name)}\b", tr_name, out, flags=re.IGNORECASE)
            # Enforce canonical Turkish form if variant appeared.
            out = re.sub(rf"\b{re.escape(tr_name.lower())}\b", tr_name, out, flags=re.IGNORECASE)
    return out


def apply_contextual_literary_fixes(source: str, text: str) -> str:
    out = text
    src_lower = source.lower()
    for fix in _book_contextual_fixes():
        if fix["source_contains"] in src_lower:
            try:
                out = re.sub(fix["pattern"], fix["replacement"], out, flags=re.IGNORECASE)
            except re.error:
                continue
    return out


def is_nonbody_caption_or_noise(source: str, translated: str) -> bool:
    src = normalize_spacing(source)
    tr = normalize_spacing(translated)
    if not src:
        return False
    src_alpha = re.findall(r"[A-Za-z]", src)
    if not src_alpha:
        return False
    src_upper = re.findall(r"[A-Z]", src)
    upper_ratio = len(src_upper) / len(src_alpha) if src_alpha else 0.0
    src_words = re.findall(r"[A-Za-z]+", src)
    # Short all-caps figure captions / running plate titles.
    if (
        upper_ratio > 0.8
        and len(src_words) <= 14
        and not re.search(r"[.!?]", src)
        and any(
            marker in src.upper()
            for marker in ["PALACE", "MAIDS", "HONOUR", "LOVELIEST", "SANS-SOUCI"]
        )
    ):
        return True
    # Corrupted plate/caption remnants in output.
    if (
        len(tr.split()) <= 10
        and any(marker in tr.upper() for marker in ["PALACE", "JUEEN", "ONUR", "SANS-SOUCI"])
        and not re.search(r"[.!?]", tr)
    ):
        return True
    # Gutenberg/scan captions and inline plate labels.
    src_upper = src.upper()
    if any(marker in src_upper for marker in ["[PICTURE", "PICTURE:", "ILLUSTRATION", "PLATE"]):
        return True
    tr_upper = tr.upper()
    if any(marker in tr_upper for marker in ["RESIM:", "ILLUSTRATION", "[PICTURE"]):
        return True
    return False


def split_probable_glued_english(text: str) -> str:
    if wordninja is None:
        return text

    def split_token(token: str) -> str:
        if TURKISH_CHAR_PATTERN.search(token):
            return token
        if not GLUED_TOKEN_PATTERN.fullmatch(token):
            return token
        parts = wordninja.split(token)
        if len(parts) <= 1:
            return token
        # Avoid over-splitting all-caps short tokens like NY.
        if token.isupper() and len(token) <= 10:
            return token
        return " ".join(parts)

    tokens = re.findall(r"\w+|[^\w\s]|\s+", text, flags=re.UNICODE)
    out: List[str] = []
    for token in tokens:
        if token.isspace() or not re.match(r"\w+", token):
            out.append(token)
        else:
            out.append(split_token(token))
    return "".join(out)


def normalize_source_text(text: str) -> str:
    text = normalize_spacing(text)
    text = split_probable_glued_english(text)
    text = re.sub(r"\b(said|asked|cried|answered|replied)(the|a|an)\b", r"\1 \2", text, flags=re.IGNORECASE)
    text = re.sub(r"\b(the|a|an)(boy|girl|swallow|prince|mother|father)\b", r"\1 \2", text, flags=re.IGNORECASE)
    text = re.sub(r"\b(Iam|Imust|Idon't|Ilike|Icannot)\b", lambda m: m.group(0).replace("I", "I "), text)
    text = re.sub(r"\b([A-Za-z])\b(?:\s+\1\b){3,}", "", text, flags=re.IGNORECASE)
    return normalize_spacing(text)


def englishish_ratio(text: str) -> float:
    words = ENGLISHISH_WORD_PATTERN.findall(text)
    if not words:
        return 0.0
    englishish = 0
    for word in words:
        lower = word.lower()
        if lower in COMMON_ENGLISH_WORDS:
            englishish += 1
            continue
        # English-looking token that does not contain Turkish chars.
        if not TURKISH_CHAR_PATTERN.search(word) and len(word) >= 4:
            englishish += 1
    return englishish / len(words)


def split_for_rescue_translation(text: str) -> List[str]:
    # Smaller pieces translate better on noisy OCR text.
    raw_parts = re.split(r"(?<=[.!?;:])\s+|,\s+", text)
    parts: List[str] = []
    for part in raw_parts:
        part = normalize_spacing(part)
        if not part:
            continue
        if len(part) <= 180:
            parts.append(part)
            continue
        words = part.split()
        current = ""
        for word in words:
            candidate = f"{current} {word}".strip()
            if len(candidate) <= 180:
                current = candidate
            else:
                if current:
                    parts.append(current)
                current = word
        if current:
            parts.append(current)
    return parts


def split_english_sentences(text: str) -> List[str]:
    normalized = normalize_spacing(text)
    if not normalized:
        return []
    chunks = re.split(r"(?<=[.!?])\s+", normalized)
    out: List[str] = []
    for chunk in chunks:
        part = normalize_spacing(chunk)
        if not part:
            continue
        if len(part) <= 220:
            out.append(part)
            continue
        # For very long OCR lines, split further by punctuation.
        subparts = re.split(r"(?<=[;:])\s+|,\s+", part)
        buffer = ""
        for s in subparts:
            s = normalize_spacing(s)
            if not s:
                continue
            candidate = f"{buffer} {s}".strip()
            if len(candidate) <= 220:
                buffer = candidate
            else:
                if buffer:
                    out.append(buffer)
                buffer = s
        if buffer:
            out.append(buffer)
    return out


def is_suspicious_turkish_paragraph(source: str, translated: str) -> bool:
    src_words = re.findall(r"[A-Za-z]+", normalize_spacing(source))
    tr_words = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]+", normalize_spacing(translated))
    if not src_words or not tr_words:
        return True
    ratio = len(tr_words) / max(len(src_words), 1)
    if ratio < 0.45 or ratio > 2.1:
        return True
    if englishish_ratio(translated) > 0.14:
        return True
    if re.search(r'"[^"]*"\s*"[^"]*"', translated):
        return True
    if re.search(r"\b(Kırlangıç)\s*\"\s*\1\b", translated, flags=re.IGNORECASE):
        return True
    if re.search(r"\b[A-ZÇĞİÖŞÜ][a-zçğıöşü]+\s+[A-ZÇĞİÖŞÜ][a-zçğıöşü]+\s+[A-ZÇĞİÖŞÜ][a-zçğıöşü]+\b", translated):
        return True
    return False


def clean_translation_artifacts(text: str) -> str:
    out = normalize_spacing(text)
    # Remove leftover caption wrappers and labels.
    out = re.sub(r"\[\s*Picture\s*:[^\]]*\]", " ", out, flags=re.IGNORECASE)
    out = re.sub(r"\bResim\s*:\s*[^.?!]{0,120}", " ", out, flags=re.IGNORECASE)
    # Trim duplicated punctuation/quote noise after aggressive MT edits.
    out = re.sub(r'"\s*"', '"', out)
    out = re.sub(r"\s{2,}", " ", out)
    return normalize_spacing(out)


def retranslate_sentence_aligned(source: str, translate_fn: Callable[[str], str]) -> str:
    pieces = split_english_sentences(source)
    if not pieces:
        return ""
    translated_parts: List[str] = []
    for piece in pieces:
        try:
            tr_piece = normalize_spacing(translate_fn(piece))
        except Exception:
            tr_piece = ""
        if not tr_piece:
            continue
        translated_parts.append(tr_piece)
    return normalize_spacing(" ".join(translated_parts))


def choose_better_paragraph(source: str, current: str, candidate: str) -> str:
    current_norm = normalize_spacing(current)
    candidate_norm = normalize_spacing(candidate)
    if not candidate_norm:
        return current_norm
    src_words = re.findall(r"[A-Za-z]+", normalize_spacing(source))
    cur_words = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]+", current_norm)
    cand_words = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]+", candidate_norm)
    if not src_words or not cur_words or not cand_words:
        return candidate_norm if candidate_norm else current_norm
    cur_ratio = len(cur_words) / max(len(src_words), 1)
    cand_ratio = len(cand_words) / max(len(src_words), 1)
    cur_penalty = abs(1.0 - cur_ratio) + (englishish_ratio(current_norm) * 1.8)
    cand_penalty = abs(1.0 - cand_ratio) + (englishish_ratio(candidate_norm) * 1.8)
    if cand_penalty + 0.03 < cur_penalty:
        return candidate_norm
    return current_norm


@dataclass
class OCRCheckResult:
    total_paragraphs: int
    suspicious_paragraphs: int
    suspicious_examples: List[str] = field(default_factory=list)

    @property
    def success_ratio(self) -> float:
        if self.total_paragraphs == 0:
            return 0.0
        return 1.0 - (self.suspicious_paragraphs / self.total_paragraphs)

    @property
    def ocr_successful(self) -> bool:
        return self.success_ratio >= 0.65


class OCRSuccessAgent:
    """Checks whether OCR/text extraction quality looks usable."""

    def evaluate(self, source_paragraphs: Sequence[str]) -> OCRCheckResult:
        suspicious = 0
        examples: List[str] = []
        for paragraph in source_paragraphs:
            normalized = normalize_spacing(paragraph)
            long_tokens = len(LONG_TOKEN_PATTERN.findall(normalized))
            words = re.findall(r"[A-Za-z]+", normalized)
            avg_word_len = (sum(len(w) for w in words) / len(words)) if words else 0
            if long_tokens >= 2 or avg_word_len > 8.5:
                suspicious += 1
                if len(examples) < 5:
                    examples.append(normalized[:220])
        return OCRCheckResult(
            total_paragraphs=len(source_paragraphs),
            suspicious_paragraphs=suspicious,
            suspicious_examples=examples,
        )


@dataclass
class TurkishFormatResult:
    total_paragraphs: int
    suspicious_paragraphs: int
    suspicious_examples: List[str] = field(default_factory=list)
    average_turkish_char_ratio: float = 0.0

    @property
    def format_ok(self) -> bool:
        if self.total_paragraphs == 0:
            return False
        return (self.suspicious_paragraphs / self.total_paragraphs) <= 0.35


class TurkishFormatAgent:
    """Checks whether translated Turkish text formatting looks healthy."""

    def evaluate(self, turkish_paragraphs: Sequence[str]) -> TurkishFormatResult:
        suspicious = 0
        examples: List[str] = []
        ratios: List[float] = []

        for paragraph in turkish_paragraphs:
            text = normalize_spacing(paragraph)
            letters = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]", text)
            tr_chars = TURKISH_CHAR_PATTERN.findall(text)
            long_latin = len(LONG_TOKEN_PATTERN.findall(text))
            ratio = (len(tr_chars) / len(letters)) if letters else 0.0
            ratios.append(ratio)

            has_many_glued_words = long_latin >= 2
            has_no_sentence_gap = bool(re.search(r"[.!?][A-ZÇĞİÖŞÜ]", text))
            if has_many_glued_words or has_no_sentence_gap:
                suspicious += 1
                if len(examples) < 5:
                    examples.append(text[:220])

        avg_ratio = (sum(ratios) / len(ratios)) if ratios else 0.0
        return TurkishFormatResult(
            total_paragraphs=len(turkish_paragraphs),
            suspicious_paragraphs=suspicious,
            suspicious_examples=examples,
            average_turkish_char_ratio=avg_ratio,
        )


@dataclass
class EditorResult:
    edited_paragraphs: List[str]
    changed_count: int
    changed_examples: List[str] = field(default_factory=list)


class TurkishEditorAgent:
    """
    Compares source and translated paragraphs and performs formatting-aware edits.
    Optionally re-translates suspicious segments from cleaned source text.
    """

    def __init__(self, translate_fn: Callable[[str], str]) -> None:
        self.translate_fn = translate_fn
        self._format_agent = TurkishFormatAgent()

    def _should_retry_translation(self, source: str, translated: str) -> bool:
        source_words = re.findall(r"[A-Za-z]+", source)
        tr_words = re.findall(r"[A-Za-zçğıöşüÇĞİÖŞÜ]+", translated)
        if not source_words or not tr_words:
            return False
        ratio = len(tr_words) / max(len(source_words), 1)
        too_short_or_long = ratio < 0.25 or ratio > 2.8
        suspicious_format = self._format_agent.evaluate([translated]).suspicious_paragraphs > 0
        has_glued_english = len(LONG_TOKEN_PATTERN.findall(source)) >= 1
        return (too_short_or_long or suspicious_format) and has_glued_english

    def _inject_missing_numbers(self, source: str, translated: str) -> str:
        src_numbers = DIGIT_PATTERN.findall(source)
        if not src_numbers:
            return translated
        tr_numbers = set(DIGIT_PATTERN.findall(translated))
        missing = [n for n in src_numbers if n not in tr_numbers]
        if not missing:
            return translated
        suffix = " ".join(missing[:5])
        return f"{translated} ({suffix})"

    def _apply_leftover_glossary(self, text: str) -> str:
        out = text
        # Common MT error for "Happy Prince" in this corpus.
        out = re.sub(r"\b[Mm]utlu\s+[İIıi]lke\b", "Mutlu Prens", out)
        for src, trg in LEFTOVER_GLOSSARY.items():
            out = re.sub(rf"\b{re.escape(src)}\b", trg, out)
        return out

    def _rescue_mixed_language(self, source: str, translated: str) -> str:
        if englishish_ratio(translated) < 0.23:
            return translated
        cleaned_source = normalize_source_text(source)
        source_parts = split_for_rescue_translation(cleaned_source)
        if not source_parts:
            return translated
        retried_parts: List[str] = []
        for part in source_parts:
            try:
                retried_parts.append(normalize_spacing(self.translate_fn(part)))
            except Exception:
                retried_parts.append(part)
        retried = normalize_spacing(" ".join(retried_parts))
        # Keep better one by checking remaining English footprint.
        if englishish_ratio(retried) <= englishish_ratio(translated):
            return retried
        return translated

    def _contextual_rewrites(self, source: str, translated: str) -> str:
        out = translated
        src_lower = source.lower()
        # "Giant" is a character name in this tale. Some MT outputs produce
        # broken forms like "Dev gibi", which reads as a comparison in Turkish.
        if re.search(r"\b(giant|ogre)\b", src_lower):
            out = re.sub(r"\b[Dd]ev\s+gibi'nin\b", "Dev'in", out)
            out = re.sub(r"\b[Dd]ev\s+gibi'yi\b", "Dev'i", out)
            out = re.sub(r"\b[Dd]ev\s+gibi'ye\b", "Dev'e", out)
            out = re.sub(r"\b[Dd]ev\s+gibi'den\b", "Dev'den", out)
            out = re.sub(r"\b[Dd]ev\s+gibi'yle\b", "Dev'le", out)
            out = re.sub(r"\b[Dd]ev\s+gibi\b", "Dev", out)
            out = re.sub(r"\bCornwall'lu\s+Dev\b", "Cornish devi", out, flags=re.IGNORECASE)
            out = re.sub(r"\bCornwall'lu\s+dev\b", "Cornish devi", out, flags=re.IGNORECASE)
        # Source-aware fixes for recurrent literary corpus mistranslations.
        if "weathercock" in src_lower:
            out = re.sub(
                r"\bBir hava durumu kuşu kadar güzel\b",
                "Bir rüzgar gülü kadar güzel",
                out,
                flags=re.IGNORECASE,
            )
        if "charity children" in src_lower:
            out = re.sub(
                r"\bCharity Children\b",
                "Yoksul çocuklar",
                out,
                flags=re.IGNORECASE,
            )
        if "town councillor" in src_lower:
            out = re.sub(
                r"\bBelediye Meclis üyelerinden biri\b",
                "Belediye meclis üyelerinden biri",
                out,
                flags=re.IGNORECASE,
            )
        if re.search(r"\bSwallow\b", source):
            out = re.sub(r"\bkırlangıç\b", "Kırlangıç", out, flags=re.IGNORECASE)
        if re.search(r"\bPrince\b", source):
            out = re.sub(r"\bprens\b", "Prens", out, flags=re.IGNORECASE)
        if re.search(r"\bReed\b", source):
            out = re.sub(r"\bsaz\b", "Saz", out, flags=re.IGNORECASE)
        for pattern, replacement in CONTEXTUAL_REWRITE_RULES:
            out = pattern.sub(replacement, out)
        out = apply_book_specific_glossary(source, out)
        out = lock_proper_nouns(source, out)
        out = apply_contextual_literary_fixes(source, out)
        out = normalize_dialogue_turkish(out)
        out = normalize_tdk_rules(out)
        return out

    def _is_edit_worse(self, before: str, after: str) -> bool:
        before_clean = normalize_spacing(before)
        after_clean = normalize_spacing(after)
        if not after_clean:
            return True
        if len(after_clean) < int(len(before_clean) * 0.6):
            return True
        if englishish_ratio(after_clean) > englishish_ratio(before_clean) + 0.03:
            return True
        before_suspicious = self._format_agent.evaluate([before_clean]).suspicious_paragraphs > 0
        after_suspicious = self._format_agent.evaluate([after_clean]).suspicious_paragraphs > 0
        if after_suspicious and not before_suspicious:
            return True
        return False

    def edit(
        self,
        source_paragraphs: Sequence[str],
        translated_paragraphs: Sequence[str],
    ) -> EditorResult:
        edited: List[str] = []
        changed = 0
        examples: List[str] = []

        for source, translated in zip(source_paragraphs, translated_paragraphs):
            original = translated
            current = normalize_spacing(translated)

            if self._should_retry_translation(source, current):
                cleaned_source = normalize_source_text(source)
                if cleaned_source and cleaned_source != source:
                    retried = self.translate_fn(cleaned_source)
                    retried = normalize_spacing(retried)
                    current = retried if retried else current

            current = self._rescue_mixed_language(source, current)
            current = self._apply_leftover_glossary(current)
            current = self._contextual_rewrites(source, current)
            current = normalize_turkish_style(current)

            current = self._inject_missing_numbers(source, current)
            if self._is_edit_worse(original, current):
                current = normalize_spacing(original)

            if current != original:
                changed += 1
                if len(examples) < 5:
                    examples.append(
                        f"SRC: {normalize_spacing(source)[:120]} | OLD: {normalize_spacing(original)[:80]} | NEW: {current[:80]}"
                    )

            edited.append(current)

        return EditorResult(
            edited_paragraphs=edited,
            changed_count=changed,
            changed_examples=examples,
        )


def build_quality_report(
    ocr_result: OCRCheckResult,
    turkish_result: TurkishFormatResult,
    editor_result: EditorResult,
) -> str:
    lines: List[str] = []
    lines.append("Book Translation Quality Report")
    lines.append("")
    lines.append("[OCR Success Agent]")
    lines.append(f"- Total paragraphs: {ocr_result.total_paragraphs}")
    lines.append(f"- Suspicious paragraphs: {ocr_result.suspicious_paragraphs}")
    lines.append(f"- Success ratio: {ocr_result.success_ratio:.2%}")
    lines.append(f"- OCR successful: {'YES' if ocr_result.ocr_successful else 'NO'}")
    if ocr_result.suspicious_examples:
        lines.append("- Examples:")
        for example in ocr_result.suspicious_examples:
            lines.append(f"  - {example}")
    lines.append("")
    lines.append("[Turkish Format Agent]")
    lines.append(f"- Total paragraphs: {turkish_result.total_paragraphs}")
    lines.append(f"- Suspicious paragraphs: {turkish_result.suspicious_paragraphs}")
    lines.append(
        f"- Avg Turkish-char ratio: {turkish_result.average_turkish_char_ratio:.2%}"
    )
    lines.append(f"- Format OK: {'YES' if turkish_result.format_ok else 'NO'}")
    if turkish_result.suspicious_examples:
        lines.append("- Examples:")
        for example in turkish_result.suspicious_examples:
            lines.append(f"  - {example}")
    lines.append("")
    lines.append("[Turkish Editor Agent]")
    lines.append(f"- Edited paragraphs: {editor_result.changed_count}")
    if editor_result.changed_examples:
        lines.append("- Sample edits:")
        for example in editor_result.changed_examples:
            lines.append(f"  - {example}")
    lines.append("")
    return "\n".join(lines).strip() + "\n"


def finalize_turkish_book_text(
    source_paragraphs: Sequence[str],
    turkish_paragraphs: Sequence[str],
    translate_fn: Optional[Callable[[str], str]] = None,
) -> List[str]:
    finalized: List[str] = []
    for source, translated in zip(source_paragraphs, turkish_paragraphs):
        text = normalize_spacing(translated)
        if is_nonbody_caption_or_noise(source, text):
            continue
        text = clean_translation_artifacts(text)
        # v5: for suspicious paragraphs, retry with sentence-aligned translation from source.
        if translate_fn is not None and is_suspicious_turkish_paragraph(source, text):
            rescue = retranslate_sentence_aligned(source, translate_fn=translate_fn)
            if rescue:
                text = choose_better_paragraph(source, text, rescue)
        text = apply_book_specific_glossary(source, text)
        text = lock_proper_nouns(source, text)
        text = apply_contextual_literary_fixes(source, text)
        text = normalize_dialogue_turkish(text)
        text = normalize_tdk_rules(text)
        finalized.append(text)
    if len(turkish_paragraphs) > len(finalized):
        for rest in turkish_paragraphs[len(finalized) :]:
            finalized.append(normalize_tdk_rules(normalize_dialogue_turkish(normalize_spacing(rest))))
    return finalized
