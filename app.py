import streamlit as st
import sqlite3
import re
import os
import html
import base64
import time
from io import BytesIO
import numpy as np
from pdf2image import convert_from_path
from paddleocr import PaddleOCR
from spellchecker import SpellChecker
from whoosh.fields import Schema, TEXT, NUMERIC, STORED, ID
from whoosh.index import create_in, exists_in, open_dir
from whoosh.qparser import QueryParser, OrGroup
from whoosh.analysis import RegexTokenizer, Filter

try:
    import docx as docx_lib  # python-docx, for .docx files
except ImportError:
    docx_lib = None

try:
    import openpyxl  # for .xlsx files
except ImportError:
    openpyxl = None

MIN_WORDS_THRESHOLD = 5
QUALITY_RATIO_THRESHOLD = 0.5
BASE_DIR = os.path.dirname(__file__)


def _load_dotenv_if_present():
    """Tiny built-in .env loader (no extra dependency needed): reads
    KEY=VALUE lines from a .env file placed next to this script and puts
    them into os.environ, without overriding anything already set by the
    real shell environment (e.g. a proper `export` on a server)."""
    env_path = os.path.join(BASE_DIR, ".env")
    if not os.path.exists(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, value = line.partition("=")
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = value


_load_dotenv_if_present()

INDEX_DIR = os.path.join(BASE_DIR, "search_index_dir")
DB_PATH = os.path.join(BASE_DIR, "smartarchive.db")

st.set_page_config(page_title="Archive+", layout="wide")

st.markdown("""
<style>
/* Google Fonts import removed -- it blocked page rendering entirely when
   offline (no WiFi). We fall back to local system fonts instead; the
   font-family stacks below already list 'sans-serif' as a fallback. */

:root {
    --ink: #0E1A2B;
    --panel: #152740;
    --panel-2: #1C3252;
    --brass: #B08D4F;
    --brass-light: #D9C08A;
    --seal-light: #C1584F;
    --text-light: #EDEAE1;
    --text-muted: #ABB6C4;
    --line: rgba(237,234,225,0.14);
    --success: #5C9B7C;
    --page-cream: #F1EDE1;
}

.stApp { background-color: var(--ink); color: var(--text-light); font-family: 'IBM Plex Sans', sans-serif; }
h1, h2, h3, h4 { font-family: 'Space Grotesk', sans-serif !important; color: var(--text-light) !important; }
[data-testid="stHeader"] { background-color: var(--ink); }

.card { background-color: var(--panel); border: 1px solid var(--line); border-radius: 14px; padding: 22px 24px; margin-bottom: 18px; }
.card-title { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 16px; margin-bottom: 4px; color: var(--text-light); }
.card-caption { color: var(--text-muted); font-size: 12.5px; margin-bottom: 14px; }

.status-pill { display: inline-block; font-size: 12.5px; color: var(--text-muted); border: 1px solid var(--line); padding: 6px 14px; border-radius: 20px; }
.status-pill.alert { color: var(--seal-light); border-color: rgba(224,149,141,0.4); background: rgba(139,42,42,0.14); }

.brand-mark { display: inline-flex; align-items: center; justify-content: center; width: 34px; height: 34px; border: 1.5px solid var(--brass); border-radius: 8px; color: var(--brass-light); font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 14px; margin-right: 10px; }

.badge-confidential { display: inline-block; background: rgba(139,42,42,0.22); color: #E0958D; border: 1px solid rgba(224,149,141,0.4); font-size: 11px; font-weight: 700; font-family: 'Space Grotesk', sans-serif; padding: 4px 11px; border-radius: 20px; }
.badge-normal { display: inline-block; background: var(--panel-2); color: var(--text-light); border: 1px solid var(--line); font-size: 11px; font-weight: 700; font-family: 'Space Grotesk', sans-serif; padding: 4px 11px; border-radius: 20px; }

.stat-row { display: flex; justify-content: space-between; align-items: baseline; padding: 10px 0; border-bottom: 1px solid var(--line); }
.stat-row:last-child { border-bottom: none; }
.stat-label { font-size: 12.5px; color: var(--text-muted); }
.stat-value { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 17px; color: var(--text-light); }
.stat-value.alert { color: #E0958D; }

.file-row { display: flex; align-items: center; justify-content: space-between; padding: 10px 0; border-bottom: 1px solid var(--line); gap: 10px; }
.file-row:last-child { border-bottom: none; }
.file-name { font-size: 12.5px; color: var(--text-light); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; flex: 1; }
.file-dot { width: 7px; height: 7px; border-radius: 50%; flex-shrink: 0; }
.empty-note { color: var(--text-muted); font-size: 12.5px; }

[data-testid="stFileUploaderDropzone"] { background-color: var(--panel-2); border: 1.5px dashed var(--line); }
[data-testid="stFileUploaderDropzoneInstructions"], [data-testid="stFileUploaderDropzoneInstructions"] span, [data-testid="stFileUploaderDropzoneInstructions"] small { color: var(--text-muted) !important; }
[data-testid="stFileUploaderDropzone"] svg { fill: var(--brass-light) !important; }
button[data-testid="stBaseButton-secondary"] { background-color: var(--panel-2) !important; color: var(--text-light) !important; border: 1px solid var(--line) !important; }
[data-testid="stFileUploaderFile"] { background-color: transparent !important; color: var(--text-light) !important; }
[data-testid="stFileUploaderFile"] span, [data-testid="stFileUploaderFile"] small { color: var(--text-light) !important; }
[data-testid="stFileUploaderFile"] svg { fill: var(--text-muted) !important; }
[data-testid="stFileUploaderDeleteBtn"] svg { fill: var(--text-muted) !important; }
[data-testid="stStatusWidget"] { background-color: var(--panel-2) !important; color: var(--text-light) !important; border: 1px solid var(--line) !important; }
[data-testid="stStatusWidget"] * { color: var(--text-light) !important; }

.stTextInput input { background-color: var(--panel-2) !important; color: var(--text-light) !important; border: 1px solid var(--line) !important; }
::placeholder { color: var(--text-muted) !important; }

[data-testid="stChatMessage"] { background-color: var(--panel-2) !important; border: 1px solid var(--line) !important; border-radius: 14px !important; }
[data-testid="stChatMessage"] p, [data-testid="stChatMessage"] div, [data-testid="stChatMessage"] span, [data-testid="stChatMessage"] li { color: var(--text-light) !important; }
[data-testid="stChatInput"] textarea { background-color: var(--panel-2) !important; color: var(--text-light) !important; border: 1px solid var(--line) !important; }
[data-testid="stChatInputSubmitButton"] svg { fill: var(--brass-light) !important; }

/* Document Viewer */
.breadcrumb { color: var(--text-muted); font-size: 14px; }
.breadcrumb b { color: var(--text-light); }
.chat-scroll { max-height: 560px; overflow-y: auto; padding-right: 4px; margin-bottom: 12px; }
.msg-row { display: flex; gap: 8px; align-items: flex-start; margin: 10px 0; }
.msg-row.user-row { justify-content: flex-end; }
.avatar { width: 30px; height: 30px; border-radius: 50%; background: var(--panel-2); border: 1px solid var(--line); display: flex; align-items: center; justify-content: center; font-size: 15px; flex-shrink: 0; }
.msg-user { background: var(--panel-2); border: 1px solid var(--line); border-radius: 14px 14px 4px 14px; padding: 12px 16px; max-width: 78%; font-size: 14px; text-align: start; }
.msg-answer-box { background: var(--panel-2); border: 1px solid var(--line); border-radius: 4px 14px 14px 14px; padding: 12px 16px; max-width: 88%; font-size: 14px; line-height: 1.65; text-align: start; }
.msg-answer-box ul { margin: 0; padding-inline-start: 18px; }
.msg-answer-box li { margin-bottom: 10px; }
.cite-pill { display: inline-block; background: var(--panel-2); color: var(--brass-light); border: 1px solid var(--line); font-size: 11px; font-weight: 600; padding: 2px 10px; border-radius: 12px; margin-left: 6px; white-space: nowrap; }
.source-label { color: var(--text-muted); font-size: 12px; letter-spacing: 0.08em; font-weight: 600; }
.page-nav { color: var(--text-light); font-size: 14px; font-weight: 600; text-align: center; }
.page-frame { background: var(--panel); border: 1px solid var(--line); border-radius: 16px; padding: 36px 0; display: flex; justify-content: center; position: relative; }
.page-sheet { background: var(--page-cream); width: 460px; min-height: 620px; border-radius: 2px; box-shadow: 0 12px 30px rgba(0,0,0,0.35); padding: 26px 30px; position: relative; }
.page-sheet img { width: 100%; display: block; }
.page-sheet .p-label { color: #6b6255; font-size: 12px; font-weight: 600; margin-bottom: 14px; }
.conf-stamp { position: absolute; bottom: 22px; right: 22px; width: 66px; height: 66px; border-radius: 50%; border: 2px solid var(--seal-light); color: var(--seal-light); display: flex; align-items: center; justify-content: center; font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 10.5px; text-align: center; transform: rotate(-8deg); letter-spacing: 0.05em; }

/* Page-thumbnail rail: turn the buttons right after #thumb-rail-marker into
   small cream squares instead of default full-width Streamlit buttons. */
#thumb-rail-marker + div [data-testid="column"] { flex: 0 0 auto !important; width: 52px !important; min-width: 52px !important; }
#thumb-rail-marker + div button {
    width: 46px !important; height: 60px !important; min-height: 60px !important;
    background: var(--page-cream) !important; color: #6b6255 !important;
    border: 2px solid transparent !important; border-radius: 4px !important;
    font-size: 11px !important; font-weight: 600 !important; padding: 0 !important;
}
#thumb-rail-marker + div button p { color: #6b6255 !important; font-size: 11px !important; margin: 0 !important; }
</style>
""", unsafe_allow_html=True)


# ==========================================================================
# OCR engine
# ==========================================================================

@st.cache_resource
def load_ocr_engine():
    return PaddleOCR(
        use_textline_orientation=True, lang='ar', ocr_version='PP-OCRv3',
        enable_mkldnn=False, text_det_thresh=0.2, text_det_box_thresh=0.4, text_det_unclip_ratio=2.2,
    )


@st.cache_resource
def load_ocr_engine_en():
    return PaddleOCR(
        use_textline_orientation=True, lang='en', ocr_version='PP-OCRv3',
        enable_mkldnn=False, text_det_thresh=0.2, text_det_box_thresh=0.4, text_det_unclip_ratio=2.2,
    )


# ==========================================================================
# Database
# ==========================================================================

def get_db_connection():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS pages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_name TEXT NOT NULL,
            page_number INTEGER NOT NULL,
            full_text TEXT,
            classification TEXT DEFAULT 'normal',
            word_count INTEGER DEFAULT 0,
            quality_ratio REAL DEFAULT 0,
            needs_review INTEGER DEFAULT 0,
            UNIQUE(file_name, page_number)
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS entities (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            page_id INTEGER NOT NULL,
            entity_type TEXT NOT NULL,
            entity_value TEXT NOT NULL,
            FOREIGN KEY (page_id) REFERENCES pages(id)
        )
    """)
    return conn


CLASSIFICATION_KEYWORDS = ['سري', 'سرية', 'السرية', 'تصنيف', 'مصنف', 'confidential', 'classification']


def is_classification_query(query):
    query_lower = query.lower()
    return any(kw in query_lower for kw in CLASSIFICATION_KEYWORDS)


def answer_classification_query():
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT file_name,
               SUM(CASE WHEN classification = 'confidential' THEN 1 ELSE 0 END) AS conf_pages,
               COUNT(*) AS total_pages
        FROM pages GROUP BY file_name
    """)
    rows = cursor.fetchall()
    if not rows:
        return "<i>No documents have been processed yet.</i>"

    cards = []
    for file_name, conf_pages, total_pages in rows:
        if conf_pages > 0:
            badge = "<span class='badge-confidential'>CONFIDENTIAL</span>"
            detail = f"{conf_pages} of {total_pages} page(s) contain sensitive data."
        else:
            badge = "<span class='badge-normal'>normal</span>"
            detail = "No sensitive data was detected in this document."
        cards.append(f"""
        <div style='margin-bottom:10px'>
            <div style='font-weight:600'>{html.escape(file_name)}</div>
            <div style='margin-top:4px'>{badge}</div>
            <div style='color:var(--text-muted);font-size:0.85rem;margin-top:4px'>{detail}</div>
        </div>
        """)
    return "".join(cards)


def get_archive_stats():
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(DISTINCT file_name) FROM pages")
    documents = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM pages")
    pages = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(DISTINCT file_name) FROM pages WHERE classification = 'confidential'")
    confidential_files = cursor.fetchone()[0]
    return {"documents": documents, "pages": pages, "confidential_files": confidential_files}


def list_recent_documents(limit=8):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT file_name, COUNT(*) AS page_count,
               SUM(CASE WHEN classification = 'confidential' THEN 1 ELSE 0 END) AS conf_pages
        FROM pages GROUP BY file_name ORDER BY MAX(id) DESC LIMIT ?
    """, (limit,))
    return cursor.fetchall()


def get_document_meta(file_name):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT COUNT(*), SUM(CASE WHEN classification = 'confidential' THEN 1 ELSE 0 END)
        FROM pages WHERE file_name = ?
    """, (file_name,))
    page_count, conf_pages = cursor.fetchone()
    return {"page_count": page_count or 0, "is_confidential": bool(conf_pages)}


def get_confidential_pages_for_file(file_name, limit=3):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT page_number FROM pages WHERE file_name = ? AND classification = 'confidential'
        ORDER BY page_number LIMIT ?
    """, (file_name, limit))
    return [row[0] for row in cursor.fetchall()]


def get_page_classification(file_name, page_number):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT classification FROM pages WHERE file_name = ? AND page_number = ?",
        (file_name, page_number),
    )
    row = cursor.fetchone()
    return row[0] if row else "normal"


def get_page_text(file_name, page_number):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT full_text, classification FROM pages WHERE file_name = ? AND page_number = ?",
        (file_name, page_number),
    )
    row = cursor.fetchone()
    return row if row else (None, None)


# ==========================================================================
# OCR quality gate
# ==========================================================================

@st.cache_resource
def get_spellchecker():
    spell = SpellChecker(language='ar')
    corpus_path = os.path.join(BASE_DIR, "government_corpus.txt")
    if os.path.exists(corpus_path):
        spell.word_frequency.load_text_file(corpus_path)
    return spell


@st.cache_resource
def get_known_words_set():
    spell = get_spellchecker()
    return set(w for w in spell.word_frequency.dictionary.keys() if len(w) >= 2)


@st.cache_resource
def get_spellchecker_en():
    return SpellChecker(language='en')


def calculate_quality_ratio(text):
    words = re.findall(r'[\u0600-\u06FF]+', text)
    words = [w for w in words if len(w) >= 2]
    if len(words) < MIN_WORDS_THRESHOLD:
        return 0.0, len(words)
    spell = get_spellchecker()
    known = spell.known(words)
    return len(known) / len(words), len(words)


def calculate_quality_ratio_en(text):
    words = re.findall(r'[A-Za-z]+', text)
    words = [w for w in words if len(w) >= 2]
    if len(words) < MIN_WORDS_THRESHOLD:
        return 0.0, len(words)
    spell = get_spellchecker_en()
    known = spell.known([w.lower() for w in words])
    return len(known) / len(words), len(words)


# ==========================================================================
# Word segmentation
# ==========================================================================

def needs_word_segmentation(text):
    words = text.split()
    if not words:
        return False
    avg_len = sum(len(w) for w in words) / len(words)
    return avg_len > 12


def segment_arabic_text(text, known_words, max_word_len=15):
    result = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch.isspace():
            result.append(' ')
            i += 1
            continue
        if ch.isdigit():
            j = i
            while j < n and text[j].isdigit():
                j += 1
            result.append(text[i:j] + ' ')
            i = j
            continue
        if not ('\u0600' <= ch <= '\u06FF'):
            j = i
            while j < n and not ('\u0600' <= text[j] <= '\u06FF') and not text[j].isspace() and not text[j].isdigit():
                j += 1
            result.append(text[i:j] + ' ')
            i = j
            continue
        matched = False
        upper = min(max_word_len, n - i)
        for length in range(upper, 1, -1):
            candidate = text[i:i + length]
            if candidate in known_words:
                result.append(candidate + ' ')
                i += length
                matched = True
                break
        if not matched:
            result.append(ch)
            i += 1
    return re.sub(r' +', ' ', ''.join(result)).strip()


def fix_merged_words(text, known_words, min_len=10):
    tokens = text.split(' ')
    fixed = []
    for tok in tokens:
        arabic_only = re.sub(r'[^\u0600-\u06FF]', '', tok)
        if len(arabic_only) >= min_len and tok not in known_words:
            fixed.append(segment_arabic_text(tok, known_words))
        else:
            fixed.append(tok)
    return ' '.join(fixed)


# ==========================================================================
# Entity extraction
# ==========================================================================

@st.cache_resource
def get_ner_pipeline():
    from transformers import pipeline
    return pipeline("ner", model="hatmimoha/arabic-ner", aggregation_strategy="simple", framework="pt")


def extract_dates(text):
    pattern = r'\d{4}[/\-]\d{1,2}[/\-]\d{1,2}|\d{1,2}[/\-]\d{1,2}[/\-]\d{4}'
    return re.findall(pattern, text)


def extract_numbers(text, exclude_text=""):
    numbers = re.findall(r'\d+(?:\.\d+)?', text)
    excluded = re.findall(r'\d+', exclude_text)
    return [n for n in numbers if n not in excluded]


def clean_entity_word(word):
    if word.startswith('و') and len(word) > 1:
        word = word[1:]
    match = re.search(r'[a-zA-Z0-9]+$', word)
    if match:
        word = word[:match.start()].strip()
    return word


def is_garbage_entity(word):
    tokens = word.split()
    if not tokens:
        return True
    short_tokens = [t for t in tokens if len(t) <= 2]
    return (len(short_tokens) / len(tokens)) > 0.4


def extract_named_entities(text, max_chunk_length=400):
    ner_pipeline = get_ner_pipeline()
    words = text.split()
    chunks = [' '.join(words[i:i + max_chunk_length]) for i in range(0, len(words), max_chunk_length)]
    all_entities = []
    for chunk in chunks:
        if not chunk.strip():
            continue
        raw_results = ner_pipeline(chunk)
        cleaned = []
        for entity in raw_results:
            w = entity['word']
            if w.startswith('##') and cleaned:
                cleaned[-1]['word'] += w[2:]
            else:
                cleaned.append({'word': w, 'entity_group': entity['entity_group'], 'score': entity['score']})
        for entity in cleaned:
            cleaned_word = clean_entity_word(entity['word'])
            if not cleaned_word or is_garbage_entity(cleaned_word):
                continue
            entity['word'] = cleaned_word
            all_entities.append(entity)
    return all_entities


def process_page_entities(text):
    dates = extract_dates(text)
    dates_text = " ".join(dates)
    numbers = extract_numbers(text, exclude_text=dates_text)
    named = extract_named_entities(text)
    return {
        "dates": dates, "numbers": numbers,
        "persons": [e['word'] for e in named if e['entity_group'] == 'PERSON'],
        "locations": [e['word'] for e in named if e['entity_group'] == 'LOCATION'],
        "organizations": [e['word'] for e in named if e['entity_group'] == 'ORGANIZATION'],
    }


def save_page_entities(conn, page_id, entities):
    cursor = conn.cursor()
    cursor.execute("DELETE FROM entities WHERE page_id = ?", (page_id,))
    if not entities:
        conn.commit()
        return
    rows = []
    for etype, values in (("DATE", entities.get("dates", [])), ("NUMBER", entities.get("numbers", [])),
                          ("PERSON", entities.get("persons", [])), ("LOCATION", entities.get("locations", [])),
                          ("ORGANIZATION", entities.get("organizations", []))):
        for v in values:
            rows.append((page_id, etype, v))
    cursor.executemany("INSERT INTO entities (page_id, entity_type, entity_value) VALUES (?, ?, ?)", rows)
    conn.commit()


# ==========================================================================
# DLP
# ==========================================================================

DOCUMENT_SENSITIVITY_KEYWORDS = [
    'سري للغاية', 'سري جداً', 'سرية للغاية', 'سري', 'سرية', 'خاص وسري',
    'top secret', 'strictly confidential', 'confidential', 'restricted',
]


def detect_sensitive_data(text):
    findings = {}
    matched_spans = set()

    def find_and_exclude(pattern, key):
        matches = []
        for m in re.finditer(pattern, text):
            if m.span() not in matched_spans:
                matches.append(m.group())
                matched_spans.add(m.span())
        findings[key] = matches

    find_and_exclude(r'\b[A-Z]{2}\d{2}[A-Z0-9]{10,30}\b', 'iban')
    find_and_exclude(r'\b\d{4}[\s\-]?\d{4}[\s\-]?\d{4}[\s\-]?\d{4}\b', 'credit_card')
    find_and_exclude(r'\b[12]\d{9}\b', 'national_id')
    find_and_exclude(r'\b\d{8}\b', 'civil_id')          # e.g. Omani civil/national ID numbers
    find_and_exclude(r'\b\d{6,18}\b', 'bank_account')   # broadened from 10-18 to catch shorter account numbers

    # explicit sensitivity markers in the document's own text -- catches
    # documents literally labeled "سري"/"confidential" even when no
    # regex-matchable number pattern is present at all
    findings['sensitivity_keyword'] = [kw for kw in DOCUMENT_SENSITIVITY_KEYWORDS if kw in text]
    return findings


def is_confidential(findings):
    return any(len(v) > 0 for v in findings.values())


# ==========================================================================
# Whoosh full-text search
# ==========================================================================

def normalize_arabic(text):
    text = re.sub(r'[\u064B-\u065F\u0670]', '', text)
    text = text.replace('أ', 'ا').replace('إ', 'ا').replace('آ', 'ا')
    text = text.replace('ى', 'ي')
    text = text.replace('ة', 'ه')
    return text


ARABIC_PREFIXES = ['وال', 'فال', 'بال', 'كال', 'ولل', 'فلل', 'ال', 'لل', 'و', 'ف', 'ب', 'ك', 'ل']


def strip_arabic_prefix(word):
    for p in sorted(ARABIC_PREFIXES, key=len, reverse=True):
        if word.startswith(p) and len(word) - len(p) >= 2:
            return word[len(p):]
    return word


class ArabicNormalizeFilter(Filter):
    def __call__(self, tokens):
        for t in tokens:
            t.text = strip_arabic_prefix(normalize_arabic(t.text))
            yield t


ARABIC_ANALYZER = RegexTokenizer() | ArabicNormalizeFilter()


def get_search_index():
    if not os.path.exists(INDEX_DIR):
        os.makedirs(INDEX_DIR)
    schema = Schema(
        doc_key=ID(unique=True, stored=True), file_name=STORED, page_number=NUMERIC(stored=True),
        content=TEXT(stored=True, analyzer=ARABIC_ANALYZER), classification=STORED,
    )
    if not exists_in(INDEX_DIR):
        return create_in(INDEX_DIR, schema)
    return open_dir(INDEX_DIR)


def index_page(file_name, page_number, content, classification):
    ix = get_search_index()
    writer = ix.writer()
    doc_key = f"{file_name}::{page_number}"
    writer.update_document(doc_key=doc_key, file_name=file_name, page_number=page_number,
                            content=content or "", classification=classification)
    writer.commit()


def search_archive(query_text, limit=10, file_name=None):
    ix = get_search_index()
    with ix.searcher() as searcher:
        parser = QueryParser("content", ix.schema, group=OrGroup)
        query = parser.parse(query_text)
        results = searcher.search(query, limit=limit * 3 if file_name else limit)
        found = []
        for r in results:
            if file_name and r["file_name"] != file_name:
                continue
            found.append({
                "file_name": r["file_name"], "page_number": r["page_number"],
                "classification": r["classification"], "snippet": r.highlights("content") or r["content"][:200],
                "full_text": r["content"],
            })
            if len(found) >= limit:
                break
        return found


def format_snippet(raw_snippet):
    snippet = re.sub(r'<b class="match term\d+">', '<strong style="color:var(--brass-light)">', raw_snippet)
    snippet = snippet.replace("</b>", "</strong>")
    return snippet


def md_safe(text):
    """Neutralize characters that Streamlit's markdown parser treats as
    special (backtick code fences, * and _ emphasis, # headings) even inside an
    unsafe_allow_html block. Without this, LLM-generated or OCR'd text that
    happens to contain e.g. a backtick can break all the HTML rendered after
    it on the page (shows as a literal '</div>' with a code copy button)."""
    if not text:
        return text
    for ch in ('\\', '`', '*', '_', '#'):
        text = text.replace(ch, '\\' + ch)
    return text


def clean_ocr_text(text, max_len=280):
    """Best-effort cleanup of raw OCR text before it's shown to a user or fed
    to the LLM as context: collapses whitespace, drops common scanned-footer
    noise (repeated 'Page N' stamps, stray punctuation runs), and trims to a
    clean sentence boundary instead of cutting mid-word."""
    if not text:
        return ""
    t = re.sub(r'\s+', ' ', text).strip()
    # drop OCR'd footer/header noise like "Page 1", "P a g e 1", stray dot runs
    t = re.sub(r'\b[Pp]\s*[Aa]\s*[Gg]\s*[Ee]\s*\d+\b', '', t)
    t = re.sub(r'\.{2,}', ' ', t)
    t = re.sub(r'\)\.', ') ', t)
    t = re.sub(r'\s+', ' ', t).strip()
    if len(t) <= max_len:
        return t
    truncated = t[:max_len]
    # cut back to the last sentence-ish boundary so we don't end mid-word
    for boundary in ['. ', '، ', '؛ ', ' ']:
        idx = truncated.rfind(boundary)
        if idx > max_len * 0.5:
            return truncated[:idx].strip() + "..."
    return truncated.strip() + "..."


def extract_relevant_window(full_text, query_text, window=90):
    """Fallback-only helper: find where the question's key words actually
    occur in the page and return a SHORT, HTML-escaped, cleaned slice around
    THAT spot with the matched word highlighted -- not a long dumped sentence.
    Returned text is already safe to render with unsafe_allow_html=True."""
    if not full_text:
        return ""
    query_words = [w for w in re.findall(r'[\u0600-\u06FFA-Za-z]+', query_text) if len(w) > 1]
    query_words.sort(key=len, reverse=True)  # prefer matching longer/more specific words first

    for w in query_words:
        candidates = [w]
        stripped = strip_arabic_prefix(w)
        if stripped != w:
            candidates.append(stripped)
        for cand in candidates:
            idx = full_text.find(cand)
            if idx != -1:
                start = max(0, idx - window // 2)
                end = min(len(full_text), idx + len(cand) + window // 2)
                cleaned = clean_ocr_text(full_text[start:end], max_len=window + 40)
                escaped = md_safe(html.escape(cleaned))
                escaped_cand = md_safe(html.escape(cand))
                return escaped.replace(escaped_cand, f"<strong style='color:var(--brass-light)'>{escaped_cand}</strong>", 1)

    # no direct match for any question word -- fall back to a short page start
    return md_safe(html.escape(clean_ocr_text(full_text, max_len=window + 40)))




ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY")
ANTHROPIC_MODEL = os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-5")

# Free alternative: Google AI Studio / Gemini API has a permanent free tier
# (no credit card required) -- get a key at https://aistudio.google.com/apikey
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
GEMINI_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash")

# Fully local/private alternative: Ollama runs an open-weight model on this
# same machine -- no document text ever leaves the network. Recommended for
# sensitive/government documents. Install from https://ollama.com, then run
# e.g. `ollama pull qwen2.5` and set OLLAMA_MODEL=qwen2.5 in .env.
OLLAMA_BASE_URL = os.environ.get("OLLAMA_BASE_URL", "http://localhost:11434")
OLLAMA_MODEL = os.environ.get("OLLAMA_MODEL")  # unset by default -> Ollama disabled

RAG_SYSTEM_PROMPT = (
    "You answer questions about scanned government/business documents using ONLY the excerpts "
    "provided below. The excerpts come from OCR and may contain minor noise -- read through that "
    "noise for the meaning. Answer in the same language as the question (Arabic question -> Arabic "
    "answer). Be concise (1-3 sentences per fact). If the excerpts don't contain the answer, say so "
    "plainly instead of guessing. Do not mention that the text came from OCR. "
    "CRITICAL: output ONLY the final answer. Do not show your reasoning, do not narrate how you "
    "found it, do not write phrases like 'let me check' or 'looking at the excerpts'. No preamble, "
    "no meta-commentary -- just the direct answer, as if you already knew it."
)


def _build_context_str(context_blocks):
    return "\n\n".join(
        f"[{b['file_name']} - Page {b['page_number']}]\n{clean_ocr_text(b['text'], max_len=1200)}"
        for b in context_blocks
    )


def _call_anthropic(question, context_str):
    import requests
    user_prompt = f"Excerpts:\n{context_str}\n\nQuestion: {question}"
    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "x-api-key": ANTHROPIC_API_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        },
        json={
            "model": ANTHROPIC_MODEL,
            "max_tokens": 400,
            "system": RAG_SYSTEM_PROMPT,
            "messages": [{"role": "user", "content": user_prompt}],
        },
        timeout=20,
    )
    if resp.status_code != 200:
        return None, f"Claude API returned {resp.status_code}: {resp.text[:300]}"
    data = resp.json()
    text_parts = [b["text"] for b in data.get("content", []) if b.get("type") == "text"]
    answer = "\n".join(text_parts).strip()
    return (answer, None) if answer else (None, "Claude API returned an empty response.")


def _call_gemini(question, context_str):
    import requests
    user_prompt = f"{RAG_SYSTEM_PROMPT}\n\nExcerpts:\n{context_str}\n\nQuestion: {question}"
    resp = requests.post(
        f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent",
        headers={"content-type": "application/json", "x-goog-api-key": GEMINI_API_KEY},
        json={"contents": [{"parts": [{"text": user_prompt}]}]},
        timeout=20,
    )
    if resp.status_code != 200:
        return None, f"Gemini API returned {resp.status_code}: {resp.text[:300]}"
    data = resp.json()
    try:
        answer = data["candidates"][0]["content"]["parts"][0]["text"].strip()
    except (KeyError, IndexError):
        return None, "Gemini API returned an unexpected response shape."
    return (answer, None) if answer else (None, "Gemini API returned an empty response.")


def _call_ollama(question, context_str):
    import requests
    user_prompt = f"Excerpts:\n{context_str}\n\nQuestion: {question}"
    resp = requests.post(
        f"{OLLAMA_BASE_URL}/api/chat",
        json={
            "model": OLLAMA_MODEL,
            "messages": [
                {"role": "system", "content": RAG_SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt},
            ],
            "stream": False,
            "think": False,  # skip Qwen3's extended <think> pass -- slow and unneeded for short RAG answers
            "keep_alive": "30m",  # keep the model warm in RAM so only the FIRST question pays the load cost
            "options": {
                "num_ctx": 4096,     # our prompts are ~1-2k tokens; the model's 262k default wastes CPU on huge KV-cache setup
                "num_predict": 250,  # cap answer length -- we want a short RAG answer, not an essay
            },
        },
        timeout=240,  # local CPU inference + first-load model warmup can be slow
    )
    if resp.status_code != 200:
        return None, f"Ollama returned {resp.status_code}: {resp.text[:300]}"
    data = resp.json()
    raw = data.get("message", {}).get("content", "").strip()
    # strip an explicit <think>...</think> block if the model included one anyway
    answer = re.sub(r'<think>.*?</think>', '', raw, flags=re.DOTALL).strip()
    return (answer, None) if answer else (None, "Ollama returned an empty response.")


def generate_llm_answer(question, context_blocks):
    """context_blocks: list of dicts with file_name, page_number, text.
    Returns (answer_text_or_None, debug_reason). Tries providers in order
    and falls through to the next on ANY failure (including no internet):
    1) Claude if ANTHROPIC_API_KEY is set (explicit paid choice),
    2) Gemini if GEMINI_API_KEY is set (fast, needs internet),
    3) Ollama if OLLAMA_MODEL is set (local/private, works offline).
    This means: if the network is up, Gemini answers quickly; if it's
    down (or Gemini errors for any reason), it automatically falls back
    to the local model instead of just giving up. debug_reason carries
    the last failure reason so callers can surface *why* instead of
    failing silently."""
    if not context_blocks:
        return None, "No retrieved context to answer from."

    context_str = _build_context_str(context_blocks)

    providers = []
    if ANTHROPIC_API_KEY:
        providers.append(("Claude", _call_anthropic))
    if GEMINI_API_KEY:
        providers.append(("Gemini", _call_gemini))
    if OLLAMA_MODEL:
        providers.append(("Ollama", _call_ollama))

    if not providers:
        return None, ("No AI backend configured -- add GEMINI_API_KEY (cloud, free, needs internet), "
                      "OLLAMA_MODEL (local, private, works offline), or ANTHROPIC_API_KEY (cloud, paid) "
                      "to your .env file.")

    last_reason = None
    for name, call_fn in providers:
        try:
            answer, reason = call_fn(question, context_str)
        except Exception as e:
            answer, reason = None, f"{name} request failed: {e}"
        if answer:
            return answer, None
        last_reason = reason or f"{name} returned no answer."
    return None, last_reason


# ==========================================================================
# Process one uploaded file end to end
# ==========================================================================

def temp_pdf_path(file_name):
    return os.path.join(BASE_DIR, f"temp_{file_name}")


def _file_key(uploaded_file):
    """Stable identity for the currently-uploaded file, used to make sure we
    only ever process it once -- not on every unrelated rerun (chat, buttons, etc.)."""
    return f"{uploaded_file.name}-{uploaded_file.size}"


def _finalize_page(cursor, conn, file_name, page_number, full_text, quality_ratio, word_count,
                    needs_review, confidential_pages, review_pages):
    """Shared last step for any source type (PDF/OCR, Word, Excel): classify,
    extract entities, save to the DB, and index for search."""
    if needs_review:
        classification = "normal"
        entities = None
        review_pages.append(page_number)
    else:
        findings = detect_sensitive_data(full_text)
        classification = "confidential" if is_confidential(findings) else "normal"
        entities = process_page_entities(full_text)
        if classification == "confidential":
            confidential_pages.append(page_number)

    cursor.execute("""
        INSERT OR REPLACE INTO pages
        (file_name, page_number, full_text, classification, word_count, quality_ratio, needs_review)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (file_name, page_number, full_text, classification, word_count, quality_ratio, int(needs_review)))
    conn.commit()

    cursor.execute("SELECT id FROM pages WHERE file_name = ? AND page_number = ?", (file_name, page_number))
    page_id = cursor.fetchone()[0]
    save_page_entities(conn, page_id, entities)
    index_page(file_name, page_number, full_text, classification)


def _ocr_page_bilingual(img_array, known_words):
    """Run both the Arabic and English OCR engines on a page image. If the
    page genuinely contains both languages, MERGE both results so nothing is
    lost -- don't just pick one. If only one language is real, use that one
    (the other engine's misreads of foreign-script text are just noise)."""
    ar_engine = load_ocr_engine()
    ar_result = ar_engine.predict(img_array)
    ar_texts = ar_result[0].get('rec_texts', []) if ar_result else []
    ar_text = " ".join(ar_texts)
    ar_text = fix_merged_words(ar_text, known_words)
    if needs_word_segmentation(ar_text):
        ar_text = segment_arabic_text(ar_text, known_words)
    ar_ratio, ar_words = calculate_quality_ratio(ar_text)

    en_engine = load_ocr_engine_en()
    en_result = en_engine.predict(img_array)
    en_texts = en_result[0].get('rec_texts', []) if en_result else []
    en_text = " ".join(en_texts)
    en_ratio, en_words = calculate_quality_ratio_en(en_text)

    # "has real content" bar is lower than the manual-review threshold --
    # we just want to know if this engine found genuine words in its
    # language at all, not whether the whole page is high-confidence.
    ar_has_content = ar_words >= MIN_WORDS_THRESHOLD and ar_ratio >= 0.15
    en_has_content = en_words >= MIN_WORDS_THRESHOLD and en_ratio >= 0.15

    if ar_has_content and en_has_content:
        # genuinely bilingual page -- keep both, don't drop either language
        return f"{ar_text}\n{en_text}", max(ar_ratio, en_ratio), ar_words + en_words
    if ar_has_content:
        return ar_text, ar_ratio, ar_words
    if en_has_content:
        return en_text, en_ratio, en_words
    # neither engine confidently found real words -- return whichever found
    # more, so it's at least flagged for manual review with some text to look at
    if en_words > ar_words:
        return en_text, en_ratio, en_words
    return ar_text, ar_ratio, ar_words


def process_pdf_file(uploaded_file, temp_path, status, conn, cursor):
    status.write("Converting PDF pages to images...")
    images = convert_from_path(temp_path, dpi=220)

    status.write(f"Found {len(images)} page(s). Loading OCR engines (Arabic + English)...")
    known_words = get_known_words_set()

    progress_bar = st.progress(0)
    confidential_pages, review_pages = [], []

    for i, image in enumerate(images):
        status.write(f"Running OCR on page {i + 1} of {len(images)}...")
        img_array = np.array(image)
        full_text, quality_ratio, word_count = _ocr_page_bilingual(img_array, known_words)
        needs_review = quality_ratio < QUALITY_RATIO_THRESHOLD

        _finalize_page(cursor, conn, uploaded_file.name, i + 1, full_text, quality_ratio, word_count,
                        needs_review, confidential_pages, review_pages)
        progress_bar.progress((i + 1) / len(images))

    return len(images), confidential_pages, review_pages


def process_docx_file(uploaded_file, temp_path, status, conn, cursor):
    if docx_lib is None:
        status.write("python-docx isn't installed -- run `pip install python-docx` and re-upload.")
        return 0, [], []

    status.write("Reading Word document text...")
    document = docx_lib.Document(temp_path)
    parts = [p.text for p in document.paragraphs if p.text.strip()]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text)
    full_text = "\n".join(parts)
    word_count = len(re.findall(r'\S+', full_text))

    confidential_pages, review_pages = [], []
    # Word docs are native digital text (not OCR), so quality is always high and
    # there's no OCR-quality gate to apply -- go straight to classification.
    _finalize_page(cursor, conn, uploaded_file.name, 1, full_text, 1.0, word_count,
                    False, confidential_pages, review_pages)
    return 1, confidential_pages, review_pages


def process_xlsx_file(uploaded_file, temp_path, status, conn, cursor):
    if openpyxl is None:
        status.write("openpyxl isn't installed -- run `pip install openpyxl` and re-upload.")
        return 0, [], []

    status.write("Reading Excel workbook...")
    workbook = openpyxl.load_workbook(temp_path, data_only=True)
    confidential_pages, review_pages = [], []

    for i, sheet_name in enumerate(workbook.sheetnames):
        sheet = workbook[sheet_name]
        rows_text = []
        for row in sheet.iter_rows(values_only=True):
            cells = [str(c) for c in row if c is not None]
            if cells:
                rows_text.append(" | ".join(cells))
        full_text = f"[{sheet_name}]\n" + "\n".join(rows_text)
        word_count = len(re.findall(r'\S+', full_text))
        # Excel cells are native digital text -- no OCR-quality gate needed.
        _finalize_page(cursor, conn, uploaded_file.name, i + 1, full_text, 1.0, word_count,
                        False, confidential_pages, review_pages)

    return len(workbook.sheetnames), confidential_pages, review_pages


def process_uploaded_file(uploaded_file):
    file_key = _file_key(uploaded_file)
    st.session_state.setdefault("processed_file_keys", set())

    # Already processed this exact file in this session -> just show the
    # last result instead of re-running extraction again.
    if file_key in st.session_state["processed_file_keys"]:
        st.markdown(f"<div class='card-caption' style='margin-top:6px'>"
                    f"Already processed: <b style='color:var(--text-light)'>{html.escape(uploaded_file.name)}</b>. "
                    f"Remove the file above and re-upload to reprocess it.</div>", unsafe_allow_html=True)
        return

    temp_path = temp_pdf_path(uploaded_file.name)
    with open(temp_path, "wb") as f:
        f.write(uploaded_file.getbuffer())

    ext = uploaded_file.name.lower().rsplit(".", 1)[-1]

    if ext == "docx" and docx_lib is None:
        st.error(f"Can't read **{uploaded_file.name}** -- the `python-docx` library isn't installed. "
                 f"Run `pip install python-docx` in your terminal, then re-upload this file.")
        return
    if ext == "xlsx" and openpyxl is None:
        st.error(f"Can't read **{uploaded_file.name}** -- the `openpyxl` library isn't installed. "
                 f"Run `pip install openpyxl` in your terminal, then re-upload this file.")
        return

    conn = get_db_connection()
    cursor = conn.cursor()

    try:
        with st.status(f"Processing {uploaded_file.name}...", expanded=True) as status:
            if ext == "pdf":
                unit_count, confidential_pages, review_pages = process_pdf_file(uploaded_file, temp_path, status, conn, cursor)
                unit_word = "page"
            elif ext == "docx":
                unit_count, confidential_pages, review_pages = process_docx_file(uploaded_file, temp_path, status, conn, cursor)
                unit_word = "page"
            elif ext == "xlsx":
                unit_count, confidential_pages, review_pages = process_xlsx_file(uploaded_file, temp_path, status, conn, cursor)
                unit_word = "sheet"
            else:
                status.write(f"Unsupported file type: .{ext}")
                unit_count, confidential_pages, review_pages, unit_word = 0, [], [], "page"

            summary_bits = [f"Processed {unit_count} {unit_word}(s)."]
            if confidential_pages:
                summary_bits.append(f"Sensitive data found on {unit_word}(s): {confidential_pages}.")
            if review_pages:
                summary_bits.append(f"Low OCR quality on {unit_word}(s) {review_pages} -- flagged for manual review.")
            status.update(label=f"Done: {uploaded_file.name}", state="complete", expanded=False)
            status.write(" ".join(summary_bits))
    except Exception as e:
        st.error(f"Couldn't process **{uploaded_file.name}** ({type(e).__name__}: {e}). "
                 f"The file may be corrupted, password-protected, or an unusual format. "
                 f"Try a different file, or re-upload this one.")
        return

    st.session_state["processed_file_keys"].add(file_key)
    if confidential_pages:
        st.markdown(f"<span class='badge-confidential'>CONFIDENTIAL</span> &nbsp; "
                    f"Sensitive data found on {unit_word}(s): {confidential_pages}", unsafe_allow_html=True)
    if review_pages:
        st.markdown(f"<div style='color:var(--text-muted);font-size:0.85rem;margin-top:8px'>"
                    f"OCR quality was low on {unit_word}(s) {review_pages} &mdash; flagged for manual review, "
                    f"entities were not extracted for these.</div>", unsafe_allow_html=True)


# ==========================================================================
# Page router (session-state based, single file, no pages/ folder)
# ==========================================================================

st.session_state.setdefault("view", "home")
st.session_state.setdefault("selected_document", None)
st.session_state.setdefault("viewer_messages", {})
st.session_state.setdefault("viewer_page", {})


def goto_viewer(file_name):
    st.session_state["view"] = "viewer"
    st.session_state["selected_document"] = file_name
    st.session_state["viewer_messages"].setdefault(file_name, [])
    st.session_state["viewer_page"].setdefault(file_name, 1)


def goto_home():
    st.session_state["view"] = "home"
    st.session_state["just_uploaded_batch"] = []


# --------------------------------------------------------------------------
# HOME VIEW
# --------------------------------------------------------------------------

def render_home():
    header_col1, header_col2 = st.columns([3, 1.2])
    with header_col1:
        st.markdown("""
        <div style='display:flex; align-items:center;'>
            <span class='brand-mark'>A+</span>
            <div>
                <span style="font-family:'Space Grotesk',sans-serif; font-weight:700; font-size:24px;">Archive+</span>
                <span style="color:var(--text-muted); font-weight:500; font-size:14px; margin-left:8px;">SmartArchive</span>
                <div style="color:var(--text-muted); font-size:11.5px; margin-top:2px;">On-premise document intelligence</div>
            </div>
        </div>
        """, unsafe_allow_html=True)
    with header_col2:
        st.markdown("<div style='text-align:right; margin-top:10px;'>"
                    "<span class='status-pill'>&#9679; Air-gapped network</span></div>", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:18px'></div>", unsafe_allow_html=True)
    left, right = st.columns([1.4, 1], gap="large")

    with left:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-title'>Upload a document</div>", unsafe_allow_html=True)
        st.markdown("<div class='card-caption'>Drag and drop scanned Arabic/English PDF, Word (.docx), or Excel (.xlsx) files to process them. You can select multiple files at once.</div>",
                    unsafe_allow_html=True)
        uploaded_files = st.file_uploader("", type=["pdf", "docx", "xlsx"], accept_multiple_files=True, label_visibility="collapsed")
        st.session_state.setdefault("processed_file_keys", set())
        newly_processed = []
        for uploaded_file in uploaded_files or []:
            was_already_done = _file_key(uploaded_file) in st.session_state["processed_file_keys"]
            process_uploaded_file(uploaded_file)
            if not was_already_done:
                newly_processed.append(uploaded_file.name)

        if newly_processed:
            st.session_state["just_uploaded_batch"] = [f.name for f in uploaded_files]
            goto_viewer(newly_processed[0])
            st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-title'>Ask the archive</div>", unsafe_allow_html=True)
        st.markdown("<div class='card-caption'>Chat across every document. Open a file from \"Recent files\" "
                    "for a focused view with the source page shown next to the answer.</div>", unsafe_allow_html=True)

        st.session_state.setdefault("messages", [])
        for msg in st.session_state.messages:
            with st.chat_message(msg["role"]):
                st.markdown(f"<div dir='auto'>{msg['content']}</div>", unsafe_allow_html=True)

        user_input = st.chat_input("Type your question here...")
        if user_input:
            st.session_state.messages.append({"role": "user", "content": html.escape(user_input)})
            try:
                if is_classification_query(user_input):
                    answer_html = answer_classification_query()
                else:
                    results = search_archive(user_input)
                    if not results:
                        answer_html = "No matching content found in the archive yet."
                    else:
                        top_results = results[:5]
                        context_blocks = [{"file_name": r["file_name"], "page_number": r["page_number"], "text": r["full_text"]}
                                           for r in top_results[:2]]
                        llm_answer, llm_debug_reason = generate_llm_answer(user_input, context_blocks)

                        if llm_answer:
                            sources = ", ".join(f"{r['file_name']} (page {r['page_number']})" for r in top_results[:3])
                            answer_html = (f"<div>{md_safe(html.escape(llm_answer))}</div>"
                                           f"<div style='color:var(--text-muted);font-size:0.8rem;margin-top:10px'>"
                                           f"Sources: {html.escape(sources)}</div>")
                        else:
                            blocks = []
                            for r in top_results:
                                badge_class = "badge-confidential" if r["classification"] == "confidential" else "badge-normal"
                                badge_text = "CONFIDENTIAL" if r["classification"] == "confidential" else "normal"
                                snippet = extract_relevant_window(html.unescape(r["full_text"]), user_input)
                                blocks.append(f"<b>{html.escape(r['file_name'])}</b> &nbsp;&middot;&nbsp; Page {r['page_number']} &nbsp;"
                                              f"<span class='{badge_class}'>{badge_text}</span><br>{snippet}")
                            answer_html = "<hr style='border-color:var(--line);margin:10px 0'>".join(blocks)
                            if llm_debug_reason:
                                answer_html += (f"<div style='color:var(--text-muted);font-size:0.75rem;margin-top:10px'>"
                                                f"AI answer unavailable ({html.escape(llm_debug_reason)}) -- showing extracted text instead.</div>")
            except Exception as e:
                answer_html = f"Something went wrong answering that ({type(e).__name__}). Try rephrasing the question."
            st.session_state.messages.append({"role": "assistant", "content": answer_html})
            st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)

    with right:
        stats = get_archive_stats()
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-title'>Archive status</div>", unsafe_allow_html=True)
        st.markdown(f"""
        <div class='stat-row'><span class='stat-label'>Documents indexed</span><span class='stat-value'>{stats['documents']}</span></div>
        <div class='stat-row'><span class='stat-label'>Pages indexed</span><span class='stat-value'>{stats['pages']}</span></div>
        <div class='stat-row'><span class='stat-label'>Files marked confidential</span><span class='stat-value alert'>{stats['confidential_files']}</span></div>
        """, unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown("<div class='card-title'>Recent files</div>", unsafe_allow_html=True)
        recent = list_recent_documents()
        if not recent:
            st.markdown("<div class='empty-note'>No documents uploaded yet.</div>", unsafe_allow_html=True)
        else:
            for file_name, page_count, conf_pages in recent:
                is_conf = conf_pages and conf_pages > 0
                dot_color = "#E0958D" if is_conf else "var(--text-muted)"
                badge_class = "badge-confidential" if is_conf else "badge-normal"
                badge_text = "confidential" if is_conf else "normal"
                row_col, btn_col = st.columns([4, 1])
                with row_col:
                    st.markdown(f"""
                    <div class='file-row'>
                        <span class='file-dot' style='background:{dot_color}'></span>
                        <span class='file-name'>{html.escape(file_name)}</span>
                        <span class='{badge_class}'>{badge_text}</span>
                    </div>
                    """, unsafe_allow_html=True)
                with btn_col:
                    if st.button("Open", key=f"open_{file_name}", use_container_width=True):
                        goto_viewer(file_name)
                        st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)


# --------------------------------------------------------------------------
# DOCUMENT VIEWER VIEW
# --------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def render_page_image_b64(pdf_path, page_number, mtime):
    images = convert_from_path(pdf_path, dpi=140, first_page=page_number, last_page=page_number)
    if not images:
        return None
    buf = BytesIO()
    images[0].save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("utf-8")


def indexed_ago_text(file_name):
    path = temp_pdf_path(file_name)
    if not os.path.exists(path):
        return "indexed"
    delta_min = max(0, int((time.time() - os.path.getmtime(path)) / 60))
    if delta_min < 1:
        return "indexed just now"
    if delta_min == 1:
        return "indexed 1 minute ago"
    if delta_min < 60:
        return f"indexed {delta_min} minutes ago"
    return f"indexed {delta_min // 60} hour(s) ago"


def build_answer_bullets(selected_doc, user_input):
    if is_classification_query(user_input):
        conf_pages = get_confidential_pages_for_file(selected_doc, limit=2)
        if conf_pages:
            return [("Sensitive data was detected in this document; it was automatically classified as confidential.",
                      conf_pages[0])]
        return [("No sensitive data was detected in this document.", None)]

    results = search_archive(user_input, limit=5, file_name=selected_doc)
    if not results:
        return [("No matching content found in this document.", None)]

    top_results = results[:3]

    # Preferred path: ask the LLM to read the actual retrieved page text and
    # produce a real, understandable answer (grounded in those pages only).
    context_blocks = [{"file_name": r["file_name"], "page_number": r["page_number"], "text": r["full_text"]}
                       for r in top_results]
    llm_answer, llm_debug_reason = generate_llm_answer(user_input, context_blocks)
    if llm_answer:
        primary_page = top_results[0]["page_number"]
        bullets = [(md_safe(html.escape(llm_answer)), primary_page)]
        other_pages = sorted({r["page_number"] for r in top_results if r["page_number"] != primary_page})
        if other_pages:
            bullets.append((
                "Related context also found on: " + ", ".join(f"page {p}" for p in other_pages), None
            ))
        return bullets

    # Fallback: no API key configured, or the call failed -- show cleaned
    # text near the actual matched keyword (not a garbled/irrelevant fragment).
    bullets = []
    for r in top_results:
        clean = extract_relevant_window(html.unescape(r["full_text"]), user_input)
        bullets.append((clean, r["page_number"]))
    if llm_debug_reason:
        bullets.append((f"<span style='color:var(--text-muted);font-size:0.8em'>"
                         f"AI answer unavailable ({html.escape(llm_debug_reason)}) -- showing extracted text instead."
                         f"</span>", None))
    return bullets


def render_viewer():
    all_files_conn = get_db_connection()
    cur = all_files_conn.cursor()
    cur.execute("SELECT DISTINCT file_name FROM pages ORDER BY file_name")
    all_files = [row[0] for row in cur.fetchall()]

    if not all_files:
        st.markdown("<div class='card'><div class='card-title'>No documents yet</div>"
                    "<div class='card-caption'>Upload a document from the home page first.</div></div>",
                    unsafe_allow_html=True)
        if st.button("← Archive+"):
            goto_home()
            st.rerun()
        return

    if st.session_state["selected_document"] not in all_files:
        st.session_state["selected_document"] = all_files[0]
    selected_doc = st.session_state["selected_document"]
    st.session_state["viewer_messages"].setdefault(selected_doc, [])
    st.session_state["viewer_page"].setdefault(selected_doc, 1)

    meta = get_document_meta(selected_doc)

    batch = st.session_state.get("just_uploaded_batch") or []
    if len(batch) > 1:
        st.markdown("<div class='card-caption' style='margin-bottom:6px'>Uploaded together:</div>", unsafe_allow_html=True)
        batch_cols = st.columns(len(batch))
        for i, name in enumerate(batch):
            with batch_cols[i]:
                is_current = name == selected_doc
                label = f"● {name}" if is_current else name
                if st.button(label, key=f"batch_switch_{name}", use_container_width=True) and not is_current:
                    goto_viewer(name)
                    st.rerun()
        st.markdown("<div style='margin-top:6px'></div>", unsafe_allow_html=True)

    crumb_col, switch_col, badge_col = st.columns([2.4, 1.6, 1.3])
    with crumb_col:
        back_col, label_col = st.columns([1, 3])
        with back_col:
            if st.button("← Archive+", key="back_home"):
                goto_home()
                st.rerun()
        with label_col:
            st.markdown(f"<div class='breadcrumb' style='margin-top:6px'><b>{html.escape(selected_doc)}</b></div>",
                        unsafe_allow_html=True)
    with switch_col:
        new_doc = st.selectbox("Switch document", all_files, index=all_files.index(selected_doc),
                                label_visibility="collapsed")
        if new_doc != selected_doc:
            goto_viewer(new_doc)
            st.rerun()
    with badge_col:
        if meta["is_confidential"]:
            st.markdown("<div style='text-align:right;margin-top:6px'>"
                        "<span class='status-pill alert'>&#9679; Confidential &mdash; sharing restricted</span></div>",
                        unsafe_allow_html=True)
        else:
            st.markdown("<div style='text-align:right;margin-top:6px'>"
                        "<span class='status-pill'>&#9679; Normal</span></div>", unsafe_allow_html=True)

    st.markdown("<div style='margin-top:14px'></div>", unsafe_allow_html=True)
    left, right = st.columns([1.4, 1.3], gap="large")

    with left:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown(f"<div class='card-title'>{html.escape(selected_doc)}</div>", unsafe_allow_html=True)
        st.markdown(f"<div class='card-caption'>{meta['page_count']} pages &middot; {indexed_ago_text(selected_doc)}</div>",
                    unsafe_allow_html=True)

        turns = st.session_state["viewer_messages"][selected_doc]
        if not turns:
            st.markdown("<div class='empty-note'>Ask a question about this document to get started.</div>",
                        unsafe_allow_html=True)
        else:
            chat_html = "<div class='chat-scroll'>"
            for turn in turns:
                chat_html += (
                    f"<div class='msg-row user-row'>"
                    f"<div class='msg-user' dir='auto'>{html.escape(turn['question'])}</div>"
                    f"<div class='avatar'>&#128100;</div>"
                    f"</div>"
                )
                bullets_html = "<ul>"
                for text, page_number in turn["bullets"]:
                    pill = f"<span class='cite-pill'>Page {page_number}</span>" if page_number else ""
                    bullets_html += f"<li>{text} {pill}</li>"
                bullets_html += "</ul>"
                chat_html += (
                    f"<div class='msg-row'>"
                    f"<div class='avatar'>&#129302;</div>"
                    f"<div class='msg-answer-box' dir='auto'>{bullets_html}</div>"
                    f"</div>"
                )
            chat_html += "</div>"
            st.markdown(chat_html, unsafe_allow_html=True)

        input_col, btn_col = st.columns([4, 1])
        with input_col:
            follow_up = st.text_input("Ask a follow-up question", key=f"followup_{selected_doc}",
                                       placeholder="Ask a follow-up question...", label_visibility="collapsed")
        with btn_col:
            ask_clicked = st.button("Ask", key=f"ask_{selected_doc}", use_container_width=True)

        if ask_clicked and follow_up.strip():
            try:
                bullets = build_answer_bullets(selected_doc, follow_up.strip())
            except Exception as e:
                bullets = [(f"Something went wrong answering that ({type(e).__name__}). Try rephrasing the question.", None)]
            st.session_state["viewer_messages"][selected_doc].append({"question": follow_up.strip(), "bullets": bullets})
            first_page = next((p for _, p in bullets if p), None)
            if first_page:
                st.session_state["viewer_page"][selected_doc] = first_page
            st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)

    with right:
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        current_page = st.session_state["viewer_page"][selected_doc]
        page_count = meta["page_count"] or 1

        label_col, nav_col = st.columns([1, 1.4])
        with label_col:
            st.markdown("<div class='source-label' style='margin-top:8px'>SOURCE PAGE</div>", unsafe_allow_html=True)
        with nav_col:
            prev_col, mid_col, next_col = st.columns([1, 2, 1])
            with prev_col:
                if st.button("‹", key="prev_page", use_container_width=True) and current_page > 1:
                    st.session_state["viewer_page"][selected_doc] = current_page - 1
                    st.rerun()
            with mid_col:
                st.markdown(f"<div class='page-nav'>Page {current_page} of {page_count}</div>", unsafe_allow_html=True)
            with next_col:
                if st.button("›", key="next_page", use_container_width=True) and current_page < page_count:
                    st.session_state["viewer_page"][selected_doc] = current_page + 1
                    st.rerun()

        pdf_path = temp_pdf_path(selected_doc)
        is_pdf = selected_doc.lower().endswith(".pdf")
        page_img_b64 = None
        if is_pdf and os.path.exists(pdf_path):
            try:
                page_img_b64 = render_page_image_b64(pdf_path, current_page, os.path.getmtime(pdf_path))
            except Exception:
                page_img_b64 = None

        stamp_html = "<div class='conf-stamp'>CONF.</div>" if get_page_classification(selected_doc, current_page) == "confidential" else ""

        if page_img_b64:
            page_body = f"<img src='data:image/png;base64,{page_img_b64}' />"
        elif not is_pdf:
            # Word/Excel have no page image -- show the extracted text instead
            extracted_text, _ = get_page_text(selected_doc, current_page)
            preview = md_safe(html.escape((extracted_text or "")[:1500]))
            page_body = f"<div style='color:#3a3630; font-size:12.5px; line-height:1.6; white-space:pre-wrap; text-align:left;' dir='auto'>{preview}</div>"
        else:
            page_body = "<div class='empty-note'>Source PDF is not available on disk for preview.</div>"

        st.markdown(f"""
        <div class='page-frame'>
            <div class='page-sheet'>
                <div class='p-label'>P.{current_page}</div>
                {page_body}
                {stamp_html}
            </div>
        </div>
        """, unsafe_allow_html=True)

        window_start = max(1, current_page - 4)
        window_end = min(page_count, window_start + 7)
        window_start = max(1, window_end - 7)

        st.markdown("<div id='thumb-rail-marker'></div>", unsafe_allow_html=True)
        thumb_cols = st.columns(window_end - window_start + 1)
        for idx, p in enumerate(range(window_start, window_end + 1)):
            with thumb_cols[idx]:
                is_current = p == current_page
                label = f"● {p}" if is_current else str(p)
                if st.button(label, key=f"thumb_{p}", use_container_width=True):
                    st.session_state["viewer_page"][selected_doc] = p
                    st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)


# --------------------------------------------------------------------------
# Router
# --------------------------------------------------------------------------

if st.session_state["view"] == "viewer":
    render_viewer()
else:
    render_home()