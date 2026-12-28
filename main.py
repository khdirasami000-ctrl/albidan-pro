import os
import re
import io
import hmac
import hashlib
import time
import json
import uuid
import html
import base64
import sqlite3
import tempfile
import urllib.request
import urllib.error
from collections import defaultdict, Counter
from pathlib import Path
from datetime import datetime
from urllib.parse import quote
from typing import List, Dict, Optional, Tuple, Any

from dotenv import load_dotenv
from fastapi import FastAPI, Request, UploadFile, File, Form, HTTPException, Header, Query
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, PlainTextResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from google import genai
from google.genai import types

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pypdf import PdfReader

try:
    from pymongo import MongoClient, UpdateOne, ASCENDING, DESCENDING
    PYMONGO_AVAILABLE = True
except ImportError:
    PYMONGO_AVAILABLE = False

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
STATIC_DIR.mkdir(exist_ok=True)

MONGODB_URI = os.getenv("MONGODB_URI", "").strip()
MONGODB_DB_NAME = os.getenv("MONGODB_DB_NAME", "albidan_corpus").strip()

# مفاتيح الذكاء الاصطناعي المجانية (الأولوية دائماً للمفتاح المجاني GEMINI_FREE_API_KEY)
GEMINI_FREE_API_KEY = os.getenv("GEMINI_FREE_API_KEY", "").strip()
DISABLE_LEGACY_GEMINI_KEY = os.getenv("DISABLE_LEGACY_GEMINI_KEY", "false").strip().lower() == "true"
LEGACY_GEMINI_KEY = "" if DISABLE_LEGACY_GEMINI_KEY else os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_API_KEY = GEMINI_FREE_API_KEY or LEGACY_GEMINI_KEY

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile").strip() or "llama-3.3-70b-versatile"
GROQ_VISION_MODEL = (
    os.getenv("GROQ_VISION_MODEL", "meta-llama/llama-4-scout-17b-16e-instruct").strip()
    or "meta-llama/llama-4-scout-17b-16e-instruct"
)
GROQ_WHISPER_MODEL = os.getenv("GROQ_WHISPER_MODEL", "whisper-large-v3").strip() or "whisper-large-v3"

OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY", "").strip()
OPENROUTER_FREE_MODELS = [
    m.strip() for m in os.getenv(
        "OPENROUTER_FREE_MODELS",
        "meta-llama/llama-3.3-70b-instruct:free,qwen/qwen-2.5-72b-instruct:free,google/gemma-3-27b-it:free",
    ).split(",")
    if m.strip()
]

AI_PROVIDER_ORDER = [
    p.strip().lower() for p in os.getenv("AI_PROVIDER_ORDER", "groq,gemini,openrouter").split(",")
    if p.strip().lower() in {"groq", "gemini", "openrouter"}
] or ["groq", "gemini", "openrouter"]

PUBLIC_DAILY_AI_LIMIT = int(os.getenv("PUBLIC_DAILY_AI_LIMIT", "6") or "6")
ALLOWED_MODELS = {
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
    "gemini-3.0-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-flash-latest",
}
FALLBACK_MODELS = [
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-flash-latest",
]

_env_gemini_model = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()
DEFAULT_GEMINI_MODEL = _env_gemini_model or "gemini-2.5-flash"

ADMIN_PIN = os.getenv("ADMIN_PIN", "").strip()
PROTECT_PUBLIC_WRITES = True  # التعديل والإضافة والتصدير للمسؤول فقط

AUDIO_MIME_MAP = {
    ".mp3": "audio/mp3", ".wav": "audio/wav", ".m4a": "audio/mp4", ".mp4": "audio/mp4",
    ".aac": "audio/aac", ".ogg": "audio/ogg", ".oga": "audio/ogg", ".opus": "audio/ogg",
    ".webm": "audio/webm", ".flac": "audio/flac",
}
IMAGE_MIME_MAP = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
FILES_API_THRESHOLD = 2 * 1024 * 1024

DEFAULT_POET_LABEL = "تراث شفهي / غير معروف"
DEFAULT_REGION_LABEL = "الصحراء المغربية"
ALBIDAN_DOI = "10.5281/zenodo.25695458"
ALBIDAN_ORCID = "0009-0006-4597-4302"


# =============================================================================
# 1. التطبيع اللغوي الحساني وتنظيف العناوين وأسماء الشعراء
# =============================================================================
ARABIC_DIACRITICS_RE = re.compile(r"[\u0610-\u061A\u064B-\u065F\u0670\u0640]")
ARABIC_HARAKAT_ONLY_RE = re.compile(r"[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06DC\u06DF-\u06E8\u06EA-\u06ED]")


def strip_arabic_diacritics(text: str, strip_tatweel: bool = True) -> str:
    """حذف الشكل (التشكيل والحركات) من النص العربي مع الحفاظ على الأسطر وبنية القصيدة."""
    if not text:
        return ""
    cleaned = ARABIC_HARAKAT_ONLY_RE.sub("", str(text))
    if strip_tatweel:
        cleaned = cleaned.replace("\u0640", "")
    return cleaned
POET_EMBED_PATTERNS = [
    re.compile(r"\s*[—–\-|•]\s*(?:الشاعر\s*/\s*الراوي|الشاعر|الراوي|قائلها|نظم)\s*[:：]\s*(.+)$"),
    re.compile(r"\s*\((?:الشاعر\s*/\s*الراوي|الشاعر|الراوي)\s*[:：]?\s*([^)]+)\)\s*$"),
    re.compile(r"\s+للشاعر\s+(.+)$"),
]
REDUNDANT_POET_PREFIX_RE = re.compile(r"^(?:الشاعر\s*/\s*الراوي|الشاعر|الراوي|للشاعر|قائلها|من كلمات|كلمات)\s*[:：\-]?\s*")


def is_ai_engine(source_engine: Optional[str]) -> bool:
    s = str(source_engine or "").strip().lower()
    if not s or "local" in s or "محلي" in s or "المحلي" in s:
        return False
    return any(tok in s for tok in ("ai", "groq", "gemini", "openrouter", "byok", "llama", "qwen", "gemma"))


def normalize_hassaniya(text: str, unify_gaf_to_kaf: bool = False) -> str:
    """تطبيع النص الحساني لأغراض البحث والفهرسة مع الحفاظ على النص الأصلي للعرض."""
    if not text:
        return ""
    t = ARABIC_DIACRITICS_RE.sub("", str(text))
    replacements = {
        "أ": "ا", "إ": "ا", "آ": "ا", "ٱ": "ا",
        "ى": "ي", "ة": "ه",
        "ݣ": "گ", "ڭ": "گ", "ڨ": "گ", "ڤ": "گ",
    }
    for src, dst in replacements.items():
        t = t.replace(src, dst)
    if unify_gaf_to_kaf:
        t = t.replace("گ", "ك").replace("ق", "ك")
    return re.sub(r"\s+", " ", t).strip().lower()


def is_default_poet(poet: str) -> bool:
    p = (poet or "").strip()
    return not p or p in {
        DEFAULT_POET_LABEL, "غير معروف", "تراث شفهي", "مجهول", "—", "-"
    }


def clean_poet_name(poet: str) -> str:
    p = (poet or "").strip()
    if not p:
        return DEFAULT_POET_LABEL
    for _ in range(3):
        cleaned = REDUNDANT_POET_PREFIX_RE.sub("", p).strip()
        if cleaned == p:
            break
        p = cleaned
    p = re.sub(r"^[:：\-—–\s]+|[:：\-—–\s]+$", "", p).strip()
    return p or DEFAULT_POET_LABEL


def clean_title_and_poet(title: str, poet: str) -> Tuple[str, str]:
    """يفصل اسم الشاعر المدمج خطأً داخل العنوان وينظف الحقلين معاً."""
    raw_title = re.sub(r"\s+", " ", (title or "").strip())
    extracted_poet = ""

    for pat in POET_EMBED_PATTERNS:
        m = pat.search(raw_title)
        if m:
            extracted_poet = clean_poet_name(m.group(1))
            raw_title = pat.sub("", raw_title).strip(" -—–|:")
            break

    final_poet = clean_poet_name(poet)
    if is_default_poet(final_poet) and extracted_poet and not is_default_poet(extracted_poet):
        final_poet = extracted_poet

    final_title = raw_title or "قصيدة بدون عنوان"
    return final_title, final_poet


def build_poem_search_text(title: str, poet: str, region: str, poem_text: str, dominant_meter: str) -> str:
    joined = f"{title} {poet} {region} {dominant_meter} {poem_text}"
    return f"{normalize_hassaniya(joined)} {normalize_hassaniya(joined, unify_gaf_to_kaf=True)}"


def get_base_url(request: Request) -> str:
    base_url = str(request.base_url).rstrip("/")
    if base_url.startswith("http://") and "localhost" not in base_url and "127.0.0.1" not in base_url:
        base_url = base_url.replace("http://", "https://", 1)
    return base_url


# =============================================================================
# 2. حماية الطلبات (Rate Limiting) ومكافحة تخمين رمز المشرف
# =============================================================================
class SimpleRateLimiter:
    def __init__(self):
        self._hits: Dict[str, List[float]] = defaultdict(list)
        self._admin_failures: Dict[str, List[float]] = defaultdict(list)

    def _client_ip(self, request: Request) -> str:
        fwd = request.headers.get("x-forwarded-for", "")
        if fwd:
            return fwd.split(",")[0].strip()
        return request.client.host if request.client else "unknown"

    def check_limit(self, request: Request, bucket: str, max_requests: int, window_seconds: int):
        ip = self._client_ip(request)
        key = f"{bucket}:{ip}"
        now = time.time()
        cutoff = now - window_seconds
        recent = [t for t in self._hits[key] if t > cutoff]
        if len(recent) >= max_requests:
            raise HTTPException(
                status_code=429,
                detail="تم تجاوز الحد المسموح به مؤقتاً حفاظاً على استقرار الخادم؛ يرجى المحاولة بعد قليل.",
            )
        recent.append(now)
        self._hits[key] = recent

    def check_admin_lockout(self, request: Request):
        ip = self._client_ip(request)
        now = time.time()
        recent = [t for t in self._admin_failures[ip] if t > now - 300]
        self._admin_failures[ip] = recent
        if len(recent) >= 5:
            raise HTTPException(
                status_code=429,
                detail="تم قفل محاولات دخول المشرف لمدة 5 دقائق بسبب تكرار الرمز الخاطئ.",
            )

    def record_admin_failure(self, request: Request):
        ip = self._client_ip(request)
        self._admin_failures[ip].append(time.time())

    def clear_admin_failures(self, request: Request):
        ip = self._client_ip(request)
        self._admin_failures.pop(ip, None)


rate_limiter = SimpleRateLimiter()


def is_valid_admin_pin(x_admin_pin: Optional[str]) -> bool:
    if not ADMIN_PIN:
        return False
    provided = (x_admin_pin or "").strip()
    return bool(provided) and hmac.compare_digest(provided, ADMIN_PIN)


def require_admin(x_admin_pin: Optional[str], request: Optional[Request] = None):
    if not ADMIN_PIN:
        raise HTTPException(
            status_code=503,
            detail="لم يتم ضبط متغير البيئة ADMIN_PIN على الخادم؛ يرجى إضافته في إعدادات Render لتفعيل صلاحيات المشرف.",
        )
    if request is not None:
        rate_limiter.check_admin_lockout(request)
    if not is_valid_admin_pin(x_admin_pin):
        if request is not None:
            rate_limiter.record_admin_failure(request)
        raise HTTPException(status_code=403, detail="رمز المشرف غير صحيح.")
    if request is not None:
        rate_limiter.clear_admin_failures(request)


# =============================================================================
# 3. نماذج البيانات (Pydantic Models)
# =============================================================================
class AILineAnalysis(BaseModel):
    original_line: str = Field(default="", description="التافلويت (الشطر) الأصلية كما أدخلها الباحث")
    phonetic_diacritized: str = Field(default="", description="التافلويت مضبوطة بالشكل الصوتي الحساني مع ضمّ الساكن لما قبله")
    mutaharrikat_count: int = Field(default=7, description="العدد الدقيق للمتحركات في التافلويت مع إهمال السواكن وفق عروض «لغن»")
    estimated_meter: str = Field(default="قيد التدقيق العروضي", description="اسم البَتْ (البحر الحساني من لَبْتُوتَة)")
    rhyme_ending: str = Field(default="—", description="الروي أو القافية الصوتية للتافلويت")


class GlossaryTerm(BaseModel):
    term: str = Field(default="", description="المفردة الحسانية")
    arabic_meaning: str = Field(default="", description="معناها بالعربية الفصحى وجذرها إن وُجد")
    english_meaning: str = Field(default="", description="معناها المختصر بالإنجليزية")


class AIPoemAnalysis(BaseModel):
    poem_type: str = Field(default="نص موزون (لغن)", description="وحدة/جنس «لغن»: طلعة، گاف/كاف، تبراع، طلعة وگاف، أو نص موزون")
    dominant_meter: str = Field(default="قيد التدقيق العروضي", description="البَتْ (البحر الحساني من لَبْتُوتَة) السائد في القصيدة")
    dominant_rhyme: str = Field(default="—", description="بنية القافية والروي العام في القطعة")
    zahr_mode: str = Field(default="", description="الظّهر (المقام أو النغم الموسيقي المرافق لأداء البحر في «لغن» إن أمكن تحديده)")
    cultural_context: str = Field(default="", description="تحليل موجز للغرض الشعري والسياق الثقافي الحساني")
    linguistic_notes: str = Field(default="", description="ملاحظات لغوية وعروضية منهجية حول التقطيع الإيقاعي وضم السواكن")
    lines: List[AILineAnalysis] = Field(default_factory=list)
    glossary: List[GlossaryTerm] = Field(default_factory=list, description="المفردات الحسانية التراثية الواردة في النص وشرحها")
    english_translation: str = Field(default="", description="ترجمة أدبية دقيقة للإنجليزية")
    french_translation: str = Field(default="", description="ترجمة أدبية دقيقة للفرنسية")


class BatchPoemItem(BaseModel):
    title: str = Field(default="", description="عنوان القصيدة")
    poet: str = Field(default="", description="اسم الشاعر أو الراوي إن ذُكر، وإلا فارغ")
    poem_text: str = Field(default="", description="نص الأبيات الحسانية مرتباً كل شطر في سطر")


class BatchSplitResult(BaseModel):
    poems: List[BatchPoemItem] = Field(default_factory=list)


class AnalyzeRequest(BaseModel):
    poem_text: str
    model_name: str = DEFAULT_GEMINI_MODEL
    use_ai: bool = True
    preferred_provider: str = "auto"


class SavePoemRequest(BaseModel):
    title: str
    poet: str = DEFAULT_POET_LABEL
    region: str = DEFAULT_REGION_LABEL
    poem_text: str
    analysis: Dict
    source_engine: str = "AI"


class BatchSaveItem(BaseModel):
    title: str = ""
    poet: str = DEFAULT_POET_LABEL
    region: str = DEFAULT_REGION_LABEL
    poem_text: str
    analysis: Optional[Dict] = None
    source_engine: str = "Local (Batch Word)"


class BatchSaveRequest(BaseModel):
    items: List[BatchSaveItem]


class BulkDeletePoemsRequest(BaseModel):
    ids: List[str] = Field(default_factory=list)


class DeleteAllArchiveRequest(BaseModel):
    include_glossary: bool = False
    include_rag: bool = False  # متروك اختيارياً لتوافق الواجهة فقط


class UpdatePoemRequest(BaseModel):
    title: str
    poet: str
    region: str
    poem_text: str


class ExportAnalysisDocxRequest(BaseModel):
    title: str = "تقرير تحليل عروضي حساني"
    poet: str = DEFAULT_POET_LABEL
    region: str = DEFAULT_REGION_LABEL
    poem_text: str
    analysis: Dict


class ContactMessageRequest(BaseModel):
    name: str
    contact: str = ""
    category: str = "تواصل بحثي"
    message: str


class PoemCommentRequest(BaseModel):
    name: str
    text: str


class EnrichGlossaryRequest(BaseModel):
    limit: int = Field(default=10, ge=1, le=25)
    model_name: str = DEFAULT_GEMINI_MODEL
    preferred_provider: str = "auto"


class StripDiacriticsRequest(BaseModel):
    strip_titles: bool = True
    strip_tatweel: bool = True
    strip_poets: bool = False


# =============================================================================
# 4. أدوات استيراد وتصدير Word (.docx) — تدعم الفقرات والجداول معاً
# =============================================================================
def _iter_docx_lines(doc: Document) -> List[Tuple[str, bool]]:
    """يستخرج النص من جميع فقرات وجداول ملف Word بالترتيب مع تمييز العناوين."""
    entries: List[Tuple[str, bool]] = []

    for p in doc.paragraphs:
        txt = (p.text or "").replace("\r", "\n").strip()
        style_name = (p.style.name if p.style else "") or ""
        is_heading = style_name.lower().startswith("heading") or txt.startswith("#")
        if not txt:
            entries.append(("", False))
            continue
        for sub in txt.split("\n"):
            sub_clean = sub.strip()
            if sub_clean:
                entries.append((sub_clean, is_heading))

    # دعم القصائد المكتوبة داخل جداول Word (شطر أيمن / شطر أيسر)
    if doc.tables:
        if entries and entries[-1][0] != "":
            entries.append(("", False))
        for tbl in doc.tables:
            for row in tbl.rows:
                cell_texts = []
                seen_ids = set()
                for cell in row.cells:
                    cid = id(cell._tc)
                    if cid in seen_ids:
                        continue
                    seen_ids.add(cid)
                    ct = re.sub(r"\s+", " ", (cell.text or "").strip())
                    if ct:
                        cell_texts.append(ct)
                if cell_texts:
                    for ct in cell_texts:
                        entries.append((ct, False))
            entries.append(("", False))

    return entries


def extract_docx_plain_text(raw: bytes) -> str:
    doc = Document(io.BytesIO(raw))
    lines = [txt for txt, _ in _iter_docx_lines(doc)]
    joined = "\n".join(lines)
    joined = re.sub(r"\n{3,}", "\n\n", joined)
    return joined.strip()


def split_plain_text_into_poems(raw_text: str, default_poet: str, default_region: str) -> List[Dict]:
    """تقسيم نصي ذكي ومنظم يستخرج كامل قصائد الديوان دون اقتطاع."""
    text = (raw_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return []

    def_poet = default_poet.strip() or DEFAULT_POET_LABEL
    def_region = default_region.strip() or DEFAULT_REGION_LABEL

    raw_blocks = [
        b.strip()
        for b in re.split(r"\n\s*(?:[*\-=ـ_~•#]{3,}|(?:\*\s*){3,})\s*\n|\n{2,}", text)
        if b.strip()
    ]

    # إذا لم توجد أسطر فارغة فاصلة في ملف طويل، نقسم وفق رؤوس القصائد المألوفة
    if len(raw_blocks) <= 1 and len(text.splitlines()) > 12:
        all_lines = [l.strip() for l in text.splitlines() if l.strip()]
        header_re = re.compile(r"^(?:(?:قصيدة|كاف|گاف|ݣاف|طلعة|تبراع|لغن|ديوان|رقم)\b|[\d٠-٩]+[\s]*[-–.)\]]|[*•▪◆])")
        grouped: List[str] = []
        cur: List[str] = []
        for line in all_lines:
            if len(cur) >= 2 and header_re.match(line) and len(line) <= 70:
                grouped.append("\n".join(cur))
                cur = [line]
            else:
                cur.append(line)
        if cur:
            grouped.append("\n".join(cur))
        if len(grouped) > 1:
            raw_blocks = grouped

    poems: List[Dict] = []
    pending_header = ""
    poet_prefix_re = re.compile(r"^(?:الشاعر\s*/\s*الراوي|الشاعر|الراوي|للشاعر|قائلها|قال|من كلمات|كلمات|الأديب)\s*[:：\-]?\s*(.+)$")
    header_like_re = re.compile(r"^(?:(?:قصيدة|كاف|گاف|ݣاف|طلعة|تبراع|عنوان|رقم)\b|[\d٠-٩]+[\s]*[-–.)\]])")

    for block in raw_blocks:
        lines = [l.strip() for l in block.splitlines() if l.strip()]
        if not lines:
            continue

        if len(lines) == 1 and len(lines[0]) <= 68 and not pending_header:
            pending_header = lines[0].lstrip("#").strip()
            continue

        title = pending_header
        poet = def_poet
        body_lines = list(lines)
        pending_header = ""

        if not title and len(body_lines) >= 3 and (
            header_like_re.match(body_lines[0])
            or body_lines[0].endswith((":", "："))
            or any(p.search(body_lines[0]) for p in POET_EMBED_PATTERNS)
        ):
            title = re.sub(r"^[#\s]+|[:：\s]+$", "", body_lines.pop(0))

        if len(body_lines) >= 2:
            pm = poet_prefix_re.match(body_lines[0])
            if pm and pm.group(1):
                poet = clean_poet_name(pm.group(1))
                body_lines.pop(0)

        poem_body = "\n".join(body_lines).strip()
        if not poem_body:
            continue

        fallback_title = title or (body_lines[0][:44] + ("…" if len(body_lines[0]) > 44 else "")) or f"قصيدة {len(poems) + 1}"
        c_title, c_poet = clean_title_and_poet(fallback_title, poet)
        poems.append({
            "title": c_title,
            "poet": c_poet,
            "region": def_region,
            "poem_text": poem_body,
        })

    if pending_header and not poems:
        c_title, c_poet = clean_title_and_poet("قصيدة 1", def_poet)
        poems.append({"title": c_title, "poet": c_poet, "region": def_region, "poem_text": pending_header})

    return poems


def split_docx_structurally(raw: bytes, default_poet: str, default_region: str) -> List[Dict]:
    doc = Document(io.BytesIO(raw))
    entries = _iter_docx_lines(doc)
    poems: List[Dict] = []
    cur_title, cur_lines = "", []
    has_headings = any(is_h for _, is_h in entries)

    if not has_headings:
        plain = extract_docx_plain_text(raw)
        return split_plain_text_into_poems(plain, default_poet, default_region)

    def flush_block():
        nonlocal cur_title, cur_lines
        clean = [l.strip() for l in cur_lines if l.strip()]
        if not clean:
            cur_title, cur_lines = "", []
            return
        title, body_lines = cur_title.strip(), clean
        if not title and len(clean) >= 2 and (
            clean[0].startswith(("قصيدة", "عنوان", "كاف", "گاف", "طلعة", "تبراع", "#"))
            or (len(clean[0]) <= 48 and clean[0].endswith((":", "：")))
            or any(p.search(clean[0]) for p in POET_EMBED_PATTERNS)
        ):
            title = re.sub(r"^[#\s]+|[:：\s]+$", "", clean[0])
            body_lines = clean[1:]
        if body_lines:
            clean_title, clean_poet = clean_title_and_poet(
                title or f"قصيدة {len(poems) + 1}",
                default_poet.strip() or DEFAULT_POET_LABEL,
            )
            poems.append({
                "title": clean_title,
                "poet": clean_poet,
                "region": default_region.strip() or DEFAULT_REGION_LABEL,
                "poem_text": "\n".join(body_lines),
            })
        cur_title, cur_lines = "", []

    for txt, is_heading in entries:
        if not txt or re.match(r"^[-_*=ـ~•]{3,}$", txt):
            if cur_lines:
                flush_block()
            continue
        if is_heading:
            if cur_lines:
                flush_block()
            cur_title = txt.lstrip("#").strip()
            continue
        cur_lines.append(txt)
    if cur_lines:
        flush_block()
    return poems


def set_paragraph_rtl(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)


def set_run_arabic(run, size_pt: float = 11.5, bold: bool = False, color_hex: Optional[str] = None, font_name: str = "Arial"):
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = font_name
    if color_hex:
        run.font.color.rgb = RGBColor(int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16))
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font_name)
    rtl = OxmlElement("w:rtl")
    rtl.set(qn("w:val"), "1")
    rPr.append(rtl)


def set_table_rtl(table):
    table._tbl.tblPr.append(OxmlElement("w:bidiVisual"))


def set_cell_shading(cell, fill_hex: str):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    cell._tc.get_or_add_tcPr().append(shd)


def add_rtl_para(doc: Document, text: str, size: float = 11.5, bold: bool = False, color: Optional[str] = None, space_after: float = 6):
    p = doc.add_paragraph()
    set_paragraph_rtl(p)
    p.paragraph_format.space_after = Pt(space_after)
    set_run_arabic(p.add_run(str(text or "")), size_pt=size, bold=bold, color_hex=color)
    return p


def add_ltr_para(doc: Document, text: str, size: float = 10.5, bold: bool = False, color: Optional[str] = None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(str(text or ""))
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = RGBColor(int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
    return p


def create_base_arabic_doc(doc_title: str, subtitle: str = "") -> Document:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(0.8)
    add_rtl_para(doc, "مختبر البيظان للذكاء الاصطناعي — ALBIDAN AI LAB", size=10, bold=True, color="9A6B13", space_after=2)
    add_rtl_para(doc, doc_title, size=16, bold=True, color="1B365D", space_after=4)
    if subtitle:
        add_rtl_para(doc, subtitle, size=10, color="555555", space_after=10)
    return doc


def append_poem_section_to_doc(doc: Document, title: str, poet: str, region: str, poem_text: str, analysis: Dict):
    add_rtl_para(doc, f"القصيدة: {title}", size=14, bold=True, color="1B365D", space_after=3)
    zahr = (analysis.get("zahr_mode") or "").strip()
    zahr_part = f"  |  الظّهر (المقام): {zahr}" if zahr else ""
    meta = f"الشاعر / الراوي: {poet}  |  المنطقة: {region}  |  الوحدة / الجنس: {analysis.get('poem_type', '—')}  |  البَتْ (البحر): {analysis.get('dominant_meter', '—')}{zahr_part}"
    add_rtl_para(doc, meta, size=10, color="555555", space_after=8)
    add_rtl_para(doc, "النص الشعري:", size=11.5, bold=True, color="9A6B13", space_after=3)
    for line in [l.strip() for l in poem_text.split("\n") if l.strip()]:
        add_rtl_para(doc, line, size=13, color="111111", space_after=3)
    if analysis.get("cultural_context"):
        add_rtl_para(doc, "السياق الثقافي والغرض الشعري:", size=11, bold=True, color="1B365D", space_after=2)
        add_rtl_para(doc, analysis["cultural_context"], size=10.5, space_after=6)
    if analysis.get("linguistic_notes"):
        add_rtl_para(doc, "ملاحظات عروضية ولغوية:", size=11, bold=True, color="1B365D", space_after=2)
        add_rtl_para(doc, analysis["linguistic_notes"], size=10.5, space_after=6)
    lines_data = analysis.get("lines") or []
    if lines_data:
        add_rtl_para(doc, "جدول التقطيع الصوتي والعروضي:", size=11, bold=True, color="1B365D", space_after=4)
        tbl = doc.add_table(rows=1, cols=5)
        tbl.style = "Table Grid"
        set_table_rtl(tbl)
        for i, h in enumerate(["التافلويت الأصلية", "التشكيل الصوتي", "المتحركات", "البَتْ / البحر", "الروي"]):
            cell = tbl.rows[0].cells[i]
            set_cell_shading(cell, "1B365D")
            p = cell.paragraphs[0]
            set_paragraph_rtl(p)
            set_run_arabic(p.add_run(h), size_pt=10, bold=True, color_hex="FFFFFF")
        for row_item in lines_data:
            cells = tbl.add_row().cells
            for i, v in enumerate([
                row_item.get("original_line", ""),
                row_item.get("phonetic_diacritized", ""),
                str(row_item.get("mutaharrikat_count", "")),
                row_item.get("estimated_meter", ""),
                row_item.get("rhyme_ending", ""),
            ]):
                p = cells[i].paragraphs[0]
                set_paragraph_rtl(p)
                set_run_arabic(p.add_run(v), size_pt=10)
        doc.add_paragraph()
    glossary = analysis.get("glossary") or []
    if glossary:
        add_rtl_para(doc, "المفردات الحسانية المشروحة:", size=11, bold=True, color="1B365D", space_after=4)
        gtbl = doc.add_table(rows=1, cols=3)
        gtbl.style = "Table Grid"
        set_table_rtl(gtbl)
        for i, h in enumerate(["المفردة", "المعنى بالعربية الفصحى", "English Meaning"]):
            cell = gtbl.rows[0].cells[i]
            set_cell_shading(cell, "EFE9DC")
            p = cell.paragraphs[0]
            set_paragraph_rtl(p)
            set_run_arabic(p.add_run(h), size_pt=10, bold=True, color_hex="1B365D")
        for g in glossary:
            cells = gtbl.add_row().cells
            for i, v in enumerate([g.get("term", ""), g.get("arabic_meaning", ""), g.get("english_meaning", "")]):
                p = cells[i].paragraphs[0]
                set_paragraph_rtl(p)
                set_run_arabic(p.add_run(v), size_pt=10)
        doc.add_paragraph()
    if analysis.get("english_translation"):
        add_ltr_para(doc, "English Literary Translation:", size=10.5, bold=True, color="1B365D")
        add_ltr_para(doc, analysis["english_translation"], size=10.5)
    if analysis.get("french_translation"):
        add_ltr_para(doc, "Traduction Littéraire (Français):", size=10.5, bold=True, color="1B365D")
        add_ltr_para(doc, analysis["french_translation"], size=10.5)


def doc_to_stream(doc: Document, filename: str) -> StreamingResponse:
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    ascii_fallback = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "albidan_export.docx"
    utf8_encoded = quote(filename)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{utf8_encoded}'
        },
    )


# =============================================================================
# 5. المحرك العروضي المحلي
# =============================================================================
class LocalHassaniyaEngine:
    short_vowels = set("َُِ")
    tanween = set("ًٌٍ")
    long_vowels = set("اويى")
    arabic_letters_re = re.compile(r"[\u0621-\u064Aگݣڭڨڤ]")
    meters_map = {
        5: "اسغير / إملخ (5-6 متحركات)",
        6: "اسغير / لبير (6 متحركات)",
        7: "لبتيت الناقص / بوعمران (7 متحركات)",
        8: "لبتيت التام (8 متحركات)",
        9: "البت الكبير (9 متحركات)",
        10: "البت الكبير (10 متحركات)",
        11: "البت الكبير (11 متحرك)",
        12: "البت الكبير (12 متحرك)",
    }

    def _estimate_line_mutaharrikat(self, line: str) -> int:
        norm = re.sub(r"[ݣڭڨڤ]", "گ", line)
        letters = self.arabic_letters_re.findall(norm)
        consonants = [ch for ch in letters if ch not in self.long_vowels]
        total_consonants = max(1, len(consonants))

        vowel_marks = sum(1 for ch in norm if ch in self.short_vowels or ch in self.tanween)
        if vowel_marks >= 5 and (vowel_marks / total_consonants) >= 0.38:
            return vowel_marks

        est = 0.0
        for raw_w in norm.split():
            w = ARABIC_DIACRITICS_RE.sub("", raw_w)
            w = "".join(self.arabic_letters_re.findall(w))
            if not w:
                continue
            if len(w) > 3 and w.startswith("ال"):
                w = w[2:]
            c_count = sum(1 for ch in w if ch not in self.long_vowels)
            if c_count <= 1:
                est += 1.0
            elif c_count == 2:
                est += 1.35
            else:
                est += max(1.5, c_count * 0.62)

        return max(4, min(14, int(round(est))))

    def _meter_label(self, count: int) -> str:
        if count in self.meters_map:
            return self.meters_map[count]
        if count > 12:
            return "البت الكبير (ممتد)"
        return "قيد التدقيق العروضي"

    def analyze(self, poem_text: str) -> Dict:
        lines = [l.strip() for l in poem_text.strip().split("\n") if l.strip()]
        details = []
        counts = []

        for line in lines:
            norm = re.sub(r"[ݣڭڨڤ]", "گ", line)
            count = self._estimate_line_mutaharrikat(norm)
            counts.append(count)
            clean = re.sub(r"[\u0610-\u061A\u064B-\u065F\u0670\u0640\s\W]", "", norm)
            rhyme = clean[-2:] if len(clean) >= 2 else (clean or "—")
            details.append({
                "original_line": line,
                "phonetic_diacritized": "تحليل أولي — افتح القصيدة في المختبر للتشكيل الصوتي الكامل",
                "mutaharrikat_count": count,
                "estimated_meter": self._meter_label(count),
                "rhyme_ending": rhyme,
            })

        if counts:
            sorted_counts = sorted(counts)
            median_count = sorted_counts[len(sorted_counts) // 2]
            dominant_meter = self._meter_label(median_count)
        else:
            dominant_meter = "قيد التدقيق العروضي"

        rhyme_counts = Counter(d["rhyme_ending"] for d in details if d["rhyme_ending"] and d["rhyme_ending"] != "—")
        dominant_rhyme = rhyme_counts.most_common(1)[0][0] if rhyme_counts else "—"

        n = len(details)
        first3_rhymes = [d["rhyme_ending"] for d in details[:3]]
        has_tal3a_opening = n >= 3 and len(set(first3_rhymes)) == 1 and first3_rhymes[0] != "—"

        if n == 2:
            poem_type = "تبراع (Tebraa)"
        elif n == 3:
            poem_type = "طلعة (Tal'aa)"
        elif n == 4:
            poem_type = "گاف (Gaf)"
        elif n in (6, 8):
            poem_type = "طلعة وگاف (Tal'aa & Gaf)" if (has_tal3a_opening and details[3]["rhyme_ending"] != first3_rhymes[0]) else "گاف (Gaf)"
        elif n >= 5:
            poem_type = "طلعة (Tal'aa)" if has_tal3a_opening else "نص موزون (لغن)"
        else:
            poem_type = "نص شعري (لغن)"

        return {
            "poem_type": poem_type,
            "dominant_meter": dominant_meter,
            "dominant_rhyme": dominant_rhyme,
            "zahr_mode": "يُحدَّد بالتحليل الأكاديمي (الظّهر)",
            "cultural_context": "قصيدة محفوظة بالتقطيع العروضي الأولي؛ افتحها في المختبر للتحليل الأكاديمي الكامل وتحديد البَتْ والظّهر والمفردات.",
            "linguistic_notes": "تقدير محلي لعدّ المتحركات في كل «تافلويت» مع إهمال السواكن وفق قواعد «لغن»؛ يُنصح بالتدقيق عبر الذكاء الاصطناعي.",
            "lines": details,
            "glossary": [],
            "english_translation": "",
            "french_translation": "",
        }


# =============================================================================
# 6. مدير قواعد البيانات والأرشيف (MongoDB Atlas + SQLite)
# =============================================================================
class ArchiveManager:
    def __init__(self, mongo_uri: str, db_name: str, sqlite_path: str = "albidan_archive.db"):
        self.sqlite_path = str(BASE_DIR / sqlite_path)
        self.db_name = db_name
        self.active_mode = "sqlite"
        self.status_message = f"قاعدة SQLite المحلية ({sqlite_path})"
        self.mongo_db = None
        self._stats_cache: Optional[Dict] = None
        self._stats_cached_at: float = 0.0

        if mongo_uri and PYMONGO_AVAILABLE:
            try:
                client = MongoClient(mongo_uri, serverSelectionTimeoutMS=5000)
                client.admin.command("ping")
                self.mongo_db = client[db_name]
                self.active_mode = "mongodb"
                self.status_message = f"متصل سحابياً بـ MongoDB Atlas ({db_name})"
                self._ensure_mongo_indexes()
            except Exception as exc:
                self.status_message = f"تعذر الاتصال بـ MongoDB ({exc})؛ تم التحويل إلى SQLite."
                self._init_sqlite()
        else:
            self._init_sqlite()

    def _invalidate_stats_cache(self):
        self._stats_cache = None
        self._stats_cached_at = 0.0

    def _ensure_mongo_indexes(self):
        if self.mongo_db is None:
            return
        try:
            self.mongo_db["poems"].create_index([("created_at", DESCENDING)])
            self.mongo_db["poems"].create_index([("poet", ASCENDING), ("dominant_meter", ASCENDING)])
            self.mongo_db["poems"].create_index([("poem_type", ASCENDING)])
            self.mongo_db["glossary"].create_index([("term", ASCENDING)])
            self.mongo_db["glossary"].create_index([("normalized_term", ASCENDING)])
            self.mongo_db["messages"].create_index([("created_at", DESCENDING)])
            self.mongo_db["comments"].create_index([("poem_id", ASCENDING), ("created_at", DESCENDING)])
        except Exception:
            pass

    def _init_sqlite(self):
        with sqlite3.connect(self.sqlite_path) as conn:
            conn.execute(
                "CREATE TABLE IF NOT EXISTS poems ("
                "id TEXT PRIMARY KEY, title TEXT NOT NULL, poet TEXT, region TEXT, "
                "poem_text TEXT NOT NULL, poem_type TEXT, dominant_meter TEXT, "
                "azawan_mode TEXT, source_engine TEXT, analysis_json TEXT NOT NULL, "
                "music_json TEXT NOT NULL, created_at TEXT NOT NULL)"
            )
            conn.execute(
                "CREATE TABLE IF NOT EXISTS glossary ("
                "term TEXT PRIMARY KEY, arabic_meaning TEXT, english_meaning TEXT, "
                "source_poem_title TEXT, updated_at TEXT NOT NULL)"
            )
            conn.execute(
                "CREATE TABLE IF NOT EXISTS messages ("
                "id TEXT PRIMARY KEY, name TEXT NOT NULL, contact TEXT, category TEXT, "
                "message TEXT NOT NULL, created_at TEXT NOT NULL)"
            )
            conn.execute(
                "CREATE TABLE IF NOT EXISTS comments ("
                "id TEXT PRIMARY KEY, poem_id TEXT NOT NULL, name TEXT NOT NULL, "
                "text TEXT NOT NULL, created_at TEXT NOT NULL)"
            )
            conn.commit()

    def _prepare_poem_record(self, payload: SavePoemRequest, fallback_title: str = "قصيدة بدون عنوان") -> Dict:
        record_id = str(uuid.uuid4())[:8]
        now_iso = datetime.now().strftime("%Y-%m-%d %H:%M")
        clean_title, clean_poet = clean_title_and_poet(payload.title or fallback_title, payload.poet)
        region = (payload.region or "").strip() or DEFAULT_REGION_LABEL
        poem_text = payload.poem_text.strip()
        analysis = payload.analysis or {}
        dominant_meter = analysis.get("dominant_meter", "قيد التدقيق العروضي")
        poem_type = analysis.get("poem_type", "غير محدد")
        verification_status = "تحليل أكاديمي آلي" if is_ai_engine(payload.source_engine) else "قيد التدقيق العروضي"

        return {
            "id": record_id,
            "title": clean_title,
            "poet": clean_poet,
            "region": region,
            "poem_text": poem_text,
            "poem_type": poem_type,
            "dominant_meter": dominant_meter,
            "source_engine": payload.source_engine,
            "verification_status": verification_status,
            "search_text": build_poem_search_text(clean_title, clean_poet, region, poem_text, dominant_meter),
            "analysis": analysis,
            "created_at": now_iso,
        }

    def _upsert_glossary_items_mongo(self, glossary_entries: List[Dict]):
        if not glossary_entries or self.mongo_db is None:
            return
        ops = []
        for g in glossary_entries:
            term = str(g.get("term", "")).strip()
            if not term:
                continue
            norm_term = normalize_hassaniya(term)
            update_doc: Dict = {
                "$set": {
                    "term": term,
                    "normalized_term": norm_term,
                    "arabic_meaning": g.get("arabic_meaning", ""),
                    "english_meaning": g.get("english_meaning", ""),
                    "source_poem_title": g.get("source_poem_title", "قصيدة موثّقة"),
                    "source_poem_id": g.get("source_poem_id", ""),
                    "updated_at": g.get("updated_at", datetime.now().strftime("%Y-%m-%d %H:%M")),
                }
            }
            if g.get("source_poem_id"):
                update_doc["$addToSet"] = {
                    "sources": {
                        "poem_id": g["source_poem_id"],
                        "poem_title": g.get("source_poem_title", ""),
                    }
                }
            ops.append(UpdateOne({"term": term}, update_doc, upsert=True))
        if ops:
            self.mongo_db["glossary"].bulk_write(ops, ordered=False)

    def save_poem(self, payload: SavePoemRequest) -> str:
        record = self._prepare_poem_record(payload)
        record_id = record["id"]
        now_iso = record["created_at"]
        glossary_items = [
            {
                "term": str(g.get("term", "")).strip(),
                "arabic_meaning": g.get("arabic_meaning", ""),
                "english_meaning": g.get("english_meaning", ""),
                "source_poem_title": record["title"],
                "source_poem_id": record_id,
                "updated_at": now_iso,
            }
            for g in (record["analysis"].get("glossary") or [])
            if str(g.get("term", "")).strip()
        ]

        if self.active_mode == "mongodb":
            self.mongo_db["poems"].insert_one(dict(record, _id=record_id))
            self._upsert_glossary_items_mongo(glossary_items)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.execute(
                    "INSERT INTO poems (id, title, poet, region, poem_text, poem_type, dominant_meter, azawan_mode, source_engine, analysis_json, music_json, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        record["id"], record["title"], record["poet"], record["region"],
                        record["poem_text"], record["poem_type"], record["dominant_meter"],
                        "", record["source_engine"], json.dumps(record["analysis"], ensure_ascii=False),
                        "{}", record["created_at"],
                    ),
                )
                for g in glossary_items:
                    conn.execute(
                        "INSERT OR REPLACE INTO glossary (term, arabic_meaning, english_meaning, source_poem_title, updated_at) VALUES (?, ?, ?, ?, ?)",
                        (g["term"], g["arabic_meaning"], g["english_meaning"], g["source_poem_title"], now_iso),
                    )
                conn.commit()
        self._invalidate_stats_cache()
        return record_id

    def save_poems_batch(self, items: List[SavePoemRequest]) -> List[str]:
        saved_ids, docs_to_insert, glossary_updates = [], [], []
        for idx, payload in enumerate(items, start=1):
            if not payload.poem_text.strip():
                continue
            record = self._prepare_poem_record(payload, fallback_title=f"قصيدة {idx}")
            saved_ids.append(record["id"])
            docs_to_insert.append(record)
            for g in (record["analysis"].get("glossary") or []):
                term = str(g.get("term", "")).strip()
                if term:
                    glossary_updates.append({
                        "term": term,
                        "arabic_meaning": g.get("arabic_meaning", ""),
                        "english_meaning": g.get("english_meaning", ""),
                        "source_poem_title": record["title"],
                        "source_poem_id": record["id"],
                        "updated_at": record["created_at"],
                    })

        if not docs_to_insert:
            return []

        if self.active_mode == "mongodb":
            self.mongo_db["poems"].insert_many([dict(d, _id=d["id"]) for d in docs_to_insert], ordered=False)
            self._upsert_glossary_items_mongo(glossary_updates)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.executemany(
                    "INSERT INTO poems (id, title, poet, region, poem_text, poem_type, dominant_meter, azawan_mode, source_engine, analysis_json, music_json, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    [
                        (
                            d["id"], d["title"], d["poet"], d["region"], d["poem_text"],
                            d["poem_type"], d["dominant_meter"], "", d["source_engine"],
                            json.dumps(d["analysis"], ensure_ascii=False), "{}", d["created_at"],
                        )
                        for d in docs_to_insert
                    ],
                )
                if glossary_updates:
                    conn.executemany(
                        "INSERT OR REPLACE INTO glossary (term, arabic_meaning, english_meaning, source_poem_title, updated_at) VALUES (?, ?, ?, ?, ?)",
                        [(g["term"], g["arabic_meaning"], g["english_meaning"], g["source_poem_title"], g["updated_at"]) for g in glossary_updates],
                    )
                conn.commit()
        self._invalidate_stats_cache()
        return saved_ids

    def get_poem(self, record_id: str) -> Optional[Dict]:
        if self.active_mode == "mongodb":
            doc = self.mongo_db["poems"].find_one({"$or": [{"_id": record_id}, {"id": record_id}]})
            if not doc:
                return None
            doc["id"] = doc.get("id") or str(doc["_id"])
            doc.pop("_id", None)
            return doc
        with sqlite3.connect(self.sqlite_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute("SELECT * FROM poems WHERE id = ?", (record_id,)).fetchone()
            if not row:
                return None
            return {
                "id": row["id"], "title": row["title"], "poet": row["poet"], "region": row["region"],
                "poem_text": row["poem_text"], "poem_type": row["poem_type"],
                "dominant_meter": row["dominant_meter"], "source_engine": row["source_engine"],
                "analysis": json.loads(row["analysis_json"]), "created_at": row["created_at"],
            }

    def update_poem(self, record_id: str, payload: UpdatePoemRequest) -> bool:
        clean_title, clean_poet = clean_title_and_poet(payload.title, payload.poet)
        region = payload.region.strip() or DEFAULT_REGION_LABEL
        poem_text = payload.poem_text.strip()
        existing = self.get_poem(record_id)
        if not existing:
            return False
        dominant_meter = existing.get("dominant_meter", "قيد التدقيق العروضي")
        updates = {
            "title": clean_title,
            "poet": clean_poet,
            "region": region,
            "poem_text": poem_text,
            "search_text": build_poem_search_text(clean_title, clean_poet, region, poem_text, dominant_meter),
        }
        if self.active_mode == "mongodb":
            ok = self.mongo_db["poems"].update_one({"$or": [{"_id": record_id}, {"id": record_id}]}, {"$set": updates}).matched_count > 0
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                cur = conn.execute(
                    "UPDATE poems SET title = ?, poet = ?, region = ?, poem_text = ? WHERE id = ?",
                    (updates["title"], updates["poet"], updates["region"], updates["poem_text"], record_id),
                )
                conn.commit()
                ok = cur.rowcount > 0
        if ok:
            self._invalidate_stats_cache()
        return ok

    def update_poem_analysis(self, record_id: str, analysis: Dict, source_engine: str) -> bool:
        rec = self.get_poem(record_id)
        if not rec:
            return False
        now_iso = datetime.now().strftime("%Y-%m-%d %H:%M")
        dominant_meter = analysis.get("dominant_meter", rec.get("dominant_meter", "قيد التدقيق العروضي"))
        poem_type = analysis.get("poem_type", rec.get("poem_type", "نص شعري"))
        search_text = build_poem_search_text(rec["title"], rec["poet"], rec["region"], rec["poem_text"], dominant_meter)
        glossary_items = [
            {
                "term": str(g.get("term", "")).strip(),
                "arabic_meaning": g.get("arabic_meaning", ""),
                "english_meaning": g.get("english_meaning", ""),
                "source_poem_title": rec["title"],
                "source_poem_id": record_id,
                "updated_at": now_iso,
            }
            for g in (analysis.get("glossary") or [])
            if str(g.get("term", "")).strip()
        ]

        if self.active_mode == "mongodb":
            self.mongo_db["poems"].update_one(
                {"$or": [{"_id": record_id}, {"id": record_id}]},
                {
                    "$set": {
                        "analysis": analysis,
                        "dominant_meter": dominant_meter,
                        "poem_type": poem_type,
                        "source_engine": source_engine,
                        "verification_status": "تحليل أكاديمي آلي" if is_ai_engine(source_engine) else "قيد التدقيق العروضي",
                        "search_text": search_text,
                    }
                },
            )
            self._upsert_glossary_items_mongo(glossary_items)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.execute(
                    "UPDATE poems SET poem_type = ?, dominant_meter = ?, source_engine = ?, analysis_json = ? WHERE id = ?",
                    (poem_type, dominant_meter, source_engine, json.dumps(analysis, ensure_ascii=False), record_id),
                )
                for g in glossary_items:
                    conn.execute(
                        "INSERT OR REPLACE INTO glossary (term, arabic_meaning, english_meaning, source_poem_title, updated_at) VALUES (?, ?, ?, ?, ?)",
                        (g["term"], g["arabic_meaning"], g["english_meaning"], g["source_poem_title"], now_iso),
                    )
                conn.commit()
        self._invalidate_stats_cache()
        return True

    def clean_existing_archive(self, local_eng: LocalHassaniyaEngine) -> Dict[str, int]:
        """تنظيف شامل للأرشيف الحالي: فصل الشاعر عن العنوان وإصلاح الأوزان التقديرية المكسورة."""
        poems = self.list_poems()
        fixed_poets = 0
        fixed_meters = 0
        updated_total = 0

        for rec in poems:
            old_title = rec.get("title", "")
            old_poet = rec.get("poet", "")
            old_meter = str(rec.get("dominant_meter", ""))
            new_title, new_poet = clean_title_and_poet(old_title, old_poet)

            needs_poet_fix = (new_title != old_title) or (new_poet != old_poet)
            old_meter_typo = ("السغير" in old_meter) or ("البت لكبير" in old_meter)
            is_broken_meter = (
                "وزن تقديري" in old_meter
                or "(1 متحرك)" in old_meter
                or "(2 متحرك)" in old_meter
                or "(3 متحرك)" in old_meter
                or "(4 متحرك)" in old_meter
                or old_meter_typo
                or not old_meter.strip()
            )
            is_local = not is_ai_engine(rec.get("source_engine", ""))

            new_analysis = rec.get("analysis") or {}
            new_meter = old_meter
            new_type = rec.get("poem_type", "نص شعري")

            fixed_this_meter = False
            if is_broken_meter and is_local and rec.get("poem_text"):
                reanalyzed = local_eng.analyze(rec["poem_text"])
                new_analysis = reanalyzed
                new_meter = reanalyzed["dominant_meter"]
                new_type = reanalyzed["poem_type"]
                fixed_meters += 1
                fixed_this_meter = True
            elif old_meter_typo:
                new_meter = old_meter.replace("السغير", "اسغير").replace("البت لكبير", "البت الكبير")
                if isinstance(new_analysis, dict):
                    new_analysis["dominant_meter"] = new_meter
                fixed_meters += 1
                fixed_this_meter = True

            if needs_poet_fix:
                fixed_poets += 1

            if needs_poet_fix or fixed_this_meter:
                updated_total += 1
                search_text = build_poem_search_text(
                    new_title, new_poet, rec.get("region", DEFAULT_REGION_LABEL), rec.get("poem_text", ""), new_meter
                )
                if self.active_mode == "mongodb":
                    self.mongo_db["poems"].update_one(
                        {"$or": [{"_id": rec["id"]}, {"id": rec["id"]}]},
                        {
                            "$set": {
                                "title": new_title,
                                "poet": new_poet,
                                "dominant_meter": new_meter,
                                "poem_type": new_type,
                                "analysis": new_analysis,
                                "search_text": search_text,
                            }
                        },
                    )
                else:
                    with sqlite3.connect(self.sqlite_path) as conn:
                        conn.execute(
                            "UPDATE poems SET title = ?, poet = ?, poem_type = ?, dominant_meter = ?, analysis_json = ? WHERE id = ?",
                            (new_title, new_poet, new_type, new_meter, json.dumps(new_analysis, ensure_ascii=False), rec["id"]),
                        )
                        conn.commit()

        self._invalidate_stats_cache()
        return {
            "scanned": len(poems),
            "updated_total": updated_total,
            "fixed_poets_and_titles": fixed_poets,
            "fixed_broken_meters": fixed_meters,
        }

    def strip_diacritics_all(
        self,
        strip_titles: bool = True,
        strip_tatweel: bool = True,
        strip_poets: bool = False,
    ) -> Dict[str, int]:
        """حذف الشكل (الحركات والتشكيل واختيارياً التطويل) من جميع القصائد المؤرشفة دفعة واحدة."""
        poems = self.list_poems()
        updated = 0
        mongo_ops = []
        sqlite_rows = []

        for rec in poems:
            old_text = str(rec.get("poem_text") or "")
            old_title = str(rec.get("title") or "")
            old_poet = str(rec.get("poet") or "")
            analysis = rec.get("analysis")

            new_text = strip_arabic_diacritics(old_text, strip_tatweel=strip_tatweel)
            new_title = strip_arabic_diacritics(old_title, strip_tatweel=strip_tatweel) if strip_titles else old_title
            new_poet = strip_arabic_diacritics(old_poet, strip_tatweel=strip_tatweel) if strip_poets else old_poet

            analysis_changed = False
            new_analysis = analysis
            if isinstance(analysis, dict) and isinstance(analysis.get("lines"), list):
                updated_lines = []
                for ln in analysis["lines"]:
                    if isinstance(ln, dict) and "original_line" in ln:
                        orig = str(ln.get("original_line") or "")
                        clean_orig = strip_arabic_diacritics(orig, strip_tatweel=strip_tatweel)
                        if clean_orig != orig:
                            ln_copy = dict(ln)
                            ln_copy["original_line"] = clean_orig
                            updated_lines.append(ln_copy)
                            analysis_changed = True
                        else:
                            updated_lines.append(ln)
                    else:
                        updated_lines.append(ln)
                if analysis_changed:
                    new_analysis = dict(analysis)
                    new_analysis["lines"] = updated_lines

            if new_text != old_text or new_title != old_title or new_poet != old_poet or analysis_changed:
                updated += 1
                search_text = build_poem_search_text(
                    new_title,
                    new_poet,
                    rec.get("region", DEFAULT_REGION_LABEL),
                    new_text,
                    rec.get("dominant_meter", ""),
                )
                if self.active_mode == "mongodb":
                    mongo_ops.append(
                        UpdateOne(
                            {"$or": [{"_id": rec["id"]}, {"id": rec["id"]}]},
                            {
                                "$set": {
                                    "poem_text": new_text,
                                    "title": new_title,
                                    "poet": new_poet,
                                    "analysis": new_analysis,
                                    "search_text": search_text,
                                }
                            },
                        )
                    )
                else:
                    sqlite_rows.append(
                        (
                            new_text,
                            new_title,
                            new_poet,
                            json.dumps(new_analysis or {}, ensure_ascii=False),
                            rec["id"],
                        )
                    )

        if self.active_mode == "mongodb" and mongo_ops:
            self.mongo_db["poems"].bulk_write(mongo_ops, ordered=False)
        elif self.active_mode != "mongodb" and sqlite_rows:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.executemany(
                    "UPDATE poems SET poem_text = ?, title = ?, poet = ?, analysis_json = ? WHERE id = ?",
                    sqlite_rows,
                )
                conn.commit()

        if updated:
            self._invalidate_stats_cache()

        return {"scanned": len(poems), "updated": updated}

    def list_poems(self, q: str = "", poem_type: str = "الكل", poet: str = "", meter: str = "") -> List[Dict]:
        records: List[Dict] = []
        if self.active_mode == "mongodb":
            for doc in self.mongo_db["poems"].find().sort("created_at", -1):
                doc["id"] = doc.get("id") or str(doc["_id"])
                doc.pop("_id", None)
                records.append(doc)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.row_factory = sqlite3.Row
                for row in conn.execute("SELECT * FROM poems ORDER BY created_at DESC").fetchall():
                    records.append({
                        "id": row["id"], "title": row["title"], "poet": row["poet"], "region": row["region"],
                        "poem_text": row["poem_text"], "poem_type": row["poem_type"],
                        "dominant_meter": row["dominant_meter"], "source_engine": row["source_engine"],
                        "analysis": json.loads(row["analysis_json"]), "created_at": row["created_at"],
                    })

        if poem_type and poem_type != "الكل":
            pt_norm = normalize_hassaniya(poem_type, unify_gaf_to_kaf=True)
            records = [r for r in records if pt_norm in normalize_hassaniya(r.get("poem_type", ""), unify_gaf_to_kaf=True)]

        if poet.strip():
            poet_norm = normalize_hassaniya(poet, unify_gaf_to_kaf=True)
            records = [r for r in records if poet_norm in normalize_hassaniya(r.get("poet", ""), unify_gaf_to_kaf=True)]

        if meter.strip():
            meter_norm = normalize_hassaniya(meter, unify_gaf_to_kaf=True)
            records = [r for r in records if meter_norm in normalize_hassaniya(r.get("dominant_meter", ""), unify_gaf_to_kaf=True)]

        if q.strip():
            q_strict = normalize_hassaniya(q)
            q_flex = normalize_hassaniya(q, unify_gaf_to_kaf=True)
            filtered = []
            for r in records:
                hay = r.get("search_text") or build_poem_search_text(
                    r.get("title", ""), r.get("poet", ""), r.get("region", ""), r.get("poem_text", ""), r.get("dominant_meter", "")
                )
                if q_strict in hay or q_flex in hay:
                    filtered.append(r)
            records = filtered
        return records

    def get_filters(self) -> Dict[str, List[str]]:
        poems = self.list_poems()
        poets = sorted({p.get("poet", "").strip() for p in poems if p.get("poet") and not is_default_poet(p.get("poet"))})
        meters = sorted({p.get("dominant_meter", "").strip() for p in poems if p.get("dominant_meter")})
        regions = sorted({p.get("region", "").strip() for p in poems if p.get("region")})
        types_ = sorted({p.get("poem_type", "").strip() for p in poems if p.get("poem_type")})
        return {"poets": poets, "meters": meters, "regions": regions, "poem_types": types_}

    def delete_poem(self, record_id: str) -> bool:
        if self.active_mode == "mongodb":
            deleted = self.mongo_db["poems"].delete_one({"$or": [{"_id": record_id}, {"id": record_id}]}).deleted_count > 0
            if deleted:
                try:
                    self.mongo_db["comments"].delete_many({"poem_id": record_id})
                except Exception:
                    pass
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                cur = conn.execute("DELETE FROM poems WHERE id = ?", (record_id,))
                conn.execute("DELETE FROM comments WHERE poem_id = ?", (record_id,))
                conn.commit()
                deleted = cur.rowcount > 0
        if deleted:
            self._invalidate_stats_cache()
        return deleted

    def delete_poems_bulk(self, record_ids: List[str]) -> int:
        clean_ids = [str(rid).strip() for rid in record_ids if str(rid).strip()]
        if not clean_ids:
            return 0
        if self.active_mode == "mongodb":
            res = self.mongo_db["poems"].delete_many(
                {"$or": [{"_id": {"$in": clean_ids}}, {"id": {"$in": clean_ids}}]}
            )
            try:
                self.mongo_db["comments"].delete_many({"poem_id": {"$in": clean_ids}})
            except Exception:
                pass
            count = int(res.deleted_count)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                placeholders = ",".join("?" for _ in clean_ids)
                cur = conn.execute(f"DELETE FROM poems WHERE id IN ({placeholders})", clean_ids)
                conn.execute(f"DELETE FROM comments WHERE poem_id IN ({placeholders})", clean_ids)
                conn.commit()
                count = int(cur.rowcount)
        self._invalidate_stats_cache()
        return count

    def delete_all_data(self, include_glossary: bool = False) -> Dict[str, int]:
        deleted_poems = deleted_glossary = 0
        if self.active_mode == "mongodb":
            deleted_poems = int(self.mongo_db["poems"].delete_many({}).deleted_count)
            try:
                self.mongo_db["comments"].delete_many({})
            except Exception:
                pass
            if include_glossary:
                deleted_glossary = int(self.mongo_db["glossary"].delete_many({}).deleted_count)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                deleted_poems = int(conn.execute("DELETE FROM poems").rowcount)
                conn.execute("DELETE FROM comments")
                if include_glossary:
                    deleted_glossary = int(conn.execute("DELETE FROM glossary").rowcount)
                conn.commit()
        self._invalidate_stats_cache()
        return {
            "deleted_poems": deleted_poems,
            "deleted_glossary": deleted_glossary,
        }

    def list_glossary(self, q: str = "") -> List[Dict]:
        items: List[Dict] = []
        if self.active_mode == "mongodb":
            for doc in self.mongo_db["glossary"].find().sort("updated_at", -1):
                doc.pop("_id", None)
                items.append(doc)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.row_factory = sqlite3.Row
                items = [dict(r) for r in conn.execute("SELECT * FROM glossary ORDER BY updated_at DESC").fetchall()]
        if q.strip():
            q_flex = normalize_hassaniya(q, unify_gaf_to_kaf=True)
            items = [
                g for g in items
                if any(
                    q_flex in normalize_hassaniya(str(g.get(k, "")), unify_gaf_to_kaf=True)
                    for k in ("term", "arabic_meaning", "english_meaning", "source_poem_title")
                )
            ]
        return items

    def delete_glossary_term(self, term: str) -> bool:
        if self.active_mode == "mongodb":
            ok = self.mongo_db["glossary"].delete_one({"term": term}).deleted_count > 0
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                cur = conn.execute("DELETE FROM glossary WHERE term = ?", (term,))
                conn.commit()
                ok = cur.rowcount > 0
        if ok:
            self._invalidate_stats_cache()
        return ok

    def save_message(self, payload: ContactMessageRequest) -> str:
        msg_id = str(uuid.uuid4())[:8]
        now_iso = datetime.now().strftime("%Y-%m-%d %H:%M")
        doc = {
            "id": msg_id, "name": payload.name.strip(), "contact": payload.contact.strip(),
            "category": payload.category.strip() or "تواصل بحثي",
            "message": payload.message.strip(), "created_at": now_iso,
        }
        if self.active_mode == "mongodb":
            self.mongo_db["messages"].insert_one(dict(doc, _id=msg_id))
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.execute(
                    "INSERT INTO messages (id, name, contact, category, message, created_at) VALUES (?, ?, ?, ?, ?, ?)",
                    (doc["id"], doc["name"], doc["contact"], doc["category"], doc["message"], doc["created_at"]),
                )
                conn.commit()
        self._invalidate_stats_cache()
        return msg_id

    def list_messages(self) -> List[Dict]:
        items: List[Dict] = []
        if self.active_mode == "mongodb":
            for doc in self.mongo_db["messages"].find().sort("created_at", -1):
                doc["id"] = doc.get("id") or str(doc["_id"])
                doc.pop("_id", None)
                items.append(doc)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.row_factory = sqlite3.Row
                items = [dict(r) for r in conn.execute("SELECT * FROM messages ORDER BY created_at DESC").fetchall()]
        return items

    def delete_message(self, msg_id: str) -> bool:
        if self.active_mode == "mongodb":
            ok = self.mongo_db["messages"].delete_one({"$or": [{"_id": msg_id}, {"id": msg_id}]}).deleted_count > 0
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                cur = conn.execute("DELETE FROM messages WHERE id = ?", (msg_id,))
                conn.commit()
                ok = cur.rowcount > 0
        if ok:
            self._invalidate_stats_cache()
        return ok

    def add_comment(self, poem_id: str, name: str, text: str) -> Dict:
        cid = str(uuid.uuid4())[:8]
        now_iso = datetime.now().strftime("%Y-%m-%d %H:%M")
        doc = {
            "id": cid,
            "poem_id": poem_id,
            "name": name.strip()[:80],
            "text": text.strip()[:800],
            "created_at": now_iso,
        }
        if self.active_mode == "mongodb":
            self.mongo_db["comments"].insert_one(dict(doc, _id=cid))
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.execute(
                    "INSERT INTO comments (id, poem_id, name, text, created_at) VALUES (?, ?, ?, ?, ?)",
                    (doc["id"], doc["poem_id"], doc["name"], doc["text"], doc["created_at"]),
                )
                conn.commit()
        return doc

    def list_comments(self, poem_id: str) -> List[Dict]:
        items: List[Dict] = []
        if self.active_mode == "mongodb":
            for doc in self.mongo_db["comments"].find({"poem_id": poem_id}).sort("created_at", -1).limit(100):
                doc["id"] = doc.get("id") or str(doc["_id"])
                doc.pop("_id", None)
                items.append(doc)
        else:
            with sqlite3.connect(self.sqlite_path) as conn:
                conn.row_factory = sqlite3.Row
                rows = conn.execute(
                    "SELECT * FROM comments WHERE poem_id = ? ORDER BY created_at DESC LIMIT 100",
                    (poem_id,),
                ).fetchall()
                items = [dict(r) for r in rows]
        return items

    def delete_comment(self, comment_id: str) -> bool:
        if self.active_mode == "mongodb":
            return self.mongo_db["comments"].delete_one({"$or": [{"_id": comment_id}, {"id": comment_id}]}).deleted_count > 0
        with sqlite3.connect(self.sqlite_path) as conn:
            cur = conn.execute("DELETE FROM comments WHERE id = ?", (comment_id,))
            conn.commit()
            return cur.rowcount > 0

    def get_stats(self) -> Dict:
        now = time.time()
        if self._stats_cache is not None and (now - self._stats_cached_at) < 30:
            return self._stats_cache

        if self.active_mode == "mongodb":
            poems_count = self.mongo_db["poems"].count_documents({})
            terms_count = self.mongo_db["glossary"].count_documents({})
            messages_count = self.mongo_db["messages"].count_documents({})
            total_lines = sum(
                len(doc.get("analysis", {}).get("lines", [])) or len([l for l in str(doc.get("poem_text", "")).split("\n") if l.strip()])
                for doc in self.mongo_db["poems"].find({}, {"analysis.lines": 1, "poem_text": 1})
            )
        else:
            poems = self.list_poems()
            poems_count, terms_count, messages_count = len(poems), len(self.list_glossary()), len(self.list_messages())
            total_lines = sum(
                len(p.get("analysis", {}).get("lines", [])) or len([l for l in str(p.get("poem_text", "")).split("\n") if l.strip()])
                for p in poems
            )

        res = {
            "poems_count": poems_count,
            "lines_count": total_lines,
            "terms_count": terms_count,
            "messages_count": messages_count,
            "db_mode": self.active_mode,
            "db_status": self.status_message,
            "ai_ready": bool(GROQ_API_KEY or GEMINI_API_KEY or OPENROUTER_API_KEY),
            "ai_providers": {
                "groq": bool(GROQ_API_KEY),
                "gemini": bool(GEMINI_API_KEY),
                "openrouter": bool(OPENROUTER_API_KEY),
            },
            "public_daily_ai_limit": PUBLIC_DAILY_AI_LIMIT,
            "default_model": DEFAULT_GEMINI_MODEL,
        }
        self._stats_cache = res
        self._stats_cached_at = now
        return res


# =============================================================================
# 7. منظومة الذكاء الاصطناعي المجانية متعددة المزودين (Groq + Gemini Free + OpenRouter + BYOK)
# =============================================================================
HASSANIYA_ANALYSIS_SYSTEM_PROMPT = """أنت باحث أكاديمي وعروضي متخصص في الشعر الشعبي الحساني («لغن») وبحوره («لَبْتُوتَة»، ومفردها «بَتْ»). التزم بدقة بالمنهجية التالية:
1. أساس الوزن في «لغن»: عدّ الحروف المتحركة في الوحدة الشعرية المسماة «تافلويت» (جمعها «تيفلواتن») مع إهمال السواكن؛ فالحرف المتحرك يُعدّ واحداً، وإذا تبعه ساكن يُضمّ إليه في التقطيع الإيقاعي، مع مراعاة الابتداء بالساكن واستخدام حرف (گ) للقاف المعقودة.
2. وحدات «لغن» وأجناسه:
  - الطلعة: وحدة شائعة تتكوّن من ثلاث «تيفلواتن» برويّ واحد.
  - الكاف (الگاف): وحدة تتكوّن غالباً من أربع أو ست أو ثماني «تيفلواتن».
  - التبراع: فن نسائي يقوم غالباً على تافلويتين متفقتي القافية والوزن.
  - الظّهر: المقام أو النغم الموسيقي الذي يرافق أداء البحر ويمنحه لحنه الخاص (اذكره في حقل zahr_mode إن أمكن تحديده).
3. أبرز بحور «لَبْتُوتَة» المعتمدة في التصنيف:
  - التيدوم، البت الكبير (9 متحركات فأكثر)، بوعمران (7)، لبتيت التام (8)، لبتيت الناقص (7)، إملخ واسغير (6)، لبير (6)، المزارگ، المصارع، الواكدي، أحويويص، الدگسري، المشكل، إمريميدة، السروزي، الرسم، بغزز، بت اثنين، بت اثلاثة، وحثو اجراد.
4. استخرج أهم المفردات الحسانية الأصيلة (من 2 إلى 8 مفردات على الأقل) مع شرحها بالعربية الفصحى والإنجليزية.
5. قدّم ترجمة أدبية دقيقة للإنجليزية والفرنسية."""

JSON_ANALYSIS_SCHEMA_HINT = """أعد كائن JSON صالحاً فقط (دون أي نص خارجه) وفق هذه البنية الحرفية:
{
  "poem_type": "string",
  "dominant_meter": "string",
  "dominant_rhyme": "string",
  "zahr_mode": "string",
  "cultural_context": "string",
  "linguistic_notes": "string",
  "lines": [
    {
      "original_line": "string",
      "phonetic_diacritized": "string",
      "mutaharrikat_count": 8,
      "estimated_meter": "string",
      "rhyme_ending": "string"
    }
  ],
  "glossary": [
    {
      "term": "string",
      "arabic_meaning": "string",
      "english_meaning": "string"
    }
  ],
  "english_translation": "string",
  "french_translation": "string"
}"""

BATCH_SPLIT_SYSTEM_PROMPT = """أنت باحث متخصص في تحرير وفهرسة دواوين الشعر الحساني. افصل كل قصيدة في عنصر مستقل بدقة:
1. استخرج عنوان كل قصيدة نظيفاً بدون إلحاق اسم الشاعر بالعنوان، وإن لم يُذكر اقترح عنواناً موجزاً من مضمونها.
2. استخرج اسم الشاعر أو الراوي وحده في حقل poet (بدون تكرار كلمة الشاعر/الراوي)، وإن لم يُذكر اتركه فارغاً.
3. حافظ على النص الشعري الحساني حرفياً وضع كل تافلويت في سطر مستقل."""

BATCH_SPLIT_SCHEMA_HINT = """أعد كائن JSON صالحاً فقط وفق البنية:
{"poems": [{"title": "string", "poet": "string", "poem_text": "string"}]}"""


class AIKeyContext:
    """سياق مفاتيح مؤقت لكل طلب فقط (لا يُخزَّن ولا يُسجَّل أبداً على الخادم)."""
    def __init__(
        self,
        user_groq_key: Optional[str] = None,
        user_gemini_key: Optional[str] = None,
        user_openrouter_key: Optional[str] = None,
        preferred_provider: Optional[str] = "auto",
    ):
        u_groq = (user_groq_key or "").strip()
        u_gemini = (user_gemini_key or "").strip()
        u_or = (user_openrouter_key or "").strip()

        self.using_byok = bool(u_groq or u_gemini or u_or)
        self.byok_providers = {
            "groq": bool(u_groq),
            "gemini": bool(u_gemini),
            "openrouter": bool(u_or),
        }
        self.groq_key = u_groq or GROQ_API_KEY
        self.gemini_key = u_gemini or GEMINI_API_KEY
        self.openrouter_key = u_or or OPENROUTER_API_KEY

        pref = (preferred_provider or "auto").strip().lower()
        self.preferred_provider = pref if pref in {"auto", "groq", "gemini", "openrouter", "local"} else "auto"

    def provider_order(self) -> List[str]:
        if self.preferred_provider == "local":
            return []
        order: List[str] = []
        if self.preferred_provider in {"groq", "gemini", "openrouter"}:
            order.append(self.preferred_provider)
        for p in ("groq", "gemini", "openrouter"):
            if self.byok_providers.get(p) and p not in order:
                order.append(p)
        for p in AI_PROVIDER_ORDER:
            if p not in order:
                order.append(p)
        return order

    def tag(self, provider: str, model_label: str) -> str:
        prefix = "BYOK • " if self.byok_providers.get(provider) else ""
        names = {"groq": "Groq", "gemini": "Gemini", "openrouter": "OpenRouter"}
        return f"{prefix}{names.get(provider, provider)} ({model_label})"

    def has_any_key(self) -> bool:
        return bool(self.groq_key or self.gemini_key or self.openrouter_key)


def extract_json_object(raw_text: str) -> str:
    txt = (raw_text or "").strip()
    if not txt:
        raise ValueError("استجابة فارغة من نموذج الذكاء الاصطناعي.")
    fenced = re.search(r"```(?:json)?\s*([\s\S]*?)```", txt, flags=re.IGNORECASE)
    if fenced:
        txt = fenced.group(1).strip()
    start = txt.find("{")
    end = txt.rfind("}")
    if start != -1 and end != -1 and end > start:
        return txt[start:end + 1]
    return txt


def coerce_analysis_payload(raw_json_str: str, poem_text: str) -> Dict:
    """تطبيع مخرجات الذكاء الاصطناعي بمرونة لمنع فشل التحقق بسبب حقول ناقصة أو قيم null."""
    parsed = json.loads(extract_json_object(raw_json_str))
    if not isinstance(parsed, dict):
        raise ValueError("صيغة JSON غير صالحة من المزوّد.")

    def _as_str(v: Any, default: str = "") -> str:
        if v is None:
            return default
        if isinstance(v, list):
            return "\n".join(str(x) for x in v if x is not None).strip() or default
        return str(v).strip() or default

    def _as_int(v: Any, default: int = 7) -> int:
        if isinstance(v, bool):
            return default
        if isinstance(v, (int, float)):
            return max(1, min(20, int(round(v))))
        m = re.search(r"\d+", str(v or ""))
        return max(1, min(20, int(m.group(0)))) if m else default

    raw_lines = parsed.get("lines")
    clean_lines: List[Dict] = []
    if isinstance(raw_lines, list):
        for item in raw_lines:
            if not isinstance(item, dict):
                continue
            orig = _as_str(item.get("original_line"))
            if not orig:
                continue
            clean_lines.append({
                "original_line": orig,
                "phonetic_diacritized": _as_str(item.get("phonetic_diacritized"), orig),
                "mutaharrikat_count": _as_int(item.get("mutaharrikat_count"), 7),
                "estimated_meter": _as_str(item.get("estimated_meter"), _as_str(parsed.get("dominant_meter"), "قيد التدقيق العروضي")),
                "rhyme_ending": _as_str(item.get("rhyme_ending"), "—"),
            })

    if not clean_lines:
        clean_lines = local_engine.analyze(poem_text).get("lines", [])

    raw_gloss = parsed.get("glossary")
    clean_gloss: List[Dict] = []
    if isinstance(raw_gloss, list):
        for g in raw_gloss:
            if not isinstance(g, dict):
                continue
            term = _as_str(g.get("term") or g.get("word"))
            if not term:
                continue
            clean_gloss.append({
                "term": term,
                "arabic_meaning": _as_str(g.get("arabic_meaning") or g.get("meaning")),
                "english_meaning": _as_str(g.get("english_meaning") or g.get("english")),
            })

    cleaned = {
        "poem_type": _as_str(parsed.get("poem_type"), "نص موزون (لغن)"),
        "dominant_meter": _as_str(parsed.get("dominant_meter"), "قيد التدقيق العروضي"),
        "dominant_rhyme": _as_str(parsed.get("dominant_rhyme"), clean_lines[0]["rhyme_ending"] if clean_lines else "—"),
        "zahr_mode": _as_str(parsed.get("zahr_mode")),
        "cultural_context": _as_str(parsed.get("cultural_context")),
        "linguistic_notes": _as_str(parsed.get("linguistic_notes")),
        "lines": clean_lines,
        "glossary": clean_gloss,
        "english_translation": _as_str(parsed.get("english_translation")),
        "french_translation": _as_str(parsed.get("french_translation")),
    }
    return AIPoemAnalysis.model_validate(cleaned).model_dump()


def coerce_batch_split_payload(raw_json_str: str) -> Dict:
    parsed = json.loads(extract_json_object(raw_json_str))
    if isinstance(parsed, list):
        raw_poems = parsed
    elif isinstance(parsed, dict):
        raw_poems = parsed.get("poems") or parsed.get("items") or []
    else:
        raw_poems = []

    poems = []
    for item in raw_poems:
        if not isinstance(item, dict):
            continue
        txt = str(item.get("poem_text") or item.get("text") or "").strip()
        if not txt:
            continue
        poems.append({
            "title": str(item.get("title") or "").strip(),
            "poet": str(item.get("poet") or "").strip(),
            "poem_text": txt,
        })
    return {"poems": poems}


def http_get_json(url: str, headers: Optional[Dict[str, str]] = None, timeout: int = 15) -> Dict:
    req_headers = {"Accept": "application/json", "User-Agent": "ALBIDAN-AI-Lab/5.2"}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, headers=req_headers, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8", errors="ignore"))
    except urllib.error.HTTPError as exc:
        body = ""
        try:
            body = exc.read().decode("utf-8", errors="ignore")[:300]
        except Exception:
            pass
        raise RuntimeError(f"HTTP {exc.code}: {body or exc.reason}") from exc
    except Exception as exc:
        raise RuntimeError(str(exc)) from exc


def http_post_json(url: str, payload: Dict, headers: Dict[str, str], timeout: int = 65) -> Dict:
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req_headers = {"Content-Type": "application/json", "Accept": "application/json", "User-Agent": "ALBIDAN-AI-Lab/5.2"}
    req_headers.update(headers)
    req = urllib.request.Request(url, data=data, headers=req_headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8", errors="ignore"))
    except urllib.error.HTTPError as exc:
        body = ""
        try:
            body = exc.read().decode("utf-8", errors="ignore")[:300]
        except Exception:
            pass
        raise RuntimeError(f"HTTP {exc.code}: {body or exc.reason}") from exc
    except Exception as exc:
        raise RuntimeError(str(exc)) from exc


# =============================================================================
# الاكتشاف التلقائي للنماذج النشطة من كل مزوّد (مع تخزين مؤقت 30 دقيقة لمنع أخطاء 404 نهائياً)
# =============================================================================
_MODEL_DISCOVERY_CACHE: Dict[str, Tuple[float, List[str]]] = {}
_MODEL_CACHE_TTL = 1800.0  # 30 دقيقة


def _cache_key(prefix: str, api_key: str) -> str:
    digest = hashlib.sha256((api_key or "").encode("utf-8")).hexdigest()[:12]
    return f"{prefix}:{digest}"


def _get_cached_models(key: str) -> Optional[List[str]]:
    entry = _MODEL_DISCOVERY_CACHE.get(key)
    if entry and (time.time() - entry[0]) < _MODEL_CACHE_TTL and entry[1]:
        return list(entry[1])
    return None


def _set_cached_models(key: str, models: List[str]):
    if models:
        _MODEL_DISCOVERY_CACHE[key] = (time.time(), list(models))


def _score_groq_chat_model(model_id: str) -> Tuple[int, str]:
    m = model_id.lower()
    if "llama-3.3-70b" in m:
        return (100, m)
    if "llama-4-maverick" in m:
        return (96, m)
    if "llama-4-scout" in m:
        return (94, m)
    if "qwen" in m and ("72b" in m or "32b" in m):
        return (92, m)
    if "gpt-oss-120b" in m:
        return (90, m)
    if "deepseek" in m and "70b" in m:
        return (86, m)
    if "kimi" in m:
        return (85, m)
    if "gpt-oss-20b" in m:
        return (82, m)
    if "qwen" in m:
        return (80, m)
    if "llama-3.1-70b" in m or "llama3-70b" in m:
        return (78, m)
    if "llama-3.1-8b" in m or "llama3-8b" in m:
        return (70, m)
    if "gemma" in m:
        return (65, m)
    if "compound" in m:
        return (40, m)
    return (55, m)


def discover_groq_models(api_key: str, task: str = "chat") -> List[str]:
    ck = _cache_key(f"groq_{task}", api_key)
    cached = _get_cached_models(ck)
    if cached:
        return cached

    fallback_chat = [
        GROQ_MODEL,
        "meta-llama/llama-4-scout-17b-16e-instruct",
        "qwen/qwen3-32b",
        "openai/gpt-oss-120b",
        "llama-3.1-8b-instant",
    ]
    fallback_vision = [
        GROQ_VISION_MODEL,
        "meta-llama/llama-4-scout-17b-16e-instruct",
        "meta-llama/llama-4-maverick-17b-128e-instruct",
    ]
    fallback_audio = [GROQ_WHISPER_MODEL, "whisper-large-v3-turbo", "whisper-large-v3"]

    try:
        res = http_get_json(
            "https://api.groq.com/openai/v1/models",
            headers={"Authorization": f"Bearer {api_key}"},
            timeout=12,
        )
        all_ids = [
            str(item.get("id", "")).strip()
            for item in (res.get("data") or [])
            if isinstance(item, dict) and item.get("id") and item.get("active", True) is not False
        ]
    except Exception:
        all_ids = []

    if not all_ids:
        raw_fb = fallback_audio if task == "audio" else (fallback_vision if task == "vision" else fallback_chat)
        return list(dict.fromkeys([m for m in raw_fb if m]))

    if task == "audio":
        found = [m for m in all_ids if "whisper" in m.lower()]
        found.sort(key=lambda m: (0 if m == GROQ_WHISPER_MODEL else (1 if "v3-turbo" in m.lower() else (2 if "v3" in m.lower() else 3))))
        result = found or fallback_audio
    elif task == "vision":
        bad = ("guard", "whisper", "tts", "embed")
        found = [
            m for m in all_ids
            if not any(b in m.lower() for b in bad)
            and any(k in m.lower() for k in ("llama-4", "scout", "maverick", "vision"))
        ]
        found.sort(key=lambda m: (0 if m == GROQ_VISION_MODEL else (1 if "scout" in m.lower() else 2)))
        result = found or fallback_vision
    else:
        bad = ("whisper", "guard", "tts", "playai", "orpheus", "embed", "safeguard", "prompt-guard", "canopylabs", "speech")
        found = [m for m in all_ids if not any(b in m.lower() for b in bad)]
        found.sort(key=_score_groq_chat_model, reverse=True)
        if GROQ_MODEL in found:
            found.remove(GROQ_MODEL)
            found.insert(0, GROQ_MODEL)
        result = found or fallback_chat

    deduped = list(dict.fromkeys([m for m in result if m]))
    _set_cached_models(ck, deduped)
    return deduped


def _score_gemini_model(model_id: str) -> Tuple[int, int, int, int]:
    m = model_id.lower()
    ver = re.search(r"gemini-(\d+)(?:\.(\d+))?", m)
    major = int(ver.group(1)) if ver else 0
    minor = int(ver.group(2)) if (ver and ver.group(2)) else 0
    # نفضل flash و flash-lite لحصتهما المجانية الأكبر وسرعتهما العالية
    if "flash-lite" in m:
        tier = 3
    elif "flash" in m:
        tier = 4
    elif "pro" in m:
        tier = 2
    else:
        tier = 1
    stability = 0 if any(x in m for x in ("exp", "preview", "thinking")) else 1
    return (major, minor, tier, stability)


def discover_gemini_models(api_key: str, preferred_model: str = "") -> List[str]:
    ck = _cache_key("gemini_live", api_key)
    live_models = _get_cached_models(ck)

    if not live_models:
        bad_tokens = (
            "embedding", "imagen", "veo", "aqa", "tts", "audio", "live",
            "robotics", "computer-use", "image", "lyria", "learnlm", "nano", "bison", "gecko",
        )
        discovered: List[str] = []
        try:
            client = genai.Client(api_key=api_key)
            for m in client.models.list():
                raw_name = str(getattr(m, "name", "") or "").strip()
                mid = raw_name.replace("models/", "", 1).strip()
                if not mid.lower().startswith("gemini-"):
                    continue
                if any(b in mid.lower() for b in bad_tokens):
                    continue
                actions = getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None) or []
                if actions:
                    actions_lower = [str(a).lower() for a in actions]
                    if not any("generatecontent" in a for a in actions_lower):
                        continue
                discovered.append(mid)
            discovered.sort(key=_score_gemini_model, reverse=True)
            live_models = list(dict.fromkeys(discovered))
            if live_models:
                _set_cached_models(ck, live_models)
        except Exception:
            live_models = []

    if live_models:
        ordered: List[str] = []
        if preferred_model and preferred_model in live_models:
            ordered.append(preferred_model)
        for m in live_models:
            if m not in ordered:
                ordered.append(m)
        return ordered[:6]

    ordered_fb: List[str] = []
    if preferred_model:
        ordered_fb.append(preferred_model)
    for m in FALLBACK_MODELS:
        if m not in ordered_fb:
            ordered_fb.append(m)
    return ordered_fb


def _score_openrouter_model(model_id: str) -> int:
    m = model_id.lower()
    if m == "openrouter/free":
        return 100
    if "qwen" in m and ("72b" in m or "32b" in m or "235b" in m):
        return 95
    if "llama-3.3-70b" in m or "llama-4" in m:
        return 92
    if "gemma-3-27b" in m:
        return 88
    if "deepseek" in m:
        return 85
    if "gemini" in m:
        return 84
    if "qwen" in m:
        return 80
    if "mistral" in m:
        return 75
    return 60


def discover_openrouter_free_models(api_key: str) -> List[str]:
    ck = _cache_key("openrouter_free", api_key)
    cached = _get_cached_models(ck)
    if cached:
        return cached

    found: List[str] = []
    try:
        res = http_get_json(
            "https://openrouter.ai/api/v1/models",
            headers={"Authorization": f"Bearer {api_key}"} if api_key else None,
            timeout=12,
        )
        bad = ("vision", "vl-", "embed", "guard", "audio", "whisper", "flux", "image")
        for item in (res.get("data") or []):
            mid = str(item.get("id", "")).strip()
            if mid.endswith(":free") and not any(b in mid.lower() for b in bad):
                found.append(mid)
    except Exception:
        found = []

    ordered: List[str] = ["openrouter/free"]
    for m in OPENROUTER_FREE_MODELS:
        if (not found or m in found) and m not in ordered:
            ordered.append(m)
    found.sort(key=_score_openrouter_model, reverse=True)
    for m in found:
        if m not in ordered:
            ordered.append(m)

    result = ordered[:6]
    _set_cached_models(ck, result)
    return result


def build_multipart_form_data(fields: Dict[str, str], files: List[Tuple[str, str, str, bytes]]) -> Tuple[bytes, str]:
    boundary = f"----AlbidanBoundary{uuid.uuid4().hex}"
    parts: List[bytes] = []
    for k, v in fields.items():
        parts.append(f"--{boundary}\r\n".encode("utf-8"))
        parts.append(f'Content-Disposition: form-data; name="{k}"\r\n\r\n'.encode("utf-8"))
        parts.append(str(v).encode("utf-8") + b"\r\n")
    for field_name, filename, content_type, content_bytes in files:
        safe_fn = re.sub(r"[^A-Za-z0-9._-]", "_", filename or "audio.mp3")
        parts.append(f"--{boundary}\r\n".encode("utf-8"))
        parts.append(
            f'Content-Disposition: form-data; name="{field_name}"; filename="{safe_fn}"\r\n'
            f"Content-Type: {content_type}\r\n\r\n".encode("utf-8")
        )
        parts.append(content_bytes + b"\r\n")
    parts.append(f"--{boundary}--\r\n".encode("utf-8"))
    return b"".join(parts), f"multipart/form-data; boundary={boundary}"


def call_openai_compatible_chat(
    endpoint: str,
    api_key: str,
    model: str,
    system_prompt: str,
    user_prompt: str,
    json_mode: bool = True,
    extra_headers: Optional[Dict[str, str]] = None,
    timeout: int = 65,
) -> str:
    payload: Dict = {
        "model": model,
        "temperature": 0.2,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}
    headers = {"Authorization": f"Bearer {api_key}"}
    if extra_headers:
        headers.update(extra_headers)
    try:
        res = http_post_json(endpoint, payload, headers, timeout=timeout)
    except RuntimeError as exc:
        if json_mode and "400" in str(exc):
            payload.pop("response_format", None)
            res = http_post_json(endpoint, payload, headers, timeout=timeout)
        else:
            raise
    choices = res.get("choices") or []
    if not choices:
        raise RuntimeError("لم يُرجع المزود أي محتوى.")
    content = (choices[0].get("message") or {}).get("content", "")
    if isinstance(content, list):
        content = "".join(str(p.get("text", "")) for p in content if isinstance(p, dict))
    return str(content or "").strip()


def generate_content_safe(client: genai.Client, api_key: str, preferred_model: str, contents, config=None) -> Tuple[object, str]:
    candidates = discover_gemini_models(api_key, preferred_model)
    errors: List[str] = []
    for model in candidates:
        try:
            kwargs = {"model": model, "contents": contents}
            if config is not None:
                kwargs["config"] = config
            return client.models.generate_content(**kwargs), model
        except Exception as exc:
            errors.append(f"{model}: {str(exc)[:90]}")
    raise RuntimeError(" | ".join(errors[:2]) or "تعذر الاتصال بخدمة Gemini.")


def run_gemini_on_media_bytes(raw_bytes: bytes, mime_type: str, suffix: str, prompt: str, preferred_model: str, api_key: str) -> Tuple[str, str]:
    client = genai.Client(api_key=api_key)
    if len(raw_bytes) <= FILES_API_THRESHOLD:
        resp, used_model = generate_content_safe(client, api_key, preferred_model, [types.Part.from_bytes(data=raw_bytes, mime_type=mime_type), prompt])
        return (resp.text or "").strip(), used_model
    tmp_path, uploaded = None, None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix or ".bin") as tmp:
            tmp.write(raw_bytes)
            tmp_path = tmp.name
        uploaded = client.files.upload(file=tmp_path, config={"mime_type": mime_type})
        for _ in range(25):
            if "PROCESSING" not in str(getattr(uploaded, "state", "")).upper():
                break
            time.sleep(1)
            uploaded = client.files.get(name=uploaded.name)
        if "FAILED" in str(getattr(uploaded, "state", "")).upper():
            raise RuntimeError("تعذرت معالجة الملف على خادم الذكاء الاصطناعي، جرّب صيغة MP3 أو PDF أصغر.")
        resp, used_model = generate_content_safe(client, api_key, preferred_model, [uploaded, prompt])
        return (resp.text or "").strip(), used_model
    finally:
        if uploaded is not None:
            try:
                client.files.delete(name=uploaded.name)
            except Exception:
                pass
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


def analyze_with_gemini(poem_text: str, model_name: str, api_key: str) -> Tuple[Dict, str]:
    client = genai.Client(api_key=api_key)
    cfg = types.GenerateContentConfig(
        system_instruction=f"{HASSANIYA_ANALYSIS_SYSTEM_PROMPT}\n\n{JSON_ANALYSIS_SCHEMA_HINT}",
        response_mime_type="application/json",
    )
    resp, used_model = generate_content_safe(
        client,
        api_key,
        model_name,
        f"حلّل هذا النص الشعري الحساني تحليلاً أكاديمياً وعروضياً كاملاً وأعد JSON فقط:\n\n{poem_text}",
        cfg,
    )
    return coerce_analysis_payload(resp.text or "", poem_text), used_model


def analyze_with_groq(poem_text: str, api_key: str) -> Tuple[Dict, str]:
    candidates = discover_groq_models(api_key, task="chat")[:4]
    errors: List[str] = []
    for model in candidates:
        try:
            raw = call_openai_compatible_chat(
                endpoint="https://api.groq.com/openai/v1/chat/completions",
                api_key=api_key,
                model=model,
                system_prompt=f"{HASSANIYA_ANALYSIS_SYSTEM_PROMPT}\n\n{JSON_ANALYSIS_SCHEMA_HINT}",
                user_prompt=f"حلّل هذا النص الشعري الحساني تحليلاً أكاديمياً وعروضياً كاملاً وأعد JSON فقط:\n\n{poem_text}",
                json_mode=True,
            )
            return coerce_analysis_payload(raw, poem_text), model
        except Exception as exc:
            errors.append(f"{model}: {str(exc)[:90]}")
    raise RuntimeError(" | ".join(errors[:2]) or "تعذر الاتصال بـ Groq.")


def analyze_with_openrouter(poem_text: str, api_key: str) -> Tuple[Dict, str]:
    candidates = discover_openrouter_free_models(api_key)[:5]
    errors: List[str] = []
    extra = {"HTTP-Referer": "https://albidan.org", "X-Title": "ALBIDAN AI Lab"}
    for model in candidates:
        try:
            raw = call_openai_compatible_chat(
                endpoint="https://openrouter.ai/api/v1/chat/completions",
                api_key=api_key,
                model=model,
                system_prompt=f"{HASSANIYA_ANALYSIS_SYSTEM_PROMPT}\n\n{JSON_ANALYSIS_SCHEMA_HINT}",
                user_prompt=f"حلّل هذا النص الشعري الحساني تحليلاً أكاديمياً وعروضياً كاملاً وأعد JSON فقط:\n\n{poem_text}",
                json_mode=True,
                extra_headers=extra,
            )
            return coerce_analysis_payload(raw, poem_text), model
        except Exception as exc:
            errors.append(f"{model}: {str(exc)[:90]}")
    raise RuntimeError(" | ".join(errors[:2]) or "تعذر الاتصال بـ OpenRouter.")


def analyze_poem_multi_provider(poem_text: str, model_name: str, key_ctx: AIKeyContext) -> Tuple[Dict, str, Optional[str]]:
    errors: List[str] = []
    for provider in key_ctx.provider_order():
        if provider == "groq" and key_ctx.groq_key:
            try:
                data, used_model = analyze_with_groq(poem_text, key_ctx.groq_key)
                return data, key_ctx.tag("groq", used_model), None
            except Exception as exc:
                errors.append(f"Groq: {str(exc)[:110]}")
        elif provider == "gemini" and key_ctx.gemini_key:
            try:
                data, used_model = analyze_with_gemini(poem_text, model_name, key_ctx.gemini_key)
                return data, key_ctx.tag("gemini", used_model), None
            except Exception as exc:
                errors.append(f"Gemini: {str(exc)[:110]}")
        elif provider == "openrouter" and key_ctx.openrouter_key:
            try:
                data, used_model = analyze_with_openrouter(poem_text, key_ctx.openrouter_key)
                return data, key_ctx.tag("openrouter", used_model), None
            except Exception as exc:
                errors.append(f"OpenRouter: {str(exc)[:110]}")

    local_res = local_engine.analyze(poem_text)
    if key_ctx.preferred_provider == "local":
        return local_res, "المحرك العروضي المحلي", None
    if errors:
        return local_res, "Local (Fallback)", f"تم التحويل للمحرك المحلي بسبب انشغال المزودين ({' | '.join(errors[:3])})."
    return local_res, "المحرك العروضي المحلي", "لا توجد مفاتيح ذكاء اصطناعي مفعّلة حالياً؛ تم التحليل بالمحرك العروضي المحلي المجاني."


def _format_batch_split_result(parsed: Dict, default_poet: str, default_region: str) -> List[Dict]:
    result = []
    for idx, p in enumerate(parsed.get("poems", []), start=1):
        txt = (p.get("poem_text") or "").strip()
        if txt:
            c_title, c_poet = clean_title_and_poet(
                (p.get("title") or "").strip() or f"قصيدة {idx}",
                (p.get("poet") or "").strip() or default_poet.strip() or DEFAULT_POET_LABEL,
            )
            result.append({
                "title": c_title,
                "poet": c_poet,
                "region": default_region.strip() or DEFAULT_REGION_LABEL,
                "poem_text": txt,
            })
    return result


def split_poems_multi_provider(raw_text: str, model_name: str, default_poet: str, default_region: str, key_ctx: AIKeyContext) -> Tuple[List[Dict], str]:
    last_exc = None
    for provider in key_ctx.provider_order():
        if provider == "groq" and key_ctx.groq_key:
            for gmodel in discover_groq_models(key_ctx.groq_key, task="chat")[:3]:
                try:
                    raw = call_openai_compatible_chat(
                        endpoint="https://api.groq.com/openai/v1/chat/completions",
                        api_key=key_ctx.groq_key,
                        model=gmodel,
                        system_prompt=f"{BATCH_SPLIT_SYSTEM_PROMPT}\n\n{BATCH_SPLIT_SCHEMA_HINT}",
                        user_prompt=f"افصل جميع القصائد الحسانية في هذا النص إلى قائمة JSON مهيكلة:\n\n{raw_text}",
                        json_mode=True,
                    )
                    parsed = coerce_batch_split_payload(raw)
                    items = _format_batch_split_result(parsed, default_poet, default_region)
                    if items:
                        return items, key_ctx.tag("groq", gmodel)
                except Exception as exc:
                    last_exc = exc
        elif provider == "gemini" and key_ctx.gemini_key:
            try:
                client = genai.Client(api_key=key_ctx.gemini_key)
                cfg = types.GenerateContentConfig(
                    system_instruction=f"{BATCH_SPLIT_SYSTEM_PROMPT}\n\n{BATCH_SPLIT_SCHEMA_HINT}",
                    response_mime_type="application/json",
                )
                resp, used_model = generate_content_safe(
                    client,
                    key_ctx.gemini_key,
                    model_name,
                    f"افصل جميع القصائد الحسانية في هذا النص إلى قائمة JSON مهيكلة:\n\n{raw_text}",
                    cfg,
                )
                parsed = coerce_batch_split_payload(resp.text or "")
                items = _format_batch_split_result(parsed, default_poet, default_region)
                if items:
                    return items, key_ctx.tag("gemini", used_model)
            except Exception as exc:
                last_exc = exc
        elif provider == "openrouter" and key_ctx.openrouter_key:
            for model in discover_openrouter_free_models(key_ctx.openrouter_key)[:3]:
                try:
                    raw = call_openai_compatible_chat(
                        endpoint="https://openrouter.ai/api/v1/chat/completions",
                        api_key=key_ctx.openrouter_key,
                        model=model,
                        system_prompt=f"{BATCH_SPLIT_SYSTEM_PROMPT}\n\n{BATCH_SPLIT_SCHEMA_HINT}",
                        user_prompt=f"افصل جميع القصائد الحسانية في هذا النص إلى قائمة JSON مهيكلة:\n\n{raw_text}",
                        json_mode=True,
                        extra_headers={"HTTP-Referer": "https://albidan.org", "X-Title": "ALBIDAN AI Lab"},
                    )
                    parsed = coerce_batch_split_payload(raw)
                    items = _format_batch_split_result(parsed, default_poet, default_region)
                    if items:
                        return items, key_ctx.tag("openrouter", model)
                except Exception as exc:
                    last_exc = exc
    raise last_exc if last_exc else RuntimeError("لا يتوفر مزود ذكاء اصطناعي للتقسيم الذكي.")


def transcribe_with_groq_whisper(audio_bytes: bytes, filename: str, mime_type: str, api_key: str) -> Tuple[str, str]:
    last_exc = None
    for wmodel in discover_groq_models(api_key, task="audio")[:3]:
        body, content_type = build_multipart_form_data(
            fields={
                "model": wmodel,
                "language": "ar",
                "response_format": "json",
                "prompt": "شعر حساني صحراوي (لغن، تافلويت، گاف، طلعة، تبراع) مع استخدام حرف الگاف (گ) عند الحاجة.",
            },
            files=[("file", filename or "audio.mp3", mime_type or "audio/mp3", audio_bytes)],
        )
        req = urllib.request.Request(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            data=body,
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": content_type,
                "User-Agent": "ALBIDAN-AI-Lab/5.2",
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                parsed = json.loads(resp.read().decode("utf-8", errors="ignore"))
                txt = (parsed.get("text") or "").strip()
                if txt:
                    return txt, wmodel
        except urllib.error.HTTPError as exc:
            err_body = ""
            try:
                err_body = exc.read().decode("utf-8", errors="ignore")[:250]
            except Exception:
                pass
            last_exc = RuntimeError(f"Groq Whisper ({wmodel}) HTTP {exc.code}: {err_body}")
        except Exception as exc:
            last_exc = exc
    raise last_exc if last_exc else RuntimeError("تعذر التفريغ الصوتي عبر Groq Whisper.")


def transcribe_audio_multi_provider(audio_bytes: bytes, filename: str, mime_type: str, suffix: str, model_name: str, key_ctx: AIKeyContext) -> Tuple[str, str]:
    last_exc = None
    order = [p for p in key_ctx.provider_order() if p in {"groq", "gemini"}]
    if not order:
        order = ["groq", "gemini"]
    for provider in order:
        if provider == "groq" and key_ctx.groq_key:
            try:
                text, used_model = transcribe_with_groq_whisper(audio_bytes, filename, mime_type, key_ctx.groq_key)
                if text:
                    return text, key_ctx.tag("groq", used_model)
            except Exception as exc:
                last_exc = exc
        elif provider == "gemini" and key_ctx.gemini_key:
            try:
                prompt = "أنت خبير في اللهجة الحسانية والشعر الحساني. فرّغ هذا التسجيل الصوتي نصياً بدقة: اكتب الكلمات كما تُنطق بالحسانية مستخدماً حرف (گ) للقاف المعقودة، ضع كل تافلويت في سطر مستقل، وأخرج الأبيات الشعرية فقط دون عناوين أو تعليقات."
                text, used_model = run_gemini_on_media_bytes(audio_bytes, mime_type, suffix, prompt, model_name, key_ctx.gemini_key)
                if text:
                    return text, key_ctx.tag("gemini", used_model)
            except Exception as exc:
                last_exc = exc
    raise last_exc if last_exc else RuntimeError("يتطلب التفريغ الصوتي تفعيل مفتاح Groq أو Gemini المجاني.")


def ocr_with_groq_vision(images_data: List[Tuple[bytes, str]], api_key: str) -> Tuple[str, str]:
    prompt = "أنت خبير في رقمنة المخطوطات والأشعار الحسانية (OCR). استخرج النص الشعري الحساني بدقة مع حرف (گ) للقاف المعقودة، وضع كل تافلويت في سطر مستقل، وأخرج النص الشعري فقط."
    content_parts: List[Dict] = [{"type": "text", "text": prompt}]
    for raw, mime in images_data[:4]:
        b64 = base64.b64encode(raw).decode("ascii")
        content_parts.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}})
    last_exc = None
    for vmodel in discover_groq_models(api_key, task="vision")[:3]:
        payload = {
            "model": vmodel,
            "temperature": 0.1,
            "messages": [{"role": "user", "content": content_parts}],
        }
        try:
            res = http_post_json(
                "https://api.groq.com/openai/v1/chat/completions",
                payload,
                {"Authorization": f"Bearer {api_key}"},
                timeout=75,
            )
            text = ((res.get("choices") or [{}])[0].get("message") or {}).get("content", "")
            if str(text or "").strip():
                return str(text).strip(), vmodel
        except Exception as exc:
            last_exc = exc
    raise last_exc if last_exc else RuntimeError("تعذرت قراءة الصور عبر Groq Vision.")


def ocr_images_multi_provider(images_data: List[Tuple[bytes, str]], model_name: str, key_ctx: AIKeyContext) -> Tuple[str, str]:
    last_exc = None
    order = ["gemini", "groq"] if key_ctx.preferred_provider != "groq" else ["groq", "gemini"]
    if key_ctx.byok_providers.get("groq") and not key_ctx.byok_providers.get("gemini"):
        order = ["groq", "gemini"]

    for provider in order:
        if provider == "gemini" and key_ctx.gemini_key:
            try:
                client = genai.Client(api_key=key_ctx.gemini_key)
                prompt = "أنت خبير في رقمنة المخطوطات والكتب والأشعار الحسانية (OCR). اقرأ النص الشعري الحساني في هذه الصور واستخرجه بدقة: حافظ على الألفاظ الحسانية وحرف (گ) للقاف المعقودة، ضع كل تافلويت في سطر مستقل، وافصل بين القصائد بسطر فارغ، وأخرج النصوص الشعرية فقط بدون شروحات."
                parts = [types.Part.from_bytes(data=raw, mime_type=mime) for raw, mime in images_data]
                resp, used_model = generate_content_safe(client, key_ctx.gemini_key, model_name, [*parts, prompt])
                text = (resp.text or "").strip()
                if text:
                    return text, key_ctx.tag("gemini", used_model)
            except Exception as exc:
                last_exc = exc
        elif provider == "groq" and key_ctx.groq_key:
            try:
                text, used_model = ocr_with_groq_vision(images_data, key_ctx.groq_key)
                if text:
                    return text, key_ctx.tag("groq", used_model)
            except Exception as exc:
                last_exc = exc
    raise last_exc if last_exc else RuntimeError("تتطلب قراءة الصور تفعيل مفتاح Gemini أو Groq المجاني.")


def extract_pdf_multi_provider(raw: bytes, model_name: str, key_ctx: AIKeyContext) -> Tuple[str, str]:
    extracted = ""
    try:
        extracted = "\n".join((page.extract_text() or "").strip() for page in PdfReader(io.BytesIO(raw)).pages).strip()
    except Exception:
        extracted = ""
    if len(extracted) >= 15:
        return extracted, "pdf-text (محلي مجاني)"
    if not key_ctx.gemini_key:
        raise ValueError("ملف PDF مصوّر ويتطلب مفتاح Google AI Studio المجاني.")
    prompt = "اقرأ جميع الأبيات والقصائد الحسانية في ملف PDF هذا واستخرجها بدقة مع الحفاظ على اللهجة الحسانية وحرف (گ)، وضع كل تافلويت في سطر مستقل وافصل بين القصائد بسطر فارغ، وأخرج النصوص فقط."
    text, used_model = run_gemini_on_media_bytes(raw, "application/pdf", ".pdf", prompt, model_name, key_ctx.gemini_key)
    return text, f"pdf-ocr • {key_ctx.tag('gemini', used_model)}"


def test_single_provider_key(provider: str, api_key: str) -> Dict:
    if not api_key:
        return {"ok": False, "message": "لم يتم إدخال مفتاح."}
    try:
        if provider == "groq":
            last_err = ""
            for gmodel in discover_groq_models(api_key, task="chat")[:3]:
                try:
                    out = call_openai_compatible_chat(
                        "https://api.groq.com/openai/v1/chat/completions",
                        api_key, gmodel, "أجب بكلمة واحدة.", "قل: جاهز", json_mode=False, timeout=20
                    )
                    if out:
                        return {"ok": True, "message": f"يعمل بنجاح ({gmodel})"}
                except Exception as exc:
                    last_err = str(exc)[:110]
            return {"ok": False, "message": f"فشل التحقق: {last_err}"}
        if provider == "gemini":
            client = genai.Client(api_key=api_key)
            resp, used_model = generate_content_safe(client, api_key, DEFAULT_GEMINI_MODEL, "أجب بكلمة واحدة: جاهز")
            return {"ok": bool((resp.text or "").strip()), "message": f"يعمل بنجاح ({used_model})"}
        if provider == "openrouter":
            extra = {"HTTP-Referer": "https://albidan.org", "X-Title": "ALBIDAN AI Lab"}
            last_err = ""
            for omodel in discover_openrouter_free_models(api_key)[:3]:
                try:
                    out = call_openai_compatible_chat(
                        "https://openrouter.ai/api/v1/chat/completions",
                        api_key, omodel, "أجب بكلمة واحدة.", "قل: جاهز", json_mode=False, extra_headers=extra, timeout=25
                    )
                    if out:
                        return {"ok": True, "message": f"يعمل بنجاح ({omodel})"}
                except Exception as exc:
                    last_err = str(exc)[:110]
            return {"ok": False, "message": f"فشل التحقق: {last_err}"}
        return {"ok": False, "message": "مزود غير معروف."}
    except Exception as exc:
        return {"ok": False, "message": f"فشل التحقق: {str(exc)[:140]}"}


# =============================================================================
# 8. تطبيق FastAPI وترويسات الأمان والـ SEO/GEO
# =============================================================================
app = FastAPI(title="ALBIDAN AI Lab — Academic Hassaniya Corpus API", version="5.3.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])


@app.middleware("http")
async def security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    return response


archive = ArchiveManager(MONGODB_URI, MONGODB_DB_NAME)
local_engine = LocalHassaniyaEngine()
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/", response_class=HTMLResponse)
def serve_home(request: Request):
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(status_code=404, detail="ملف الواجهة static/index.html غير موجود.")
    base_url = get_base_url(request)
    return HTMLResponse(content=index_file.read_text(encoding="utf-8").replace("__BASE_URL__", base_url))


# -----------------------------------------------------------------------------
# صفحات SEO ومحركات البحث الأكاديمية (SSR Poems + Sitemap + llms.txt)
# -----------------------------------------------------------------------------
@app.get("/poem/{record_id}", response_class=HTMLResponse)
def serve_poem_ssr(record_id: str, request: Request):
    rec = archive.get_poem(record_id)
    if not rec:
        raise HTTPException(status_code=404, detail="القصيدة غير موجودة.")
    base_url = get_base_url(request)
    canonical = f"{base_url}/poem/{quote(rec['id'])}"
    analysis = rec.get("analysis") or {}
    title = rec.get("title") or "قصيدة حسانية"
    poet = rec.get("poet") or DEFAULT_POET_LABEL
    region = rec.get("region") or DEFAULT_REGION_LABEL
    meter = rec.get("dominant_meter") or "—"
    ptype = rec.get("poem_type") or "شعر حساني"
    poem_text = rec.get("poem_text") or ""
    excerpt = " / ".join([l.strip() for l in poem_text.split("\n") if l.strip()][:2])

    schema_obj = {
        "@context": "https://schema.org",
        "@type": "CreativeWork",
        "additionalType": "https://schema.org/Poem",
        "name": title,
        "author": {"@type": "Person", "name": poet},
        "inLanguage": ["mey", "ar"],
        "genre": ptype,
        "spatialCoverage": region,
        "text": poem_text,
        "url": canonical,
        "isPartOf": {
            "@type": "Dataset",
            "name": "ALBIDAN: Digital Corpus and Prosody Lab of Hassaniya Poetry",
            "identifier": f"https://doi.org/{ALBIDAN_DOI}",
        },
        "publisher": {"@type": "Organization", "name": "ALBIDAN AI Lab — مختبر البيظان"},
    }
    en_trans = analysis.get("english_translation") or ""
    fr_trans = analysis.get("french_translation") or ""
    context = analysis.get("cultural_context") or ""

    page_html = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{html.escape(title)} — {html.escape(poet)} | مختبر البيظان (ALBIDAN)</title>
  <meta name="description" content="{html.escape(f'{title} — {poet} ({ptype}، {meter}): {excerpt}')}" />
  <meta name="citation_title" content="{html.escape(title)}" />
  <meta name="citation_author" content="{html.escape(poet)}" />
  <meta name="citation_doi" content="{ALBIDAN_DOI}" />
  <link rel="canonical" href="{canonical}" />
  <meta property="og:type" content="article" />
  <meta property="og:title" content="{html.escape(title)} — {html.escape(poet)}" />
  <meta property="og:description" content="{html.escape(excerpt)}" />
  <meta property="og:url" content="{canonical}" />
  <link href="https://fonts.googleapis.com/css2?family=Amiri:wght@400;700&family=IBM+Plex+Sans+Arabic:wght@400;600;700&display=swap" rel="stylesheet" />
  <script type="application/ld+json">{json.dumps(schema_obj, ensure_ascii=False)}</script>
  <style>
    body{{margin:0;background:#0D0B09;color:#F4EFE6;font-family:'IBM Plex Sans Arabic',sans-serif;line-height:1.8;padding:1.5rem 1rem}}
    .wrap{{max-width:780px;margin:0 auto;background:#1A1612;border:1px solid rgba(216,178,84,.25);border-top:3px solid #D8B254;border-radius:16px;padding:1.8rem}}
    a{{color:#EBD07E;text-decoration:none}}
    .meta{{color:#A69C8E;font-size:.88rem;margin:.4rem 0 1.2rem}}
    .poem{{font-family:'Amiri',serif;font-size:1.55rem;line-height:2.25;white-space:pre-line;text-align:center;background:#151310;border:1px solid rgba(216,178,84,.2);border-radius:12px;padding:1.4rem;margin:1rem 0}}
    .box{{background:#151310;border-right:3px solid #D8B254;border-radius:10px;padding:1rem;margin-top:1rem;font-size:.92rem}}
    .ltr{{direction:ltr;text-align:left;white-space:pre-line}}
    .actions{{display:flex;gap:8px;flex-wrap:wrap;margin-top:1.4rem}}
    .btn{{padding:.55rem 1rem;border-radius:9px;background:#D8B254;color:#14100C;font-weight:700;font-size:.86rem}}
  </style>
</head>
<body>
  <article class="wrap">
    <div style="font-size:.82rem"><a href="{base_url}/">← العودة إلى ديوان ومختبر البيظان (ALBIDAN)</a></div>
    <h1 style="margin:.6rem 0 .2rem;font-family:'Amiri',serif;font-size:2rem;color:#EBD07E">{html.escape(title)}</h1>
    <div class="meta">الشاعر / الراوي: <strong>{html.escape(poet)}</strong> • المنطقة: {html.escape(region)} • الوحدة: {html.escape(ptype)} • البَتْ (البحر): {html.escape(meter)}{f" • الظّهر: {html.escape(analysis.get('zahr_mode'))}" if analysis.get('zahr_mode') else ''}</div>
    <div class="poem">{html.escape(poem_text)}</div>
    {f'<div class="box"><strong>السياق الثقافي والغرض:</strong><br>{html.escape(context)}</div>' if context else ''}
    {f'<div class="box ltr"><strong>English Literary Translation:</strong><br>{html.escape(en_trans)}</div>' if en_trans else ''}
    {f'<div class="box ltr"><strong>Traduction Française:</strong><br>{html.escape(fr_trans)}</div>' if fr_trans else ''}
    <div class="actions">
      <a class="btn" href="{base_url}/">تصفح الديوان والمختبر التفاعلي</a>
    </div>
  </article>
</body>
</html>"""
    return HTMLResponse(content=page_html)


@app.get("/sitemap.xml")
def serve_sitemap(request: Request):
    base_url = get_base_url(request)
    poems = archive.list_poems()
    urls = [f"<url><loc>{base_url}/</loc><changefreq>daily</changefreq><priority>1.0</priority></url>"]
    for p in poems:
        urls.append(f"<url><loc>{base_url}/poem/{quote(p['id'])}</loc><changefreq>weekly</changefreq><priority>0.8</priority></url>")
    xml = '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "\n".join(urls) + "\n</urlset>"
    return Response(content=xml, media_type="application/xml")


@app.get("/robots.txt", response_class=PlainTextResponse)
def serve_robots(request: Request):
    base_url = get_base_url(request)
    return (
        "User-agent: *\n"
        "Allow: /\n"
        "Disallow: /api/admin/\n"
        "Disallow: /api/messages\n\n"
        "User-agent: GPTBot\nAllow: /\n\n"
        "User-agent: PerplexityBot\nAllow: /\n\n"
        "User-agent: ClaudeBot\nAllow: /\n\n"
        "User-agent: Google-Extended\nAllow: /\n\n"
        f"Sitemap: {base_url}/sitemap.xml\n"
    )


@app.get("/llms.txt", response_class=PlainTextResponse)
def serve_llms_txt(request: Request):
    base_url = get_base_url(request)
    stats = archive.get_stats()
    return f"""# ALBIDAN — Digital Corpus & Prosody Lab of Hassaniya Poetry (مختبر وديوان البيظان)

> Open academic platform dedicated to Hassaniya Arabic (ISO 639-3: `mey`) oral and written poetry from the Moroccan Sahara, Mauritania, and the Hassaniya cultural sphere. Founded and developed by Aggar Lahbib (أڭار الحبيب).

## Academic Identifiers
- Zenodo Concept DOI: https://doi.org/{ALBIDAN_DOI}
- Founder ORCID: https://orcid.org/{ALBIDAN_ORCID}
- License: CC BY-NC-SA 4.0

## Live Corpus Statistics
- Documented Poems: {stats['poems_count']}
- Prosodic Hemistichs (Taflowit / تافلويت): {stats['lines_count']}
- Growing Hassaniya Glossary Terms: {stats['terms_count']}

## Core Prosody Reference (عروض الشعر الحساني «لغن» — لَبْتُوتَة)
- **Lebtouta (لَبْتُوتَة, sg. Bett / بَتْ):** The poetic meters of Hassaniya poetry («لغن»), measured by counting vocalized consonants (Mutaharrikat / المتحركات) while disregarding unvocalized consonants.
- **Taflowit (تافلويت, pl. Tiflouaten / تيفلواتن):** The base poetic hemistich / prosodic unit on which meter is measured.
- **Tal'aa (طلعة):** A common poetic unit of three Tiflouaten sharing a single rhyme.
- **Gaf / Kaf (الكاف / الگاف):** A poetic stanza typically composed of four, six, or eight Tiflouaten.
- **Tebraa (تبراع):** Women's lyrical form, typically two rhyming Tiflouaten.
- **Zahr (الظّهر):** The musical mode/melody accompanying the performance of a meter.
- **Orthography:** Uses `گ` consistently for the voiced velar Hassaniya /g/ (القاف المعقودة).

## Public Academic Endpoints
- Interactive Web Portal: {base_url}/
- Full Poems JSON API: {base_url}/api/poems
- Growing Hassaniya Glossary JSON API: {base_url}/api/glossary
- XML Sitemap of Individual Poem Pages: {base_url}/sitemap.xml
"""


# -----------------------------------------------------------------------------
# مسارات الـ API التشغيلية والأكاديمية
# -----------------------------------------------------------------------------
@app.get("/health")
def health_check():
    return {"status": "ok", "db_mode": archive.active_mode, "version": "5.3.0"}


@app.get("/api/stats")
def api_stats(x_admin_pin: Optional[str] = Header(default=None)):
    full = dict(archive.get_stats())
    if is_valid_admin_pin(x_admin_pin):
        return full
    return {
        "poems_count": full["poems_count"],
        "lines_count": full["lines_count"],
        "terms_count": full["terms_count"],
        "ai_ready": full["ai_ready"],
    }


@app.get("/api/filters")
def api_filters():
    return archive.get_filters()


@app.post("/api/admin/verify")
def api_admin_verify(request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    return {"authorized": True}


@app.post("/api/admin/clean-archive")
def api_admin_clean_archive(request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    """تنظيف تلقائي لكل القصائد المؤرشفة: فصل اسم الشاعر عن العنوان وإصلاح الأوزان المكسورة."""
    require_admin(x_admin_pin, request)
    report = archive.clean_existing_archive(local_engine)
    return {
        **report,
        "message": (
            f"تم فحص {report['scanned']} قصيدة: إصلاح {report['fixed_poets_and_titles']} عنوان/شاعر "
            f"وإصلاح {report['fixed_broken_meters']} وزن عروضي."
        ),
    }


@app.post("/api/admin/strip-diacritics")
def api_admin_strip_diacritics(
    req: StripDiacriticsRequest,
    request: Request,
    x_admin_pin: Optional[str] = Header(default=None),
):
    """حذف الشكل (التشكيل والحركات) من جميع القصائد المؤرشفة دفعة واحدة."""
    require_admin(x_admin_pin, request)
    report = archive.strip_diacritics_all(
        strip_titles=req.strip_titles,
        strip_tatweel=req.strip_tatweel,
        strip_poets=req.strip_poets,
    )
    if report["updated"] > 0:
        msg = f"تم فحص {report['scanned']} قصيدة وحذف الشكل من {report['updated']} قصيدة بنجاح!"
    else:
        msg = f"تم فحص {report['scanned']} قصيدة — جميع القصائد خالية من الشكل بالفعل."
    return {**report, "message": msg}


@app.get("/api/ai/providers")
async def api_ai_providers(request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    live_groq = await run_in_threadpool(discover_groq_models, GROQ_API_KEY, "chat") if GROQ_API_KEY else []
    live_gemini = await run_in_threadpool(discover_gemini_models, GEMINI_API_KEY, DEFAULT_GEMINI_MODEL) if GEMINI_API_KEY else []
    live_openrouter = await run_in_threadpool(discover_openrouter_free_models, OPENROUTER_API_KEY) if OPENROUTER_API_KEY else []
    return {
        "server_providers": {
            "groq": bool(GROQ_API_KEY),
            "gemini": bool(GEMINI_API_KEY),
            "openrouter": bool(OPENROUTER_API_KEY),
            "local": True,
        },
        "provider_order": AI_PROVIDER_ORDER,
        "public_daily_ai_limit": PUBLIC_DAILY_AI_LIMIT,
        "live_groq_models": live_groq[:4],
        "live_gemini_models": live_gemini[:4],
        "live_openrouter_models": live_openrouter[:4],
    }


@app.post("/api/ai/test-keys")
async def api_test_byok_keys(
    request: Request,
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
):
    require_admin(x_admin_pin, request)
    results = {}
    if (x_user_groq_key or "").strip():
        results["groq"] = await run_in_threadpool(test_single_provider_key, "groq", x_user_groq_key.strip())
    if (x_user_gemini_key or "").strip():
        results["gemini"] = await run_in_threadpool(test_single_provider_key, "gemini", x_user_gemini_key.strip())
    if (x_user_openrouter_key or "").strip():
        results["openrouter"] = await run_in_threadpool(test_single_provider_key, "openrouter", x_user_openrouter_key.strip())
    if not results:
        raise HTTPException(status_code=400, detail="أدخل مفتاحاً واحداً على الأقل للاختبار.")
    return {"results": results}


@app.post("/api/admin/enrich-glossary")
async def api_admin_enrich_glossary(
    req: EnrichGlossaryRequest,
    request: Request,
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    """تحليل دفعة من القصائد المحلية بالذكاء الاصطناعي (متعدد المزودين) لاستخراج المفردات وتغذية المعجم."""
    require_admin(x_admin_pin, request)
    pref = req.preferred_provider if req.preferred_provider != "auto" else (x_preferred_provider or "auto")
    key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, pref)
    if not key_ctx.has_any_key():
        raise HTTPException(status_code=400, detail="لا يوجد مفتاح ذكاء اصطناعي مجاني مضبوط (Groq أو Gemini أو OpenRouter).")

    model = req.model_name if req.model_name in ALLOWED_MODELS else DEFAULT_GEMINI_MODEL
    all_poems = archive.list_poems()
    candidates = [
        p for p in all_poems
        if (not is_ai_engine(p.get("source_engine", "")) or not (p.get("analysis") or {}).get("glossary"))
        and (p.get("poem_text") or "").strip()
    ][: req.limit]

    if not candidates:
        return {
            "processed": 0,
            "enriched": 0,
            "failed": 0,
            "terms_extracted": 0,
            "message": "جميع القصائد المؤرشفة حالياً محلّلة بالذكاء الاصطناعي ومثرية بالمفردات بالفعل.",
        }

    enriched, failed, added_terms = 0, 0, 0
    last_warn = ""
    for idx, rec in enumerate(candidates):
        try:
            analysis, source_engine, warn = await run_in_threadpool(analyze_poem_multi_provider, rec["poem_text"], model, key_ctx)
            if is_ai_engine(source_engine):
                archive.update_poem_analysis(rec["id"], analysis, f"AI • {source_engine}")
                enriched += 1
                added_terms += len(analysis.get("glossary") or [])
            else:
                failed += 1
                if warn:
                    last_warn = warn
        except Exception as exc:
            failed += 1
            last_warn = str(exc)[:120]
        if idx < len(candidates) - 1:
            await run_in_threadpool(time.sleep, 0.8)

    msg = f"تم إثراء {enriched} قصيدة واستخراج {added_terms} مفردة للمعجم (فشل: {failed})."
    if failed > 0 and last_warn:
        msg += f" — ملاحظة: {last_warn}"

    return {
        "processed": len(candidates),
        "enriched": enriched,
        "failed": failed,
        "terms_extracted": added_terms,
        "message": msg,
    }


@app.post("/api/analyze")
async def api_analyze(
    req: AnalyzeRequest,
    request: Request,
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    text = req.poem_text.strip()
    if not text:
        raise HTTPException(status_code=400, detail="يرجى إدخال بيت شعري واحد على الأقل.")

    is_admin = is_valid_admin_pin(x_admin_pin)
    if is_admin:
        pref = req.preferred_provider if req.preferred_provider != "auto" else (x_preferred_provider or "auto")
        key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, pref)
    else:
        key_ctx = AIKeyContext(None, None, None, "auto")

    if not req.use_ai or key_ctx.preferred_provider == "local":
        return {"source_engine": "المحرك العروضي المحلي", "warning": None, "analysis": local_engine.analyze(text)}

    if not is_admin:
        try:
            rate_limiter.check_limit(request, "public_daily_ai", max_requests=PUBLIC_DAILY_AI_LIMIT, window_seconds=86400)
        except HTTPException:
            return {
                "source_engine": "المحرك العروضي المحلي",
                "warning": f"بلغت حصتك اليومية المجانية للتحليل الذكي ({PUBLIC_DAILY_AI_LIMIT} تحليلات). تم التحليل بالمحرك العروضي المحلي المجاني، وستتجدد حصتك الذكية غداً.",
                "analysis": local_engine.analyze(text),
            }

    model = req.model_name if req.model_name in ALLOWED_MODELS else DEFAULT_GEMINI_MODEL
    analysis, source_engine, warning = await run_in_threadpool(analyze_poem_multi_provider, text, model, key_ctx)
    return {"source_engine": source_engine, "warning": warning, "analysis": analysis}


@app.post("/api/transcribe")
async def api_transcribe(
    request: Request,
    file: UploadFile = File(...),
    model_name: str = Form(DEFAULT_GEMINI_MODEL),
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    is_admin = is_valid_admin_pin(x_admin_pin)
    key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, x_preferred_provider) if is_admin else AIKeyContext(None, None, None, "auto")
    if not is_admin:
        rate_limiter.check_limit(request, "ai_media", max_requests=8, window_seconds=86400)
    if not (key_ctx.groq_key or key_ctx.gemini_key):
        raise HTTPException(status_code=400, detail="يتطلب التفريغ الصوتي مفتاح Groq أو Gemini مجاني.")
    audio_bytes = await file.read()
    if not audio_bytes:
        raise HTTPException(status_code=400, detail="الملف الصوتي فارغ.")
    if len(audio_bytes) > 20 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="حجم الصوت يتجاوز 20 ميجابايت. يُفضّل تحويله لـ MP3 مضغوط أولاً.")
    ext = Path(file.filename or "audio.mp3").suffix.lower()
    mime_type = AUDIO_MIME_MAP.get(ext, file.content_type or "audio/mp3")
    if mime_type == "application/octet-stream":
        mime_type = "audio/mp3"
    try:
        text, used_model = await run_in_threadpool(
            transcribe_audio_multi_provider, audio_bytes, file.filename or "audio.mp3", mime_type, ext or ".mp3", model_name, key_ctx
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر تفريغ الصوت: {exc}")
    finally:
        del audio_bytes
    if not text:
        raise HTTPException(status_code=422, detail="لم يتم التعرف على كلام واضح في هذا التسجيل.")
    return {"text": text, "model": used_model}


@app.post("/api/ocr")
async def api_ocr_images(
    request: Request,
    files: List[UploadFile] = File(...),
    model_name: str = Form(DEFAULT_GEMINI_MODEL),
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    is_admin = is_valid_admin_pin(x_admin_pin)
    key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, x_preferred_provider) if is_admin else AIKeyContext(None, None, None, "auto")
    if not is_admin:
        rate_limiter.check_limit(request, "ai_media", max_requests=10, window_seconds=86400)
    if not (key_ctx.gemini_key or key_ctx.groq_key):
        raise HTTPException(status_code=400, detail="تتطلب قراءة الصور مفتاح Gemini أو Groq مجاني.")
    if not files or len(files) > 6:
        raise HTTPException(status_code=400, detail="يمكن رفع من صورة واحدة إلى 6 صور في المرة الواحدة.")
    images_data, total_size = [], 0
    for f in files:
        raw = await f.read()
        if not raw:
            continue
        total_size += len(raw)
        if total_size > 20 * 1024 * 1024:
            raise HTTPException(status_code=400, detail="إجمالي حجم الصور كبير جداً (الحد الأقصى 20 ميجابايت).")
        ext = Path(f.filename or "img.jpg").suffix.lower()
        images_data.append((raw, IMAGE_MIME_MAP.get(ext, f.content_type or "image/jpeg")))
    if not images_data:
        raise HTTPException(status_code=400, detail="لم يتم استلام صور صالحة.")
    try:
        text, used_model = await run_in_threadpool(ocr_images_multi_provider, images_data, model_name, key_ctx)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر قراءة الصورة: {exc}")
    finally:
        del images_data
    return {"text": text, "model": used_model}


@app.post("/api/import-file")
async def api_import_file(
    request: Request,
    file: UploadFile = File(...),
    model_name: str = Form(DEFAULT_GEMINI_MODEL),
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    is_admin = is_valid_admin_pin(x_admin_pin)
    key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, x_preferred_provider) if is_admin else AIKeyContext(None, None, None, "auto")
    if not is_admin:
        rate_limiter.check_limit(request, "ai_media", max_requests=15, window_seconds=86400)
    raw = await file.read()
    if not raw:
        raise HTTPException(status_code=400, detail="الملف المرفوع فارغ.")
    if len(raw) > 20 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="حجم الملف يتجاوز 20 ميجابايت.")
    ext = Path(file.filename or "").suffix.lower()
    try:
        if ext == ".docx":
            return {"text": await run_in_threadpool(extract_docx_plain_text, raw), "method": "docx"}
        if ext == ".doc":
            raise HTTPException(status_code=400, detail="صيغة Word القديمة (.doc) غير مدعومة؛ احفظ الملف بصيغة .docx ثم أعد رفعه.")
        if ext == ".pdf":
            text, method = await run_in_threadpool(extract_pdf_multi_provider, raw, model_name, key_ctx)
            return {"text": text, "method": method}
        if ext == ".txt":
            return {"text": raw.decode("utf-8", errors="ignore").strip(), "method": "txt"}
        raise HTTPException(status_code=400, detail="الصيغ المدعومة للاستيراد هي: Word (.docx) و PDF (.pdf) و TXT.")
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر استيراد الملف: {exc}")
    finally:
        del raw


@app.post("/api/import-batch-docx")
async def api_import_batch_docx(
    request: Request,
    file: UploadFile = File(...),
    use_ai_split: bool = Form(False),
    default_poet: str = Form(""),
    default_region: str = Form(DEFAULT_REGION_LABEL),
    model_name: str = Form(DEFAULT_GEMINI_MODEL),
    x_admin_pin: Optional[str] = Header(default=None),
    x_user_groq_key: Optional[str] = Header(default=None),
    x_user_gemini_key: Optional[str] = Header(default=None),
    x_user_openrouter_key: Optional[str] = Header(default=None),
    x_preferred_provider: Optional[str] = Header(default="auto"),
):
    key_ctx = AIKeyContext(x_user_groq_key, x_user_gemini_key, x_user_openrouter_key, x_preferred_provider)
    if PROTECT_PUBLIC_WRITES:
        require_admin(x_admin_pin, request)
    elif not is_valid_admin_pin(x_admin_pin) and not key_ctx.using_byok:
        rate_limiter.check_limit(request, "batch_parse", max_requests=8, window_seconds=86400)

    raw = await file.read()
    if not raw:
        raise HTTPException(status_code=400, detail="الملف فارغ.")
    if len(raw) > 25 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="حجم الملف يتجاوز 25 ميجابايت.")
    ext = Path(file.filename or "").suffix.lower()
    if ext == ".doc":
        raise HTTPException(status_code=400, detail="احفظ الملف من Word بصيغة (.docx) الحديثة بدلاً من (.doc) القديمة.")
    if ext not in (".docx", ".txt"):
        raise HTTPException(status_code=400, detail="يدعم الاستيراد الجماعي ملفات Word (.docx) أو TXT فقط.")
    try:
        plain_text = await run_in_threadpool(extract_docx_plain_text, raw) if ext == ".docx" else raw.decode("utf-8", errors="ignore").strip()
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"تعذر قراءة الملف: {exc}")
    if not plain_text.strip():
        raise HTTPException(status_code=400, detail="الملف فارغ ولا يحتوي على نصوص قابلة للقراءة.")

    warning, items, method = None, [], "structural"
    # نستخدم التقسيم الذكي بالذكاء الاصطناعي فقط للملفات القصيرة (≤ 12000 حرف) لتفادي اقتطاع الدواوين الطويلة
    if use_ai_split and key_ctx.has_any_key() and key_ctx.preferred_provider != "local" and len(plain_text) <= 12000:
        try:
            items, used_model = await run_in_threadpool(split_poems_multi_provider, plain_text, model_name, default_poet, default_region, key_ctx)
            method = f"ai • {used_model}"
        except Exception as exc:
            warning = f"تعذر التقسيم الذكي ({str(exc)[:90]})، تم التحويل للتقسيم الهيكلي الشامل."

    if not items:
        if ext == ".docx":
            items = await run_in_threadpool(split_docx_structurally, raw, default_poet, default_region)
        else:
            items = split_plain_text_into_poems(plain_text, default_poet, default_region)
        if use_ai_split and len(plain_text) > 12000:
            warning = f"الملف طويل ({len(plain_text)} حرف)، تم استخدام الاستخراج الهيكلي الشامل لضمان استخراج كامل الديوان ({len(items)} قصيدة) دون اقتطاع."

    del raw
    return {"count": len(items), "method": method, "warning": warning, "items": items}


@app.get("/api/poems")
def api_list_poems(
    q: str = Query(""),
    poem_type: str = Query("الكل"),
    poet: str = Query(""),
    meter: str = Query(""),
):
    return {"items": archive.list_poems(q=q, poem_type=poem_type, poet=poet, meter=meter)}


@app.post("/api/poems")
def api_save_poem(req: SavePoemRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    if PROTECT_PUBLIC_WRITES:
        require_admin(x_admin_pin, request)
    elif not is_valid_admin_pin(x_admin_pin):
        rate_limiter.check_limit(request, "save_poem", max_requests=25, window_seconds=3600)
    if not req.poem_text.strip():
        raise HTTPException(status_code=400, detail="نص القصيدة فارغ.")
    return {"id": archive.save_poem(req), "message": "تم التوثيق في المدونة وتحديث المعجم بنجاح."}


@app.post("/api/poems/batch")
def api_save_poems_batch(req: BatchSaveRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    if PROTECT_PUBLIC_WRITES:
        require_admin(x_admin_pin, request)
    elif not is_valid_admin_pin(x_admin_pin):
        rate_limiter.check_limit(request, "save_batch", max_requests=10, window_seconds=3600)
    if not req.items:
        raise HTTPException(status_code=400, detail="لم يتم تحديد أي قصيدة للحفظ.")
    prepared = [
        SavePoemRequest(
            title=item.title,
            poet=item.poet,
            region=item.region,
            poem_text=item.poem_text.strip(),
            analysis=item.analysis or local_engine.analyze(item.poem_text.strip()),
            source_engine=item.source_engine,
        )
        for item in req.items if item.poem_text.strip()
    ]
    if not prepared:
        raise HTTPException(status_code=400, detail="جميع القصائد المحددة فارغة.")
    ids = archive.save_poems_batch(prepared)
    return {"saved_count": len(ids), "ids": ids, "message": f"تم حفظ {len(ids)} قصيدة دفعة واحدة بنجاح!"}


@app.post("/api/poems/bulk-delete")
def api_bulk_delete_poems(req: BulkDeletePoemsRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not req.ids:
        raise HTTPException(status_code=400, detail="لم يتم تحديد أي قصيدة للحذف.")
    deleted_count = archive.delete_poems_bulk(req.ids)
    return {"deleted_count": deleted_count, "message": f"تم حذف {deleted_count} قصيدة دفعة واحدة بنجاح."}


@app.post("/api/poems/delete-all")
def api_delete_all_poems(req: DeleteAllArchiveRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    stats = archive.delete_all_data(include_glossary=req.include_glossary)
    return {
        **stats,
        "message": (
            f"تم الحذف الشامل بنجاح (القصائد: {stats['deleted_poems']}، "
            f"المعجم: {stats['deleted_glossary']})."
        ),
    }


@app.put("/api/poems/{record_id}")
def api_update_poem(record_id: str, req: UpdatePoemRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not req.poem_text.strip():
        raise HTTPException(status_code=400, detail="نص القصيدة لا يمكن أن يكون فارغاً.")
    if not archive.update_poem(record_id, req):
        raise HTTPException(status_code=404, detail="القصيدة غير موجودة.")
    return {"updated": True, "id": record_id}


@app.delete("/api/poems/{record_id}")
def api_delete_poem(record_id: str, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not archive.delete_poem(record_id):
        raise HTTPException(status_code=404, detail="القصيدة غير موجودة.")
    return {"deleted": True, "id": record_id}


@app.get("/api/glossary")
def api_list_glossary(q: str = Query("")):
    return {"items": archive.list_glossary(q=q)}


@app.delete("/api/glossary/{term}")
def api_delete_glossary(term: str, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not archive.delete_glossary_term(term):
        raise HTTPException(status_code=404, detail="المفردة غير موجودة.")
    return {"deleted": True, "term": term}


@app.post("/api/messages")
def api_save_message(req: ContactMessageRequest, request: Request):
    rate_limiter.check_limit(request, "messages", max_requests=8, window_seconds=3600)
    if not req.name.strip() or not req.message.strip():
        raise HTTPException(status_code=400, detail="يرجى كتابة الاسم والرسالة.")
    return {"id": archive.save_message(req), "message": "تم استلام مساهمتك بنجاح! شكراً لإثرائك مختبر البيظان."}


@app.get("/api/messages")
def api_list_messages(request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    return {"items": archive.list_messages()}


@app.delete("/api/messages/{msg_id}")
def api_delete_message(msg_id: str, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not archive.delete_message(msg_id):
        raise HTTPException(status_code=404, detail="الرسالة غير موجودة.")
    return {"deleted": True, "id": msg_id}


@app.get("/api/poems/{record_id}/comments")
def api_list_poem_comments(record_id: str):
    return {"items": archive.list_comments(record_id)}


@app.post("/api/poems/{record_id}/comments")
def api_add_poem_comment(record_id: str, req: PoemCommentRequest, request: Request):
    rate_limiter.check_limit(request, "comments", max_requests=10, window_seconds=3600)
    if not req.name.strip() or not req.text.strip():
        raise HTTPException(status_code=400, detail="يرجى كتابة الاسم ونص التعليق.")
    if not archive.get_poem(record_id):
        raise HTTPException(status_code=404, detail="القصيدة غير موجودة.")
    comment = archive.add_comment(record_id, req.name, req.text)
    return {"item": comment, "message": "تم نشر تعليقك بنجاح!"}


@app.delete("/api/comments/{comment_id}")
def api_delete_comment(comment_id: str, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    if not archive.delete_comment(comment_id):
        raise HTTPException(status_code=404, detail="التعليق غير موجود.")
    return {"deleted": True, "id": comment_id}


@app.get("/api/export/glossary.docx")
def api_export_glossary_docx(request: Request, q: str = Query(""), x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    items = archive.list_glossary(q=q)
    doc = create_base_arabic_doc("المعجم الحساني المتنامي", f"تاريخ التصدير: {datetime.now().strftime('%Y-%m-%d')}  |  عدد المفردات الموثقة: {len(items)}")
    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = "Table Grid"
    set_table_rtl(tbl)
    for i, h in enumerate(["المفردة الحسانية", "المعنى بالعربية الفصحى", "English Meaning", "المصدر (القصيدة)"]):
        cell = tbl.rows[0].cells[i]
        set_cell_shading(cell, "1B365D")
        p = cell.paragraphs[0]
        set_paragraph_rtl(p)
        set_run_arabic(p.add_run(h), size_pt=10.5, bold=True, color_hex="FFFFFF")
    for g in items:
        cells = tbl.add_row().cells
        for i, v in enumerate([g.get("term", ""), g.get("arabic_meaning", ""), g.get("english_meaning", ""), g.get("source_poem_title", "")]):
            p = cells[i].paragraphs[0]
            set_paragraph_rtl(p)
            set_run_arabic(p.add_run(v), size_pt=10.5, bold=(i == 0))
    return doc_to_stream(doc, "albidan_hassaniya_glossary.docx")


@app.post("/api/export/analysis.docx")
def api_export_analysis_docx(req: ExportAnalysisDocxRequest, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    doc = create_base_arabic_doc("تقرير التحليل العروضي واللساني", f"تاريخ الإصدار: {datetime.now().strftime('%Y-%m-%d')}")
    append_poem_section_to_doc(doc, req.title, req.poet, req.region, req.poem_text, req.analysis)
    return doc_to_stream(doc, "albidan_poem_analysis.docx")


@app.get("/api/export/poem/{record_id}.docx")
def api_export_single_poem_docx(record_id: str, request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    rec = archive.get_poem(record_id)
    if not rec:
        raise HTTPException(status_code=404, detail="القصيدة غير موجودة.")
    doc = create_base_arabic_doc("وثيقة شعرية حسانية محقّقة", f"معرّف التوثيق: {rec['id']}  |  تاريخ الأرشفة: {rec.get('created_at', '')}")
    append_poem_section_to_doc(doc, rec["title"], rec["poet"], rec["region"], rec["poem_text"], rec.get("analysis", {}))
    return doc_to_stream(doc, f"albidan_poem_{rec['id']}.docx")


@app.get("/api/export/poems.docx")
def api_export_all_poems_docx(request: Request, q: str = Query(""), poem_type: str = Query("الكل"), x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    poems = archive.list_poems(q=q, poem_type=poem_type)
    doc = create_base_arabic_doc("المدونة الحسانية المفتوحة — ديوان النصوص الموثقة", f"تاريخ التصدير: {datetime.now().strftime('%Y-%m-%d')}  |  عدد القصائد: {len(poems)}")
    for idx, rec in enumerate(poems):
        append_poem_section_to_doc(doc, rec["title"], rec["poet"], rec["region"], rec["poem_text"], rec.get("analysis", {}))
        if idx < len(poems) - 1:
            doc.add_page_break()
    return doc_to_stream(doc, "albidan_hassaniya_anthology.docx")


@app.get("/api/export/jsonl")
def api_export_jsonl(request: Request, x_admin_pin: Optional[str] = Header(default=None)):
    require_admin(x_admin_pin, request)
    content = "\n".join(json.dumps(p, ensure_ascii=False) for p in archive.list_poems())
    return StreamingResponse(
        io.BytesIO(content.encode("utf-8")),
        media_type="application/jsonl",
        headers={"Content-Disposition": "attachment; filename=albidan_hassaniya_corpus.jsonl"},
    )
