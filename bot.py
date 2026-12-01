# -*- coding: utf-8 -*-
"""
المنصة الأكاديمية الذكية - بوت تلغرام
قسم علوم الحاسوب — المرحلتان الأولى والثانية

الخدمات: تقرير (Word / PDF) مع ورقة المصادر - شرح موضوع أو صفحة ملزمة - حل مسائل
         تدقيق أكواد - بنك أسئلة وكويزات تفاعلية - تحميل واختبار الملازم
         متابعة ومناقشة الإجابات - تواصل مع المشرف
لغة الناتج تتبع لغة دراسة المادة، ما عدا الشرح فيكون بالعربية افتراضياً
مع الحفاظ على المصطلحات الإنكليزية. الصور مدعومة في المسائل والأكواد والشرح.

إحصائيات دائمة: عدد المستخدمين ومرات استخدام كل خدمة، مع نسخ احتياطي
تلقائي إلى قناة خاصة واستعادة تلقائية بعد كل إعادة نشر.

هذا الملف هو نقطة التشغيل: الواجهة والأوامر والأزرار ومعالجة الرسائل.
"""

import io
import os
import re
import html
import json
import time
import inspect
import asyncio
import threading
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, Poll
from telegram.constants import ChatAction
from telegram.error import Forbidden, RetryAfter, Conflict, InvalidToken
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    ContextTypes,
    PicklePersistence,
    filters,
)

try:
    from pypdf import PdfReader
    PYPDF_OK = True
except Exception:
    PdfReader = None
    PYPDF_OK = False

try:
    from docx import Document as DocxDocument
    DOCX_READ_OK = True
except Exception:
    DocxDocument = None
    DOCX_READ_OK = False

from config import (
    logger, TELEGRAM_BOT_TOKEN, GROQ_API_KEY, ADMIN_ID, PORT,
    DATA_DIR, STATS_FILE, PERSIST_FILE, BACKUP_CHAT_ID, BACKUP_HOURS,
    MAX_INPUT_CHARS, MAX_IMAGES, ALBUM_WAIT,
    YOUTUBE_API_KEY, YT_RESULTS, YT_FETCH, YT_MAX_QUERIES,
    EXPLAIN_IN_ARABIC, BUSY_USERS, SUBJECTS, SERVICE_LABELS, STAGES,
    ACADEMIC_YEAR_ENV, academic_year, AR_TTF, AR_TTF_BOLD, MONO_TTF,
    GEMINI_API_KEY, PROVIDER_LABELS, available_providers,
)
from text_utils import (
    clean_code_output, clean_report_text, clean_text_strictly,
    strip_latin_parentheticals, headings_for_telegram, extract_topic,
    split_for_telegram, safe_filename,
)
from ai_client import query_ai_text, query_ai_vision, VisionUnavailable, fetch_images, PIL_OK
from youtube_api import build_youtube_block, send_plain, _YT_CACHE
from prompts import SYS_BUILDERS, explain_lang, OCR_EXPLAIN, OCR_PREFIX, OCR_CODE_EXTRA
from documents import create_academic_docx, create_academic_pdf, _pdf_ready, FPDF_OK, BIDI_OK
from stats import (
    record_activity, record_file, remove_users, get_stats, build_stats_text,
    do_backup, restore_stats, backup_job, mark_clean,
    _stats_lock, _read_stats_file, _write_stats_file, _merge_stats,
)

# تسجيل تسميات الخدمات الإضافية لتظهر بالعربية في /stats تلقائياً
SERVICE_LABELS.setdefault("lectures", "📂 تحميل الملازم")
SERVICE_LABELS.setdefault("rep", "📝 إنشاء التقارير")
SERVICE_LABELS.setdefault("followup", "💬 متابعة ومناقشة")
SERVICE_LABELS.setdefault("lec_quiz", "🎯 اختبار من ملزمة")
SERVICE_LABELS.setdefault("quiz_poll", "🎯 كويز تفاعلي")


# ===================== مساعد تلوين الأزرار (Telegram Bot API 9.4+) =====================

_BTN_HAS_STYLE = "style" in inspect.signature(InlineKeyboardButton.__init__).parameters


def _btn(text: str, *, callback_data: str | None = None,
         url: str | None = None, style: str | None = None) -> InlineKeyboardButton:
    """ينشئ زر تلغرام مع دعم الألوان الرسمية: primary (أزرق) | success (أخضر) | danger (أحمر)."""
    kwargs: dict = {}
    if callback_data is not None:
        kwargs["callback_data"] = callback_data
    if url is not None:
        kwargs["url"] = url
    if style:
        if _BTN_HAS_STYLE:
            kwargs["style"] = style
        else:
            kwargs["api_kwargs"] = {"style": style}
    return InlineKeyboardButton(text, **kwargs)


# ===================== إعداد المرونة عند التعارض =====================

POLL_RETRY_CONFLICT = 25      # ثانية انتظار قبل إعادة المحاولة بعد Conflict
POLL_RETRY_OTHER = 15         # ثانية انتظار بعد أي انقطاع آخر
POLL_MAX_FAILURES = 5         # بعد هذا العدد نُخرج العملية ليعيدها مشرف العمليات

DROP_PENDING_UPDATES = os.getenv("DROP_PENDING_UPDATES", "0").strip() == "1"

MAX_LECTURE_TEXT_CHARS = 12000
MAX_FOLLOWUP_HISTORY = 4
UI_LINE = "───────────────"


# ===================== مساعدات المرحلة الدراسية =====================

def _get_user_stage(context: ContextTypes.DEFAULT_TYPE) -> int:
    """يعيد المرحلة المختارة للطالب (1 أو 2)، والافتراضي 2 للأزرار القديمة."""
    st = (context.user_data or {}).get("stage")
    return st if st in STAGES else 2


def _stage_name(stage: int) -> str:
    return STAGES.get(stage, STAGES[2])


# ===================== الملازم والمحاضرات (الأولى + الثانية) =====================

LECTURE_SUBJECTS = {
    # -- المرحلة الأولى --
    "s1_prog1":     "أساسيات البرمجة (كورس 1)",
    "s1_it":        "تكنولوجيا المعلومات",
    "s1_en":        "اللغة الإنكليزية",
    "s1_ar":        "اللغة العربية",
    "s1_math":      "الرياضيات",
    "s1_econ":      "الاقتصاد",
    "s1_logic":     "التصميم المنطقي نظري",
    "s1_logic_lab": "التصميم المنطقي عملي",
    "s1_disc":      "الهياكل المتقطعة",
    "s1_org":       "تركيب الحاسوب",
    "s1_dem":       "الديمقراطية",
    "s1_baath":     "جرائم حزب البعث",
    "s1_prog2":     "أساسيات البرمجة (كورس 2)",

    # -- المرحلة الثانية (المفاتيح القديمة كما هي للحفاظ على النسخ الاحتياطي) --
    "oop":          "البرمجة الكيانية نظري",
    "micro":        "المعالجات الدقيقة نظري",
    "micro_lab":    "المعالجات الدقيقة عملي",
    "algo":         "الخوارزميات",
    "emgmt":        "الإدارة الإلكترونية",
    "arab":         "اللغة العربية",
    "oop_prac":     "البرمجة الكيانية عملي",
}

LECTURE_STAGE = {
    "s1_prog1": 1, "s1_it": 1, "s1_en": 1, "s1_ar": 1, "s1_math": 1, "s1_econ": 1,
    "s1_logic": 1, "s1_logic_lab": 1, "s1_disc": 1, "s1_org": 1,
    "s1_dem": 1, "s1_baath": 1, "s1_prog2": 1,

    "oop": 2, "micro": 2, "micro_lab": 2, "algo": 2,
    "emgmt": 2, "arab": 2, "oop_prac": 2,
}

LECTURE_LANGS = {
    "s1_prog1": "en", "s1_it": "en", "s1_en": "en", "s1_ar": "ar",
    "s1_math": "en", "s1_econ": "ar", "s1_logic": "en", "s1_logic_lab": "en",
    "s1_disc": "en", "s1_org": "en", "s1_dem": "ar", "s1_baath": "ar",
    "s1_prog2": "en",

    "oop": "en", "micro": "en", "micro_lab": "en", "algo": "en",
    "emgmt": "ar", "arab": "ar", "oop_prac": "en",
}

LECTURE_COUNT = 7             # الحد الأدنى لعدد أزرار المحاضرات المعروضة لكل مادة
DELETED_MARKER = "__DELETED__"
FULL_BOOKLET_KEY = "__full_booklet__"

LECTURES: dict[str, dict[int, str | list[str]]] = {
    "oop": {
        1: "BQACAgIAAxkBAAIIZWrKkMUw6UBpTHUOMX0dfBfow3WNAALXoAACe0xYSnUgFN1EgYB-PQQ",
    },
    "micro": {
        1: "BQACAgIAAxkBAAIGXGq4GTM_ehC2koTfuyxShWEi6PBbAAIpowACxuDBSWkJNjeZxCzpPQQ",
        2: "BQACAgIAAxkBAAIHvmrH2j7r1zbrowvihi0HvNFio6ZPAAJrqgACDmtASsU-27ak9tXNPQQ",
        3: "BQACAgIAAxkBAAIIg2rKlwtZa2W4e09H-YOv61t1otFkAAOhAAJ7TFhKcirMAXnZDMY9BA",
        4: "BQACAgIAAxkBAAIILmrKbAZxeAVUinOYeEB-iP2awRrsAAKtnwACe0xYStvC_yZ0cYeRPQQ",
        5: "BQACAgIAAxkBAAIIMGrKbA0ngPs4UkPsXOd7gvA4jaaqAAKunwACe0xYSjZR4fAYrfQWPQQ",
        6: "BQACAgIAAxkBAAIIMmrKbBP6IbssDufAYc1ArUK5lZ5OAAKwnwACe0xYSmxV_cJOp4-CPQQ",
        7: "BQACAgIAAxkBAAIINGrKbBmFuYDKpQYoUJxFgkhf7A4WAAKxnwACe0xYStXSxM_-obAfPQQ",
    },
    "micro_lab": {
        1: "BQACAgIAAxkBAAIHx2rH3UNOgbeCw7cN5MOXPtYQjxU3AAKrqgACDmtAStJ7uBPpN-PGPQQ",
    },
    "algo": {
        1: "BQACAgIAAxkBAAIHQ2rEDbkeZAtD4FJuI_MWbnt13RyjAAJhsAACmnQgSk9PRF1j-iHFPQQ",
        2: "BQACAgIAAxkBAAII72rOEZ3aPZGsmIl-XQABolxRaJJWJQACz6gAAucJcUqHDmajvwIBaT0E",
    },
    "emgmt": {
        1: "BQACAgIAAxkBAAIHrWrH1Xlkd9MNVNmKaPVjXxlbHfLvAAKMsAACzhg5Sgg-btX63PpsPQQ",
        2: "BQACAgIAAxkBAAIHr2rH1amXWSshfsPVyWwM8PwzV9H1AAKNsAACzhg5SnINS0mStTH3PQQ",
        3: "BQACAgIAAxkBAAIIzGrNWVkoZE53GoFXqmyvnaFhHylYAAJfrQAChb1oSk2DjeI3lqn-PQQ",
    },
    "arab": {
        1: "BQACAgIAAxkBAAIJQ2rQlF3KJsrRs_X2XWsUnJFuDL7UAAIZrAACC3uBSm_bkhAgPEaxPQQ",
    },
    "oop_prac": {
        1: "BQACAgIAAxkBAAIJRWrQlI2_rV4YQSOVmNEWhBjm0DQuAAIcrAACC3uBSvgQ5pETdmNRPQQ",
    },
}


def stage_lecture_keys(stage: int) -> list[str]:
    return [k for k in LECTURE_SUBJECTS if LECTURE_STAGE.get(k, 2) == stage]


def is_full_booklet(key: str) -> bool:
    """هل المادة مضبوطة كملزمة واحدة شاملة لكامل المادة؟"""
    try:
        raw = _read_stats_file()
        val = raw.get("custom_lectures", {}).get(key, {}).get(FULL_BOOKLET_KEY)
        if val is not None:
            return str(val).strip() in ("1", "true", "True", "yes")
    except Exception:
        pass
    return False


def _parse_parts(val) -> list[dict[str, str]]:
    """يحوّل قيمة المحاضرة إلى قائمة أجزاء [{"fid": ..., "title": ...}]."""
    raw_items: list[str] = []
    if isinstance(val, list):
        raw_items = [str(x).strip() for x in val]
    elif isinstance(val, str):
        s = val.strip()
        if not s or s == DELETED_MARKER:
            return []
        raw_items = [p.strip() for p in s.split("|")]
    parts: list[dict[str, str]] = []
    for item in raw_items:
        if not item or item == DELETED_MARKER:
            continue
        if "::" in item:
            fid, title = item.split("::", 1)
            fid, title = fid.strip(), title.strip()
        else:
            fid, title = item.strip(), ""
        if fid and fid != DELETED_MARKER:
            parts.append({"fid": fid, "title": title})
    return parts


def _serialize_parts(parts: list[dict[str, str]]) -> str:
    """يحوّل قائمة الأجزاء إلى نص واحد متوافق تماماً مع stats.py والنسخ الاحتياطي."""
    if not parts:
        return DELETED_MARKER
    encoded: list[str] = []
    for p in parts:
        fid = p["fid"].strip()
        if not fid or fid == DELETED_MARKER:
            continue
        title = p.get("title", "").replace("|", "-").replace("::", ":").strip()[:60]
        encoded.append(f"{fid}::{title}" if title else fid)
    return "|".join(encoded) if encoded else DELETED_MARKER


def get_subject_lectures(key: str) -> dict[int, list[dict[str, str]]]:
    """تدمج الملازم الثابتة مع المضافة ديناميكياً (بما فيها الأجزاء وعناوينها)، وتستبعد المحذوفة."""
    base: dict[int, list[dict[str, str]]] = {}
    for k, v in LECTURES.get(key, {}).items():
        parsed = _parse_parts(v)
        if parsed:
            base[int(k)] = parsed
    try:
        raw = _read_stats_file()
        dyn = raw.get("custom_lectures", {}).get(key, {})
        for k, v in dyn.items():
            if str(k) == FULL_BOOKLET_KEY:
                continue
            num = int(k)
            if isinstance(v, str) and v.strip() == DELETED_MARKER:
                base.pop(num, None)
            else:
                parsed = _parse_parts(v)
                if parsed:
                    base[num] = parsed
    except Exception:
        pass
    return base


def subject_max_slot(key: str, for_admin: bool = False) -> int:
    """يحدد عدد أزرار المحاضرات: للطلاب 7 أو أعلى محاضرة مرفوعة، وللمشرف يفتح خانتين إضافيتين دائماً."""
    have = get_subject_lectures(key)
    highest = max(have.keys(), default=0)
    base_max = max(LECTURE_COUNT, highest)
    return base_max + 2 if for_admin else base_max


def lectures_total(stage: int | None = None) -> int:
    """عدد المحاضرات المتوفرة (لكل المراحل أو لمرحلة محددة)."""
    keys = stage_lecture_keys(stage) if stage in STAGES else list(LECTURE_SUBJECTS)
    return sum(len(get_subject_lectures(k)) for k in keys)


def lectures_total_slots(stage: int | None = None) -> int:
    """مجموع الخانات المتاحة حالياً."""
    keys = stage_lecture_keys(stage) if stage in STAGES else list(LECTURE_SUBJECTS)
    return sum(subject_max_slot(k, for_admin=False) for k in keys)


# ===================== استخراج نص الملازم (PDF / DOCX) =====================

def _extract_document_text_sync(raw_bytes: bytes) -> str:
    """يستخرج النص من ملف PDF أو Word ويعيد نصاً منظّفاً بحد أقصى مناسب للذكاء الاصطناعي."""
    pages_text: list[str] = []

    if b"%PDF" in raw_bytes[:1024]:
        if not PYPDF_OK or PdfReader is None:
            raise RuntimeError("مكتبة pypdf غير مثبّتة على الخادم.")
        reader = PdfReader(io.BytesIO(raw_bytes))
        for page in reader.pages[:60]:
            try:
                t = (page.extract_text() or "").strip()
                if t:
                    pages_text.append(t)
            except Exception:
                continue
    elif raw_bytes[:4] == b"PK\x03\x04" and DOCX_READ_OK and DocxDocument is not None:
        doc = DocxDocument(io.BytesIO(raw_bytes))
        paras = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
        if paras:
            pages_text.append("\n".join(paras))
    else:
        raise RuntimeError("صيغة هذا الملف غير مدعومة للقراءة التلقائية (يدعم PDF و Word فقط).")

    if not pages_text:
        return ""

    cleaned_pages = [re.sub(r"[ \t]+", " ", p) for p in pages_text]
    cleaned_pages = [re.sub(r"\n{3,}", "\n\n", p).strip() for p in cleaned_pages if p.strip()]
    full_text = "\n\n---\n\n".join(cleaned_pages)

    if len(full_text) <= MAX_LECTURE_TEXT_CHARS:
        return full_text

    per_page = max(250, MAX_LECTURE_TEXT_CHARS // max(1, len(cleaned_pages)))
    sampled = [p[:per_page] for p in cleaned_pages]
    return "\n\n---\n\n".join(sampled)[:MAX_LECTURE_TEXT_CHARS]


async def _get_lecture_text(bot, context: ContextTypes.DEFAULT_TYPE, fid: str) -> str:
    """يجلب نص الملزمة من الذاكرة المؤقتة أو يحمّلها من تلغرام ويستخرج نصها."""
    cache = context.bot_data.setdefault("lec_text_cache", {})
    if fid in cache:
        return cache[fid]

    tg_file = await bot.get_file(fid)
    if getattr(tg_file, "file_size", 0) and tg_file.file_size > 19 * 1024 * 1024:
        raise RuntimeError("حجم الملف أكبر من الحد المسموح للتحليل التلقائي (19 MB).")

    raw_bytes = bytes(await tg_file.download_as_bytearray())
    extracted = await asyncio.to_thread(_extract_document_text_sync, raw_bytes)
    if extracted:
        cache[fid] = extracted
        if len(cache) > 25:
            for old_k in list(cache.keys())[:-20]:
                cache.pop(old_k, None)
    return extracted


# ===================== توليد وإرسال الكويزات التفاعلية (Polls) =====================

def _truncate_str(s: str, limit: int) -> str:
    s = re.sub(r"\s+", " ", (s or "").strip())
    if len(s) <= limit:
        return s
    return s[:limit - 1].rstrip() + "…"


def _parse_quiz_json(raw: str) -> list[dict]:
    """يستخرج قائمة أسئلة صالحة لـ Telegram Quiz Polls من مخرجات الذكاء الاصطناعي."""
    if not raw:
        return []
    txt = raw.strip()
    txt = re.sub(r"^```(?:json)?\s*", "", txt, flags=re.IGNORECASE)
    txt = re.sub(r"\s*```$", "", txt)

    start = txt.find("[")
    end = txt.rfind("]")
    if start == -1 or end == -1 or end <= start:
        return []

    try:
        items = json.loads(txt[start:end + 1])
    except Exception:
        return []

    if not isinstance(items, list):
        return []

    valid: list[dict] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        q_text = _truncate_str(str(item.get("q") or item.get("question") or ""), 290)
        raw_opts = item.get("options") or item.get("choices") or []
        if not q_text or not isinstance(raw_opts, list) or len(raw_opts) < 2:
            continue

        try:
            corr = int(item.get("correct", item.get("answer_index", -1)))
        except Exception:
            continue
        if corr < 0 or corr >= len(raw_opts):
            continue

        opts: list[str] = []
        seen: set[str] = set()
        new_corr = -1
        for i, o in enumerate(raw_opts[:4]):
            clean_o = _truncate_str(str(o), 95)
            clean_o = re.sub(r"^(?:[A-Da-d]|[1-4])[\)\.\-:]\s+", "", clean_o).strip()
            if not clean_o:
                continue
            key_o = clean_o.lower()
            if key_o in seen:
                continue
            seen.add(key_o)
            if i == corr:
                new_corr = len(opts)
            opts.append(clean_o)

        if len(opts) < 2 or new_corr == -1:
            continue

        exp = _truncate_str(str(item.get("exp") or item.get("explanation") or ""), 190)
        valid.append({
            "q": q_text,
            "options": opts,
            "correct": new_corr,
            "exp": exp,
        })
        if len(valid) >= 5:
            break

    return valid


async def _generate_interactive_polls(subject_name: str, lang: str,
                                      topic: str = "", source_text: str = "") -> list[dict]:
    """يولّد 5 أسئلة اختيار من متعدد بتنسيق JSON دقيق ومتوافق مع حدود Telegram Poll."""
    if lang == "en":
        sys_p = (
            "You are a Computer Science university exam writer. "
            "Generate exactly 5 accurate multiple-choice quiz questions in clear English. "
            "Return ONLY a valid JSON array with no extra text before or after it. "
            "Schema for each object: "
            '{"q": "question (max 240 chars)", '
            '"options": ["opt1 (max 85 chars)", "opt2", "opt3", "opt4"], '
            '"correct": 0, '
            '"exp": "brief explanation of the right answer (max 170 chars)"}. '
            "Rules: strictly 4 distinct options per question; 'correct' is the 0-based index (0..3); "
            "no markdown, no LaTeX, no dollar signs; verify every answer carefully."
        )
        if source_text:
            usr_p = (
                f"Course: {subject_name}\n"
                f"Create 5 conceptual and applied MCQ questions strictly based on this lecture content:\n\n"
                f"{source_text}"
            )
        else:
            usr_p = f"Course: {subject_name}\nTopic: {topic}\nCreate 5 varied MCQ questions."
    else:
        sys_p = (
            "أنت أستاذ جامعي مختص بكتابة أسئلة الاختبارات. "
            "أنشئ بالضبط 5 أسئلة اختيار من متعدد دقيقة باللغة العربية الفصحى. "
            "أرجِع مصفوفة JSON صالحة فقط بلا أي كلام قبلها أو بعدها. "
            "صيغة كل عنصر: "
            '{"q": "نص السؤال (أقل من 240 حرف)", '
            '"options": ["خيار 1 (أقل من 85 حرف)", "خيار 2", "خيار 3", "خيار 4"], '
            '"correct": 0, '
            '"exp": "تعليل موجز للإجابة الصحيحة (أقل من 170 حرف)"}. '
            "القواعد: 4 خيارات متمايزة لكل سؤال، و correct هو رقم فهرس الإجابة الصحيحة من 0 إلى 3، "
            "بلا markdown ولا LaTeX ولا علامات دولار، وتحقّق من صحة كل إجابة قبل إخراجها."
        )
        if source_text:
            usr_p = (
                f"المادة: {subject_name}\n"
                f"أنشئ 5 أسئلة اختيار من متعدد مبنية حصراً على محتوى هذه المحاضرة:\n\n"
                f"{source_text}"
            )
        else:
            usr_p = f"المادة: {subject_name}\nالموضوع: {topic}\nأنشئ 5 أسئلة اختيار من متعدد متنوعة."

    raw = await query_ai_text(sys_p, usr_p, merge_system=False,
                              max_tokens=2500, temperature=0.35)
    return _parse_quiz_json(raw)


async def _send_quiz_polls(bot, chat_id: int, polls: list[dict], header_html: str) -> int:
    """يرسل قائمة الكويزات التفاعلية كاستطلاعات Quiz أصلية في تلغرام."""
    await bot.send_message(chat_id, header_html, parse_mode="HTML")
    sent_count = 0
    for idx, item in enumerate(polls, start=1):
        q_str = _truncate_str(f"س{idx}: {item['q']}", 295)
        kwargs = {
            "chat_id": chat_id,
            "question": q_str,
            "options": item["options"],
            "type": Poll.QUIZ,
            "correct_option_id": item["correct"],
            "is_anonymous": True,
        }
        if item.get("exp"):
            kwargs["explanation"] = item["exp"]
        try:
            await bot.send_poll(**kwargs)
            sent_count += 1
        except RetryAfter as e:
            await asyncio.sleep(e.retry_after + 1)
            try:
                await bot.send_poll(**kwargs)
                sent_count += 1
            except Exception as e2:
                logger.warning("send_poll retry failed: %s", e2)
        except Exception as e:
            logger.warning("send_poll failed: %s", e)
        await asyncio.sleep(0.35)
    return sent_count


# ===================== الواجهة والأزرار الملوّنة =====================

STALE_SUBJECT_MSG = (
    "⚠️ <b>هذه المادة لم تعد متاحة في البوت.</b>\n"
    "اختر الخدمة والمادة من القائمة الرئيسية:"
)

DISABLED_SERVICES: dict[str, set[str]] = {
    "rep": {"t1_ar"},
}


def service_allowed(service: str, code: str | None) -> bool:
    """هل الخدمة متاحة لهذه المادة؟"""
    return code not in DISABLED_SERVICES.get(service, set())


def get_subject(state: dict | None) -> dict | None:
    """يعيد المادة من الحالة، أو None إن كانت الحالة ناقصة أو المادة محذوفة
    أو الخدمة معطّلة لها."""
    if not state or "service" not in state:
        return None
    code = state.get("code")
    if not service_allowed(state["service"], code):
        return None
    return SUBJECTS.get(code)


STAGE_SELECT_TEXT = (
    "◈ <b>المنصة الأكاديمية الذكية</b>\n"
    "<i>قسم علوم الحاسوب — جامعة القادسية</i>\n"
    f"{UI_LINE}\n"
    "<blockquote>"
    "أهلاً بك! اختر مرحلتك الدراسية مرة واحدة ليتم عرض موادك وملازمك "
    "وإعداد غلاف التقارير تلقائياً، ويمكنك تغييرها لاحقاً في أي وقت من الإعدادات."
    "</blockquote>\n"
    "اختر مرحلتك الدراسية الآن:"
)


def stage_select_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [_btn("🎓 المرحلة الأولى", callback_data="set_stage:1", style="primary")],
        [_btn("🎓 المرحلة الثانية", callback_data="set_stage:2", style="primary")],
    ])


def welcome_text(stage: int) -> str:
    return (
        "◈ <b>المنصة الأكاديمية الذكية</b>\n"
        f"<i>علوم الحاسوب — {html.escape(_stage_name(stage))}</i>\n"
        f"{UI_LINE}\n"
        "<blockquote>"
        "مساعدك الدراسي الشامل للشرح، إعداد التقارير الأكاديمية، حل المسائل، "
        "تدقيق الأكواد، الاختبارات التفاعلية، وتحميل ملازم المحاضرات."
        "</blockquote>\n"
        "اختر الخدمة المطلوبة من القائمة أدناه:"
    )


def main_menu_kb() -> InlineKeyboardMarkup:
    """شبكة أزرار متوازنة وملوّنة للواجهة الرئيسية."""
    return InlineKeyboardMarkup([
        [_btn("🎓 شرح موضوع أو صفحة ملزمة", callback_data="svc:exp", style="primary")],
        [_btn("📝 إنشاء تقرير", callback_data="svc:rep", style="primary"),
         _btn("📚 بنك أسئلة وكويز", callback_data="svc:quiz", style="primary")],
        [_btn("🧮 حل مسألة", callback_data="svc:math"),
         _btn("💻 تدقيق كود", callback_data="svc:code")],
        [_btn("📂 الملازم (محاضرات المواد)", callback_data="lectures", style="success")],
        [_btn("✉️ تواصل وإبلاغ", callback_data="support"),
         _btn("⚙️ الإعدادات", callback_data="settings")],
    ])


def subjects_kb(service: str, stage: int) -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = []
    for term in (1, 2):
        items = [(c, s) for c, s in SUBJECTS.items()
                 if s.get("stage", 2) == stage
                 and s["term"] == term
                 and (s["is_code"] if service == "code" else True)
                 and service_allowed(service, c)]
        if not items:
            continue
        rows.append([_btn(f"◈ الكورس {'الأول' if term == 1 else 'الثاني'} ◈", callback_data="noop")])
        for code, sub in items:
            rows.append([_btn(f"▸ {sub['name']}", callback_data=f"sub:{code}", style="primary")])
    rows.append([_btn("↩️ القائمة الرئيسية", callback_data="menu")])
    return InlineKeyboardMarkup(rows)


def report_pages_kb() -> InlineKeyboardMarkup:
    """أزرار اختيار عدد صفحات التقرير (بحد أقصى 6 صفحات)."""
    return InlineKeyboardMarkup([
        [_btn("2 صفحات", callback_data="reppages:2", style="primary"),
         _btn("3 صفحات", callback_data="reppages:3", style="primary"),
         _btn("4 صفحات", callback_data="reppages:4", style="primary")],
        [_btn("5 صفحات", callback_data="reppages:5", style="primary"),
         _btn("6 صفحات", callback_data="reppages:6", style="primary")],
        [_btn("↩️ القائمة الرئيسية", callback_data="menu")],
    ])


def has_subjects(service: str, stage: int) -> bool:
    """هل بقيت مادة واحدة على الأقل لهذه الخدمة في هذه المرحلة؟"""
    return any(
        s.get("stage", 2) == stage
        and (s["is_code"] if service == "code" else True)
        and service_allowed(service, c)
        for c, s in SUBJECTS.items()
    )


def settings_kb(context: ContextTypes.DEFAULT_TYPE) -> InlineKeyboardMarkup:
    cover = context.user_data.get("cover", False)
    cur_stage = _get_user_stage(context)
    other_stage = 2 if cur_stage == 1 else 1
    return InlineKeyboardMarkup([
        [_btn(
            f"🎓 التبديل إلى {_stage_name(other_stage)}",
            callback_data="stage:toggle",
            style="primary",
        )],
        [_btn(
            f"صفحة الغلاف: {'مفعّلة ✅' if cover else 'معطّلة ❌'}",
            callback_data="cover:toggle",
            style="success" if cover else None,
        )],
        [_btn("↩️ القائمة الرئيسية", callback_data="menu")],
    ])


def download_kb(context: ContextTypes.DEFAULT_TYPE,
                with_followup: bool = False) -> InlineKeyboardMarkup:
    cover = (context.user_data or {}).get("cover", False)
    rows: list[list[InlineKeyboardButton]] = [
        [_btn("📄 تحميل Word", callback_data="dl:word", style="primary"),
         _btn("📕 تحميل PDF", callback_data="dl:pdf", style="primary")],
        [_btn(
            f"صفحة الغلاف: {'مفعّلة ✅ (إزالة)' if cover else 'معطّلة ❌ (إضافة)'}",
            callback_data="cover:toggle",
            style="success" if cover else None,
        )],
    ]
    if with_followup:
        rows.append([_btn("💬 عندي سؤال إضافي", callback_data="followup:start", style="primary")])
    rows.append([_btn("↩️ القائمة الرئيسية", callback_data="menu")])
    return InlineKeyboardMarkup(rows)


def followup_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [_btn("💬 عندي سؤال إضافي", callback_data="followup:start", style="primary")],
        [_btn("↩️ القائمة الرئيسية", callback_data="menu")],
    ])


def quiz_done_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [_btn("🎯 اختبار تفاعلي (Polls)", callback_data="quiz:polls", style="success")],
        [_btn("💬 عندي سؤال إضافي", callback_data="followup:start", style="primary")],
        [_btn("↩️ القائمة الرئيسية", callback_data="menu")],
    ])


def lectures_kb(stage: int) -> InlineKeyboardMarkup:
    """قائمة مواد الملازم مع تمييز المواد ذات الملزمة الشاملة بعبارة (ملزمة كاملة)."""
    rows: list[list[InlineKeyboardButton]] = []
    for key in stage_lecture_keys(stage):
        name = LECTURE_SUBJECTS[key]
        have = get_subject_lectures(key)
        if is_full_booklet(key):
            has_full = bool(have.get(1))
            tag = " (ملزمة كاملة)" if has_full else " (لا شيء بعد)"
            st = "primary" if has_full else None
        else:
            ready = len(have)
            tag = f" ({ready})" if ready else " (لا شيء بعد)"
            st = "primary" if ready else None
        rows.append([_btn(name + tag, callback_data=f"lec_sub:{key}", style=st)])
    rows.append([_btn("🔙 القائمة الرئيسية", callback_data="menu")])
    return InlineKeyboardMarkup(rows)


def lecture_numbers_kb(key: str) -> InlineKeyboardMarkup:
    """أزرار أرقام المحاضرات: زر واحد للملزمة الشاملة، أو أزرار مرقّمة بعلامة ✅ و ❌."""
    have = get_subject_lectures(key)
    if is_full_booklet(key):
        parts = have.get(1)
        if parts:
            lbl = (f"📘 تحميل الملزمة الشاملة — كامل المادة ({len(parts)} أجزاء) ✅"
                   if len(parts) > 1
                   else "📘 تحميل الملزمة الشاملة — كامل المادة ✅")
            rows = [[_btn(lbl, callback_data=f"lec_get:{key}:1", style="success")]]
        else:
            rows = [[_btn("❌ الملزمة الشاملة غير متوفرة بعد", callback_data=f"lec_get:{key}:1")]]
        rows.append([_btn("🔙 المواد", callback_data="lectures")])
        return InlineKeyboardMarkup(rows)

    max_slot = subject_max_slot(key, for_admin=False)
    btns = []
    for n in range(1, max_slot + 1):
        parts = have.get(n)
        if parts:
            label = f"✅ {n} ({len(parts)})" if len(parts) > 1 else f"✅ {n}"
            btns.append(_btn(label, callback_data=f"lec_get:{key}:{n}", style="success"))
        else:
            btns.append(_btn(f"❌ {n}", callback_data=f"lec_get:{key}:{n}"))
    rows = [btns[i:i + 4] for i in range(0, len(btns), 4)]
    rows.append([_btn("🔙 المواد", callback_data="lectures")])
    return InlineKeyboardMarkup(rows)


def lecture_actions_kb(key: str, num: int, idx: int) -> InlineKeyboardMarkup:
    """زر اختبار تفاعلي بالأخضر يظهر تحت كل ملزمة PDF يُحمّلها الطالب."""
    return InlineKeyboardMarkup([
        [_btn("🎯 اختبار تفاعلي منها", callback_data=f"lec_ai:quiz:{key}:{num}:{idx}", style="success")],
    ])


SERVICE_NOTES = {
    "exp": "يدعم اسم الموضوع نصاً أو صورة صفحة من الملزمة، مع مقاطع يوتيوب ومتابعة النقاش.",
    "rep": "يُعدّ تقريراً أكاديمياً منسّقاً (2 إلى 6 صفحات) مع ورقة مصادر ومراجع موثّقة بصيغة Word و PDF.",
    "math": "يدعم نص المسألة أو صورتها، ويعرض الحل خطوة بخطوة مع إمكانية طرح أسئلة إضافية.",
    "code": "يدعم الكود نصاً أو صورة، ويستخرج الأخطاء ويقدّم النسخة المصحّحة (للمواد البرمجية فقط).",
    "quiz": "ينشئ بنك أسئلة ومفتاح إجابات مع خيار تحويله إلى اختبار تفاعلي (Polls).",
}

DISCLAIMER_HTML = (
    f"\n{UI_LINE}\n"
    "<i>تنبيه: ناتج آلي مساعد للمراجعة ولا يُغني عن المحاضرة الأصلية. "
    "تحقّق دائماً من الأرقام والحسابات.</i>"
)

SERVICE_TEMPERATURE = {
    "rep": 0.5,
    "exp": 0.6,
    "quiz": 0.4,
    "math": 0.2,
    "code": 0.2,
}


def _settings_text(context: ContextTypes.DEFAULT_TYPE) -> str:
    stage_lbl = html.escape(_stage_name(_get_user_stage(context)))
    name = html.escape(context.user_data.get("student", "غير محدد"))
    prof = html.escape(context.user_data.get("professor", "غير محدد"))
    cover = "مفعّلة ✅" if context.user_data.get("cover", False) else "معطّلة ❌"
    yr = html.escape(academic_year())
    return (
        "⚙️ <b>إعدادات المنصة والغلاف</b>\n"
        f"{UI_LINE}\n"
        "<blockquote>"
        f"• <b>المرحلة الدراسية:</b> {stage_lbl}\n"
        f"• <b>صفحة الغلاف:</b> {cover}\n"
        f"• <b>اسم الطالب:</b> {name}\n"
        f"• <b>أستاذ المادة:</b> {prof}\n"
        f"• <b>السنة الدراسية:</b> {yr}"
        "</blockquote>\n"
        "لتعديل بيانات الغلاف أو المرحلة:\n"
        "▸ <code>/name الاسم الثلاثي</code>\n"
        "▸ <code>/prof اسم الأستاذ</code>\n"
        "▸ <code>/stage</code> لتغيير المرحلة\n"
        "<i>للمسح أرسل: /name مسح أو /prof مسح</i>"
    )


# ===================== مساعدات التواصل والرد =====================

def _remember_support_msg(context: ContextTypes.DEFAULT_TYPE, admin_msg_id: int, student_id: int) -> None:
    smap = context.bot_data.setdefault("support_map", {})
    smap[admin_msg_id] = student_id
    if len(smap) > 500:
        for old_k in list(smap.keys())[:-400]:
            smap.pop(old_k, None)


def _extract_reply_target(reply_msg, context: ContextTypes.DEFAULT_TYPE) -> int | None:
    """يستخرج معرّف الطالب من الرسالة التي ردّ عليها المشرف (يعمل حتى بعد إعادة التشغيل)."""
    if reply_msg is None:
        return None
    smap = context.bot_data.get("support_map", {})
    if reply_msg.message_id in smap:
        return int(smap[reply_msg.message_id])

    for ent in list(reply_msg.entities or []) + list(reply_msg.caption_entities or []):
        url = getattr(ent, "url", None) or ""
        m = re.search(r"tg://user\?id=(\d+)", url)
        if m:
            return int(m.group(1))

    txt = (reply_msg.text or reply_msg.caption or "")
    m = re.search(r"ID:\s*(\d+)", txt)
    if m:
        return int(m.group(1))
    return None


async def _try_admin_reply(update: Update, context: ContextTypes.DEFAULT_TYPE) -> bool:
    """إن ردّ المشرف (Reply) على إشعار أو بلاغ طالب، يُرسل ردّه للطالب مباشرة."""
    user = update.effective_user
    msg = update.message
    if not ADMIN_ID or user.id != ADMIN_ID or not msg or not msg.reply_to_message:
        return False
    rep = msg.reply_to_message
    if not rep.from_user or rep.from_user.id != context.bot.id:
        return False

    target_id = _extract_reply_target(rep, context)
    if not target_id or target_id == ADMIN_ID:
        return False

    try:
        if msg.photo:
            cap = (msg.caption or "").strip()
            out_cap = f"📩 <b>رد من المشرف:</b>\n\n{html.escape(cap)}" if cap else "📩 <b>رد من المشرف</b>"
            await context.bot.send_photo(chat_id=target_id, photo=msg.photo[-1].file_id,
                                         caption=out_cap[:1024], parse_mode="HTML")
        elif msg.document:
            cap = (msg.caption or "").strip()
            out_cap = f"📩 <b>رد من المشرف:</b>\n\n{html.escape(cap)}" if cap else "📩 <b>رد من المشرف</b>"
            await context.bot.send_document(chat_id=target_id, document=msg.document.file_id,
                                            caption=out_cap[:1024], parse_mode="HTML")
        elif msg.text:
            await context.bot.send_message(
                chat_id=target_id,
                text=f"📩 <b>رد من المشرف:</b>\n{UI_LINE}\n{html.escape(msg.text.strip())}",
                parse_mode="HTML",
            )
        else:
            await msg.reply_text("الرد المباشر يدعم النص أو الصورة أو الملف.")
            return True
        await msg.reply_text("✅ تم إيصال ردّك إلى الطالب بنجاح.")
    except Forbidden:
        await msg.reply_text("⚠️ تعذّر إرسال الرد: الطالب قام بحظر البوت.")
    except Exception as e:
        await msg.reply_text(f"⚠️ تعذّر إرسال الرد إلى الطالب: {e}")
    return True


def _save_followup_context(user_data: dict | None, *, service: str, subject: str,
                           lang: str, question: str, answer: str,
                           code: str | None = None, stage_label: str = "") -> None:
    """يحفظ سياق آخر إجابة لتفعيل زر «عندي سؤال إضافي»."""
    if user_data is None:
        return
    user_data["last_context"] = {
        "service": service,
        "code": code,
        "subject": subject,
        "lang": lang,
        "stage_label": stage_label or STAGES.get(user_data.get("stage"), STAGES[2]),
        "question": (question or "")[:800],
        "answer": (answer or "")[:5500],
        "history": [],
    }


# ===================== الأوامر =====================

async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data.pop("state", None)
    u = update.effective_user
    await record_activity(u.id, None, u.full_name or "", u.username or "")
    if context.user_data.get("stage") not in STAGES:
        await update.message.reply_text(
            STAGE_SELECT_TEXT,
            reply_markup=stage_select_kb(),
            parse_mode="HTML",
        )
        return
    stage = _get_user_stage(context)
    await update.message.reply_text(
        welcome_text(stage),
        reply_markup=main_menu_kb(),
        parse_mode="HTML",
    )


async def stage_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يفتح شاشة اختيار المرحلة الدراسية في أي وقت."""
    context.user_data.pop("state", None)
    await update.message.reply_text(
        STAGE_SELECT_TEXT,
        reply_markup=stage_select_kb(),
        parse_mode="HTML",
    )


async def cancel_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data.pop("state", None)
    context.user_data.pop("await_forward", None)
    context.user_data.pop("pending_lecture_fid", None)
    context.user_data.pop("pending_lecture_full", None)
    context.user_data.pop("await_part_title", None)
    BUSY_USERS.discard(update.effective_user.id)
    if context.user_data.get("stage") not in STAGES:
        await update.message.reply_text(
            "تم إلغاء الطلب الحالي.\n" + STAGE_SELECT_TEXT,
            reply_markup=stage_select_kb(),
            parse_mode="HTML",
        )
        return
    stage = _get_user_stage(context)
    await update.message.reply_text(
        "تم إلغاء الطلب الحالي.\n" + welcome_text(stage),
        reply_markup=main_menu_kb(),
        parse_mode="HTML",
    )


async def settings_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        _settings_text(context),
        reply_markup=settings_kb(context),
        parse_mode="HTML",
    )


async def name_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    arg = " ".join(context.args).strip()
    if not arg:
        await update.message.reply_text(
            "اكتب الاسم بعد الأمر، مثال:\n<code>/name أحمد علي حسين</code>\nللمسح: <code>/name مسح</code>",
            parse_mode="HTML",
        )
        return
    if arg in ("-", "مسح", "حذف"):
        context.user_data.pop("student", None)
        await update.message.reply_text("✅ تم مسح اسم الطالب من الغلاف.")
        return
    context.user_data["student"] = arg[:80]
    await update.message.reply_text(f"✅ تم حفظ اسم الطالب: <b>{html.escape(arg[:80])}</b>",
                                    parse_mode="HTML")


async def prof_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    arg = " ".join(context.args).strip()
    if not arg:
        await update.message.reply_text(
            "اكتب اسم أستاذ المادة بعد الأمر، مثال:\n<code>/prof د. محمد علي</code>\nللمسح: <code>/prof مسح</code>",
            parse_mode="HTML",
        )
        return
    if arg in ("-", "مسح", "حذف"):
        context.user_data.pop("professor", None)
        await update.message.reply_text("✅ تم مسح اسم أستاذ المادة من الغلاف.")
        return
    context.user_data["professor"] = arg[:80]
    await update.message.reply_text(f"✅ تم حفظ اسم أستاذ المادة: <b>{html.escape(arg[:80])}</b>",
                                    parse_mode="HTML")


async def admin_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    st = await get_stats()
    ok, why = _pdf_ready()
    bold_ok = os.path.exists(AR_TTF_BOLD)
    mono_ok = os.path.exists(MONO_TTF)
    yt = "مفتاح API مضبوط ✅" if YOUTUBE_API_KEY else "روابط بحث فقط"
    provs = available_providers()
    prov_txt = " ← ".join(PROVIDER_LABELS.get(p, p) for p in provs) if provs else "لا يوجد ❌"
    kb = InlineKeyboardMarkup([
        [_btn("📂 إدارة الملازم (حذف وتسمية وتعيين الشاملة)", callback_data="adm_lec_del_menu", style="primary")]
    ])
    await update.message.reply_text(
        "🛠 <b>لوحة تحكم المنصة الأكاديمية</b>\n"
        f"{UI_LINE}\n"
        "<blockquote>"
        f"• <b>الطلبة المسجلون:</b> {len(st['users'])}\n"
        f"• <b>مجموع العمليات:</b> {st['requests_count']}\n"
        f"• <b>طلبات قيد التنفيذ:</b> {len(BUSY_USERS)}\n"
        f"• <b>المواد المتاحة:</b> {len(SUBJECTS)} (الأولى + الثانية)\n"
        f"• <b>الملازم المرفوعة:</b> {lectures_total()} (الأولى: {lectures_total(1)} | الثانية: {lectures_total(2)})\n"
        f"• <b>قراءة ملازم PDF:</b> {'جاهز ✅' if PYPDF_OK else 'غير جاهز ❌'}\n"
        f"• <b>توليد PDF:</b> {'جاهز ✅' if ok else 'غير جاهز ❌ — ' + html.escape(why)}"
        "</blockquote>\n"
        f"<b>مزوّدو الذكاء:</b> {html.escape(prov_txt)}\n"
        f"Groq: {'✅' if GROQ_API_KEY else '❌'} | Gemini: {'✅' if GEMINI_API_KEY else '❌'} | يوتيوب: {yt}\n"
        f"<b>السنة الدراسية:</b> {html.escape(academic_year())}"
        f"{' (يدوي)' if ACADEMIC_YEAR_ENV else ' (تلقائي)'}\n"
        f"<b>النسخ الاحتياطي:</b> كل {BACKUP_HOURS} ساعة | القناة: <code>{BACKUP_CHAT_ID or 'غير مضبوطة'}</code>\n"
        f"<b>الخطوط:</b> عادي {'✅' if os.path.exists(AR_TTF) else '❌'} | "
        f"عريض {'✅' if bold_ok else 'بديل'} | كود {'✅' if mono_ok else 'بديل'}\n"
        f"<b>الشرح:</b> {'العربية دائماً' if EXPLAIN_IN_ARABIC else 'حسب المادة'} | "
        f"<b>الصور:</b> حد {MAX_IMAGES} (ضغط {'✅' if PIL_OK else '❌'})\n"
        f"{UI_LINE}\n"
        "<i>▸ أرسل أي ملف هنا لإضافته للمرحلة الأولى أو الثانية (كملزمة شاملة أو محاضرة).\n"
        "▸ اعمل Reply على إشعار أي طالب للرد عليه مباشرة.</i>\n"
        "<code>/stats</code> <code>/users</code> <code>/whois</code> <code>/backup</code> <code>/restore</code> <code>/getid</code> <code>/broadcast</code>",
        parse_mode="HTML",
        reply_markup=kb,
    )


async def stats_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    st = await get_stats()
    for part in split_for_telegram(build_stats_text(st)):
        await update.message.reply_text(part)


async def users_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    st = await get_stats()
    rows = ["id\tname\tusername\trequests\tfirst_seen\tlast_seen"]
    for uid, r in sorted(st["users"].items(), key=lambda x: -x[1].get("requests", 0)):
        rows.append("\t".join([uid, r.get("name", ""), r.get("username", ""),
                               str(r.get("requests", 0)),
                               r.get("first_seen", ""), r.get("last_seen", "")]))
    buf = io.BytesIO("\n".join(rows).encode("utf-8"))
    await update.message.reply_document(document=buf, filename="users.tsv",
                                        caption=f"عدد الطلبة: {len(st['users'])}")


async def whois_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يسحب صورة الحساب ومعلوماته الكاملة من تلغرام عبر الـ ID حتى لو كان بدون يوزر."""
    if update.effective_user.id != ADMIN_ID:
        return
    if not context.args:
        await update.message.reply_text("اكتب الـ ID بعد الأمر، مثال:\n<code>/whois 123456789</code>",
                                        parse_mode="HTML")
        return

    uid_str = context.args[0].strip()
    try:
        uid = int(uid_str)
    except ValueError:
        await update.message.reply_text("الـ ID يجب أن يكون أرقاماً فقط.")
        return

    st = await get_stats()
    rec = st["users"].get(uid_str, {})

    try:
        chat = await context.bot.get_chat(uid)
        full_name = html.escape(chat.full_name or rec.get("name") or "بدون اسم")
        uname = f"@{chat.username}" if chat.username else "لا يوجد (مخفي)"
        bio = html.escape(chat.bio or "لا توجد نبذة (Bio)")
    except Exception as e:
        full_name = html.escape(rec.get("name") or "غير معروف")
        uname = f"@{rec['username']}" if rec.get("username") else "لا يوجد"
        bio = f"تعذّر الجلب المباشر ({html.escape(str(e))})"

    info_text = (
        f"👤 <b>بطاقة المستخدم من تلغرام</b>\n"
        f"{UI_LINE}\n"
        "<blockquote>"
        f"• <b>الاسم الحالي:</b> <a href='tg://user?id={uid}'>{full_name}</a>\n"
        f"• <b>الاسم المسجل بالبوت:</b> {html.escape(rec.get('name', '-'))}\n"
        f"• <b>المعرّف (ID):</b> <code>{uid}</code>\n"
        f"• <b>اليوزر:</b> {uname}\n"
        f"• <b>النبذة (Bio):</b> {bio}\n"
        f"• <b>عدد الطلبات:</b> {rec.get('requests', 0)}\n"
        f"• <b>أول دخول:</b> {html.escape(rec.get('first_seen', 'غير مسجل'))}\n"
        f"• <b>آخر ظهور:</b> {html.escape(rec.get('last_seen', 'غير مسجل'))}"
        "</blockquote>"
    )

    kb = InlineKeyboardMarkup([
        [_btn("👤 فتح البروفايل في تلغرام", url=f"tg://user?id={uid}", style="primary")]
    ])

    try:
        photos = await context.bot.get_user_profile_photos(uid, limit=1)
        if photos and photos.total_count > 0:
            photo_fid = photos.photos[0][-1].file_id
            await update.message.reply_photo(
                photo=photo_fid,
                caption=info_text,
                parse_mode="HTML",
                reply_markup=kb,
            )
            return
    except Exception:
        pass

    await update.message.reply_text(info_text, parse_mode="HTML", reply_markup=kb)


async def backup_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    if await do_backup(context.bot, "يدوي"):
        mark_clean()
        await update.message.reply_text("✅ تم إرسال النسخة إلى القناة وتثبيتها.")
        return
    st = await get_stats()
    blob = json.dumps(st, ensure_ascii=False, indent=1).encode("utf-8")
    await update.message.reply_document(
        document=io.BytesIO(blob), filename="bot_stats.json",
        caption="قناة النسخ غير مضبوطة أو فشل الإرسال، احفظ هذا الملف يدوياً.")


async def restore_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    data = await restore_stats(context.bot)
    if data:
        await update.message.reply_text(
            f"✅ <b>تمت الاستعادة بنجاح</b>\n"
            f"• الطلبة: {len(data['users'])}\n"
            f"• العمليات: {data['requests_count']}\n"
            f"• الملازم المتاحة: {lectures_total()} (الأولى: {lectures_total(1)} | الثانية: {lectures_total(2)})",
            parse_mode="HTML",
        )
    else:
        await update.message.reply_text(
            "لم أجد نسخة مثبّتة في القناة. يمكنك إرسال ملف bot_stats.json هنا مباشرة.")


async def getid_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    context.user_data["await_forward"] = True
    await update.message.reply_text(
        "أعد توجيه أي رسالة من القناة الآن، وسأخبرك بمعرّفها.")


async def _broadcast_worker(bot, ids: list[int], text: str, admin_id: int) -> None:
    sent, failed, blocked = 0, 0, []
    for uid in ids:
        try:
            await bot.send_message(uid, text)
            sent += 1
        except Forbidden:
            blocked.append(uid)
            failed += 1
        except RetryAfter as e:
            await asyncio.sleep(e.retry_after + 1)
            try:
                await bot.send_message(uid, text)
                sent += 1
            except Exception:
                failed += 1
        except Exception:
            failed += 1
        await asyncio.sleep(0.03)
    await remove_users(blocked)
    try:
        await bot.send_message(
            admin_id,
            f"✅ <b>انتهى الإرسال الجماعي</b>\n"
            f"• نجح: {sent}\n• فشل: {failed}\n• حُذف (حاظرون): {len(blocked)}",
            parse_mode="HTML",
        )
    except Exception:
        pass


async def broadcast_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id != ADMIN_ID:
        return
    text = " ".join(context.args).strip()
    if not text:
        await update.message.reply_text("اكتب النص بعد الأمر:\n<code>/broadcast مرحباً بالطلبة</code>",
                                        parse_mode="HTML")
        return
    st = await get_stats()
    ids = [int(u) for u in st["users"].keys() if str(u) != str(ADMIN_ID)]
    await update.message.reply_text(f"بدأ الإرسال إلى {len(ids)} مستخدم…")
    asyncio.create_task(_broadcast_worker(context.bot, ids, text, ADMIN_ID))


# ===================== أزرار الملازم والاختبار منها (بالواجهة الأصلية) =====================

async def lectures_menu(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    await q.answer()
    context.user_data.pop("state", None)
    stage = _get_user_stage(context)
    await q.edit_message_text(
        f"📂 الملازم والمحاضرات — {_stage_name(stage)}\n\n"
        "اختر المادة، ثم رقم المحاضرة.\n"
        "الرقم بين قوسين هو عدد المحاضرات المتوفرة حالياً، "
        "والمواد التي تحمل عبارة (ملزمة كاملة) تحتوي على كامل المادة في ملزمة واحدة.",
        reply_markup=lectures_kb(stage),
    )


async def lecture_subject(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    await q.answer()
    key = q.data.split(":", 1)[1]
    name = LECTURE_SUBJECTS.get(key)
    stage = _get_user_stage(context)
    if name is None:
        await q.edit_message_text("هذه المادة لم تعد متاحة.", reply_markup=lectures_kb(stage))
        return

    if is_full_booklet(key):
        has_full = bool(get_subject_lectures(key).get(1))
        if has_full:
            body_txt = (
                f"📖 {name}\n\n"
                "✅ هذه المادة تحتوي على ملزمة واحدة شاملة لكامل المادة.\n\n"
                "اضغط على الزر أدناه لتحميل الملزمة كاملة:"
            )
        else:
            body_txt = (
                f"📖 {name}\n\n"
                "❌ الملزمة الشاملة لهذه المادة غير متوفرة بعد، ستُضاف حين تصل من الدكتور."
            )
        await q.edit_message_text(body_txt, reply_markup=lecture_numbers_kb(key))
        return

    ready = len(get_subject_lectures(key))
    max_slot = subject_max_slot(key, for_admin=False)
    await q.edit_message_text(
        f"📖 {name}\n"
        f"المتوفر: {ready} من {max_slot}\n\n"
        "اختر رقم المحاضرة:\n"
        "✅ متوفرة   ❌ غير متوفرة بعد",
        reply_markup=lecture_numbers_kb(key),
    )


async def lecture_send(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    try:
        _, key, num_raw = q.data.split(":")
        num = int(num_raw)
    except ValueError:
        await q.answer()
        return

    name = LECTURE_SUBJECTS.get(key, "")
    full_mode = is_full_booklet(key)
    parts = get_subject_lectures(key).get(num, [])
    if not parts:
        empty_msg = (
            "الملزمة الشاملة لهذه المادة غير متوفرة بعد، ستُضاف حين تصل من الدكتور."
            if full_mode else
            "هذه المحاضرة غير متوفرة بعد، ستُضاف حين تصل من الدكتور."
        )
        await q.answer(empty_msg, show_alert=True)
        return

    await q.answer("جارٍ الإرسال…")
    u = q.from_user
    chat_id = q.message.chat_id
    lec_stage = _stage_name(LECTURE_STAGE.get(key, 2))
    lec_unit = "الملزمة الشاملة (كامل المادة)" if full_mode else f"المحاضرة {num}"
    try:
        total_parts = len(parts)
        for idx, part in enumerate(parts):
            await context.bot.send_chat_action(chat_id, ChatAction.UPLOAD_DOCUMENT)
            title_tag = part.get("title", "").strip()
            if total_parts > 1:
                suffix = f" (الجزء {idx + 1} من {total_parts}" + (f": {title_tag})" if title_tag else ")")
            else:
                suffix = f" ({title_tag})" if title_tag else ""
            cap = f"📚 {name} — {lec_unit}{suffix}"
            await context.bot.send_document(
                chat_id=chat_id,
                document=part["fid"],
                caption=cap[:1024],
                reply_markup=lecture_actions_kb(key, num, idx),
            )

        await record_activity(u.id, "lectures", u.full_name or "", u.username or "",
                              provider="telegram")

        if ADMIN_ID and u.id != ADMIN_ID:
            try:
                safe_name = html.escape(u.full_name or "طالب")
                uname_str = f"@{u.username}" if u.username else f"ID: <code>{u.id}</code>"
                parts_txt = f" ({total_parts} أجزاء)" if total_parts > 1 else ""
                await context.bot.send_message(
                    chat_id=ADMIN_ID,
                    text=(f"📂 <b>تحميل ملزمة</b>\n"
                          f"• <b>الطالب:</b> <a href='tg://user?id={u.id}'>{safe_name}</a> ({uname_str})\n"
                          f"• <b>المرحلة:</b> {html.escape(lec_stage)}\n"
                          f"• <b>المادة:</b> {html.escape(name)}\n"
                          f"• <b>الملف:</b> {html.escape(lec_unit)}{parts_txt}"),
                    parse_mode="HTML",
                )
            except Exception:
                pass
    except Exception:
        logger.exception("failed to send lecture %s/%s", key, num)
        await context.bot.send_message(
            chat_id,
            "تعذّر إرسال الملزمة. إن تكرر ذلك فقد يكون معرّف الملف قديماً، "
            "أبلغ المشرف عبر «تواصل وإبلاغ».")


async def lecture_ai_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يقرأ نص ملزمة PDF/Word ويولّد منها اختباراً تفاعلياً (Polls)."""
    q = update.callback_query
    u = q.from_user
    chat_id = q.message.chat_id

    try:
        _, action, key, num_str, idx_str = q.data.split(":")
        num, idx = int(num_str), int(idx_str)
    except Exception:
        await q.answer("بيانات غير صالحة.", show_alert=True)
        return

    if action != "quiz":
        await q.answer("هذا الخيار غير مفعّل حالياً.", show_alert=True)
        return

    name = LECTURE_SUBJECTS.get(key)
    parts = get_subject_lectures(key).get(num, []) if name else []
    if not name or idx < 0 or idx >= len(parts):
        await q.answer("هذه الملزمة لم تعد متوفرة.", show_alert=True)
        return

    if u.id in BUSY_USERS:
        await q.answer("طلبك السابق قيد المعالجة، انتظر انتهاءه.", show_alert=True)
        return

    if not PYPDF_OK:
        await q.answer("ميزة قراءة الملازم غير مفعّلة على الخادم بعد (أضف pypdf).", show_alert=True)
        return

    await q.answer("جارٍ قراءة الملزمة…")
    part = parts[idx]
    base_unit = "الملزمة الشاملة (كامل المادة)" if is_full_booklet(key) else f"المحاضرة {num}"
    part_label = base_unit + (f" (الجزء {idx + 1})" if len(parts) > 1 else "")
    if part.get("title"):
        part_label += f" — {part['title']}"
    lec_stage_lbl = _stage_name(LECTURE_STAGE.get(key, 2))

    BUSY_USERS.add(u.id)
    notice = None
    try:
        notice = await context.bot.send_message(
            chat_id,
            f"⏳ جارٍ قراءة محتوى <b>{html.escape(name)}</b> ({html.escape(part_label)})…",
            parse_mode="HTML",
        )
        await context.bot.send_chat_action(chat_id, ChatAction.TYPING)

        lec_text = await _get_lecture_text(context.bot, context, part["fid"])
        if len(lec_text.strip()) < 80:
            await notice.edit_text(
                "⚠️ <b>تعذّر استخراج نص كافٍ من هذه الملزمة</b>\n"
                "غالباً لأنها مصوّرة كـ Scan وليست ملفاً نصياً.\n\n"
                "<i>يمكنك تصوير أي صفحة منها وإرسالها في خدمة «🎓 شرح موضوع أو صفحة ملزمة».</i>",
                parse_mode="HTML",
                reply_markup=main_menu_kb(),
            )
            return

        sub_lang = LECTURE_LANGS.get(key, "en")

        try:
            await notice.edit_text("🎯 جارٍ إعداد اختبار تفاعلي من محتوى الملزمة…")
        except Exception:
            pass

        polls = await _generate_interactive_polls(
            subject_name=name,
            lang=sub_lang,
            source_text=lec_text,
        )
        if not polls:
            raise RuntimeError("تعذّر توليد أسئلة الاختبار التفاعلي")

        try:
            await notice.delete()
        except Exception:
            pass

        header_html = (
            "🎯 <b>اختبار تفاعلي من محتوى الملزمة</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>الملف:</b> {html.escape(part_label)}\n"
            f"• <b>عدد الأسئلة:</b> {len(polls)}\n\n"
            "<i>اضغط على الإجابة الصحيحة لظهور النتيجة والتعليل فوراً.</i>"
        )
        sent_n = await _send_quiz_polls(context.bot, chat_id, polls, header_html)
        if sent_n == 0:
            raise RuntimeError("فشل إرسال أسئلة الاختبار")

        summary_for_ctx = "\n".join(
            f"Q{i+1}: {p['q']} | Answer: {p['options'][p['correct']]} ({p['exp']})"
            for i, p in enumerate(polls)
        )
        _save_followup_context(
            context.user_data,
            service="lec_quiz",
            subject=name,
            lang="ar" if sub_lang == "ar" else "en",
            question=f"اختبار تفاعلي من {name} — {part_label}",
            answer=summary_for_ctx,
            stage_label=lec_stage_lbl,
        )
        await context.bot.send_message(
            chat_id,
            "✅ <b>انتهت أسئلة الاختبار التفاعلي</b>\n"
            "إذا لم تفهم أي سؤال اضغط على «عندي سؤال إضافي» لمناقشته." + DISCLAIMER_HTML,
            parse_mode="HTML",
            reply_markup=followup_kb(),
        )
        await record_activity(u.id, "lec_quiz", u.full_name or "", u.username or "")

    except Exception as e:
        logger.exception("lecture_ai_callback failed")
        err_msg = str(e) if isinstance(e, RuntimeError) and len(str(e)) < 160 else "تعذّر تحليل الملزمة حالياً. أعد المحاولة بعد قليل."
        try:
            if notice is not None:
                await notice.edit_text(f"⚠️ {html.escape(err_msg)}", parse_mode="HTML",
                                       reply_markup=main_menu_kb())
            else:
                await context.bot.send_message(chat_id, f"⚠️ {html.escape(err_msg)}",
                                               parse_mode="HTML", reply_markup=main_menu_kb())
        except Exception:
            pass
    finally:
        BUSY_USERS.discard(u.id)


# ===================== أزرار المتابعة والكويز التفاعلي =====================

async def followup_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    await q.answer()
    ctx = context.user_data.get("last_context")
    if not ctx:
        await q.message.reply_text(
            "لا توجد إجابة سابقة محفوظة للمتابعة. اختر خدمة من القائمة الرئيسية:",
            reply_markup=main_menu_kb(),
        )
        return

    context.user_data["state"] = {"service": "followup"}
    await q.message.reply_text(
        f"💬 <b>وضع المتابعة والمناقشة</b> — {html.escape(ctx['subject'])}\n"
        f"{UI_LINE}\n"
        "<blockquote>"
        "اكتب سؤالك الإضافي الآن (مثلاً: «أعد شرح الخطوة الثانية بمثال أبسط» "
        "أو «قارن بينهما»)، وسأجيبك بناءً على الإجابة السابقة."
        "</blockquote>\n"
        "<i>للخروج: اضغط القائمة الرئيسية أو أرسل /cancel</i>",
        parse_mode="HTML",
        reply_markup=InlineKeyboardMarkup([
            [_btn("↩️ القائمة الرئيسية", callback_data="menu")]
        ]),
    )


async def quiz_polls_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يحوّل آخر موضوع في بنك الأسئلة إلى اختبار تفاعلي فوري (Telegram Polls)."""
    q = update.callback_query
    u = q.from_user
    chat_id = q.message.chat_id
    lquiz = context.user_data.get("last_quiz")

    if not lquiz:
        await q.answer("أنشئ بنك أسئلة أولاً ثم اضغط على هذا الزر.", show_alert=True)
        return
    if u.id in BUSY_USERS:
        await q.answer("طلبك السابق قيد المعالجة، انتظر انتهاءه.", show_alert=True)
        return

    await q.answer("جارٍ تجهيز الكويز التفاعلي…")
    BUSY_USERS.add(u.id)
    notice = None
    try:
        notice = await context.bot.send_message(chat_id, "🎯 جارٍ إنشاء أسئلة الكويز التفاعلي (Polls)…")
        await context.bot.send_chat_action(chat_id, ChatAction.TYPING)

        sub_label = lquiz["en"] if lquiz["lang"] == "en" and lquiz.get("en") else lquiz["subject"]
        polls = await _generate_interactive_polls(
            subject_name=sub_label,
            lang=lquiz["lang"],
            topic=lquiz["topic"],
        )
        if not polls:
            raise RuntimeError("تعذّر توليد الكويز التفاعلي")

        try:
            await notice.delete()
        except Exception:
            pass

        header_html = (
            "🎯 <b>اختبار تفاعلي</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المادة:</b> {html.escape(lquiz['subject'])}\n"
            f"• <b>الموضوع:</b> {html.escape(lquiz['topic'])}\n"
            f"• <b>عدد الأسئلة:</b> {len(polls)}\n\n"
            "<i>اختر الإجابة لظهور النتيجة والتعليل فوراً.</i>"
        )
        sent_n = await _send_quiz_polls(context.bot, chat_id, polls, header_html)
        if sent_n == 0:
            raise RuntimeError("فشل إرسال الأسئلة التفاعلية")

        summary_for_ctx = "\n".join(
            f"Q{i+1}: {p['q']} | Answer: {p['options'][p['correct']]} ({p['exp']})"
            for i, p in enumerate(polls)
        )
        _save_followup_context(
            context.user_data,
            service="quiz_poll",
            subject=lquiz["subject"],
            lang=lquiz["lang"],
            question=lquiz["topic"],
            answer=summary_for_ctx,
            code=lquiz.get("code"),
            stage_label=lquiz.get("stage_label", ""),
        )
        await context.bot.send_message(
            chat_id,
            "✅ <b>انتهى الكويز التفاعلي</b>\n"
            "يمكنك طرح سؤال إضافي حول أي سؤال لم تفهمه." + DISCLAIMER_HTML,
            parse_mode="HTML",
            reply_markup=followup_kb(),
        )
        await record_activity(u.id, "quiz_poll", u.full_name or "", u.username or "",
                              lquiz.get("code"))
    except Exception:
        logger.exception("quiz_polls_callback failed")
        fail_txt = "تعذّر إنشاء الكويز التفاعلي حالياً. أعد المحاولة بعد قليل."
        try:
            if notice is not None:
                await notice.edit_text(fail_txt, reply_markup=main_menu_kb())
            else:
                await context.bot.send_message(chat_id, fail_txt, reply_markup=main_menu_kb())
        except Exception:
            pass
    finally:
        BUSY_USERS.discard(u.id)


# ===================== إدارة الملازم للمشرف (الأولى + الثانية + الملزمة الشاملة) =====================

async def _render_admin_delsub(q, key: str) -> None:
    """يعرض محاضرات مادة معيّنة في لوحة إدارة المشرف مع زر التبديل بين الشاملة والمتعددة."""
    name = LECTURE_SUBJECTS.get(key, key)
    st_num = LECTURE_STAGE.get(key, 2)
    full_mode = is_full_booklet(key)
    have = get_subject_lectures(key)
    if not have:
        await q.edit_message_text(
            "لا توجد ملازم مرفوعة في هذه المادة.",
            reply_markup=InlineKeyboardMarkup([
                [_btn("↩️ رجوع للمواد", callback_data=f"adm_lec_delstage:{st_num}")]
            ]),
        )
        return

    btns = []
    for n in sorted(have.keys()):
        cnt = len(have[n])
        if full_mode and n == 1:
            lbl = f"📘 الملزمة الشاملة ({cnt} أجزاء)" if cnt > 1 else "📘 الملزمة الشاملة"
        else:
            lbl = f"🗂 محاضرة {n} ({cnt} أجزاء)" if cnt > 1 else f"🗂 محاضرة {n}"
        btns.append(_btn(lbl, callback_data=f"adm_lec_manage:{key}:{n}", style="primary"))
    rows = [btns[i:i + 3] for i in range(0, len(btns), 3)]

    if full_mode:
        rows.append([_btn("📑 تحويل إلى نظام المحاضرات المتعددة",
                          callback_data=f"adm_lec_setfull:{key}:0")])
    else:
        rows.append([_btn("📘 تعيين كملزمة شاملة (كامل المادة)",
                          callback_data=f"adm_lec_setfull:{key}:1", style="success")])

    rows.append([_btn("↩️ رجوع للمواد", callback_data=f"adm_lec_delstage:{st_num}")])
    mode_lbl = "ملزمة واحدة شاملة (كامل المادة)" if full_mode else "محاضرات متعددة"
    await q.edit_message_text(
        f"📖 <b>{html.escape(name)}</b> ({_stage_name(st_num)})\n"
        f"{UI_LINE}\n"
        f"• <b>وضع العرض للطلاب:</b> {mode_lbl}\n\n"
        "اختر المحاضرة لإدارة أجزائها أو حذفها:",
        parse_mode="HTML",
        reply_markup=InlineKeyboardMarkup(rows),
    )


async def _render_admin_sub_upload(q, key: str) -> None:
    """يعرض خيارات حفظ الملف المرفوع في مادة معيّنة (ملزمة شاملة أو رقم محاضرة)."""
    name = LECTURE_SUBJECTS.get(key, key)
    st_num = LECTURE_STAGE.get(key, 2)
    full_mode = is_full_booklet(key)
    have = get_subject_lectures(key)

    if full_mode:
        existing = have.get(1, [])
        if existing:
            lbl = f"🔄 تحديث/إضافة جزء للملزمة الشاملة ({len(existing)})"
            st_btn = "primary"
        else:
            lbl = "📘 حفظ كملزمة شاملة (كامل المادة)"
            st_btn = "success"
        rows = [
            [_btn(lbl, callback_data=f"adm_lec_fullsave:{key}", style=st_btn)],
            [_btn("📑 تحويل المادة إلى محاضرات متعددة (1، 2، 3…)",
                  callback_data=f"adm_lec_setfull_up:{key}:0")],
            [
                _btn("↩️ المواد", callback_data=f"adm_lec_stage:{st_num}"),
                _btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger"),
            ],
        ]
        await q.edit_message_text(
            f"📖 <b>{html.escape(name)}</b> ({_stage_name(st_num)})\n"
            f"{UI_LINE}\n"
            "هذه المادة مضبوطة كـ <b>ملزمة واحدة شاملة لكامل المادة</b>.\n"
            "اضغط الزر أدناه لحفظ الملف فيها:",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    max_slot = subject_max_slot(key, for_admin=True)
    btns = []
    for n in range(1, max_slot + 1):
        existing = have.get(n, [])
        if len(existing) > 1:
            lbl = f"🔄 محاضرة {n} ({len(existing)})"
            st_btn = "primary"
        elif existing:
            lbl = f"🔄 محاضرة {n}"
            st_btn = "primary"
        else:
            lbl = f"➕ محاضرة {n}"
            st_btn = "success"
        btns.append(_btn(lbl, callback_data=f"adm_lec_save:{key}:{n}", style=st_btn))

    rows = [
        [_btn("📘 حفظ كملزمة شاملة (كامل المادة — خانة واحدة)",
              callback_data=f"adm_lec_fullsave:{key}", style="success")]
    ]
    rows += [btns[i:i + 4] for i in range(0, len(btns), 4)]
    rows.append([
        _btn("↩️ المواد", callback_data=f"adm_lec_stage:{st_num}"),
        _btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger"),
    ])

    await q.edit_message_text(
        f"📖 <b>{html.escape(name)}</b> ({_stage_name(st_num)})\n"
        f"{UI_LINE}\n"
        "اختر <b>حفظ كملزمة شاملة</b> إن كان الملف يغطي كامل المادة، "
        "أو اختر رقم المحاضرة:\n"
        "<i>(➕ إضافة جديدة | 🔄 موجودة مسبقاً: إضافة جزء أو استبدال جزء محدد)</i>",
        parse_mode="HTML",
        reply_markup=InlineKeyboardMarkup(rows),
    )


async def _render_lecture_manage(q, key: str, num: int) -> None:
    """يعرض شاشة إدارة أجزاء محاضرة معيّنة (تسمية أو حذف جزء محدد أو حذف الكل)."""
    name = LECTURE_SUBJECTS.get(key, key)
    st_lbl = _stage_name(LECTURE_STAGE.get(key, 2))
    unit_lbl = "الملزمة الشاملة" if (is_full_booklet(key) and num == 1) else f"المحاضرة {num}"
    parts = get_subject_lectures(key).get(num, [])
    if not parts:
        kb = InlineKeyboardMarkup([
            [_btn("↩️ رجوع للمادة", callback_data=f"adm_lec_delsub:{key}")],
            [_btn("✕ إغلاق", callback_data="adm_lec_cancel", style="danger")],
        ])
        await q.edit_message_text(
            f"لا توجد ملفات متبقية في <b>{unit_lbl}</b> من مادة <b>{html.escape(name)}</b>.",
            parse_mode="HTML",
            reply_markup=kb,
        )
        return

    lines = [
        f"📖 <b>{html.escape(name)}</b> ({html.escape(st_lbl)})",
        f"{UI_LINE}",
        f"🗂 إدارة <b>{unit_lbl}</b> (عدد الأجزاء: {len(parts)}):",
        "",
    ]
    rows: list[list[InlineKeyboardButton]] = []
    for idx, p in enumerate(parts):
        t = p.get("title", "").strip()
        desc = f" — {html.escape(t)}" if t else ""
        lines.append(f"• الجزء {idx + 1}{desc}")
        rows.append([
            _btn(f"🏷 تسمية جزء {idx + 1}", callback_data=f"adm_lec_rename:{key}:{num}:{idx}", style="primary"),
            _btn(f"🗑 حذف جزء {idx + 1}", callback_data=f"adm_lec_delpart:{key}:{num}:{idx}", style="danger"),
        ])
    if len(parts) > 1:
        rows.append([_btn(f"🗑 حذف {unit_lbl} بالكامل", callback_data=f"adm_lec_deldo:{key}:{num}", style="danger")])
    rows.append([_btn("↩️ رجوع للمحاضرات", callback_data=f"adm_lec_delsub:{key}")])

    await q.edit_message_text(
        "\n".join(lines),
        parse_mode="HTML",
        reply_markup=InlineKeyboardMarkup(rows),
    )


async def admin_lecture_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """معالج خاص بالمشرف لإدارة الملازم: إضافة، تعيين الشاملة، استبدال جزء أو الكل، تسمية، وحذف."""
    q = update.callback_query
    if q.from_user.id != ADMIN_ID:
        await q.answer("غير مصرح لك.", show_alert=True)
        return

    data = q.data or ""

    if data == "adm_lec_cancel":
        context.user_data.pop("pending_lecture_fid", None)
        context.user_data.pop("pending_lecture_full", None)
        context.user_data.pop("await_part_title", None)
        await q.answer("تم الإغلاق")
        await q.edit_message_text("تم إغلاق نافذة إدارة الملازم.")
        return

    # ─── مسار إدارة وحذف وتسمية وتعيين الملازم الشاملة ───
    if data == "adm_lec_del_menu":
        await q.answer()
        rows = [
            [_btn(f"🎓 المرحلة الأولى ({lectures_total(1)} محاضرة)", callback_data="adm_lec_delstage:1", style="primary")],
            [_btn(f"🎓 المرحلة الثانية ({lectures_total(2)} محاضرة)", callback_data="adm_lec_delstage:2", style="primary")],
            [_btn("✕ إغلاق", callback_data="adm_lec_cancel", style="danger")],
        ]
        await q.edit_message_text(
            "📂 <b>إدارة الملازم المرفوعة</b>\n"
            f"{UI_LINE}\n"
            "اختر المرحلة لإدارة محاضراتها (حذف، تسمية الأجزاء، أو تعيين ملزمة شاملة):",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    if data.startswith("adm_lec_delstage:"):
        await q.answer()
        st_num = int(data.split(":", 1)[1])
        rows = []
        for key in stage_lecture_keys(st_num):
            name = LECTURE_SUBJECTS[key]
            have = get_subject_lectures(key)
            cnt = len(have)
            if cnt > 0:
                tag = " (ملزمة كاملة)" if is_full_booklet(key) else f" ({cnt} متوفرة)"
                rows.append([_btn(
                    f"▸ {name}{tag}",
                    callback_data=f"adm_lec_delsub:{key}",
                    style="primary",
                )])
        if not rows:
            rows = [[_btn("↩️ رجوع للمراحل", callback_data="adm_lec_del_menu")]]
            await q.edit_message_text(
                f"لا توجد أي ملازم مرفوعة حالياً في <b>{_stage_name(st_num)}</b>.",
                parse_mode="HTML",
                reply_markup=InlineKeyboardMarkup(rows),
            )
            return
        rows.append([_btn("↩️ رجوع للمراحل", callback_data="adm_lec_del_menu")])
        rows.append([_btn("✕ إغلاق", callback_data="adm_lec_cancel", style="danger")])
        await q.edit_message_text(
            f"📂 <b>ملازم {_stage_name(st_num)}</b>\n"
            f"{UI_LINE}\n"
            "اختر المادة لإدارة محاضراتها:",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    if data.startswith("adm_lec_delsub:"):
        await q.answer()
        key = data.split(":", 1)[1]
        await _render_admin_delsub(q, key)
        return

    if data.startswith("adm_lec_setfull:"):
        _, key, val = data.split(":")
        name = LECTURE_SUBJECTS.get(key, key)
        val_clean = "1" if val == "1" else "0"
        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[FULL_BOOKLET_KEY] = val_clean
            await asyncio.to_thread(_write_stats_file, st_data)

        label = "تعيين ملزمة شاملة" if val_clean == "1" else "تحويل لمحاضرات متعددة"
        await q.answer("تم تحديث وضع المادة ✅")
        backed_up = await do_backup(context.bot, f"{label}: {name}")
        if backed_up:
            mark_clean()
        await _render_admin_delsub(q, key)
        return

    if data.startswith("adm_lec_manage:"):
        await q.answer()
        _, key, num_str = data.split(":")
        await _render_lecture_manage(q, key, int(num_str))
        return

    if data.startswith("adm_lec_rename:"):
        await q.answer()
        _, key, num_str, idx_str = data.split(":")
        num, idx = int(num_str), int(idx_str)
        name = LECTURE_SUBJECTS.get(key, key)
        parts = get_subject_lectures(key).get(num, [])
        if idx < 0 or idx >= len(parts):
            await q.edit_message_text("هذا الجزء لم يعد موجوداً.")
            return
        cur_title = parts[idx].get("title", "").strip() or "بدون اسم مخصص"
        context.user_data["await_part_title"] = {"key": key, "num": num, "idx": idx}
        await q.edit_message_text(
            f"🏷 <b>تسمية جزء محاضرة</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>المحاضرة:</b> {num} — الجزء {idx + 1}\n"
            f"• <b>الاسم الحالي:</b> {html.escape(cur_title)}\n\n"
            "أرسل الآن الاسم المخصص لهذا الجزء (مثلاً: <code>الجزء النظري</code> أو <code>أمثلة محلولة</code>).\n"
            "لإزالة الاسم أرسل: <code>-</code> | للإلغاء: <code>/cancel</code>",
            parse_mode="HTML",
        )
        return

    if data.startswith("adm_lec_delpart:"):
        _, key, num_str, idx_str = data.split(":")
        num, idx = int(num_str), int(idx_str)
        name = LECTURE_SUBJECTS.get(key, key)
        parts = get_subject_lectures(key).get(num, [])
        if idx < 0 or idx >= len(parts):
            await q.answer("هذا الجزء غير موجود.", show_alert=True)
            return

        parts.pop(idx)
        val_to_save = _serialize_parts(parts)

        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[str(num)] = val_to_save
            await asyncio.to_thread(_write_stats_file, st_data)

        await q.answer(f"تم حذف الجزء {idx + 1} 🗑")
        backed_up = await do_backup(context.bot, f"حذف جزء {idx + 1} من {name} #{num}")
        if backed_up:
            mark_clean()
        await _render_lecture_manage(q, key, num)
        return

    if data.startswith("adm_lec_deldo:"):
        _, key, num_str = data.split(":")
        num = int(num_str)
        name = LECTURE_SUBJECTS.get(key, key)
        unit_lbl = "الملزمة الشاملة" if (is_full_booklet(key) and num == 1) else f"المحاضرة {num}"

        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[str(num)] = DELETED_MARKER
            await asyncio.to_thread(_write_stats_file, st_data)

        await q.answer("تم الحذف 🗑")
        backed_up = await do_backup(context.bot, f"حذف ملزمة {name} #{num}")
        if backed_up:
            mark_clean()
            backup_msg = "وتم تحديث النسخة الاحتياطية في القناة ✅"
        else:
            backup_msg = "⚠️ تذكّر عمل /backup لتحديث النسخة الاحتياطية."

        await q.edit_message_text(
            f"✅ تم حذف <b>{unit_lbl}</b> بالكامل من مادة <b>{html.escape(name)}</b>.\n{backup_msg}",
            parse_mode="HTML",
        )
        return

    # ─── مسار رفع/إضافة ملزمة جديدة (اختيار المرحلة ← المادة ← ملزمة شاملة أو رقم محاضرة) ───
    fid = context.user_data.get("pending_lecture_fid")
    if not fid:
        await q.answer("انتهت صلاحية الملف، أرسله مرة أخرى.", show_alert=True)
        return

    if data == "adm_lec_stage_pick":
        await q.answer()
        rows = [
            [_btn("🎓 المرحلة الأولى", callback_data="adm_lec_stage:1", style="primary")],
            [_btn("🎓 المرحلة الثانية", callback_data="adm_lec_stage:2", style="primary")],
            [_btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger")],
        ]
        await q.edit_message_text(
            "📌 <b>اختر المرحلة لإضافة هذه الملزمة إليها:</b>",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    if data.startswith("adm_lec_stage:"):
        await q.answer()
        st_num = int(data.split(":", 1)[1])
        rows = [
            [_btn(f"▸ {LECTURE_SUBJECTS[key]}", callback_data=f"adm_lec_sub:{key}", style="primary")]
            for key in stage_lecture_keys(st_num)
        ]
        rows.append([
            _btn("↩️ المراحل", callback_data="adm_lec_stage_pick"),
            _btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger"),
        ])
        await q.edit_message_text(
            f"🎓 <b>{_stage_name(st_num)}</b>\n"
            f"{UI_LINE}\n"
            "اختر المادة لإضافة هذه الملزمة إليها:",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    if data.startswith("adm_lec_sub:"):
        await q.answer()
        context.user_data.pop("pending_lecture_full", None)
        key = data.split(":", 1)[1]
        await _render_admin_sub_upload(q, key)
        return

    if data.startswith("adm_lec_setfull_up:"):
        _, key, val = data.split(":")
        val_clean = "1" if val == "1" else "0"
        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[FULL_BOOKLET_KEY] = val_clean
            await asyncio.to_thread(_write_stats_file, st_data)
        await q.answer("تم تحديث وضع المادة ✅")
        await _render_admin_sub_upload(q, key)
        return

    if data.startswith("adm_lec_fullsave:"):
        key = data.split(":", 1)[1]
        name = LECTURE_SUBJECTS.get(key, key)
        st_lbl = _stage_name(LECTURE_STAGE.get(key, 2))
        existing = get_subject_lectures(key).get(1, [])

        if existing:
            await q.answer()
            context.user_data["pending_lecture_full"] = True
            next_part = len(existing) + 1
            rows: list[list[InlineKeyboardButton]] = [
                [_btn(
                    f"➕ إضافة كجزء {next_part} للملزمة الشاملة",
                    callback_data=f"adm_lec_mode:{key}:1:append",
                    style="success",
                )]
            ]
            if len(existing) > 1:
                for idx, p in enumerate(existing):
                    t = p.get("title", "").strip()
                    t_lbl = f" ({t[:18]})" if t else ""
                    rows.append([_btn(
                        f"🔄 استبدال الجزء {idx + 1} فقط{t_lbl}",
                        callback_data=f"adm_lec_reppart:{key}:1:{idx}",
                        style="primary",
                    )])
            rows.append([_btn(
                "🔄 استبدال الملزمة الشاملة بهذا الملف",
                callback_data=f"adm_lec_mode:{key}:1:replace",
                style="danger",
            )])
            rows.append([
                _btn("↩️ رجوع", callback_data=f"adm_lec_sub:{key}"),
                _btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger"),
            ])
            await q.edit_message_text(
                f"📖 <b>{html.escape(name)}</b> ({st_lbl})\n"
                f"الخانة الأساسية تحتوي حالياً على <b>{len(existing)}</b> ملف.\n"
                "سيتم اعتماد المادة كـ <b>ملزمة شاملة لكامل المادة</b> — ماذا تريد أن تفعل؟",
                parse_mode="HTML",
                reply_markup=InlineKeyboardMarkup(rows),
            )
            return

        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[FULL_BOOKLET_KEY] = "1"
            subj_dict["1"] = _serialize_parts([{"fid": fid, "title": ""}])
            await asyncio.to_thread(_write_stats_file, st_data)

        context.user_data.pop("pending_lecture_fid", None)
        context.user_data.pop("pending_lecture_full", None)
        await q.answer("تم حفظ الملزمة الشاملة ✅")

        backed_up = await do_backup(context.bot, f"إضافة الملزمة الشاملة: {name}")
        if backed_up:
            mark_clean()
            backup_msg = "وتم حفظ نسخة احتياطية في القناة تلقائياً ✅"
        else:
            backup_msg = "⚠️ تذكّر عمل /backup لحفظها في القناة."

        kb = InlineKeyboardMarkup([
            [_btn("🏷 وضع اسم مخصص للملزمة", callback_data=f"adm_lec_rename:{key}:1:0", style="primary")]
        ])
        await q.edit_message_text(
            f"✅ <b>تم تفعيل الملزمة الشاملة لكامل المادة فوراً</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المرحلة:</b> {st_lbl}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>الوضع:</b> ملزمة واحدة شاملة (كامل المادة)\n"
            f"{backup_msg}",
            parse_mode="HTML",
            reply_markup=kb,
        )
        return

    if data.startswith("adm_lec_save:"):
        context.user_data.pop("pending_lecture_full", None)
        _, key, num_str = data.split(":")
        num = int(num_str)
        name = LECTURE_SUBJECTS.get(key, key)
        st_lbl = _stage_name(LECTURE_STAGE.get(key, 2))
        existing = get_subject_lectures(key).get(num, [])

        if existing:
            await q.answer()
            next_part = len(existing) + 1
            rows: list[list[InlineKeyboardButton]] = [
                [_btn(
                    f"➕ إضافة كجزء {next_part} (يُبقي السابق)",
                    callback_data=f"adm_lec_mode:{key}:{num}:append",
                    style="success",
                )]
            ]
            if len(existing) > 1:
                for idx, p in enumerate(existing):
                    t = p.get("title", "").strip()
                    t_lbl = f" ({t[:18]})" if t else ""
                    rows.append([_btn(
                        f"🔄 استبدال الجزء {idx + 1} فقط{t_lbl}",
                        callback_data=f"adm_lec_reppart:{key}:{num}:{idx}",
                        style="primary",
                    )])
            rows.append([_btn(
                "🔄 استبدال الكل بهذا الملف",
                callback_data=f"adm_lec_mode:{key}:{num}:replace",
                style="danger",
            )])
            rows.append([
                _btn("↩️ رجوع", callback_data=f"adm_lec_sub:{key}"),
                _btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger"),
            ])
            await q.edit_message_text(
                f"📖 <b>{html.escape(name)}</b> ({st_lbl})\n"
                f"المحاضرة <b>{num}</b> تحتوي حالياً على <b>{len(existing)}</b> ملف.\n\n"
                "ماذا تريد أن تفعل بهذا الملف الجديد؟",
                parse_mode="HTML",
                reply_markup=InlineKeyboardMarkup(rows),
            )
            return

        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[str(num)] = _serialize_parts([{"fid": fid, "title": ""}])
            await asyncio.to_thread(_write_stats_file, st_data)

        context.user_data.pop("pending_lecture_fid", None)
        await q.answer("تم الحفظ بنجاح ✅")

        backed_up = await do_backup(context.bot, f"إضافة ملزمة {name} #{num}")
        if backed_up:
            mark_clean()
            backup_msg = "وتم حفظ نسخة احتياطية في القناة تلقائياً ✅"
        else:
            backup_msg = "⚠️ تذكّر عمل /backup لحفظها في القناة."

        kb = InlineKeyboardMarkup([
            [_btn("🏷 وضع اسم مخصص لهذا الملف", callback_data=f"adm_lec_rename:{key}:{num}:0", style="primary")]
        ])
        await q.edit_message_text(
            f"✅ <b>تم تفعيل الملزمة للطلاب فوراً</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المرحلة:</b> {st_lbl}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>المحاضرة:</b> {num}\n"
            f"{backup_msg}",
            parse_mode="HTML",
            reply_markup=kb,
        )
        return

    if data.startswith("adm_lec_reppart:"):
        _, key, num_str, idx_str = data.split(":")
        num, idx = int(num_str), int(idx_str)
        name = LECTURE_SUBJECTS.get(key, key)
        st_lbl = _stage_name(LECTURE_STAGE.get(key, 2))
        existing = get_subject_lectures(key).get(num, [])
        if idx < 0 or idx >= len(existing):
            await q.answer("هذا الجزء غير موجود.", show_alert=True)
            return

        mark_full = bool(context.user_data.pop("pending_lecture_full", False))
        old_title = existing[idx].get("title", "")
        existing[idx] = {"fid": fid, "title": old_title}
        val_to_save = _serialize_parts(existing)

        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            if mark_full:
                subj_dict[FULL_BOOKLET_KEY] = "1"
            subj_dict[str(num)] = val_to_save
            await asyncio.to_thread(_write_stats_file, st_data)

        context.user_data.pop("pending_lecture_fid", None)
        await q.answer("تم الاستبدال بنجاح ✅")

        backed_up = await do_backup(context.bot, f"استبدال جزء {idx + 1} من {name} #{num}")
        if backed_up:
            mark_clean()
            backup_msg = "وتم حفظ نسخة احتياطية في القناة تلقائياً ✅"
        else:
            backup_msg = "⚠️ تذكّر عمل /backup لحفظها في القناة."

        unit_lbl = "الملزمة الشاملة" if (mark_full or is_full_booklet(key)) else f"المحاضرة {num}"
        kb = InlineKeyboardMarkup([
            [_btn(f"🏷 تعديل اسم الجزء {idx + 1}", callback_data=f"adm_lec_rename:{key}:{num}:{idx}", style="primary")]
        ])
        await q.edit_message_text(
            f"✅ <b>تم استبدال الجزء {idx + 1} فقط بنجاح</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المرحلة:</b> {st_lbl}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>الملف:</b> {unit_lbl} (إجمالي الأجزاء: {len(existing)})\n"
            f"{backup_msg}",
            parse_mode="HTML",
            reply_markup=kb,
        )
        return

    if data.startswith("adm_lec_mode:"):
        _, key, num_str, mode = data.split(":")
        num = int(num_str)
        name = LECTURE_SUBJECTS.get(key, key)
        st_lbl = _stage_name(LECTURE_STAGE.get(key, 2))
        existing = get_subject_lectures(key).get(num, [])
        mark_full = bool(context.user_data.pop("pending_lecture_full", False))
        full_now = mark_full or is_full_booklet(key)
        unit_lbl = "الملزمة الشاملة (كامل المادة)" if full_now else f"المحاضرة {num}"

        if mode == "append":
            new_parts = existing + [{"fid": fid, "title": ""}]
            target_idx = len(new_parts) - 1
            title_msg = f"تمت إضافة الجزء {len(new_parts)} بنجاح"
            backup_label = f"إضافة جزء {len(new_parts)} لملزمة {name} #{num}"
        else:
            new_parts = [{"fid": fid, "title": ""}]
            target_idx = 0
            title_msg = "تم استبدال الملف بنجاح"
            backup_label = f"استبدال ملزمة {name} #{num}"

        val_to_save = _serialize_parts(new_parts)
        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            if mark_full:
                subj_dict[FULL_BOOKLET_KEY] = "1"
            subj_dict[str(num)] = val_to_save
            await asyncio.to_thread(_write_stats_file, st_data)

        context.user_data.pop("pending_lecture_fid", None)
        await q.answer("تم الحفظ بنجاح ✅")

        backed_up = await do_backup(context.bot, backup_label)
        if backed_up:
            mark_clean()
            backup_msg = "وتم حفظ نسخة احتياطية في القناة تلقائياً ✅"
        else:
            backup_msg = "⚠️ تذكّر عمل /backup لحفظها في القناة."

        kb = InlineKeyboardMarkup([
            [_btn(
                f"🏷 وضع اسم مخصص للجزء {target_idx + 1}",
                callback_data=f"adm_lec_rename:{key}:{num}:{target_idx}",
                style="primary",
            )]
        ])
        await q.edit_message_text(
            f"✅ <b>{title_msg}</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المرحلة:</b> {st_lbl}\n"
            f"• <b>المادة:</b> {html.escape(name)}\n"
            f"• <b>الملف:</b> {unit_lbl} (إجمالي الأجزاء الآن: {len(new_parts)})\n"
            f"{backup_msg}",
            parse_mode="HTML",
            reply_markup=kb,
        )
# ===================== الأزرار العامة =====================

async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    data = q.data or ""
    await q.answer()

    if data == "noop":
        return

    if data.startswith("set_stage:"):
        try:
            chosen = int(data.split(":", 1)[1])
        except ValueError:
            chosen = 2
        if chosen not in STAGES:
            chosen = 2
        context.user_data["stage"] = chosen
        context.user_data.pop("state", None)
        await q.edit_message_text(
            welcome_text(chosen),
            reply_markup=main_menu_kb(),
            parse_mode="HTML",
        )
        return

    if data == "stage:toggle":
        cur = _get_user_stage(context)
        nxt = 2 if cur == 1 else 1
        context.user_data["stage"] = nxt
        context.user_data.pop("state", None)
        await q.edit_message_text(
            _settings_text(context),
            reply_markup=settings_kb(context),
            parse_mode="HTML",
        )
        return

    if data == "menu":
        context.user_data.pop("state", None)
        stage = _get_user_stage(context)
        await q.edit_message_text(welcome_text(stage), reply_markup=main_menu_kb(),
                                  parse_mode="HTML")
        return

    if data == "support":
        context.user_data["state"] = {"service": "support"}
        await q.edit_message_text(
            "✉️ <b>التواصل مع المشرف والإبلاغ</b>\n"
            f"{UI_LINE}\n"
            "<blockquote>"
            "أرسل رسالتك الآن (ملاحظة، اقتراح، أو إبلاغ عن نقص في ملزمة أو خطأ)، "
            "ويمكنك إرسال نص أو صورة مع تعليق، وسيصلك الرد هنا مباشرة."
            "</blockquote>\n"
            "<i>للإلغاء: /cancel</i>",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup([
                [_btn("↩️ القائمة الرئيسية", callback_data="menu")]
            ]),
        )
        return

    if data == "settings":
        await q.edit_message_text(
            _settings_text(context),
            reply_markup=settings_kb(context),
            parse_mode="HTML",
        )
        return

    if data == "cover:toggle":
        context.user_data["cover"] = not context.user_data.get("cover", False)
        on = context.user_data["cover"]
        if context.user_data.get("last_report"):
            has_fu = bool(context.user_data.get("last_context"))
            await q.edit_message_text(
                f"صفحة الغلاف أصبحت <b>{'مفعّلة ✅' if on else 'معطّلة ❌'}</b>.\n"
                "اختر صيغة التحميل:",
                parse_mode="HTML",
                reply_markup=download_kb(context, with_followup=has_fu),
            )
        else:
            await q.edit_message_text(
                _settings_text(context),
                parse_mode="HTML",
                reply_markup=settings_kb(context),
            )
        return

    if data.startswith("svc:"):
        svc = data.split(":", 1)[1]
        if svc not in SYS_BUILDERS:
            return
        stage = _get_user_stage(context)
        if not has_subjects(svc, stage):
            await q.edit_message_text(
                f"لا توجد مواد متاحة لهذه الخدمة في {_stage_name(stage)} حالياً.",
                reply_markup=main_menu_kb())
            return
        context.user_data["state"] = {"service": svc}
        note = SERVICE_NOTES.get(svc, "")
        label = SERVICE_LABELS.get(svc, svc)
        await q.edit_message_text(
            f"◈ <b>{html.escape(label)}</b> — <i>{html.escape(_stage_name(stage))}</i>\n"
            f"{UI_LINE}\n"
            f"<blockquote>{html.escape(note)}</blockquote>\n"
            "اختر المادة الدراسية:\n"
            "<i>للإلغاء في أي وقت: /cancel</i>",
            parse_mode="HTML",
            reply_markup=subjects_kb(svc, stage),
        )
        return

    if data.startswith("sub:"):
        code = data.split(":", 1)[1]
        sub = SUBJECTS.get(code)
        state = context.user_data.get("state") or {}
        if sub is None:
            context.user_data.pop("state", None)
            await q.edit_message_text(STALE_SUBJECT_MSG, parse_mode="HTML",
                                      reply_markup=main_menu_kb())
            return
        if "service" not in state:
            await q.edit_message_text("انتهت صلاحية الاختيار. ابدأ من جديد.",
                                      reply_markup=main_menu_kb())
            return
        if not service_allowed(state["service"], code):
            context.user_data.pop("state", None)
            await q.edit_message_text(
                "هذه الخدمة غير متاحة لهذه المادة.\nاختر الخدمة والمادة من جديد:",
                reply_markup=main_menu_kb())
            return
        state.update({"code": code, "subject": sub["name"], "lang": sub["lang"]})
        context.user_data["state"] = state
        svc = state["service"]

        if svc == "rep":
            await q.edit_message_text(
                f"📝 <b>إنشاء تقرير أكاديمي</b>\n"
                f"{UI_LINE}\n"
                f"• <b>المادة:</b> {html.escape(sub['name'])}\n\n"
                "اختر عدد الصفحات التقريبي للتقرير:",
                parse_mode="HTML",
                reply_markup=report_pages_kb(),
            )
            return

        prompts = {
            "exp": ("أرسل اسم الموضوع الذي تريد شرحه،\n"
                    f"أو صوّر صفحة من الملزمة وأرسلها (حتى {MAX_IMAGES} صور كألبوم).\n"
                    "يمكنك إضافة تعليق مع الصورة مثل: «اشرح لي الجزء الثاني فقط»."),
            "math": f"أرسل نص المسألة، أو صوّرها وأرسلها (حتى {MAX_IMAGES} صور كألبوم).",
            "code": ("أرسل الكود نصاً (الأفضل والأدق)، أو صورة له.\n"
                     "ملاحظة: تصوير الكود من محرر بواجهة عربية قد يقلب مواضع الأقواس."),
            "quiz": "أرسل الموضوع أو الفصل المطلوب إنشاء أسئلة عنه.",
        }
        await q.edit_message_text(
            f"◈ <b>{html.escape(sub['name'])}</b>\n"
            f"{UI_LINE}\n"
            f"<blockquote>{html.escape(prompts[svc])}</blockquote>\n"
            "<i>للإلغاء: /cancel</i>",
            parse_mode="HTML",
        )
        return

    if data.startswith("reppages:"):
        state = context.user_data.get("state") or {}
        if state.get("service") != "rep" or "code" not in state:
            await q.edit_message_text("انتهت صلاحية الاختيار. ابدأ من جديد.",
                                      reply_markup=main_menu_kb())
            return
        try:
            pages = int(data.split(":", 1)[1])
        except ValueError:
            pages = 3
        pages = max(1, min(pages, 6))
        state["pages"] = pages
        context.user_data["state"] = state
        await q.edit_message_text(
            f"📝 <b>إعداد التقرير</b>\n"
            f"{UI_LINE}\n"
            f"• <b>المادة:</b> {html.escape(state['subject'])}\n"
            f"• <b>الحجم المطلوب:</b> {pages} صفحات + ورقة المصادر\n\n"
            "أرسل الآن <b>عنوان التقرير</b> المطلوب:\n"
            "<i>للإلغاء: /cancel</i>",
            parse_mode="HTML",
        )
        return

    if data.startswith("dl:"):
        fmt = data.split(":", 1)[1]
        rep = context.user_data.get("last_report")
        if not rep:
            await q.edit_message_text("لا يوجد ملف محفوظ. أنشئ تقريراً أو شرحاً جديداً.",
                                      reply_markup=main_menu_kb())
            return
        cover = context.user_data.get("cover", False)
        student = context.user_data.get("student", "")
        professor = context.user_data.get("professor", "")
        stage_lbl = rep.get("stage_label") or _stage_name(_get_user_stage(context))
        base = safe_filename(rep["title"])
        chat_id = q.message.chat_id
        u = q.from_user
        try:
            if fmt == "word":
                await context.bot.send_chat_action(chat_id, ChatAction.UPLOAD_DOCUMENT)
                blob = await asyncio.to_thread(
                    create_academic_docx, rep["title"], rep["body"], rep["subject"],
                    rep["lang"], cover, student, professor, stage_lbl)
                await context.bot.send_document(
                    chat_id, document=io.BytesIO(blob), filename=f"{base}.docx",
                    caption=f"📄 {rep['title']}")
                await record_file("word")
                fmt_label = "Word (.docx)"
            else:
                ok, why = _pdf_ready(rep["lang"])
                if not ok:
                    await context.bot.send_message(chat_id, f"تعذّر إنشاء PDF: {why}")
                    return
                await context.bot.send_chat_action(chat_id, ChatAction.UPLOAD_DOCUMENT)
                blob = await asyncio.to_thread(
                    create_academic_pdf, rep["title"], rep["body"], rep["subject"],
                    rep["lang"], cover, student, professor, stage_lbl)
                await context.bot.send_document(
                    chat_id, document=io.BytesIO(blob), filename=f"{base}.pdf",
                    caption=f"📕 {rep['title']}")
                await record_file("pdf")
                fmt_label = "PDF (.pdf)"

            if ADMIN_ID and u.id != ADMIN_ID:
                try:
                    safe_name = html.escape(u.full_name or "طالب")
                    uname_str = f"@{u.username}" if u.username else f"ID: <code>{u.id}</code>"
                    cover_txt = "مع غلاف ✅" if cover else "بدون غلاف"
                    await context.bot.send_message(
                        chat_id=ADMIN_ID,
                        text=(f"📝 <b>تحميل ملف تقرير</b>\n"
                              f"• <b>الطالب:</b> <a href='tg://user?id={u.id}'>{safe_name}</a> ({uname_str})\n"
                              f"• <b>المرحلة:</b> {html.escape(stage_lbl)}\n"
                              f"• <b>المادة:</b> {html.escape(rep['subject'])}\n"
                              f"• <b>العنوان:</b> {html.escape(rep['title'])}\n"
                              f"• <b>الصيغة:</b> {fmt_label} ({cover_txt})"),
                        parse_mode="HTML",
                    )
                except Exception:
                    pass
        except Exception as e:
            logger.exception("download failed")
            if ADMIN_ID and q.from_user.id == ADMIN_ID:
                await context.bot.send_message(
                    chat_id, f"تفاصيل الخطأ:\n{type(e).__name__}: {e}"[:3500])
            else:
                await context.bot.send_message(
                    chat_id, "حدث خطأ أثناء توليد الملف. جرّب الصيغة الأخرى.")
        return


# ===================== المصادر الحديثة والموثّقة للتقارير (الأولى + الثانية) =====================

SUBJECT_REFERENCES: dict[str, list[str]] = {
    # -- المرحلة الأولى: الكورس الأول --
    "s1_t1_prog": [
        "Bjarne Stroustrup, Programming: Principles and Practice Using C++, 3rd Edition, Addison-Wesley Professional, 2024.",
        "Paul Deitel and Harvey Deitel, C++20 for Programmers: An Objects-Natural Approach, 3rd Edition, Pearson, 2022.",
        "Tony Gaddis, Starting Out with C++ from Control Structures to Objects, 10th Edition, Pearson, 2021.",
    ],
    "s1_t1_it": [
        "Timothy J. O'Leary, Linda I. O'Leary, and Daniel A. O'Leary, Computing Essentials 2023, McGraw-Hill Education, 2023.",
        "Alan Evans, Kendall Martin, and Mary Anne Poatsy, Technology in Action Complete, 17th Edition, Pearson, 2022.",
        "J. Glenn Brookshear and Dennis Brylow, Computer Science: An Overview, 13th Edition, Pearson, 2019.",
    ],
    "s1_t1_en": [
        "Martin Hewings, Advanced Grammar in Use, 4th Edition, Cambridge University Press, 2023.",
        "Raymond Murphy, English Grammar in Use, 5th Edition, Cambridge University Press, 2019.",
        "Liz Soars, John Soars, and Paul Hancock, Headway Pre-Intermediate Student's Book, 5th Edition, Oxford University Press, 2019.",
    ],
    "s1_t1_ar": [
        "فاضل صالح السامرائي، النحو العربي: أحكام ومعانٍ، دار ابن كثير، بيروت، 2014.",
        "مجمع اللغة العربية بالقاهرة، المعجم الوسيط، الطبعة الخامسة، مكتبة الشروق الدولية، القاهرة، 2011.",
        "أحمد مختار عمر، معجم اللغة العربية المعاصرة، عالم الكتب، القاهرة، 2008.",
    ],
    "s1_t1_math": [
        "Joel Hass, Christopher Heil, Przemyslaw Bogacki, Maurice D. Weir, and George B. Thomas, Thomas' Calculus: Early Transcendentals, 15th Edition, Pearson, 2023.",
        "Howard Anton, Irl C. Bivens, and Stephen Davis, Calculus: Early Transcendentals, 12th Edition, Wiley, 2022.",
        "James Stewart, Daniel K. Clegg, and Saleem Watson, Calculus: Early Transcendentals, 9th Edition, Cengage Learning, 2020.",
    ],
    "s1_t1_econ": [
        "محمود حسين الوادي وإبراهيم محمد خريس ونضال علي عباس، مبادئ علم الاقتصاد، الطبعة الثالثة، دار المسيرة للنشر والتوزيع، عمّان، 2020.",
        "N. Gregory Mankiw, Principles of Economics, 10th Edition, Cengage Learning, 2024.",
        "Paul Krugman and Robin Wells, Economics, 6th Edition, Worth Publishers, 2021.",
    ],

    # -- المرحلة الأولى: الكورس الثاني --
    "s1_t2_logic": [
        "Sarah L. Harris and David Harris, Digital Design and Computer Architecture: RISC-V Edition, Morgan Kaufmann, 2022.",
        "M. Morris Mano and Michael D. Ciletti, Digital Design: With an Introduction to the Verilog HDL, VHDL, and SystemVerilog, 6th Edition, Pearson, 2018.",
        "John F. Wakerly, Digital Design: Principles and Practices, 5th Edition, Pearson, 2018.",
    ],
    "s1_t2_disc": [
        "Susanna S. Epp, Discrete Mathematics with Applications, 5th Edition, Cengage Learning, 2020.",
        "Kenneth H. Rosen, Discrete Mathematics and Its Applications, 8th Edition, McGraw-Hill Education, 2019.",
        "Richard Johnsonbaugh, Discrete Mathematics, 8th Edition, Pearson, 2018.",
    ],
    "s1_t2_org": [
        "David A. Patterson and John L. Hennessy, Computer Organization and Design: The Hardware/Software Interface, MIPS Edition, 6th Edition, Morgan Kaufmann, 2020.",
        "William Stallings, Computer Organization and Architecture: Designing for Performance, 11th Edition, Pearson, 2019.",
        "Linda Null and Julia Lobur, The Essentials of Computer Organization and Architecture, 5th Edition, Jones & Bartlett Learning, 2019.",
    ],
    "s1_t2_dem": [
        "برنامج الأمم المتحدة الإنمائي، تقرير التنمية البشرية 2023/2024: الخروج من المأزق، نيويورك، 2024.",
        "Jack Donnelly and Daniel J. Whelan, International Human Rights, 6th Edition, Routledge, 2020.",
        "Robert A. Dahl and Ian Shapiro, On Democracy, 2nd Edition, Yale University Press, 2020.",
    ],
    "s1_t2_baath": [
        "قيس ناصر راهي وعبد الهادي معتوق، التأسيس المعرفي لدراسة جرائم حزب البعث في العراق، المركز العراقي لتوثيق جرائم التطرف، 2023.",
        "قانون حظر حزب البعث والكيانات والأحزاب والأنشطة العنصرية والإرهابية والتكفيرية رقم (32) لسنة 2016، الوقائع العراقية، بغداد، 2016.",
        "قانون مؤسسة الشهداء رقم (2) لسنة 2016 وتعديلاته، الوقائع العراقية، بغداد، 2016.",
    ],
    "s1_t2_prog": [
        "Bjarne Stroustrup, Programming: Principles and Practice Using C++, 3rd Edition, Addison-Wesley Professional, 2024.",
        "Paul Deitel and Harvey Deitel, C++20 for Programmers: An Objects-Natural Approach, 3rd Edition, Pearson, 2022.",
        "Tony Gaddis, Starting Out with C++ from Control Structures to Objects, 10th Edition, Pearson, 2021.",
    ],

    # -- المرحلة الثانية: الكورس الأول --
    "t1_oop": [
        "Marc Gregoire, Professional C++, 6th Edition, Wiley, 2024.",
        "Bjarne Stroustrup, A Tour of C++, 3rd Edition, Addison-Wesley Professional, 2022.",
        "Paul Deitel and Harvey Deitel, C++20 for Programmers: An Objects-Natural Approach, 3rd Edition, Pearson, 2022.",
    ],
    "t1_mp": [
        "Daniel Kusswurm, Modern X86 Assembly Language Programming, 3rd Edition, Apress, 2023.",
        "Randall Hyde, The Art of 64-Bit Assembly, Volume 1: x86-64 Machine Organization and Programming, No Starch Press, 2021.",
        "Kip R. Irvine, Assembly Language for x86 Processors, 8th Edition, Pearson, 2020.",
    ],
    "t1_num": [
        "Steven C. Chapra and David E. Clough, Applied Numerical Methods with MATLAB for Engineers and Scientists, 5th Edition, McGraw-Hill Education, 2023.",
        "Steven C. Chapra and Raymond P. Canale, Numerical Methods for Engineers, 8th Edition, McGraw-Hill Education, 2021.",
        "Timothy Sauer, Numerical Analysis, 3rd Edition, Pearson, 2018.",
    ],
    "t1_algo": [
        "Aditya Y. Bhargava, Grokking Algorithms, 2nd Edition, Manning Publications, 2024.",
        "Thomas H. Cormen, Charles E. Leiserson, Ronald L. Rivest, and Clifford Stein, Introduction to Algorithms, 4th Edition, MIT Press, 2022.",
        "Steven S. Skiena, The Algorithm Design Manual, 3rd Edition, Springer, 2020.",
    ],
    "t1_emg": [
        "الأمم المتحدة (إدارة الشؤون الاقتصادية والاجتماعية)، مسح الأمم المتحدة للحكومة الإلكترونية 2024: تسريع التحول الرقمي من أجل التنمية المستدامة، نيويورك، 2024.",
        "Kenneth C. Laudon and Carol Guercio Traver, E-Commerce 2023-2024: Business, Technology, and Society, 18th Edition, Pearson, 2023.",
        "Kenneth C. Laudon and Jane P. Laudon, Management Information Systems: Managing the Digital Firm, 17th Edition, Pearson, 2022.",
    ],

    # -- المرحلة الثانية: الكورس الثاني --
    "t2_ds": [
        "Thomas H. Cormen, Charles E. Leiserson, Ronald L. Rivest, and Clifford Stein, Introduction to Algorithms, 4th Edition, MIT Press, 2022.",
        "Marcello La Rocca, Advanced Algorithms and Data Structures, Manning Publications, 2021.",
        "Jay Wengrow, A Common-Sense Guide to Data Structures and Algorithms, 2nd Edition, Pragmatic Bookshelf, 2020.",
    ],
    "t2_java": [
        "Herbert Schildt and Danny Coward, Java: The Complete Reference, 13th Edition, McGraw-Hill, 2024.",
        "Cay S. Horstmann, Core Java, Volume I: Fundamentals, 12th Edition, Addison-Wesley Professional, 2022.",
        "Y. Daniel Liang, Introduction to Java Programming and Data Structures, Comprehensive Version, 12th Edition, Pearson, 2020.",
    ],
    "t2_toc": [
        "Peter Linz and Susan H. Rodger, An Introduction to Formal Languages and Automata, 7th Edition, Jones & Bartlett Learning, 2023.",
        "John MacCormick, What Can Be Computed?: A Practical Guide to the Theory of Computation, Princeton University Press, 2018.",
        "Michael Sipser, Introduction to the Theory of Computation, 3rd Edition, Cengage Learning, 2013.",
    ],
    "t2_stat": [
        "Sheldon M. Ross, Introduction to Probability and Statistics for Engineers and Scientists, 6th Edition, Academic Press, 2021.",
        "Jay L. Devore, Kenneth N. Berk, and Matthew A. Carlton, Modern Mathematical Statistics with Applications, 3rd Edition, Springer, 2021.",
        "Joseph K. Blitzstein and Jessica Hwang, Introduction to Probability, 2nd Edition, CRC Press, 2019.",
    ],
    "t2_arch": [
        "Sarah L. Harris and David Harris, Digital Design and Computer Architecture: RISC-V Edition, Morgan Kaufmann, 2022.",
        "David A. Patterson and John L. Hennessy, Computer Organization and Design: The Hardware/Software Interface, MIPS Edition, 6th Edition, Morgan Kaufmann, 2020.",
        "William Stallings, Computer Organization and Architecture: Designing for Performance, 11th Edition, Pearson, 2019.",
    ],
    "t2_en": [
        "Martin Hewings, Advanced Grammar in Use, 4th Edition, Cambridge University Press, 2023.",
        "Raymond Murphy, English Grammar in Use, 5th Edition, Cambridge University Press, 2019.",
        "Stephen Bailey, Academic Writing: A Handbook for International Students, 5th Edition, Routledge, 2018.",
    ],
}


def _get_verified_references(code: str, lang: str) -> str:
    """يعيد ورقة المصادر والمراجع الموثّقة للمادة دون هلوسة."""
    refs = SUBJECT_REFERENCES.get(code)
    if not refs:
        return ""
    heading = "## المصادر والمراجع" if lang == "ar" else "## References"
    numbered = [f"{idx}. {ref}" for idx, ref in enumerate(refs, start=1)]
    return heading + "\n\n" + "\n\n".join(numbered)


# ===================== تنظيم وترتيب بنية التقرير =====================

_INTRO_HEADINGS = {
    "المقدمة", "مقدمة", "المقدمه", "مقدمه", "تمهيد", "مقدمة عامة",
    "introduction", "overview",
}
_CONCL_HEADINGS = {
    "الخاتمة", "خاتمة", "الخاتمه", "خاتمه", "الخلاصة", "خلاصة",
    "الاستنتاج", "الاستنتاجات", "الخاتمة والتوصيات", "خاتمة وتوصيات",
    "conclusion", "conclusions", "concluding remarks",
}
_RECOM_HEADINGS = {
    "التوصيات", "توصيات", "التوصيات العملية", "توصيات عملية",
    "التوصيات والمقترحات", "المقترحات والتوصيات",
    "recommendations", "practical recommendations",
}


def _classify_report_heading(heading: str) -> str:
    cleaned = re.sub(r"[:：\-–—\.\s]+", " ", (heading or "").strip()).strip().lower()
    if cleaned in _INTRO_HEADINGS:
        return "intro"
    if cleaned in _CONCL_HEADINGS:
        return "concl"
    if cleaned in _RECOM_HEADINGS:
        return "recom"
    return "body"


def _clean_incomplete_tail(text: str) -> str:
    """ينظّف حروف الجر المكررة ويزيل أي جملة مقطوعة في نهاية الفقرات."""
    if not text:
        return ""
    out_lines: list[str] = []
    in_code = False
    for ln in text.splitlines():
        st = ln.strip()
        if st.startswith("```"):
            in_code = not in_code
            out_lines.append(ln)
            continue
        if in_code or not st or st.startswith("## "):
            out_lines.append(ln)
            continue
        st = re.sub(r"\b(في|من|على|إلى|عن|أن|إن|و)\s+\1\b", r"\1", st)
        if len(st.split()) >= 10 and st[-1] not in ".!؟?\"'»)]":
            last_end = max(st.rfind("."), st.rfind("؟"), st.rfind("?"), st.rfind("!"))
            if last_end > len(st) // 2:
                st = st[:last_end + 1].strip()
        out_lines.append(st)
    return "\n".join(out_lines)


def _has_conclusion_section(body: str) -> bool:
    """يتحقق مما إذا كان التقرير يحتوي فعلاً على قسم خاتمة."""
    for ln in (body or "").splitlines():
        st = ln.strip()
        if st.startswith("## ") and _classify_report_heading(st[3:]) == "concl":
            return True
    return False


def _normalize_report_structure(body: str, lang: str,
                                max_sections: int | None = None) -> str:
    """يضمن كتابة المقدمة والخاتمة كعناوين عريضة (##)، ويرتّب التقرير:
    المقدمة أولاً -> محاور التقرير -> التوصيات -> الخاتمة أخيراً قبل المصادر مباشرة.
    """
    intro_title = "المقدمة" if lang == "ar" else "Introduction"
    concl_title = "الخاتمة" if lang == "ar" else "Conclusion"

    body = _clean_incomplete_tail(body)

    # 1) تحويل أي «مقدمة» أو «خاتمة» مدمجة في بداية الفقرة إلى عنوان مستقل بـ ##
    norm_lines: list[str] = []
    in_code = False
    for raw_ln in (body or "").splitlines():
        st = raw_ln.strip()
        if st.startswith("```"):
            in_code = not in_code
            norm_lines.append(raw_ln)
            continue
        if in_code or not st:
            norm_lines.append(raw_ln)
            continue
        if st.startswith("## "):
            norm_lines.append(st)
            continue

        kind_solo = _classify_report_heading(st)
        if kind_solo == "intro":
            norm_lines.append(f"## {intro_title}")
            continue
        if kind_solo == "concl":
            norm_lines.append(f"## {concl_title}")
            continue

        m_ar = re.match(
            r"^(?:ال)?(مقدمة|مقدمه|خاتمة|خاتمه|خلاصة)(?:\s*[:：\-–—]\s*|\s+)(.+)$",
            st,
        )
        if m_ar and len(m_ar.group(2).strip()) >= 12:
            kw, rest = m_ar.group(1), m_ar.group(2).strip()
            h_lbl = intro_title if kw.startswith("مقدم") else concl_title
            norm_lines.append(f"## {h_lbl}")
            norm_lines.append("")
            norm_lines.append(rest)
            continue

        m_en = re.match(
            r"^(Introduction|Conclusion)(?:\s*[:\-–—]\s*|\s+(?=[A-Z]))(.+)$",
            st,
            flags=re.IGNORECASE,
        )
        if m_en and len(m_en.group(2).strip()) >= 12:
            kw, rest = m_en.group(1).lower(), m_en.group(2).strip()
            h_lbl = intro_title if kw == "introduction" else concl_title
            norm_lines.append(f"## {h_lbl}")
            norm_lines.append("")
            norm_lines.append(rest)
            continue

        norm_lines.append(raw_ln)

    # 2) تقسيم النص إلى أقسام (مقدمة / محاور / توصيات / خاتمة) مع الحفاظ على ترتيب المحاور
    preamble: list[str] = []
    sections: list[tuple[str, list[str]]] = []
    cur_head: str | None = None
    cur_lines: list[str] = []
    in_code = False

    for ln in norm_lines:
        st = ln.strip()
        if st.startswith("```"):
            in_code = not in_code
        if not in_code and st.startswith("## "):
            if cur_head is not None:
                sections.append((cur_head, cur_lines))
            cur_head = st[3:].strip()
            cur_lines = []
        else:
            if cur_head is None:
                preamble.append(ln)
            else:
                cur_lines.append(ln)

    if cur_head is not None:
        sections.append((cur_head, cur_lines))

    intro_chunks: list[str] = []
    body_sections: list[tuple[str, str]] = []
    recom_sections: list[tuple[str, str]] = []
    concl_chunks: list[str] = []

    def _clean_chunk(lines: list[str]) -> str:
        txt = "\n".join(lines).strip()
        return re.sub(r"\n{3,}", "\n\n", txt)

    pre_txt = _clean_chunk(preamble)
    if pre_txt:
        intro_chunks.append(pre_txt)

    for h, lines in sections:
        txt = _clean_chunk(lines)
        if not txt:
            continue
        cls = _classify_report_heading(h)
        if cls == "intro":
            intro_chunks.append(txt)
        elif cls == "concl":
            concl_chunks.append(txt)
        elif cls == "recom":
            recom_sections.append((h, txt))
        else:
            body_sections.append((h, txt))

    if max_sections is not None and max_sections >= 4:
        reserved = (1 if intro_chunks else 0) + len(recom_sections) + (1 if concl_chunks else 0)
        max_body = max(1, max_sections - reserved)
        body_sections = body_sections[:max_body]

    # 3) إعادة بناء التقرير بالترتيب الأكاديمي الصحيح
    out_parts: list[str] = []
    if intro_chunks:
        out_parts.append(f"## {intro_title}\n\n" + "\n\n".join(intro_chunks))
    for h, txt in body_sections:
        out_parts.append(f"## {h}\n\n{txt}")
    for h, txt in recom_sections:
        out_parts.append(f"## {h}\n\n{txt}")
    if concl_chunks:
        out_parts.append(f"## {concl_title}\n\n" + "\n\n".join(concl_chunks))

    return "\n\n".join(out_parts).strip() or body


# ===================== معالجة المتابعة والمناقشة =====================

async def _handle_followup_text(update: Update, context: ContextTypes.DEFAULT_TYPE,
                                text: str) -> None:
    user = update.effective_user
    msg = update.message
    ctx = context.user_data.get("last_context")
    if not ctx:
        context.user_data.pop("state", None)
        await msg.reply_text("انتهى سياق المناقشة السابقة. اختر من القائمة الرئيسية:",
                             reply_markup=main_menu_kb())
        return

    if user.id in BUSY_USERS:
        await msg.reply_text("طلبك السابق قيد المعالجة، انتظر انتهاءه أو أرسل /cancel")
        return

    if len(text) > MAX_INPUT_CHARS:
        await msg.reply_text(f"النص طويل جداً ({len(text)} حرف). الحد {MAX_INPUT_CHARS} حرف.")
        return

    BUSY_USERS.add(user.id)
    notice = None
    try:
        notice = await msg.reply_text("💬 جارٍ تحضير الرد على سؤالك الإضافي…")
        await context.bot.send_chat_action(msg.chat_id, ChatAction.TYPING)

        hist_lines: list[str] = []
        for turn in ctx.get("history", [])[-MAX_FOLLOWUP_HISTORY:]:
            hist_lines.append(f"سؤال سابق للطالب: {turn['q']}\nإجابتك السابقة: {turn['a']}")
        hist_block = ("\n\n" + "\n\n".join(hist_lines)) if hist_lines else ""

        stage_lbl = ctx.get("stage_label") or _stage_name(_get_user_stage(context))
        sys_fu = (
            f"أنت مدرّس خصوصي صبور لمادة ({ctx['subject']}) في {stage_lbl} بقسم علوم الحاسوب. "
            "الطالب يطرح سؤال متابعة على إجابتك السابقة. "
            "أجب بدقة ووضوح وبأسلوب مبسّط يبني مباشرة على السياق السابق دون إعادة كتابة كل شيء من الصفر. "
            "اكتب الشرح بالعربية الواضحة، مع الحفاظ على المصطلحات البرمجية والأكواد والرموز الرياضية كما هي. "
            "نص عادي فقط: بلا جداول وبلا LaTeX وبلا علامات دولار."
        )
        usr_fu = (
            f"الطلب الأصلي: {ctx['question']}\n\n"
            f"إجابتك السابقة:\n{ctx['answer']}"
            f"{hist_block}\n\n"
            f"سؤال المتابعة الجديد من الطالب:\n{text}"
        )

        raw = await query_ai_text(sys_fu, usr_fu, merge_system=False, temperature=0.4)
        body = (clean_code_output(raw) if ctx.get("service") == "code"
                else clean_text_strictly(raw, "ar"))
        if not body:
            raise RuntimeError("ناتج فارغ")

        try:
            await notice.delete()
        except Exception:
            pass

        hist = ctx.setdefault("history", [])
        hist.append({"q": text[:400], "a": body[:1500]})
        if len(hist) > MAX_FOLLOWUP_HISTORY:
            del hist[:-MAX_FOLLOWUP_HISTORY]

        for part in split_for_telegram(headings_for_telegram(body)):
            await msg.reply_text(part)
        await msg.reply_text(
            "💬 يمكنك إرسال سؤال إضافي آخر مباشرة، أو العودة للقائمة الرئيسية." + DISCLAIMER_HTML,
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup([
                [_btn("↩️ القائمة الرئيسية", callback_data="menu")]
            ]),
        )
        await record_activity(user.id, "followup", user.full_name or "",
                              user.username or "", ctx.get("code"))
    except Exception:
        logger.exception("followup failed")
        fail_txt = "تعذّر الإجابة على سؤال المتابعة حالياً. أعد المحاولة بعد قليل."
        try:
            if notice is not None:
                await notice.edit_text(fail_txt, reply_markup=main_menu_kb())
            else:
                await msg.reply_text(fail_txt, reply_markup=main_menu_kb())
        except Exception:
            pass
    finally:
        BUSY_USERS.discard(user.id)
# ===================== معالجة النص =====================

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    msg = update.message
    text = (msg.text or "").strip()
    if not text:
        return

    # 1) إذا ردّ المشرف (Reply) على إشعار أو بلاغ طالب
    if await _try_admin_reply(update, context):
        return

    # 2) إذا كان المشرف يُدخل اسماً مخصصاً لجزء محاضرة
    if user.id == ADMIN_ID and context.user_data.get("await_part_title"):
        info = context.user_data.pop("await_part_title")
        key, num, idx = info["key"], info["num"], info["idx"]
        name = LECTURE_SUBJECTS.get(key, key)
        parts = get_subject_lectures(key).get(num, [])
        if idx < 0 or idx >= len(parts):
            await msg.reply_text("تعذّر الحفظ: هذا الجزء لم يعد موجوداً.")
            return
        new_title = "" if text in ("-", "مسح", "حذف", "بدون") else text.replace("|", "-").replace("::", ":").strip()[:60]
        parts[idx]["title"] = new_title
        val_to_save = _serialize_parts(parts)
        async with _stats_lock:
            st_data = await asyncio.to_thread(_read_stats_file)
            custom = st_data.setdefault("custom_lectures", {})
            subj_dict = custom.setdefault(key, {})
            subj_dict[str(num)] = val_to_save
            await asyncio.to_thread(_write_stats_file, st_data)

        backed_up = await do_backup(context.bot, f"تسمية جزء {idx + 1} من {name} #{num}")
        if backed_up:
            mark_clean()
        shown = html.escape(new_title) if new_title else "بدون اسم مخصص"
        unit_lbl = "الملزمة الشاملة" if (is_full_booklet(key) and num == 1) else f"المحاضرة {num}"
        await msg.reply_text(
            f"✅ تم تحديث اسم <b>الجزء {idx + 1}</b> من <b>{unit_lbl}</b> ({html.escape(name)}):\n"
            f"الاسم الجديد: <b>{shown}</b>",
            parse_mode="HTML",
        )
        return

    state = context.user_data.get("state")

    # 3) صندوق التواصل والبلاغات مع المشرف
    if state and state.get("service") == "support":
        context.user_data.pop("state", None)
        await record_activity(user.id, None, user.full_name or "", user.username or "")
        if ADMIN_ID:
            try:
                safe_name = html.escape(user.full_name or "طالب")
                uname_str = f"@{user.username}" if user.username else "بدون يوزر"
                st_lbl = _stage_name(_get_user_stage(context))
                sent = await context.bot.send_message(
                    chat_id=ADMIN_ID,
                    text=(f"✉️ <b>رسالة تواصل / بلاغ جديد</b>\n"
                          f"{UI_LINE}\n"
                          f"• <b>الطالب:</b> <a href='tg://user?id={user.id}'>{safe_name}</a> ({uname_str})\n"
                          f"• <b>المرحلة:</b> {html.escape(st_lbl)}\n"
                          f"• <b>ID:</b> <code>{user.id}</code>\n\n"
                          f"<blockquote>{html.escape(text[:3000])}</blockquote>\n"
                          "<i>للرد على الطالب: اعمل Reply على هذه الرسالة مباشرة.</i>"),
                    parse_mode="HTML",
                )
                _remember_support_msg(context, sent.message_id, user.id)
            except Exception:
                logger.exception("failed to deliver support message")
        await msg.reply_text(
            "✅ <b>تم إرسال رسالتك إلى المشرف بنجاح</b>\n"
            "سيصلك الرد هنا في أقرب وقت.",
            parse_mode="HTML",
            reply_markup=main_menu_kb(),
        )
        return

    # 4) وضع المتابعة والمناقشة على الإجابة السابقة
    if state and state.get("service") == "followup":
        await _handle_followup_text(update, context, text)
        return

    if ADMIN_ID and user.id != ADMIN_ID:
        try:
            safe_name = html.escape(user.full_name or "طالب")
            uname_str = f"@{user.username}" if user.username else f"ID: <code>{user.id}</code>"
            sub_info = get_subject(state) if state else None
            if state and state.get("service") == "rep" and sub_info:
                pages_req = state.get("pages", 3)
                sub_stage = _stage_name(sub_info.get("stage", 2))
                await context.bot.send_message(
                    chat_id=ADMIN_ID,
                    text=(f"📝 <b>طلب إنشاء تقرير</b>\n"
                          f"• <b>الطالب:</b> <a href='tg://user?id={user.id}'>{safe_name}</a> ({uname_str})\n"
                          f"• <b>المرحلة:</b> {html.escape(sub_stage)}\n"
                          f"• <b>المادة:</b> {html.escape(sub_info['name'])}\n"
                          f"• <b>عدد الصفحات:</b> {pages_req}\n"
                          f"• <b>العنوان:</b> {html.escape(text[:300])}"),
                    parse_mode="HTML",
                )
            else:
                await context.bot.send_message(
                    chat_id=ADMIN_ID,
                    text=(f"📩 طلب جديد من: <a href='tg://user?id={user.id}'>{safe_name}</a> ({uname_str})\n\n"
                          f"النص:\n{html.escape(text[:1000])}"),
                    parse_mode="HTML",
                )
        except Exception:
            pass

    if not state or "service" not in state or "code" not in state:
        await msg.reply_text("اختر الخدمة والمادة أولاً:", reply_markup=main_menu_kb())
        return

    sub = get_subject(state)
    if sub is None:
        context.user_data.pop("state", None)
        await msg.reply_text(STALE_SUBJECT_MSG, parse_mode="HTML",
                             reply_markup=main_menu_kb())
        return

    if user.id in BUSY_USERS:
        await msg.reply_text("طلبك السابق قيد المعالجة، انتظر انتهاءه أو أرسل /cancel")
        return

    if len(text) > MAX_INPUT_CHARS:
        await msg.reply_text(f"النص طويل جداً ({len(text)} حرف). الحد {MAX_INPUT_CHARS} حرف.")
        return

    svc = state["service"]
    lang = explain_lang(sub) if svc == "exp" else sub["lang"]
    sub_stage_lbl = _stage_name(sub.get("stage", _get_user_stage(context)))

    BUSY_USERS.add(user.id)
    notice = None
    try:
        notice = await msg.reply_text("⏳ جارٍ المعالجة…")
        await context.bot.send_chat_action(msg.chat_id, ChatAction.TYPING)
        system = SYS_BUILDERS[svc](sub)
        merge = svc in ("math", "quiz")

        if svc == "rep":
            pages = state.get("pages", 3)
            total_sections = pages * 4
            body_sections = max(4, total_sections - 2)
            rep_max_tokens = min(6500, max(3200, pages * 1050))
            if sub["lang"] == "en":
                per_page_max = 270
                target_words = pages * 250
                max_words = pages * per_page_max
                user_msg = (
                    f"Report title: {text}\n"
                    f"Target length: {pages} pages (about {target_words} words total, "
                    f"strictly NOT exceeding {max_words} words; max {per_page_max} words per page).\n"
                    f"Required structure ({total_sections} short sections total, 4 per page):\n"
                    f"1) Start with '## Introduction' followed by ONE concise paragraph (55-65 words).\n"
                    f"2) Write exactly {body_sections} focused body sections, each with a short '## ' heading "
                    f"and ONE crisp paragraph (55-68 words). Include a concrete practical example section, "
                    f"a challenges section, and a practical recommendations section.\n"
                    f"3) End with '## Conclusion' followed by ONE concise closing paragraph (55-65 words).\n"
                    f"Finish every sentence cleanly. Do NOT include a References or Sources section."
                )
            else:
                per_page_max = 230
                target_words = pages * 210
                max_words = pages * per_page_max
                user_msg = (
                    f"عنوان التقرير: {text}\n"
                    f"الطول المطلوب: {pages} صفحات (بحدود {target_words} كلمة إجمالاً، "
                    f"وبما لا يتجاوز {max_words} كلمة؛ بحد أقصى {per_page_max} كلمة في الصفحة الواحدة).\n"
                    f"البنية المطلوبة ({total_sections} محاور قصيرة إجمالاً، بمعدل 4 محاور في كل صفحة):\n"
                    f"1) ابدأ بعنوان مستقل '## المقدمة' تليه فقرة واحدة مركّزة (45 إلى 55 كلمة).\n"
                    f"2) اكتب بالضبط {body_sections} محوراً موضوعياً، لكل محور عنوان قصير يبدأ بـ '## ' "
                    f"وتحته فقرة واحدة عملية ومباشرة (45 إلى 58 كلمة)، مع تضمين محور بمثال تطبيقي واقعي "
                    f"ومحور للعوائق ومحور للتوصيات العملية.\n"
                    f"3) اختم بعنوان مستقل '## الخاتمة' تليه فقرة ختامية واحدة متماسكة (45 إلى 55 كلمة).\n"
                    f"أكمل كل جملة بنقطة واضحة، ولا تكتب قسم المصادر أو المراجع."
                )
            raw = await query_ai_text(
                system, user_msg, merge_system=False,
                max_tokens=rep_max_tokens,
                temperature=SERVICE_TEMPERATURE.get(svc, 0.5),
            )
        elif svc == "exp":
            user_msg = (f"الموضوع المطلوب شرحه: {text}\n"
                        f"المادة: {sub['name']} — {sub.get('en', '')}")
            raw = await query_ai_text(system, user_msg, merge_system=merge,
                                      temperature=SERVICE_TEMPERATURE.get(svc, 0.4))
        else:
            user_msg = text
            raw = await query_ai_text(system, user_msg, merge_system=merge,
                                      temperature=SERVICE_TEMPERATURE.get(svc, 0.4))

        # استكمال مضبوط بالعدد الدقيق للمحاور الناقصة حتى تمتلئ الصفحة الأخيرة بـ 4 محاور كاملة
        if svc == "rep":
            pages = state.get("pages", 3)
            total_sections = pages * 4
            cur_headings = [ln for ln in raw.splitlines() if ln.strip().startswith("## ")]
            has_concl_raw = any(_classify_report_heading(h[3:]) == "concl" for h in cur_headings)
            effective_sections = len(cur_headings) + (0 if has_concl_raw else 1)
            missing_sections = total_sections - effective_sections

            if missing_sections > 0:
                extra_sections = min(6, missing_sections)
                if notice is not None:
                    try:
                        await notice.edit_text("⏳ جارٍ إكمال المحاور المتبقية لضبط الصفحة الأخيرة…")
                    except Exception:
                        pass
                headings_txt = "\n".join(cur_headings) if cur_headings else "(none)"
                if sub["lang"] == "en":
                    cont_msg = (
                        f"Add exactly {extra_sections} NEW body sections to complete the report titled '{text}'.\n"
                        f"Existing headings (do NOT repeat them):\n{headings_txt}\n\n"
                        f"For each new section write a short '## ' heading followed by ONE crisp paragraph "
                        f"(55-62 words). Do NOT write Introduction, Recommendations, Conclusion, or References."
                    )
                else:
                    cont_msg = (
                        f"أضف بالضبط {extra_sections} محاور موضوعية جديدة لإكمال التقرير بعنوان «{text}».\n"
                        f"العناوين الموجودة سابقاً (لا تكررها):\n{headings_txt}\n\n"
                        f"لكل محور جديد اكتب عنواناً قصيراً يبدأ بـ '## ' وتحته فقرة واحدة عملية ومركّزة "
                        f"(44 إلى 52 كلمة). لا تكتب مقدمة ولا توصيات ولا خاتمة ولا مصادر."
                    )
                extra = await query_ai_text(
                    system, cont_msg, merge_system=False,
                    max_tokens=1600,
                    temperature=SERVICE_TEMPERATURE.get(svc, 0.5),
                )
                if extra and extra.strip():
                    raw = raw.rstrip() + "\n\n" + extra.strip()

        if svc == "code":
            body = clean_code_output(raw)
        elif svc in ("rep", "exp"):
            body = clean_report_text(raw, lang)
            if lang == "ar" and (svc == "rep" or sub["lang"] == "ar"):
                body = strip_latin_parentheticals(body)
        else:
            body = clean_text_strictly(raw, lang)
            if lang == "ar":
                body = strip_latin_parentheticals(body)

        if not body:
            raise RuntimeError("ناتج فارغ بعد التنظيف")

        # ترتيب التقرير وضمان وجود الخاتمة وضبط العدد الدقيق للمحاور قبل إلحاق المصادر
        if svc == "rep":
            pages = state.get("pages", 3)
            body = _normalize_report_structure(body, lang)

            if not _has_conclusion_section(body):
                concl_h = "الخاتمة" if lang == "ar" else "Conclusion"
                headings_all = [ln[3:].strip() for ln in body.splitlines() if ln.strip().startswith("## ")]
                h_summary = "، ".join(headings_all) if lang == "ar" else ", ".join(headings_all)
                if lang == "en":
                    c_prompt = (
                        f"Write ONLY the closing section for the report titled '{text}' "
                        f"(covered sections: {h_summary}). Start with '## Conclusion' on its own line, "
                        f"followed by ONE cohesive paragraph of 55-62 words ending with a complete sentence."
                    )
                else:
                    c_prompt = (
                        f"اكتب قسم الخاتمة فقط لتقرير بعنوان «{text}» "
                        f"(المحاور التي غطاها: {h_summary}). ابدأ بسطر '## الخاتمة' "
                        f"تليه فقرة ختامية واحدة متماسكة وعملية من 44 إلى 52 كلمة تنتهي بنقطة."
                    )
                try:
                    c_raw = await query_ai_text(system, c_prompt, merge_system=False,
                                                max_tokens=450, temperature=0.4)
                    c_clean = clean_report_text(c_raw, lang)
                    if lang == "ar":
                        c_clean = strip_latin_parentheticals(c_clean)
                    c_clean = _clean_incomplete_tail(c_clean).strip()
                    if c_clean:
                        if not any(ln.strip().startswith("## ") for ln in c_clean.splitlines()):
                            c_clean = f"## {concl_h}\n\n{c_clean}"
                        body = body + "\n\n" + c_clean
                except Exception as e:
                    logger.warning("fallback conclusion generation failed: %s", e)

            body = _normalize_report_structure(body, lang, max_sections=pages * 4)
            refs_block = _get_verified_references(state["code"], lang)
            if refs_block:
                body = body.rstrip() + "\n\n" + refs_block

        if notice is not None:
            try:
                await notice.delete()
            except Exception:
                pass

        if svc == "rep":
            pages = state.get("pages", 3)
            context.user_data["last_report"] = {
                "title": text[:120], "body": body,
                "subject": sub["name"], "lang": lang,
                "stage_label": sub_stage_lbl,
            }
            cover = context.user_data.get("cover", False)
            await msg.reply_text(
                "✅ <b>التقرير جاهز للتحميل</b>\n"
                f"{UI_LINE}\n"
                "<blockquote>"
                f"• <b>العنوان:</b> {html.escape(text[:120])}\n"
                f"• <b>المرحلة:</b> {html.escape(sub_stage_lbl)}\n"
                f"• <b>المادة:</b> {html.escape(sub['name'])}\n"
                f"• <b>الحجم:</b> {pages} صفحات + ورقة المصادر (≈ {len(body.split())} كلمة)\n"
                f"• <b>صفحة الغلاف:</b> {'مفعّلة ✅' if cover else 'معطّلة ❌'}"
                "</blockquote>\n"
                "اختر صيغة التحميل:" + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=download_kb(context),
            )

        elif svc == "exp":
            topic = text[:120]
            context.user_data["last_report"] = {
                "title": f"شرح: {topic}"[:120], "body": body,
                "subject": sub["name"], "lang": lang,
                "stage_label": sub_stage_lbl,
            }
            _save_followup_context(
                context.user_data,
                service="exp",
                subject=sub["name"],
                lang=lang,
                question=topic,
                answer=body,
                code=state["code"],
                stage_label=sub_stage_lbl,
            )
            for part in split_for_telegram(headings_for_telegram(body)):
                await msg.reply_text(part)
            try:
                yt = await build_youtube_block(topic, sub)
                if yt:
                    await send_plain(context.bot, msg.chat_id, yt, parse_mode="HTML")
            except Exception as e:
                logger.warning("youtube block failed: %s", e)
            await msg.reply_text(
                "يمكنك تحميل الشرح كملف، أو طرح سؤال إضافي حوله، أو إرسال موضوع آخر لشرحه."
                + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=download_kb(context, with_followup=True),
            )

        elif svc == "quiz":
            context.user_data["last_quiz"] = {
                "topic": text[:200],
                "code": state["code"],
                "subject": sub["name"],
                "en": sub.get("en", ""),
                "lang": sub["lang"],
                "stage_label": sub_stage_lbl,
            }
            _save_followup_context(
                context.user_data,
                service="quiz",
                subject=sub["name"],
                lang=lang,
                question=text[:200],
                answer=body,
                code=state["code"],
                stage_label=sub_stage_lbl,
            )
            for part in split_for_telegram(body):
                await msg.reply_text(part)
            await msg.reply_text(
                "يمكنك تجربة «اختبار تفاعلي (Polls)» على نفس الموضوع أو طرح سؤال إضافي."
                + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=quiz_done_kb(),
            )

        else:
            _save_followup_context(
                context.user_data,
                service=svc,
                subject=sub["name"],
                lang=lang,
                question=text[:600],
                answer=body,
                code=state["code"],
                stage_label=sub_stage_lbl,
            )
            for part in split_for_telegram(body):
                await msg.reply_text(part)
            await msg.reply_text(
                "يمكنك طرح سؤال إضافي حول الحل أو العودة للقائمة الرئيسية." + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=followup_kb(),
            )

        await record_activity(user.id, svc, user.full_name or "",
                              user.username or "", state["code"])

    except Exception:
        logger.exception("handle_text failed")
        fail_txt = "تعذّر إكمال الطلب حالياً. أعد المحاولة بعد قليل."
        try:
            if notice is not None:
                await notice.edit_text(fail_txt)
            else:
                await msg.reply_text(fail_txt)
        except Exception:
            try:
                await msg.reply_text(fail_txt)
            except Exception:
                pass
    finally:
        BUSY_USERS.discard(user.id)
        if svc not in ("rep", "exp"):
            context.user_data.pop("state", None)


# ===================== معالجة الصور =====================

async def run_image_request(context: ContextTypes.DEFAULT_TYPE, chat_id: int, user_id: int,
                            state: dict, file_ids: list[str], caption: str,
                            name: str = "", username: str = "") -> None:
    sub = get_subject(state)
    if sub is None:
        await context.bot.send_message(chat_id, STALE_SUBJECT_MSG, parse_mode="HTML",
                                       reply_markup=main_menu_kb())
        return
    svc = state["service"]
    lang = explain_lang(sub) if svc == "exp" else sub["lang"]
    sub_stage_lbl = _stage_name(sub.get("stage", 2))

    if user_id in BUSY_USERS:
        await context.bot.send_message(chat_id, "طلبك السابق قيد المعالجة، انتظر انتهاءه.")
        return

    BUSY_USERS.add(user_id)
    wait_note = ("🔍 جارٍ قراءة الصفحة وتحضير الشرح…" if svc == "exp"
                 else "🔍 جارٍ قراءة الصورة ومعالجتها…")
    notice = None
    try:
        notice = await context.bot.send_message(chat_id, wait_note)
        await context.bot.send_chat_action(chat_id, ChatAction.TYPING)
        images = await fetch_images(context.bot, file_ids)
        if not images:
            raise RuntimeError("لا توجد صور صالحة")

        parts = [SYS_BUILDERS[svc](sub), ""]
        parts.append(OCR_EXPLAIN if svc == "exp" else OCR_PREFIX)
        if svc == "code":
            parts.append(OCR_CODE_EXTRA)
        if caption:
            parts.append(("تعليق الطالب: " if lang == "ar" else "Student note: ") + caption)
        prompt = "\n\n".join(parts)

        raw = await query_ai_vision(prompt, images)

        if svc == "code":
            body = clean_code_output(raw)
        elif svc == "exp":
            body = clean_report_text(raw, lang)
            if lang == "ar" and sub["lang"] == "ar":
                body = strip_latin_parentheticals(body)
        else:
            body = clean_text_strictly(raw, lang)
            if lang == "ar":
                body = strip_latin_parentheticals(body)

        if not body:
            raise RuntimeError("ناتج فارغ")

        if notice is not None:
            try:
                await notice.delete()
            except Exception:
                pass

        if svc == "exp":
            topic = extract_topic(body, caption or sub["name"])
            kb = main_menu_kb()
            try:
                if context.user_data is not None:
                    context.user_data["last_report"] = {
                        "title": f"شرح: {topic}"[:120], "body": body,
                        "subject": sub["name"], "lang": lang,
                        "stage_label": sub_stage_lbl,
                    }
                    _save_followup_context(
                        context.user_data,
                        service="exp",
                        subject=sub["name"],
                        lang=lang,
                        question=caption or topic,
                        answer=body,
                        code=state["code"],
                        stage_label=sub_stage_lbl,
                    )
                    kb = download_kb(context, with_followup=True)
            except Exception as e:
                logger.warning("cannot store explanation: %s", e)

            for part in split_for_telegram(headings_for_telegram(body)):
                await context.bot.send_message(chat_id, part)
            try:
                yt = await build_youtube_block(topic, sub)
                if yt:
                    await send_plain(context.bot, chat_id, yt, parse_mode="HTML")
            except Exception as e:
                logger.warning("youtube block failed: %s", e)
            await context.bot.send_message(
                chat_id,
                "يمكنك تحميل الشرح كملف، أو طرح سؤال إضافي، أو إرسال صفحة أخرى لشرحها." + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=kb,
            )
        else:
            kb = main_menu_kb()
            try:
                if context.user_data is not None:
                    _save_followup_context(
                        context.user_data,
                        service=svc,
                        subject=sub["name"],
                        lang=lang,
                        question=caption or f"صورة في {sub['name']}",
                        answer=body,
                        code=state["code"],
                        stage_label=sub_stage_lbl,
                    )
                    kb = followup_kb()
            except Exception:
                pass
            for part in split_for_telegram(body):
                await context.bot.send_message(chat_id, part)
            await context.bot.send_message(
                chat_id,
                "يمكنك طرح سؤال إضافي حول الحل أو العودة للقائمة الرئيسية." + DISCLAIMER_HTML,
                parse_mode="HTML",
                reply_markup=kb,
            )

        await record_activity(user_id, f"{svc}_img", name, username, state["code"])

    except VisionUnavailable:
        logger.exception("vision chain unavailable")
        txt = ("خدمة قراءة الصور غير متاحة الآن. "
               "أرسل السؤال أو الكود مكتوباً نصاً وسيعمل الطلب عادياً.")
        try:
            if notice is not None:
                await notice.edit_text(txt)
            else:
                await context.bot.send_message(chat_id, txt)
        except Exception:
            try:
                await context.bot.send_message(chat_id, txt)
            except Exception:
                pass
    except Exception:
        logger.exception("image request failed")
        txt = "تعذّرت قراءة الصورة. جرّب صورة أوضح أو أرسل النص مكتوباً."
        try:
            if notice is not None:
                await notice.edit_text(txt)
            else:
                await context.bot.send_message(chat_id, txt)
        except Exception:
            try:
                await context.bot.send_message(chat_id, txt)
            except Exception:
                pass
    finally:
        BUSY_USERS.discard(user_id)
        if svc not in ("rep", "exp") and context.user_data is not None:
            context.user_data.pop("state", None)


async def _album_job(context: ContextTypes.DEFAULT_TYPE) -> None:
    job = context.job
    key = job.data["key"]
    state = job.data["state"]
    buf = (context.chat_data or {}).pop(key, None)
    if not buf:
        return
    await run_image_request(context, job.chat_id, job.user_id, state,
                            buf["file_ids"], buf.get("caption", ""),
                            job.data.get("name", ""), job.data.get("username", ""))


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg = update.message
    user = update.effective_user

    # ردّ المشرف بصورة على بلاغ طالب
    if await _try_admin_reply(update, context):
        return

    state = context.user_data.get("state")

    # إرسال صورة عبر صندوق التواصل مع المشرف
    if state and state.get("service") == "support":
        context.user_data.pop("state", None)
        await record_activity(user.id, None, user.full_name or "", user.username or "")
        if ADMIN_ID:
            try:
                safe_name = html.escape(user.full_name or "طالب")
                uname_str = f"@{user.username}" if user.username else "بدون يوزر"
                st_lbl = _stage_name(_get_user_stage(context))
                cap = (msg.caption or "").strip()
                cap_line = f"\n\n<blockquote>{html.escape(cap[:600])}</blockquote>" if cap else ""
                sent = await context.bot.send_photo(
                    chat_id=ADMIN_ID,
                    photo=msg.photo[-1].file_id,
                    caption=(f"✉️ <b>بلاغ / صورة من طالب</b>\n"
                             f"{UI_LINE}\n"
                             f"• <b>الطالب:</b> <a href='tg://user?id={user.id}'>{safe_name}</a> ({uname_str})\n"
                             f"• <b>المرحلة:</b> {html.escape(st_lbl)}\n"
                             f"• <b>ID:</b> <code>{user.id}</code>{cap_line}\n"
                             "<i>للرد على الطالب: اعمل Reply على هذه الرسالة.</i>"),
                    parse_mode="HTML",
                )
                _remember_support_msg(context, sent.message_id, user.id)
            except Exception:
                logger.exception("failed to deliver support photo")
        await msg.reply_text(
            "✅ <b>تم إرسال رسالتك إلى المشرف بنجاح</b>\n"
            "سيصلك الرد هنا في أقرب وقت.",
            parse_mode="HTML",
            reply_markup=main_menu_kb(),
        )
        return

    if not state or "service" not in state or "code" not in state:
        await msg.reply_text("اختر الخدمة والمادة أولاً ثم أرسل الصورة:",
                             reply_markup=main_menu_kb())
        return

    if get_subject(state) is None:
        context.user_data.pop("state", None)
        await msg.reply_text(STALE_SUBJECT_MSG, parse_mode="HTML",
                             reply_markup=main_menu_kb())
        return

    svc = state["service"]
    if svc == "rep":
        await msg.reply_text("خدمة التقرير تحتاج عنواناً نصياً. أرسل عنوان التقرير.")
        return
    if svc == "quiz":
        await msg.reply_text("خدمة بنك الأسئلة تحتاج اسم الموضوع نصاً.")
        return

    fid = msg.photo[-1].file_id
    caption = (msg.caption or "").strip()

    if msg.media_group_id:
        key = f"album:{msg.media_group_id}"
        buf = context.chat_data.setdefault(key, {"file_ids": [], "caption": ""})
        if len(buf["file_ids"]) < MAX_IMAGES:
            buf["file_ids"].append(fid)
        if caption and not buf["caption"]:
            buf["caption"] = caption
        if context.job_queue:
            for j in context.job_queue.get_jobs_by_name(key):
                j.schedule_removal()
            context.job_queue.run_once(
                _album_job, ALBUM_WAIT, name=key,
                chat_id=msg.chat_id, user_id=user.id,
                data={"key": key, "state": state,
                      "name": user.full_name or "", "username": user.username or ""},
            )
        return

    await run_image_request(context, msg.chat_id, user.id, state, [fid], caption,
                            user.full_name or "", user.username or "")


async def handle_forwarded(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يعمل بعد /getid فقط؛ وإلا يمرّر الرسالة إلى معالجها الطبيعي."""
    msg = update.message
    if not context.user_data.pop("await_forward", False):
        if msg.photo:
            await handle_photo(update, context)
        elif msg.document:
            await handle_document(update, context)
        elif msg.text:
            await handle_text(update, context)
        return
    origin = getattr(msg, "forward_origin", None)
    src = getattr(origin, "chat", None) or getattr(origin, "sender_chat", None)
    lines = [f"معرّف هذه الدردشة: {msg.chat_id}"]
    if src is not None:
        lines += [f"نوع المصدر: {src.type}",
                  f"العنوان: {src.title or '-'}",
                  f"معرّف المصدر: {src.id}", "",
                  "ضع معرّف المصدر في المتغيّر BACKUP_CHAT_ID"]
    else:
        lines.append("تعذّر قراءة معرّف المصدر. أعد التوجيه من القناة نفسها.")
    await msg.reply_text("\n".join(lines))


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg = update.message
    doc = msg.document
    is_admin = update.effective_user.id == ADMIN_ID

    # ردّ المشرف بملف على بلاغ طالب
    if is_admin and await _try_admin_reply(update, context):
        return

    # استعادة الإحصائيات من ملف JSON مرسل يدوياً
    if is_admin and doc and (doc.file_name or "").lower().endswith(".json"):
        try:
            f = await doc.get_file()
            raw = bytes(await f.download_as_bytearray())
            incoming = json.loads(raw.decode("utf-8"))
            async with _stats_lock:
                data = await asyncio.to_thread(_read_stats_file)
                data = _merge_stats(data, incoming)
                await asyncio.to_thread(_write_stats_file, data)
            await msg.reply_text(
                f"✅ تم دمج النسخة\n• الطلبة: {len(data['users'])}\n"
                f"• العمليات: {data['requests_count']}\n"
                f"• الملازم المتاحة: {lectures_total()} (الأولى: {lectures_total(1)} | الثانية: {lectures_total(2)})")
        except Exception as e:
            await msg.reply_text(f"فشل قراءة الملف: {e}")
        return

    # أي ملف آخر من المشرف: نحفظ معرّفه مؤقتاً ونطلب اختيار المرحلة أولاً
    if is_admin and doc:
        size_mb = (doc.file_size or 0) / 1048576
        fname = html.escape(doc.file_name or "-")
        context.user_data["pending_lecture_fid"] = doc.file_id.strip()
        context.user_data.pop("pending_lecture_full", None)

        rows = [
            [_btn("🎓 المرحلة الأولى", callback_data="adm_lec_stage:1", style="primary")],
            [_btn("🎓 المرحلة الثانية", callback_data="adm_lec_stage:2", style="primary")],
            [_btn("✕ إلغاء", callback_data="adm_lec_cancel", style="danger")],
        ]

        await msg.reply_text(
            "🆔 <b>تم استلام الملف بنجاح</b>\n"
            f"{UI_LINE}\n"
            f"• <b>الاسم:</b> {fname} ({size_mb:.2f} MB)\n"
            f"• <b>المعرّف:</b> <code>{html.escape(doc.file_id)}</code>\n\n"
            "اختر <b>المرحلة الدراسية</b> لإضافة هذه الملزمة إليها:",
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return

    await msg.reply_text("الملفات غير مدعومة. أرسل النص مكتوباً أو صورة للصفحة أو المسألة.")


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    if isinstance(context.error, Conflict):
        logger.warning("conflict: another instance is polling the same token")
        return
    logger.error("unhandled error", exc_info=context.error)


# ===================== خادم الفحص =====================

class SimpleHealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        body = b'{"status":"ok","service":"academic_bot"}'
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_HEAD(self):
        self.send_response(200)
        self.end_headers()

    def log_message(self, *args):
        return


def run_http_server() -> None:
    try:
        ThreadingHTTPServer(("0.0.0.0", PORT), SimpleHealthHandler).serve_forever()
    except Exception as e:
        logger.error("health server stopped: %s", e)


# ===================== الإقلاع والإيقاف =====================

async def post_init(app) -> None:
    data = await get_stats()
    if not data["users"] and not data.get("custom_lectures"):
        restored = await restore_stats(app.bot)
        if restored:
            data = restored
    if app.job_queue and BACKUP_CHAT_ID:
        app.job_queue.run_repeating(backup_job, interval=int(BACKUP_HOURS * 3600),
                                    first=180, name="stats_backup")
        logger.info("auto backup every %s hours", BACKUP_HOURS)
    if ADMIN_ID:
        provs = available_providers()
        prov_txt = " ← ".join(PROVIDER_LABELS.get(p, p) for p in provs) if provs else "لا يوجد"
        try:
            await app.bot.send_message(
                ADMIN_ID,
                "◈ <b>المنصة الأكاديمية تعمل الآن ✅</b>\n"
                f"{UI_LINE}\n"
                f"• <b>الطلبة:</b> {len(data['users'])} | <b>العمليات:</b> {data['requests_count']}\n"
                f"• <b>المواد:</b> {len(SUBJECTS)} (الأولى + الثانية)\n"
                f"• <b>الملازم:</b> {lectures_total()} (الأولى: {lectures_total(1)} | الثانية: {lectures_total(2)})\n"
                f"• <b>قراءة PDF للملازم:</b> {'جاهز ✅' if PYPDF_OK else 'غير جاهز ❌'}\n"
                f"• <b>السنة الدراسية:</b> {html.escape(academic_year())}\n"
                f"• <b>مزوّدو الذكاء:</b> {html.escape(prov_txt)}\n"
                f"• <b>يوتيوب:</b> {'مفتاح مضبوط ✅' if YOUTUBE_API_KEY else 'روابط بحث فقط'}",
                parse_mode="HTML",
            )
        except Exception:
            pass


async def post_stop(app) -> None:
    await do_backup(app.bot, "إيقاف")


# ===================== التشغيل =====================

def build_app() -> Application:
    """يبني تطبيقاً جديداً بكل معالجاته."""
    persistence = PicklePersistence(filepath=PERSIST_FILE)
    app = (
        Application.builder()
        .token(TELEGRAM_BOT_TOKEN)
        .persistence(persistence)
        .post_init(post_init)
        .post_stop(post_stop)
        .concurrent_updates(True)
        .build()
    )

    app.add_handler(CommandHandler("start", start_command))
    app.add_handler(CommandHandler("stage", stage_command))
    app.add_handler(CommandHandler("cancel", cancel_command))
    app.add_handler(CommandHandler("settings", settings_command))
    app.add_handler(CommandHandler("name", name_command))
    app.add_handler(CommandHandler("prof", prof_command))
    app.add_handler(CommandHandler("admin", admin_command))
    app.add_handler(CommandHandler("stats", stats_command))
    app.add_handler(CommandHandler("users", users_command))
    app.add_handler(CommandHandler("whois", whois_command))
    app.add_handler(CommandHandler("backup", backup_command))
    app.add_handler(CommandHandler("restore", restore_command))
    app.add_handler(CommandHandler("getid", getid_command))
    app.add_handler(CommandHandler("broadcast", broadcast_command))

    # أزرار الملازم والذكاء التفاعلي والمتابعة ومعالج المشرف قبل المعالج العام
    app.add_handler(CallbackQueryHandler(lectures_menu, pattern=r"^lectures$"))
    app.add_handler(CallbackQueryHandler(lecture_subject, pattern=r"^lec_sub:"))
    app.add_handler(CallbackQueryHandler(lecture_send, pattern=r"^lec_get:"))
    app.add_handler(CallbackQueryHandler(lecture_ai_callback, pattern=r"^lec_ai:"))
    app.add_handler(CallbackQueryHandler(followup_callback, pattern=r"^followup:"))
    app.add_handler(CallbackQueryHandler(quiz_polls_callback, pattern=r"^quiz:polls$"))
    app.add_handler(CallbackQueryHandler(admin_lecture_callback, pattern=r"^adm_lec_"))
    app.add_handler(CallbackQueryHandler(handle_callback))

    if ADMIN_ID:
        app.add_handler(MessageHandler(
            filters.FORWARDED & filters.User(ADMIN_ID), handle_forwarded))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    app.add_error_handler(error_handler)
    return app


def main() -> None:
    if not TELEGRAM_BOT_TOKEN:
        raise SystemExit("TELEGRAM_BOT_TOKEN غير موجود في متغيرات البيئة.")
    providers = available_providers()
    if not providers:
        raise SystemExit(
            "لا يوجد أي مفتاح مزوّد. اضبط GROQ_API_KEY أو GEMINI_API_KEY "
            "(أو كليهما) في متغيرات البيئة.")
    if not SUBJECTS:
        raise SystemExit("قاموس SUBJECTS فارغ في config.py.")

    os.makedirs(DATA_DIR, exist_ok=True)

    threading.Thread(target=run_http_server, daemon=True).start()
    logger.info("health server on port %s", PORT)
    logger.info("ai providers: %s | max images per request: %s",
                ", ".join(providers), MAX_IMAGES)
    logger.info("subjects loaded: %s | %s",
                len(SUBJECTS), ", ".join(f"{c}={s['lang']}" for c, s in SUBJECTS.items()))
    logger.info("lectures uploaded: %s/%s across %s subjects | pypdf=%s",
                lectures_total(), lectures_total_slots(),
                len(LECTURE_SUBJECTS), PYPDF_OK)
    logger.info("PDF: fpdf2=%s font=%s bold=%s mono=%s bidi_fallback=%s",
                FPDF_OK, os.path.exists(AR_TTF), os.path.exists(AR_TTF_BOLD),
                os.path.exists(MONO_TTF), BIDI_OK)
    logger.info("stats file: %s | backup chat: %s", STATS_FILE, BACKUP_CHAT_ID or "none")
    logger.info("academic year: %s | youtube key: %s | queries per request: %s",
                academic_year(), bool(YOUTUBE_API_KEY), YT_MAX_QUERIES)
    logger.info("drop pending updates: %s", DROP_PENDING_UPDATES)
    logger.info("disabled services: %s", {k: sorted(v) for k, v in DISABLED_SERVICES.items()})

    failures = 0
    while True:
        app = build_app()
        try:
            logger.info("bot started")
            app.run_polling(
                drop_pending_updates=DROP_PENDING_UPDATES,
                allowed_updates=Update.ALL_TYPES,
                close_loop=False,
            )
            logger.info("polling stopped normally, exiting")
            return
        except InvalidToken:
            raise SystemExit("TELEGRAM_BOT_TOKEN غير صالح، صحّحه في متغيرات البيئة.")
        except Conflict:
            failures += 1
            logger.warning(
                "conflict from telegram (attempt %s/%s): another instance is running, "
                "retrying in %ss", failures, POLL_MAX_FAILURES, POLL_RETRY_CONFLICT)
            time.sleep(POLL_RETRY_CONFLICT)
        except Exception:
            failures += 1
            logger.exception(
                "polling crashed (attempt %s/%s), retrying in %ss",
                failures, POLL_MAX_FAILURES, POLL_RETRY_OTHER)
            time.sleep(POLL_RETRY_OTHER)

        if failures >= POLL_MAX_FAILURES:
            raise SystemExit(
                f"فشل الاستقصاء {failures} مرات متتالية، الخروج ليعيد المشرف التشغيل.")


if __name__ == "__main__":
    main()
