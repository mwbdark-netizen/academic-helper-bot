# -*- coding: utf-8 -*-
"""بناء عبارات البحث، استدعاء YouTube Data API، ترتيب النتائج وتنسيق الكتلة."""

import re
import html as _h          # لفكّ ترميز عناوين يوتيوب؛ لا يتعارض مع escape أدناه
from html import escape
from urllib.parse import quote_plus

import httpx

from config import (
    logger, NO_PREVIEW,
    YOUTUBE_API_KEY, YT_RESULTS, YT_FETCH, YT_MAX_QUERIES,
    YT_TIMEOUT, YT_API, YT_SEARCH_URL,
)
from text_utils import has_arabic, _norm_w, _keys

# ===================== يوتيوب =====================

_YT_CACHE: dict[str, list[dict]] = {}
_YT_CACHE_MAX = 300

_TOPIC_NOISE = re.compile(
    r"^\s*(?:الموضوع|العنوان|شرح|مقدمة\s+(?:في|عن)|مراجعة|ملخص|درس|محاضرة|"
    r"topic|title|introduction\s+to|overview\s+of|lecture)\s*[:：\-–]?\s+",
    re.IGNORECASE)

# مؤشرات المحتوى المدرسي: تُستبعد لأن الطالب جامعي
# أُضيفت صيغ البكالوريا المغاربية والسادس العلمي بعد ظهور «تانية بكالوريا» في النتائج
_SCHOOL_NOISE = re.compile(
    r"(الصف\s*(?:الأول|الثاني|الثالث|الرابع|الخامس|السادس|\d)|"
    r"الثانوي|ثانوي|المتوسط|الابتدائي|ابتدائي|الإعدادي|اعدادي|"
    r"بكالوريا|باكالوريا|\bباك\b|تانية\s*باك|أولى\s*باك|"
    r"السادس\s*العلمي|السادس\s*الأدبي|"
    r"المنهج\s*السعودي|المنهج\s*المصري|مهارات\s*رقمية|تقنية\s*رقمية|"
    r"حاسب\s*[1-6]\b|للأطفال|"
    r"grade\s*\d|\b\d{1,2}(?:th|st|nd|rd)\s+grade\b|"
    r"high\s*school|middle\s*school|for\s+kids)",
    re.IGNORECASE)

# محتوى تعريفي للمبتدئين: صحيح لكنه أدنى من المستوى الجامعي، فيُخصم لا يُستبعد
_BEGINNER = re.compile(
    r"(for\s+beginners|beginners?\s+guide|basics\s+for|simple\s+explanation|"
    r"animated|teardown|crash\s*course|explained\s+in\s+\d+|"
    r"للمبتدئين|للمبتدئ|بأبسط\s*الطرق)",
    re.IGNORECASE)

# مواضيع مجاورة: صحيحة أكاديمياً لكنها ليست موضوع الصفحة
_NEAR_TOPIC = re.compile(
    r"(operating\s*system|أنظمة\s*التشغيل|نظم\s*التشغيل|compiler|مترجم|"
    r"شبكات|network|database|قواعد\s*البيانات|assembly)", re.IGNORECASE)

# مصطلح إنكليزي بين قوسين داخل عنوان الموضوع
_PAREN_EN = re.compile(r"[\(\[]\s*([A-Za-z][A-Za-z0-9 &/\.\-]{2,40})\s*[\)\]]")

# رموز تبقى معلّقة في نهاية العنوان بعد القصّ فتُحذف قبل إضافة النقاط
_TRAIL = " \t\u2026.,،؛;:|/\\-–—([{«\"'"


def _short(t: str, limit: int = 72) -> str:
    """قصّ عند حدّ الكلمة، بلا رمز معلّق ولا قوس مفتوح دون إغلاق."""
    t = re.sub(r"\s+", " ", t or "").strip()
    if len(t) <= limit:
        return t
    cut = t[:limit].rsplit(" ", 1)[0] or t[:limit]
    # قوس فُتح ثم قطعه القصّ: نحذفه وما بعده حتى لا يظهر «(أنواع الأجهزة…»
    for op, cl in (("(", ")"), ("[", "]"), ("«", "»")):
        if cut.count(op) > cut.count(cl):
            cut = cut[: cut.rfind(op)]
    cut = cut.rstrip(_TRAIL)
    return (cut or t[:limit].rstrip(_TRAIL) or t[:limit]) + "…"


def _is_school_level(item: dict) -> bool:
    txt = f"{item.get('title', '')} {item.get('channel', '')}"
    return bool(_SCHOOL_NOISE.search(txt))


def _off_topic(title: str, guard: set[str]) -> bool:
    """موضوع مجاور فعلاً، لا مادتنا؛ يُلغى الخصم إن كان جزءاً من المادة."""
    m = _NEAR_TOPIC.search(title or "")
    if not m:
        return False
    hit = {_norm_w(w) for w in re.findall(r"[\w\u0600-\u06FF]{3,}", m.group(0))}
    return not (hit & guard)


def _score(v: dict, tkeys: set[str], skeys: set[str], guard: set[str]) -> int:
    """كلما صغُرت القيمة تقدّم المقطع. الفرز مستقر فيبقى ترتيب يوتيوب عند التعادل."""
    title = v.get("title", "")
    s = 3 * len(tkeys & _keys(title))                            # تطابق موضوع الصفحة
    s += len(skeys & _keys(f"{title} {v.get('channel', '')}"))   # تطابق المادة
    s -= int(v.get("qi", 0))        # خصم خفيف: نتائج العبارة الثانية تنافس بعدالة
    if _BEGINNER.search(f"{title} {v.get('channel', '')}"):
        s -= 2                      # محتوى تعريفي للمبتدئين يتراجع أمام الجامعي
    if _off_topic(title, guard):
        s -= 3
    return -s


def _clean_topic(topic: str, subject: dict) -> str:
    """يقصّر الموضوع ليصلح عبارة بحث، ويعيد نصاً فارغاً إن كان عاماً."""
    t = re.sub(r"[\(\[].*?[\)\]]", " ", topic or "")   # المصطلح الإنكليزي يُستخرج منفصلاً
    t = _TOPIC_NOISE.sub("", t.strip())
    t = re.sub(r"[^\w\s\u0600-\u06FF+#.\-]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    words = [w for w in t.split(" ") if w]
    if len(words) > 6:
        t = " ".join(words[:6])
    t = t[:60].strip()

    tk = _keys(t)
    if not tk:
        return ""
    # الموضوع مطابق لاسم المادة ⇒ عبارة بحث عامة لا تصلح
    if tk <= _keys(f"{subject.get('name', '')} {subject.get('en', '')}"):
        return ""
    return t


def _split_topic(topic: str, subject: dict) -> tuple[str, str]:
    """يفصل «أجزاء العتاد (Computer Hardware)» إلى جزء عربي ومصطلح إنكليزي."""
    m = _PAREN_EN.search(topic or "")
    en_term = re.sub(r"\s+", " ", m.group(1)).strip() if m else ""
    return _clean_topic(topic, subject), en_term


def _mix(*parts: str) -> str:
    """يدمج أجزاء عبارة البحث ويُسقط أي جزء تكرّرت كل كلماته سلفاً."""
    out: list[str] = []
    seen: set[str] = set()
    for p in parts:
        p = (p or "").strip()
        if not p:
            continue
        pk = _keys(p)
        if pk and pk <= seen:
            continue
        seen |= pk
        out.append(p)
    return " ".join(out)


def _cap_query(q: str, max_words: int = 10, limit: int = 75) -> str:
    """يقصّ عبارة البحث عند حدّ الكلمة لا في منتصفها."""
    q = re.sub(r"\s+", " ", q or "").strip()
    w = q.split(" ")
    if len(w) > max_words:
        q = " ".join(w[:max_words])
    if len(q) <= limit:
        return q
    cut = q[:limit].rfind(" ")
    return (q[:cut] if cut > 20 else q[:limit]).strip()


def yt_queries(topic: str, subject: dict) -> list[str]:
    """عبارات بحث مرتبطة بموضوع الصفحة واسم المادة، بلا تكرار للكلمات."""
    t, en_term = _split_topic(topic, subject)
    en = (subject.get("en") or "").strip()
    ar = re.sub(r"\s*[\(\[].*?[\)\]]", "", subject.get("name", "")).strip()
    # المواد التقنية: المحتوى الإنكليزي الجامعي أوفر وأدق
    tech = bool(subject.get("is_code")) or subject.get("lang") == "en"

    if not t:                                   # موضوع عام أو مطابق لاسم المادة
        raw = [_mix("شرح", ar, "محاضرة جامعة"),
               f"{en} lecture" if en else _mix("شرح", ar)]
    elif has_arabic(t):
        raw = [
            # «جامعية» تُبعد نتائج المبتدئين والمناهج المدرسية عن العبارة الأولى
            _mix(f"شرح {t}", ar, "محاضرة جامعية"),
            _mix(en_term or t, en, "lecture") if (en_term or en) else f"شرح {t} جامعة",
            f"شرح {t} جامعة",
        ]
    elif tech:
        raw = [
            _mix(t, en, "lecture"),
            f"{t} explained",
            _mix(f"شرح {t}", ar),
        ]
    else:
        raw = [
            _mix(f"شرح {t}", ar),
            _mix(t, en) or f"{t} محاضرة",
            f"{t} explained",
        ]

    out, seen = [], set()
    for q in raw:
        q = _cap_query(q)
        if q and q.lower() not in seen:
            seen.add(q.lower())
            out.append(q)
    return out[:3]


async def yt_search(query: str, limit: int = YT_FETCH) -> list[dict]:
    """بحث واحد عبر YouTube Data API. يكلّف 100 وحدة مهما كان عدد النتائج."""
    if not YOUTUBE_API_KEY:
        return []
    params = {
        "part": "snippet", "q": query, "type": "video",
        "maxResults": limit, "safeSearch": "strict",
        "relevanceLanguage": "ar" if has_arabic(query) else "en",
        "key": YOUTUBE_API_KEY,
    }
    try:
        async with httpx.AsyncClient(timeout=YT_TIMEOUT) as client:
            r = await client.get(YT_API, params=params)
        if r.status_code != 200:
            logger.warning("youtube api %s: %s", r.status_code, r.text[:200])
            return []
        items = (r.json() or {}).get("items", [])
    except Exception as e:
        logger.warning("youtube search failed: %s", e)
        return []

    out = []
    for it in items:
        vid = (it.get("id") or {}).get("videoId")
        sn = it.get("snippet") or {}
        if not vid:
            continue
        # يوتيوب يعيد العنوان مرمّزاً (&amp; &quot; &#39;) وسنطبّق escape عند العرض،
        # لذا يُفكّ الترميز هنا مرة واحدة فقط لتفادي &amp;amp;
        out.append({
            "id": vid,
            "title": _h.unescape(sn.get("title") or "").strip(),
            "channel": _h.unescape(sn.get("channelTitle") or "").strip(),
            "url": f"https://www.youtube.com/watch?v={vid}",
        })
    return out


async def yt_search_many(queries: list[str], limit: int = YT_FETCH) -> list[dict]:
    """يجمع نتائج كل العبارات المسموحة مع تسجيل رقم العبارة.

    لا توقّف مبكراً: العبارة العربية تُشبع العدد دائماً فتمنع تنفيذ العبارة
    الإنكليزية، وهي غالباً الأدقّ في المواد التقنية.
    """
    out: list[dict] = []
    seen: set[str] = set()
    for qi, q in enumerate(queries[:YT_MAX_QUERIES]):
        key = f"{q.lower()}|{limit}"
        raw = _YT_CACHE.get(key)
        if raw is None:
            raw = await yt_search(q, limit)
            if raw:                       # لا نخزّن الفشل المؤقّت للشبكة
                if len(_YT_CACHE) >= _YT_CACHE_MAX:
                    _YT_CACHE.clear()
                _YT_CACHE[key] = raw
        for v in raw:
            if v["id"] in seen:
                continue
            seen.add(v["id"])
            item = dict(v)                # نسخة مستقلة: لا نكتب qi داخل الذاكرة المؤقتة
            item["qi"] = qi
            out.append(item)
    return out


async def build_youtube_block(topic: str, subject: dict) -> str:
    """كتلة يوتيوب بصيغة HTML: مقاطع حقيقية عند توفّر المفتاح، وإلا روابط بحث."""
    queries = yt_queries(topic, subject)
    if not queries:
        return ""

    videos: list[dict] = []
    if YOUTUBE_API_KEY:
        raw = await yt_search_many(queries)
        if raw:
            tkeys = _keys(topic)
            skeys = _keys(f"{subject.get('name', '')} {subject.get('en', '')}")
            guard = tkeys | skeys
            pool = [v for v in raw if not _is_school_level(v)] or raw
            pool.sort(key=lambda v: _score(v, tkeys, skeys, guard))
            videos = pool[:YT_RESULTS]

    if videos:
        lines = ["🎬 <b>مقاطع يوتيوب مقترحة</b>", ""]
        for v in videos:
            title = escape(_short(v["title"])) or "مقطع"
            lines.append(f"▫️ <a href=\"{v['url']}\">{title}</a>")
            if v["channel"]:
                lines.append(f"     <i>{escape(_short(v['channel'], 34))}</i>")
        more = YT_SEARCH_URL + quote_plus(queries[0])
        lines += ["", f"🔎 <a href=\"{more}\">مزيد من النتائج على يوتيوب</a>"]
    else:
        lines = ["🔎 <b>ابحث في يوتيوب عبر إحدى هذه العبارات</b>", ""]
        for q in queries:
            url = YT_SEARCH_URL + quote_plus(q)
            lines.append(f"▫️ <a href=\"{url}\">{escape(q)}</a>")

    # التنبيه العام انتقل إلى الرسالة الأخيرة (DISCLAIMER) فلا يُكرَّر هنا
    return "\n".join(lines)


async def send_plain(bot, chat_id: int, text: str, **kw) -> None:
    """إرسال نص بدون معاينة روابط، مع توافق مع إصدارات المكتبة."""
    try:
        if NO_PREVIEW is not None:
            await bot.send_message(chat_id, text, link_preview_options=NO_PREVIEW, **kw)
        else:
            await bot.send_message(chat_id, text, disable_web_page_preview=True, **kw)
    except TypeError:
        await bot.send_message(chat_id, text, **kw)
