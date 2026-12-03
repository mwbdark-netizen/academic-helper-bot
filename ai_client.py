# -*- coding: utf-8 -*-
"""الاتصال بنماذج Groq و Gemini نصاً ورؤيةً، مع ضغط الصور وتحويلها إلى base64."""

import io
import base64
import asyncio
from contextvars import ContextVar

from groq import AsyncGroq

try:
    from openai import AsyncOpenAI
    OPENAI_SDK_OK = True
except Exception:
    AsyncOpenAI = None
    OPENAI_SDK_OK = False

from config import (
    GROQ_API_KEY, logger,
    MAX_IMAGES, IMG_MAX_SIDE, IMG_QUALITY, IMG_MAX_BYTES,
    GEMINI_API_KEY, GEMINI_BASE_URL, GEMINI_TIMEOUT,
    GEMINI_TEXT_CHAIN, GEMINI_VISION_CHAIN, GEMINI_REASONING_EFFORT,
    available_providers,
)
from text_utils import check_repetition

try:
    from PIL import Image
    PIL_OK = True
except Exception:
    PIL_OK = False

# ══════════════════════════════ نماذج Groq ══════════════════════════════
# حدّ الرموز في الدقيقة على الحساب المجاني هو 8K لكل نموذج، وهو يشمل
# نصّ النظام والطلب والرد معاً. لذلك سقف الرد 6000 لا 8192، وإلا قد
# يتجاوز الطلب الواحد حدّ الدقيقة كاملاً فيُرفض بـ 429 بلا سبب حقيقي.
# الحصة اليومية 200K رمز أيضاً، فكل رمز موفَّر = تقارير أكثر في اليوم.

GROQ_MAX_TOKENS = 6000

TEXT_CHAIN = [
    {"id": "openai/gpt-oss-120b", "max_tokens": GROQ_MAX_TOKENS,
     "extra": {"include_reasoning": False}},
    {"id": "openai/gpt-oss-20b",  "max_tokens": GROQ_MAX_TOKENS,
     "extra": {"include_reasoning": False}},
    {"id": "qwen/qwen3.8-27b",    "max_tokens": GROQ_MAX_TOKENS,
     "extra": {"reasoning_format": "hidden"}},
]

# qwen/qwen3.8-27b هو نموذج الرؤية الوحيد على Groq: 3 صور كحد أقصى،
# وكل صورة = 2048 رمز إدخال (3 صور ≈ 6144 من أصل 8K TPM). الصور وحدها
# تلتهم أغلب حدّ الدقيقة، لذلك سقف الرد هنا أضيق من مسار النص.
VISION_CHAIN = [
    {"id": "qwen/qwen3.8-27b", "max_images": 3, "max_tokens": 4000,
     "extra": {"reasoning_format": "hidden"}},
]

# ═══════════════════════════ نماذج Gemini ═══════════════════════════
# تُبنى من الإعدادات؛ طبقة التوافق مع OpenAI تستخدم نفس بنية messages.
# حدّ Gemini المجاني 250K رمز في الدقيقة، فلا داعي لتضييق السقف هنا.

GEMINI_TEXT_MODELS = [
    {"id": mid, "max_tokens": 8192,
     "extra": {"reasoning_effort": GEMINI_REASONING_EFFORT}}
    for mid in GEMINI_TEXT_CHAIN
]

GEMINI_VISION_MODELS = [
    {"id": mid, "max_images": MAX_IMAGES, "max_tokens": 8192,
     "extra": {"reasoning_effort": GEMINI_REASONING_EFFORT}}
    for mid in GEMINI_VISION_CHAIN
]

# حرارة التوليد الافتراضية للنصوص. 0.3 كانت تدفع النموذج للانغلاق على
# عبارة واحدة وتكرارها حتى نفاد max_tokens في القوائم العربية المتشابهة.
DEFAULT_TEXT_TEMPERATURE = 0.6

# أقل نسبة محتوى سليم مقبولة بعد طيّ الحلقة المكرّرة؛ دونها يُهجر النموذج.
REPETITION_MIN_KEEP = 0.6

# آخر مزوّد خدم الطلب الحالي — ContextVar لأن الطلبات متزامنة
_last_provider: ContextVar[str] = ContextVar("_last_provider", default="")


def get_last_provider() -> str:
    """اسم المزوّد الذي نجح في آخر طلب داخل نفس السياق ('groq' أو 'gemini')."""
    return _last_provider.get()


_groq_client: AsyncGroq | None = None
_gemini_client = None


def get_groq_client() -> AsyncGroq:
    global _groq_client
    if _groq_client is None:
        if not GROQ_API_KEY:
            raise RuntimeError("GROQ_API_KEY غير موجود في متغيرات البيئة.")
        _groq_client = AsyncGroq(api_key=GROQ_API_KEY, timeout=90.0, max_retries=1)
    return _groq_client


def get_gemini_client():
    global _gemini_client
    if _gemini_client is None:
        if not OPENAI_SDK_OK:
            raise RuntimeError("حزمة openai غير مثبّتة؛ أضف openai إلى requirements.txt.")
        if not GEMINI_API_KEY:
            raise RuntimeError("GEMINI_API_KEY غير موجود في متغيرات البيئة.")
        _gemini_client = AsyncOpenAI(
            api_key=GEMINI_API_KEY,
            base_url=GEMINI_BASE_URL,
            timeout=GEMINI_TIMEOUT,
            max_retries=1,
        )
    return _gemini_client


def _build_messages(system: str, user: str, merge_system: bool):
    if merge_system:
        return [{"role": "user", "content": f"{system}\n\n---\n\n{user}"}]
    return [
        {"role": "system", "content": system},
        {"role": "user", "content": user},
    ]


def _build_vision_content(prompt: str, images: list[str], limit: int):
    content = [{"type": "text", "text": prompt}]
    for b64 in images[:limit]:
        content.append({
            "type": "image_url",
            "image_url": {"url": f"data:image/jpeg;base64,{b64}"},
        })
    return content


def _status_of(e: Exception) -> int | None:
    """رمز HTTP من استثناءات groq/openai إن وُجد."""
    code = getattr(e, "status_code", None)
    if isinstance(code, int):
        return code
    resp = getattr(e, "response", None)
    code = getattr(resp, "status_code", None)
    return code if isinstance(code, int) else None


def _retry_after_of(e: Exception) -> str:
    """قيمة الرأس retry-after (يُرسل مع 429 فقط) للتسجيل."""
    try:
        return str(e.response.headers.get("retry-after", "?"))
    except Exception:
        return "?"


class Degenerated(RuntimeError):
    """انغلق النموذج على عبارة وكرّرها حتى أتلف أغلب الرد."""


async def _try_chain(client, chain, messages_builder, temperature, max_tokens,
                     provider: str, extra_base: dict | None = None):
    """يجرّب نماذج مزوّد واحد بالترتيب.

    عند 429 (نفاد الحصة) ننتقل فوراً إلى النموذج التالي بدل إعادة المحاولة،
    لأن كل محاولة تُحتسب من الحصة اليومية. المحاولة الثانية بدون extra
    مخصّصة لأخطاء المعاملات (400/422) حين يرفض النموذج حقلاً غير مدعوم.

    كل رد يمرّ على حارس التكرار: إن أتلفت الحلقة أكثر من 40٪ من النص
    نهجر النموذج إلى التالي، وإلا نطوي الحلقة ونُرجع الباقي.

    سقف الرد يُقيَّد بحد النموذج نفسه حتى لو طلب المستدعي أكثر، فحدود
    الرموز في الدقيقة على Groq أضيق من سقف السياق.
    """
    last_err: Exception | None = None
    for m in chain:
        cap = m["max_tokens"]
        base = dict(
            model=m["id"],
            messages=messages_builder(m),
            temperature=temperature,
            max_completion_tokens=min(max_tokens, cap) if max_tokens else cap,
        )
        if extra_base:
            base.update(extra_base)
        for attempt in (1, 2):
            kwargs = dict(base)
            if attempt == 1:
                kwargs.update(m.get("extra", {}))
            try:
                resp = await client.chat.completions.create(**kwargs)
                txt = (resp.choices[0].message.content or "").strip()
                if txt:
                    txt, kept = check_repetition(txt)
                    if kept < REPETITION_MIN_KEEP:
                        logger.warning(
                            "[%s] model %s degenerated (kept %.0f%%) — switching model",
                            provider, m["id"], kept * 100)
                        last_err = Degenerated(f"{m['id']} كرّر نفسه")
                        break
                    if kept < 1.0:
                        logger.warning("[%s] model %s: trimmed repetition loop (kept %.0f%%)",
                                       provider, m["id"], kept * 100)
                    _last_provider.set(provider)
                    return txt
                last_err = RuntimeError("رد فارغ")
            except Exception as e:
                last_err = e
                status = _status_of(e)
                if status == 429:
                    logger.warning("[%s] model %s rate-limited (retry-after=%s) — skipping",
                                   provider, m["id"], _retry_after_of(e))
                    break
                logger.warning("[%s] model %s (attempt %s, status %s) failed: %s",
                               provider, m["id"], attempt, status, e)
                if status is not None and status not in (400, 422):
                    break
    raise last_err or RuntimeError("لا توجد نماذج متاحة")


async def query_ai_text(system: str, user: str, merge_system: bool = False,
                        max_tokens: int | None = None,
                        temperature: float = DEFAULT_TEXT_TEMPERATURE) -> str:
    last_err: Exception | None = None
    providers = available_providers()
    if not providers:
        raise RuntimeError("لا يوجد أي مفتاح مزوّد في متغيرات البيئة (GROQ_API_KEY / GEMINI_API_KEY).")

    for provider in providers:
        try:
            if provider == "groq":
                client, chain = get_groq_client(), TEXT_CHAIN
                extra_base = {"top_p": 0.95}
            elif provider == "gemini":
                client, chain = get_gemini_client(), GEMINI_TEXT_MODELS
                extra_base = {"top_p": 0.95}
            else:
                continue
            return await _try_chain(
                client, chain,
                lambda m: _build_messages(system, user, merge_system),
                temperature, max_tokens, provider, extra_base,
            )
        except Exception as e:
            last_err = e
            logger.warning("provider %s exhausted for text: %s", provider, e)

    raise RuntimeError(f"تعذّر الحصول على رد من جميع النماذج: {last_err}")


class VisionUnavailable(RuntimeError):
    """سقطت سلسلة نماذج الرؤية كلها؛ نماذج الرؤية على Groq من فئة المعاينة."""


async def query_ai_vision(prompt: str, images: list[str]) -> str:
    last_err: Exception | None = None
    providers = available_providers()
    if not providers:
        raise VisionUnavailable("لا يوجد أي مفتاح مزوّد في متغيرات البيئة.")

    for provider in providers:
        try:
            if provider == "groq":
                client, chain = get_groq_client(), VISION_CHAIN
            elif provider == "gemini":
                client, chain = get_gemini_client(), GEMINI_VISION_MODELS
            else:
                continue
            return await _try_chain(
                client, chain,
                lambda m: [{"role": "user",
                            "content": _build_vision_content(prompt, images, m["max_images"])}],
                0.2, None, provider,
            )
        except Exception as e:
            last_err = e
            logger.warning("provider %s exhausted for vision: %s", provider, e)

    raise VisionUnavailable(f"تعذّر تحليل الصورة: {last_err}")


# ══════════════════════════════ معالجة الصور ══════════════════════════════

def compress_image(raw: bytes) -> bytes:
    if not PIL_OK:
        return raw
    try:
        im = Image.open(io.BytesIO(raw))
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        w, h = im.size
        if max(w, h) > IMG_MAX_SIDE:
            scale = IMG_MAX_SIDE / float(max(w, h))
            im = im.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
        out = io.BytesIO()
        q = IMG_QUALITY
        while True:
            out.seek(0)
            out.truncate(0)
            im.save(out, format="JPEG", quality=q, optimize=True)
            if out.tell() <= IMG_MAX_BYTES or q <= 45:
                break
            q -= 10
        return out.getvalue()
    except Exception as e:
        logger.warning("compress_image failed: %s", e)
        return raw


async def fetch_images(bot, file_ids: list[str]) -> list[str]:
    out: list[str] = []
    for fid in file_ids[:MAX_IMAGES]:
        f = await bot.get_file(fid)
        raw = bytes(await f.download_as_bytearray())
        small = await asyncio.to_thread(compress_image, raw)
        out.append(base64.b64encode(small).decode("ascii"))
    return out
