# -*- coding: utf-8 -*-
"""تنظيف النصوص وتقسيمها وكشف العربية — لا يعتمد على تلغرام ولا على النماذج."""

import re

from config import TELEGRAM_CHUNK

# ===================== كشف العربية =====================

_AR_CHARS = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF"
                       r"\uFB50-\uFDFF\uFE70-\uFEFF]")


def has_arabic(text: str) -> bool:
    return bool(_AR_CHARS.search(text or ""))


# ===================== تطبيع الكلمات =====================

def _norm_w(w: str) -> str:
    """تطبيع الكلمة: حذف التشكيل وتوحيد الهمزات وإسقاط أداة التعريف."""
    w = re.sub(r"[\u064B-\u0652\u0640]", "", (w or "").lower())
    w = (w.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
          .replace("ى", "ي").replace("ة", "ه"))
    return w[2:] if w.startswith("ال") and len(w) > 4 else w


# تُطبَّع عند التعريف، وإلا لن تطابق ناتج _norm_w إطلاقاً (محاضرة ← محاضره)
_STOP_W = {_norm_w(w) for w in (
    "شرح", "محاضرة", "محاضرات", "درس", "دروس", "في", "من", "على", "الى",
    "مع", "عن", "كامل", "بالتفصيل",
    "the", "of", "and", "for", "with", "part", "lecture", "lectures",
    "explained", "tutorial", "intro", "introduction",
)}


def _keys(text: str) -> set[str]:
    ws = re.findall(r"[\w\u0600-\u06FF]{3,}", text or "")
    return {_norm_w(w) for w in ws} - _STOP_W


# ============ حارس التكرار المنفلت (degeneration) ============
# النموذج قد ينغلق على عبارة ويكرّرها آلاف المرات حتى نفاد max_tokens
# (مثال واقعي: «ما استقرّ» مكرّرة سبع صفحات في تقرير «كان وأخواتها»).
# الفحص محلي ورخيص ولا يمسّ النصوص السليمة إطلاقاً.

_TOKEN_RE = re.compile(r"\S+")

_REP_NGRAM = 6        # طول العبارة المفحوصة بالكلمات
_REP_MAX = 4          # أكثر من هذا العدد من التكرارات = حلقة منفلتة
_REP_DENSITY = 3      # التكرارات يجب أن تكون متلاصقة، لا عبارة تتكرر عبر المتن


def _loop_span(words):
    """يرجع (أول موضع، آخر موضع) للعبارة المنفلتة، أو None.

    أُعيد بناؤها: النسخة الأصلية ضاعت، فاختبرها على نص سليم طويل
    قبل الاعتماد عليها، وتأكّد أنها لا تقصّ ما لا يجب قصّه.
    """
    n = _REP_NGRAM
    if len(words) < n * 2:
        return None
    seen: dict[str, list[int]] = {}
    for i in range(len(words) - n + 1):
        key = " ".join(words[i:i + n]).lower()
        seen.setdefault(key, []).append(i)
    for pos in seen.values():
        if len(pos) > _REP_MAX and (pos[-1] - pos[0]) < len(pos) * n * _REP_DENSITY:
            return pos[0], pos[-1] + n
    return None


def detect_repetition(text: str):
    """يكشف الحلقة دون تعديل النص؛ يرجع (أول موضع، آخر موضع) أو None."""
    return _loop_span(_TOKEN_RE.findall(text or ""))


def check_repetition(text: str) -> tuple[str, float]:
    """يرجع (النص بعد القصّ، نسبة ما بقي من طوله الأصلي 0..1).

    النسبة 1.0 تعني أن النص سليم ولم يُقصّ منه شيء. ai_client يقيسها
    بـ REPETITION_MIN_KEEP فيهجر النموذج إن أتلفت الحلقة أغلب الرد،
    لذلك يجب أن تكون نسبة لا قيمة منطقية.

    القصّ يتمّ على مواضع الأحرف لا على الكلمات، حتى لا تضيع الأسطر
    والفراغات كما يحدث لو أُعيد بناء النص بـ join.
    """
    if not text:
        return "", 1.0
    toks = list(_TOKEN_RE.finditer(text))
    span = _loop_span([m.group(0) for m in toks])
    if not span:
        return text, 1.0
    start, _end = span
    idx = min(start + _REP_NGRAM, len(toks)) - 1
    out = text[: toks[idx].end()].rstrip()
    return out, (len(out) / len(text) if text else 1.0)


def trim_repetition(text: str) -> str:
    """نسخة مختصرة تُرجع النص المُصلَح فقط."""
    return check_repetition(text)[0]


# ===================== تنظيف النصوص =====================

# سياج كامل بما فيه، يُحتفظ به عند التقسيم فلا تُمسّ كتل الكود
_FENCE_RE = re.compile(r"(```.*?```)", re.DOTALL)
# سطر سياج كامل، مع وسم اللغة اختيارياً؛ يُستخدم عند بناء الملفات
FENCE_LINE = re.compile(r"^\s*```\s*[A-Za-z0-9+#.\-]*\s*$")


def _strip_reasoning(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"<think>.*?</think>", "", text, flags=re.DOTALL | re.IGNORECASE)
    text = re.sub(r"<reasoning>.*?</reasoning>", "", text,
                  flags=re.DOTALL | re.IGNORECASE)
    return text.strip()


# ============ فكّ أوامر LaTeX المتداخلة ============
# الحذف المباشر للأمر عبر \\[a-zA-Z]+ كان يترك أقواسه المعقوفة يتيمة،
# فيخرج «σ = {{sum (x - {x})²{n}}» بدل «σ = √((∑ (x - x)²)/(n))».
# لذلك تُفكّ الأوامر من الداخل إلى الخارج أولاً، ثم يُحذف ما تبقّى.
#
# والأهم: الأقواس التي تصنعها ^{} و _{} كانت تمنع _FRAC_RE و _SQRT_RE من
# المطابقة، فيُحذف الأمر لاحقاً ويلتصق البسط بالمقام:
# \frac{61^{2}}{36} ← 61²36، و \sqrt{s^{2}} ← s². لذلك تُزال أقواس
# الأُسس والدلائل داخل الحلقة نفسها لا بعدها.

_BAR_RE = re.compile(
    r"\\(?:overline|bar)\s*(?:\{\s*([A-Za-z])\s*\}|([A-Za-z])\b)")
_ACCENT_RE = re.compile(
    r"\\(?:underline|overrightarrow|hat|vec|tilde|dot)\s*\{([^{}]*)\}")
_WRAP_RE = re.compile(
    r"\\(?:text|textbf|textit|mathrm|mathbf|mathit|mathcal|mathsf|operatorname)"
    r"\s*\{([^{}]*)\}")
_FRAC_RE = re.compile(r"\\[dt]?frac\s*\{([^{}]*)\}\s*\{([^{}]*)\}")
_SQRT_RE = re.compile(r"\\sqrt\s*\{([^{}]*)\}")
_SUP_BRACE_RE = re.compile(r"\^\{([^{}]+)\}")
_SUB_BRACE_RE = re.compile(r"_\{([^{}]+)\}")
# بيئات المحاذاة: \begin{aligned} كانت تُحذف جزئياً فتبقى كلمة aligned نصاً
_ENV_RE = re.compile(r"\\(?:begin|end)\s*\{[^{}]*\}")
# فاصل الصفوف \\ ومعه إزاحة اختيارية مثل \\[2mm]
_ROW_BREAK_RE = re.compile(r"\\\\\s*(?:\[[^\]\n]*\])?")

# خطّ علوي مسافي مستقل (U+203E) لا ماكرون مركّب (U+0304): المركّب يعتمد
# على دعم الخط للتركيب فيسقط أو يُستبدل، وقد وصل سابقاً كمحرف غير مرئي.
_BAR_CHAR = "\u203E"


def _unwrap_latex(text: str) -> str:
    """يفكّ frac و sqrt والأُسس والعلامات العلوية، من الداخل إلى الخارج."""
    text = _ENV_RE.sub("", text)
    text = _ROW_BREAK_RE.sub("\n", text)
    for _ in range(8):
        prev = text
        text = _SUP_BRACE_RE.sub(r"^\1", text)
        text = _SUB_BRACE_RE.sub(r"\1", text)
        text = _BAR_RE.sub(lambda m: (m.group(1) or m.group(2)) + _BAR_CHAR, text)
        text = _ACCENT_RE.sub(r"\1", text)
        text = _WRAP_RE.sub(r"\1", text)
        text = _FRAC_RE.sub(r"(\1)/(\2)", text)
        text = _SQRT_RE.sub(r"√(\1)", text)
        if text == prev:
            break
    return text.replace("&=", "=")


# ============ تسطيح جداول الماركداون ============
# تلغرام لا يعرض | كجدول، و iter_doc_blocks يمرّر الصفوف كسطور نص فتظهر
# مشوّهة في الوورد و PDF. المعالجة سطرية، فتعمل سواء وصل النص كاملاً
# أو سطراً سطراً (كما في clean_report_text).

_TABLE_SEP_RE = re.compile(
    r"^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$")
_TABLE_ROW_RE = re.compile(r"^\s*\|(.+)\|\s*$")


def _flatten_table_line(line: str):
    """يحوّل صف جدول إلى سطر نصي، ويُرجع None للسطر الذي يجب حذفه."""
    if _TABLE_SEP_RE.match(line):
        return None
    m = _TABLE_ROW_RE.match(line)
    if not m:
        return line
    cells = [c.strip() for c in m.group(1).split("|")]
    cells = [c for c in cells if c and c not in {"-", "–", "—"}]
    return " — ".join(cells) if cells else None


def flatten_tables(text: str) -> str:
    """يحوّل جداول الماركداون إلى سطور نصية ويحذف سطور الفواصل."""
    out = []
    for line in (text or "").split("\n"):
        new = _flatten_table_line(line)
        if new is not None:
            out.append(new)
    return "\n".join(out)


# قوس معقوف يتيم: قصير وبسطر واحد وبلا فاصلة منقوطة، حتى لا تُمسّ
# أقواس الكود التي تمتد عبر أسطر أو تحوي جُملاً برمجية.
_ORPHAN_BRACE_RE = re.compile(r"\{([^{}\n;]{0,40})\}")


def _strip_orphan_braces(text: str) -> str:
    for _ in range(3):
        new = _ORPHAN_BRACE_RE.sub(r"\1", text)
        if new == text:
            break
        text = new
    return text


def _clean_prose_segment(seg: str) -> str:
    seg = flatten_tables(seg)
    seg = re.sub(r"\$\$(.*?)\$\$", r"\1", seg, flags=re.DOTALL)
    seg = re.sub(r"\$([^$\n]+)\$", r"\1", seg)
    seg = re.sub(r"\\?O\s*\(\s*n\s*\^\s*\{?2\}?\s*\)", "O(n²)", seg)
    seg = re.sub(r"\^\{?2\}?", "²", seg)
    seg = re.sub(r"\^\{?3\}?", "³", seg)
    seg = seg.replace("**", "").replace("__", "")
    seg = re.sub(r"^\s*#{1,6}\s+", "", seg, flags=re.MULTILINE)
    seg = re.sub(r"^\s{0,8}[\*\-]\s+", "• ", seg, flags=re.MULTILINE)
    return seg


def clean_code_output(text: str) -> str:
    """ينظّف الشرح ويترك ما بين السياجات الثلاثية كما هو."""
    if not text:
        return ""
    text = _strip_reasoning(text)
    parts = _FENCE_RE.split(text)
    text = "".join(
        p if p.startswith("```") else _clean_prose_segment(trim_repetition(p))
        for p in parts
    )
    return re.sub(r"\n{3,}", "\n\n", text).strip()


_LATEX_MAP_AR = {
    r"\times": "×", r"\div": "÷", r"\cdot": "·", r"\pm": "±",
    r"\leq": "≤", r"\geq": "≥", r"\neq": "≠", r"\approx": "≈",
    r"\infty": "∞", r"\sum": "∑", r"\int": "∫",
    r"\alpha": "α", r"\beta": "β", r"\theta": "θ", r"\pi": "π",
    r"\mu": "μ", r"\sigma": "σ", r"\lambda": "λ", r"\Delta": "Δ",
    r"\left": "", r"\right": "", r"\,": " ", r"\;": " ", r"\!": "",
    # الرموز المهروبة لا يطابقها \\[a-zA-Z]+ فكانت تبقى حرفياً في الناتج
    r"\%": "%", r"\$": "$", r"\_": "_", r"\&": "&", r"\#": "#",
    r"\quad": " ", r"\qquad": "  ",
}

_LATEX_MAP_EN = dict(_LATEX_MAP_AR)


def clean_text_strictly(text: str, lang: str = "ar") -> str:
    """يحوّل LaTeX إلى رموز قابلة للعرض في تلغرام والوورد."""
    if not text:
        return ""
    text = _strip_reasoning(text)
    text = trim_repetition(text)
    text = flatten_tables(text)
    # يسبق معالجة \[ ... \] حتى لا يُفهم \\[2mm] كبداية معادلة معروضة
    text = _ROW_BREAK_RE.sub("\n", text)
    text = re.sub(r"\$\$(.*?)\$\$", r"\1", text, flags=re.DOTALL)
    text = re.sub(r"\$([^$\n]+)\$", r"\1", text)
    text = re.sub(r"\\\[(.*?)\\\]", r"\1", text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", r"\1", text, flags=re.DOTALL)
    text = _unwrap_latex(text)
    mapping = _LATEX_MAP_AR if lang == "ar" else _LATEX_MAP_EN
    for k, v in mapping.items():
        text = text.replace(k, v)
    text = re.sub(r"\^\{?2\}?", "²", text)
    text = re.sub(r"\^\{?3\}?", "³", text)
    text = re.sub(r"\^\{([^{}]+)\}", r"^\1", text)
    text = re.sub(r"_\{([^{}]+)\}", r"\1", text)
    text = re.sub(r"\\[a-zA-Z]+", "", text)
    text = _strip_orphan_braces(text)
    text = text.replace("**", "").replace("__", "")
    text = re.sub(r"^\s*#{1,6}\s+", "", text, flags=re.MULTILINE)
    text = re.sub(r"^\s{0,8}[\*\-]\s+", "• ", text, flags=re.MULTILINE)
    text = re.sub(r"[ \t]{2,}", " ", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def clean_report_text(text: str, lang: str = "ar") -> str:
    """مثل clean_text_strictly لكنه يحافظ على علامة العنوان ## للتنسيق.

    كتل الكود تُترك كما هي، وإلا فُهم #include على أنه عنوان markdown
    فيتحوّل إلى ◾ ويتعطّل الكود.
    """
    if not text:
        return ""
    text = _strip_reasoning(text)
    out: list[str] = []
    for seg in _FENCE_RE.split(text):
        if seg.startswith("```"):
            out.append(seg)
            continue
        seg = trim_repetition(seg)
        lines = []
        for line in seg.split("\n"):
            m = re.match(r"^\s*#{1,6}[ \t]+(.+?)\s*$", line)
            if m:
                lines.append("## " + clean_text_strictly(m.group(1), lang))
            else:
                lines.append(clean_text_strictly(line, lang))
        out.append("\n".join(lines))
    return re.sub(r"\n{3,}", "\n\n", "".join(out)).strip()


# أُعيد بناؤه: يطابق قوساً محتواه لاتيني خالص (حروف وأرقام وعلامات وصل).
# انتبه أنه يطال الأقواس الرياضية ذات الحروف اللاتينية مثل (x - m).
_PAREN_LATIN_RE = re.compile(
    r"\s*[\(\[]\s*[A-Za-z][A-Za-z0-9 ,&/\.\-\u2010-\u2015']*\s*[\)\]]")


def strip_latin_parentheticals(text: str) -> str:
    """يحذف الأقواس التي تحوي مصطلحات لاتينية فقط، للمواد العربية.

    كتل الكود مستثناة، فلا تُمسّ أقواس الدوال ولا وسائطها.
    """
    if not text:
        return ""
    out: list[str] = []
    for seg in _FENCE_RE.split(text):
        if seg.startswith("```"):
            out.append(seg)
            continue
        seg = _PAREN_LATIN_RE.sub("", seg)
        seg = re.sub(r"[ \t]{2,}", " ", seg)
        out.append(re.sub(r"\s+([،.:؛])", r"\1", seg))
    return "".join(out).strip()


def headings_for_telegram(text: str) -> str:
    """يحوّل '## عنوان' إلى صيغة مقروءة في تلغرام، ولا يمسّ كتل الكود."""
    return "".join(
        p if p.startswith("```")
        else re.sub(r"^\s*##\s+(.+?)\s*$", r"◾ \1", p, flags=re.MULTILINE)
        for p in _FENCE_RE.split(text or "")
    )


# ============ تقسيم المتن إلى كتل للمستندات ============
# يستدعيها documents.py في بناء Word و PDF معاً بصيغة:
#   for kind, item in iter_doc_blocks(body)
# فـ "code" يرافقها قائمة أسطر تُطبع بخط ثابت العرض وبإزاحتها كما هي،
# و"head" و"text" يرافقهما نصّ واحد. الالتفاف يتكفّل به Word و fpdf،
# لذلك تُدمج الأسطر المتتالية في فقرة واحدة، أما سطور التعداد فتبقى
# كل واحدة فقرةً مستقلة وإلا التصقت النقاط في سطر واحد طويل.

_HASH_RE = re.compile(r"^\s*#{1,6}\s+")
_SYM_HEAD_RE = re.compile(r"^\s*[\u25fe\u25aa\u25a0\u25fc]\s*")
_BOLD_LINE_RE = re.compile(r"^\s*\*\*([^*].*?)\*\*\s*:?\s*$")
_BULLET_RE = re.compile(r"^\s*([-*+\u2022\u00b7]|\d{1,2}[.)]|[A-Za-z][.)])\s+")
_INLINE_BOLD_RE = re.compile(r"\*\*(.+?)\*\*", re.S)
_INLINE_ITAL_RE = re.compile(r"(?<!\*)\*(?!\s)(.+?)(?<!\s)\*(?!\*)", re.S)


def _clean_inline(s: str) -> str:
    """يزيل علامات ماركداون داخل السطر لأن Word و PDF لا يفهمانها."""
    s = _INLINE_BOLD_RE.sub(r"\1", s)
    s = _INLINE_ITAL_RE.sub(r"\1", s)
    s = s.replace("`", "")
    return re.sub(r"[ \t]{2,}", " ", s).strip()


def _as_heading(line: str) -> str | None:
    """يُرجع نص العنوان إن كان السطر عنواناً، وإلا None."""
    if _HASH_RE.match(line):
        return _clean_inline(_HASH_RE.sub("", line))
    if _SYM_HEAD_RE.match(line):
        return _clean_inline(_SYM_HEAD_RE.sub("", line))
    m = _BOLD_LINE_RE.match(line)
    if m and len(m.group(1)) <= 90:
        return _clean_inline(m.group(1))
    return None


def _norm_bullet(line: str) -> str:
    m = _BULLET_RE.match(line)
    if not m:
        return line
    mark = m.group(1)
    rest = line[m.end():]
    if mark in "-*+\u2022\u00b7":
        return "\u2022 " + rest
    return mark + " " + rest


def iter_doc_blocks(body: str):
    """يقسّم المتن إلى كتل للمستندات.

    يُنتج أزواجاً: ("code", [أسطر]) أو ("head", نص) أو ("text", نص).
    كتلة كود فُتحت ولم تُغلق تُنتج كما هي في الآخر بدل أن تضيع.
    """
    if not body:
        return
    lines = body.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    para: list[str] = []
    code: list[str] | None = None

    for raw in lines:
        line = raw.rstrip()

        if FENCE_LINE.match(line):
            if code is None:
                if para:
                    yield ("text", _clean_inline(" ".join(para)))
                    para = []
                code = []
            else:
                if code:
                    yield ("code", code)
                code = None
            continue

        if code is not None:
            code.append(line)
            continue

        if not line.strip():
            if para:
                yield ("text", _clean_inline(" ".join(para)))
                para = []
            continue

        head = _as_heading(line)
        if head:
            if para:
                yield ("text", _clean_inline(" ".join(para)))
                para = []
            yield ("head", head)
            continue

        if _BULLET_RE.match(line):
            if para:
                yield ("text", _clean_inline(" ".join(para)))
                para = []
            yield ("text", _clean_inline(_norm_bullet(line)))
            continue

        para.append(line.strip())

    if code:
        yield ("code", code)
    elif para:
        yield ("text", _clean_inline(" ".join(para)))


_TOPIC_RE = re.compile(
    r"^\s*(?:الموضوع|العنوان|Topic|Title)\s*[:：]\s*(.+)$", re.MULTILINE)

# عناوين الأقسام الثابتة: ليست موضوعاً، وكانت تُعاد كموضوع فتفسد بحث يوتيوب
_GENERIC_HEADS = {_norm_w(h) for h in (
    "نظرة عامة", "المصطلحات الأساسية", "الشرح المفصل", "مثال محلول",
    "أخطاء شائعة", "أسئلة للمراجعة الذاتية", "ما ورد في الصفحة",
    "مفتاح الإجابات",
    "Overview", "Key Terms", "Detailed Explanation", "Worked Example",
    "Common Mistakes", "Self-Check Questions", "Answer Key",
)}


def extract_topic(body: str, fallback: str = "") -> str:
    """يستخرج عنوان الموضوع من ناتج الشرح ليُستخدم في البحث وفي اسم الملف."""
    m = _TOPIC_RE.search(body or "")
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()[:120]
    for line in (body or "").split("\n"):
        s = re.sub(r"^\s*#{1,6}\s*", "", line).strip()
        if len(s) >= 4 and _norm_w(s) not in _GENERIC_HEADS:
            return s[:120]
    return (fallback or "شرح")[:120]


def split_for_telegram(text: str, limit: int = TELEGRAM_CHUNK) -> list[str]:
    """أُعيد بناؤها: تقطيع عند الفقرة ثم السطر ثم الفراغ، بلا قطع كلمة."""
    text = (text or "").strip()
    if len(text) <= limit:
        return [text] if text else []
    parts: list[str] = []
    rest = text
    while len(rest) > limit:
        window = rest[:limit]
        cut = window.rfind("\n\n")
        if cut < limit // 2:
            cut = window.rfind("\n")
        if cut < limit // 2:
            cut = window.rfind(" ")
        if cut <= 0:
            cut = limit
        parts.append(rest[:cut].strip())
        rest = rest[cut:].lstrip()
    if rest:
        parts.append(rest)
    return [p for p in parts if p]


def safe_filename(text: str, fallback: str = "document") -> str:
    text = re.sub(r"[\\/:*?\"<>|\n\r\t]+", " ", text or "").strip()
    text = re.sub(r"\s{2,}", " ", text)[:60]
    return text or fallback
