"""Curățarea unui fragment de text: invizibile Unicode, markdown, ghilimele, utm AI."""

import re
import unicodedata

# ---------------------------------------------------------------------------
# Curățare text
# ---------------------------------------------------------------------------

# Markdown doar în context: "# Titlu", "*cuvânt*", "---" pe linie separată.
# Nu mai șterge #, * sau - din textul obișnuit (ex. "co--op", "*" de notă).
RE_MD_HASHES = re.compile(r"(?<!\S)#{1,6}(?=\s)")     # "# Titlu" / "### Subtitlu"
RE_MD_STARS = re.compile(r"\*{1,3}(?=\S)|(?<=\S)\*{1,3}")  # **bold** / *italic*
RE_MD_HRULE = re.compile(r"(?<!\S)-{3,}(?!\S)")        # "---" izolat
RE_INVISIBLE_LEGACY = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")
RE_INVISIBLE = RE_INVISIBLE_LEGACY  # compatibilitate: setul „clasic” (curățare simplă)
RE_DOUBLE_SPACE = re.compile(r" {2,}")

# ---------------------------------------------------------------------------
# Detectare/curățare profundă AI: caractere invizibile Unicode, metadate ascunse
#
# Principiu: agresiv cu adevăratele invizibile din documentele latine/române,
# conservator cu caracterele legitime — ZWJ/ZWNJ păstrate în emoji și în text
# arab/persan, mărcile bidi păstrate în scriere RTL, selectorii de variație
# păstrați lângă emoji, textul alb de pe fond umbrit (antete de tabel) păstrat.
# Scanarea (scan_ai_traces) raportează tot, inclusiv ce se păstrează intenționat
# la curățare; indicatorii stilistici sunt raport, nu dovadă de autorat AI.
# ---------------------------------------------------------------------------

# Orice spațiu Unicode exotic -> spațiu normal (apoi se colapsează spațiul dublu)
_UNICODE_SPACE_CPS = ([0x00A0, 0x1680, 0x202F, 0x205F, 0x3000, 0x2028, 0x2029]
                      + list(range(0x2000, 0x200B)))
# Întotdeauna de eliminat (invizibile fără rol vizual în documente academice):
# ZWSP/WJ/BOM, soft hyphen, combining grapheme joiner, operatori matematici
# invizibili, 180E, caracterele-tag (smuggling/subdivision flags), caractere
# de control C0/C1 (cu excepția tab/newline, care în w:t nu apar ca atare).
_DEEP_REMOVE_CPS = (
    [0x200B, 0x2060, 0xFEFF, 0x00AD, 0x034F, 0x180E, 0x2065,
     0x2061, 0x2062, 0x2063, 0x2064]
    + list(range(0xE0001, 0xE0002)) + list(range(0xE0020, 0xE0080))
    + [cp for cp in range(0x00, 0x20) if cp not in (0x09, 0x0A, 0x0D)]
    + list(range(0x7F, 0xA0))
)
_DEEP_REMOVE_MAP = {cp: None for cp in _DEEP_REMOVE_CPS}
_DEEP_REMOVE_MAP.update({cp: 0x20 for cp in _UNICODE_SPACE_CPS})
# ZWJ/ZWNJ: eliminabile doar fără emoji/RTL în același fragment
_RE_ZWJ_ZWNJ = re.compile("[\u200c\u200d]")
# Bidi: în text latin se elimină tot; în RTL rămân mărcile de direcție, dar
# embeddings/overrides (202A-202E, „Trojan Source”) se elimină mereu.
_RE_BIDI_ALL = re.compile("[\u061c\u200e\u200f\u202a-\u202e\u2066-\u206f]")
_RE_BIDI_OVERRIDE = re.compile("[\u202a-\u202e]")
# Variation selectors: fără emoji în fragment sunt invizibile inutile
_RE_VAR_SELECTORS = re.compile("[\ufe00-\ufe0f\U000e0100-\U000e01ef]")


def _build_math_alnum_map() -> dict:
    """Traducere pentru litere/cifre „matematice” (𝐀, 𝘢, 𝟏…) și fullwidth
    (ＡＢＣ): NFKC le reduce la ASCII de bază — semnătură tipică de text
    generat/copiat, invizibilă ca diferență față de formatarea reală bold."""
    out = {}
    for cp in range(0x1D400, 0x1D800):
        ch = chr(cp)
        decomp = unicodedata.normalize("NFKC", ch)
        if decomp != ch and len(decomp) == 1 and decomp.isalnum():
            out[cp] = decomp
    for cp in range(0xFF01, 0xFF5F):  # fullwidth, incl. punctuație
        ch = chr(cp)
        decomp = unicodedata.normalize("NFKC", ch)
        if decomp != ch and len(decomp) == 1 and ord(decomp) < 0x80:
            out[cp] = decomp
    return out


_MATH_ALNUM_MAP = _build_math_alnum_map()

# Fragmente de citare rămase din chat-uri AI în textul copiat
AI_CITATION_RES = [
    ("oaicite_brackets", re.compile(r"【\s*(?:oaicite|oai[-_ ]?cite|turn\d|contentReference|cite)\b[^】]*】", re.IGNORECASE)),
    ("oaicite_paranteze", re.compile(r"\[\s*oaicite[^\]]*\]", re.IGNORECASE)),
    # forma completă din ChatGPT: „:contentReference[oaicite:0]{index=0}”;
    # parantezele sunt opționale, „[oaicite:0]” poate fi deja tăiat de regula de mai sus
    ("contentReference", re.compile(r":?contentReference\s*(?:\[[^\]]*\])?(?:\{[^}]*\})?", re.IGNORECASE)),
    # „citeturn0search1turn0news3”, lipit de text, fără paranteze
    ("citeturn", re.compile(r"\bcite(?:turn\d+[a-z]+\d+)+", re.IGNORECASE)),
    ("attached_file", re.compile(r"\[attached_file(?::\d+)?\]", re.IGNORECASE)),
    ("turn_search", re.compile(r"\bturn\d+(?:search|view|fetch|news|images?|open)\d*\b", re.IGNORECASE)),
    ("oaicite_token", re.compile(r"\b(?:oaicite|oai[-_ ]cite|chatgpt[-_]citation|copilot[-_]citation)\b[^\s.,;:()\[\]{}]*", re.IGNORECASE)),
]

# Parametri de tracking AI într-un URL scris ca text simplu
_AI_TRACKING_TOKENS = ("chatgpt", "openai", "copilot", "claude", "gemini", "perplexity",
                       "grok", "deepseek")
# pe lângă utm_*, unele asistente marchează linkul cu referrer=grok.com / ref=...
_AI_PARAM_NAMES = r"(?:utm_(?:source|medium|campaign|term|content)|referrer|ref)"
_AI_TOKENS_RE = "(?:" + "|".join(_AI_TRACKING_TOKENS) + ")"
_RE_AI_UTM_MID = re.compile(
    r"([?&])" + _AI_PARAM_NAMES + r"=[^&\s'\"<>\)]*?"
    + _AI_TOKENS_RE + r"[^&\s'\"<>\)]*&", re.IGNORECASE)
_RE_AI_UTM_END = re.compile(
    r"[?&]" + _AI_PARAM_NAMES + r"=[^&\s'\"<>\)]*?"
    + _AI_TOKENS_RE + r"[^&\s'\"<>\)]*", re.IGNORECASE)
_RE_OAICITE_PARAM = re.compile(r"([?&])oaicite=[^&\s'\"<>\)]*&|[?&]oaicite=[^&\s'\"<>\)]*")


def _text_has_rtl(s: str) -> bool:
    return any(("\u0590" <= ch <= "\u08ff") or ("\ufb1d" <= ch <= "\ufdfd")
               or ("\ufe70" <= ch <= "\ufeff" and ch != "\ufeff") for ch in s)


def _text_has_emoji(s: str) -> bool:
    return any(ord(ch) >= 0x1F000 or 0x2600 <= ord(ch) <= 0x27BF
               or 0x2300 <= ord(ch) <= 0x23FF for ch in s)


def _strip_ai_tracking_in_text(s: str) -> str:
    """Elimină parametrii utm_* cu valori AI + oaicite= dintr-un URL-text."""
    s = _RE_AI_UTM_MID.sub(r"\1", s)
    s = _RE_AI_UTM_END.sub("", s)
    s = _RE_OAICITE_PARAM.sub(lambda m: (m.group(1) if m.group(1) else ""), s)
    # „url/?” rămas fără parametri -> scoate „?”-ul singuratic înainte de spațiu/final
    s = re.sub(r"\?(?=[\s.,;:\)\]]|$)", "", s)
    return s


def _fix_quotes(s: str) -> str:
    """Ghilimele românești: „deschidere” ... ”închidere”.
    "..."  -> „...”   (pereche, alternant)
    «...»  -> „...”
    “      -> „       (deschiderea AI) — închiderea ” rămâne corectă
    """
    out = []
    straight_open = True  # următorul " este de deschidere
    for ch in s:
        if ch == "\u201C":          # “
            out.append("\u201E")
        elif ch == "\u00AB":        # «
            out.append("\u201E")
        elif ch == "\u00BB":        # »
            out.append("\u201D")
        elif ch == '"':
            out.append("\u201E" if straight_open else "\u201D")
            straight_open = not straight_open
        else:
            out.append(ch)
    return "".join(out)


def clean_text(s: str, deep: bool = True) -> str:
    """Curățare text per fragment w:t.

    deep=False: comportamentul clasic (ZWSP/ZWNJ/ZWJ/WJ/BOM + NBSP + markdown).
    deep=True: + spații Unicode exotice, soft hyphen, tag/control chars,
    operatori invizibili, bidi (cu excepții RTL/emoji), litere matematice/
    fullwidth normalizate la ASCII, fragmente de citare AI și parametri
    utm AI din URL-urile scrise ca text."""
    if not s:
        return s
    if not deep:
        s = RE_INVISIBLE_LEGACY.sub("", s)
        s = s.replace("\u00a0", " ")
    else:
        for _label, rx in AI_CITATION_RES:
            s = rx.sub("", s)
        if _MATH_ALNUM_MAP:
            s = s.translate(_MATH_ALNUM_MAP)
        s = s.translate(_DEEP_REMOVE_MAP)
        if not (_text_has_rtl(s) or _text_has_emoji(s)):
            s = _RE_ZWJ_ZWNJ.sub("", s)
        if _text_has_rtl(s):
            s = _RE_BIDI_OVERRIDE.sub("", s)
        else:
            s = _RE_BIDI_ALL.sub("", s)
        if not _text_has_emoji(s):
            s = _RE_VAR_SELECTORS.sub("", s)
        s = _strip_ai_tracking_in_text(s)
    s = RE_MD_HASHES.sub("", s)
    s = RE_MD_STARS.sub("", s)
    s = RE_MD_HRULE.sub("", s)
    s = _fix_quotes(s)
    s = RE_DOUBLE_SPACE.sub(" ", s)
    return s
