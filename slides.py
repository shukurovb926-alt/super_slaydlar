"""
slides.py  -  AI yordamida kontent yaratish + python-pptx bilan zamonaviy dizayn.
generate_presentation(topic, n, author) -> .pptx baytlari

YANGI (eski versiyaga nisbatan):
 - 8 ta rang mavzusi (eski 5 ta o'rniga)
 - "timeline" maketi: 4 qadamli jarayon / bosqichlar slaydi
 - XULOSA slaydi har doim "E'tiboringiz uchun rahmat" dan oldin turadi; slaydlar reja (agenda)
   tartibida, bo'lim ajratuvchi ("2-bo'lim") slaydlar yo'q
 - tarkib slaydlarida nozik dekorativ nuqtalar va yon aksent chizig'i
 - progress bar endi yumaloq, o'ng burchakda slayd raqami belgisi bilan
 - MAVZUGA DOIR RASMLAR: AI har slayd uchun inglizcha "image" kalit so'zlarini
   beradi, bot Wikipedia / Wikimedia Commons / Openverse (kalit kerak emas) orqali mos
   rasmni yuklab, split va detail slaydlari panellariga joylaydi.
   Internet bo'lmasa yoki rasm topilmasa, dekorativ dizayn o'zgarmaydi.
"""
import io
import json
import math
import os
import random
import re
import ipaddress
import socket
import urllib.error
import urllib.parse
import urllib.request

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

W, H = 13.333, 7.5

# ----------------------------------------------------------------------------
# SHRIFTLAR (har taqdimotda 2-3 xil) VA ZAMONAVIY RANG MAVZULARI
#   BODY  - asosiy matn, head - sarlavhalar (mavzuga qarab), SERIF - iqtibos/izoh
# ----------------------------------------------------------------------------
BODY = "Segoe UI"
SERIF = "Georgia"
# shriftning o'rtacha belgi kengligi (shrift o'lchamiga nisbatan) - matn sig'ishini hisoblash uchun
CW = {"Georgia": 0.60, "Trebuchet MS": 0.57, "Segoe UI Semibold": 0.56, "Segoe UI": 0.54}

THEMES = [
    {"dark": "0B1026", "dark2": "2A1B6B", "accent": "7C5CFF", "accent2": "22D3EE", "light": "F6F7FE",
     "card": "FFFFFF", "text": "151A3A", "muted": "566082", "line": "E1E5F5",
     "head": "Segoe UI Semibold", "hb": False},
    {"dark": "1A0B2E", "dark2": "5B1F6B", "accent": "FF7A45", "accent2": "FFC145", "light": "FFF8F4",
     "card": "FFFFFF", "text": "2A1238", "muted": "775F82", "line": "F0E2DA",
     "head": "Georgia", "hb": True},
    {"dark": "04201B", "dark2": "0B5D4B", "accent": "2DD4A7", "accent2": "F5C451", "light": "F3FBF8",
     "card": "FFFFFF", "text": "0A2A24", "muted": "4C6E66", "line": "D9EEE8",
     "head": "Trebuchet MS", "hb": True},
    {"dark": "061A33", "dark2": "0E4C92", "accent": "38BDF8", "accent2": "34D399", "light": "F3F8FD",
     "card": "FFFFFF", "text": "0B2545", "muted": "506B8C", "line": "DCE8F4",
     "head": "Segoe UI Semibold", "hb": False},
    {"dark": "2B0A23", "dark2": "7A1F5C", "accent": "F43F7A", "accent2": "FFB86B", "light": "FFF6F9",
     "card": "FFFFFF", "text": "3B0F30", "muted": "82546B", "line": "F4DCE5",
     "head": "Georgia", "hb": True},
    # --- yangi mavzular ---
    {"dark": "1C1917", "dark2": "78350F", "accent": "F59E0B", "accent2": "84CC16", "light": "FEFCEC",
     "card": "FFFFFF", "text": "292018", "muted": "7C6A50", "line": "F0E6CC",
     "head": "Trebuchet MS", "hb": True},
    {"dark": "0F172A", "dark2": "334155", "accent": "A78BFA", "accent2": "F0ABFC", "light": "F8FAFC",
     "card": "FFFFFF", "text": "1E293B", "muted": "64748B", "line": "E2E8F0",
     "head": "Segoe UI Semibold", "hb": False},
    {"dark": "14532D", "dark2": "166534", "accent": "4ADE80", "accent2": "FEF08A", "light": "F7FEE7",
     "card": "FFFFFF", "text": "14532D", "muted": "5B7A5E", "line": "DCFCE7",
     "head": "Georgia", "hb": True},
]


# Mavzu kalit so'zlari bo'yicha mos mavzu (tema) tanlanadi; mosi topilmasa - tasodifiy.
_THEME_KEYWORDS = [
    (["tarix", "davlat", "temur", "imperiya", "urush", "harbiy", "amirlik", "xonlik", "mustaqillik"], 5),  # oltin-yashil
    (["ekolog", "atrof", "tabiat", "resurs", "suv", "o'rmon", "iqlim", "yashil"], 7),                       # yashil
    (["iqtisod", "soliq", "moliya", "bank", "bozor", "savdo", "biznes", "tadbirkor", "investitsiya"], 6),   # binafsha-fuksiya
    (["san'at", "madaniy", "adabiyot", "musiqa", "tasviriy", "san'atshunos"], 1),                           # binafsha-to'q sariq
    (["tif", "xavfsizlik", " strategiya", "texnolog", "raqamli", "informatika", "dasturlash"], 3),          # ko'k-yashil
    (["huquq", "qonun", "boshqaruv", "siyosat", "jamiyat", "ijtimoiy", "sotsiolog"], 2),                    # yashil-oltin
    (["kimyo", "biolog", "tib", "meditsina", "salomatlik", "farmatsiya"], 4),                               # pushti
]


def _pick_theme(topic: str):
    t = str(topic or "").lower()
    for keys, idx in _THEME_KEYWORDS:
        if any(k in t for k in keys):
            return THEMES[idx % len(THEMES)]
    return random.choice(THEMES)


# ----------------------------------------------------------------------------
# AI (Groq)
# ----------------------------------------------------------------------------
def _prompt(topic: str, n: int) -> str:
    k = n - 4  # sarlavha + reja + xulosa + rahmat slaydlari kodda qo'shiladi; "slides" faqat asosiy slaydlar
    a = 5 if n <= 10 else 8  # reja bandlari soni
    return f"""You are an expert presentation designer and subject-matter writer.
Create the content for a professional {n}-slide presentation on this topic: "{topic}".
The finished deck is: title slide, agenda slide, {k} content slides, 1 conclusion slide, thank-you slide. You write the agenda, the {k} content slides and the conclusion.

LANGUAGE AND SPELLING (CRITICAL): write EVERYTHING in the same language as the topic. If the topic is Uzbek, write in Uzbek (Latin alphabet).
Uzbek spelling rules you MUST follow:
- Use correct apostrophes: "o'" (o'tkish, o'simlik), "g'" (g'oya, g'arb). Never write plain o or g where o' or g' is required.
- Write personal names and place names correctly and capitalized: Ulug'bek (never "ulugbek"/"emir"), Mirzo Ulug'bek, Amir Temur, Temuriylar, Samarqand, Buxoro, Xiva, Registon, Gur-Emir maqbarasi, Bibi-Xonim masjidi, Shah-i-Zinda. NEVER transliterate names through Russian ("Guri Emir", "Ulugbek guri" are WRONG; "Gur-Emir", "Ulug'bek" are correct).
- Never mix Russian words or spellings into Uzbek text. Check every word's spelling twice.

Return ONLY valid JSON (no markdown) with exactly this structure:
{{
  "title": "presentation title, max 8 words",
  "subtitle": "max 14 words",
  "topic_image": "2-4 simple ENGLISH keywords naming the real, photographable subject of the whole topic (for example: Registan square Samarkand)",
  "agenda_title": "the word for 'Agenda / Plan' in that language",
  "agenda": [ exactly {a} short plan items, max 5 words each, in the order of the slides; the LAST item is the conclusion ],
  "slides": [ exactly {k} content slide objects ],
  "conclusion": {{"title": "the word for 'Conclusion' in that language", "points": [ exactly 3 objects {{"heading": max 5 words, "text": 20-26 words, exactly 2 complete sentences summarizing the main takeaways}} ]}}
}}

Every content slide object has: "layout", "title" (max 7 words), plus:
- "image": 2-4 simple ENGLISH keywords naming the real, specific, photographable subject of THIS slide (a place, building, object, tool, process or the work of a person; for example "Registan square Samarkand" or "solar panels field"). Never use abstract words such as concept, success, idea, growth or strategy. Omit only if nothing visual fits.
- layout "split":      "points": exactly 3 objects {{"heading": max 5 words, "text": 22-28 words, exactly 2 complete sentences}}
- layout "cards":      "points": exactly 3 objects {{"heading": max 5 words, "text": 20-26 words, exactly 2 complete sentences}}
- layout "two_column": "left": {{"title": max 4 words, "points": [4 strings, each 8-13 words, each one complete sentence ending with a period]}}, "right": same shape
- layout "detail":     "paragraph": 38-50 words, exactly 3 complete sentences explaining the topic of the slide, "side_title": max 3 words, "key_points": [3-4 strings, each max 10 words, each a complete short sentence ending with a period]
- layout "timeline":   "steps": exactly 4 objects {{"step_title": max 4 words, "text": 15-22 words, exactly one complete sentence}} - use for processes, stages, history or step-by-step development
- layout "flow":       "steps": exactly 4 objects {{"step_title": max 5 words, "text": max 12 words, exactly one complete sentence}} - use for cause-and-effect chains (cause -> consequence -> impact); at most once per deck
- layout "table":      "columns": [2 or 3 short column headers, max 3 words each], "rows": exactly 4-6 rows, each row an array with the same number of cells as columns, each cell max 6 words - use for real statistics or side-by-side comparisons; at most once per deck
- layout "quote":      "quote": a short key insight, max 25 words, "author": "—"

Rules:
- The agenda is the PLAN of the talk. The {k} content slides MUST follow it in the same order: every plan item (except the last, which is the conclusion) is covered by one or more consecutive content slides whose titles clearly match it. Do not add content slides that are not in the plan.
- NEVER create divider slides, "part 2 / section 3 / bo'lim" slides, transition slides, or slides that only announce the next part. Every content slide must give real, concrete information about its plan item: facts, definitions, causes, examples, comparisons.
- First content slide: layout "split" (introduction / overview).
- The conclusion is NOT part of "slides". It only summarizes the main takeaways of the whole presentation (no new facts) and is shown right before the thank-you slide.
- Vary layouts across the deck; use "split" and "detail" often (they carry photos). NEVER use the "stats" or "section" layouts.
- Use "timeline" for exactly one slide if the topic has a natural process, sequence or stages; otherwise skip it.
- Use "table" for one slide ONLY when the topic naturally contains statistics, figures or a multi-criteria comparison. If the topic is historical, literary, artistic, philosophical or otherwise non-numeric, do NOT use "table" at all. Never invent numbers, use only widely known reliable data.
- Use "flow" for one slide when a clear cause-and-effect chain fits the topic; otherwise skip it.
- Use "quote" at most once, "two_column" for comparisons / pros-cons.
- Be concrete, informative and accurate. Use only well-known, reliable facts. NEVER invent precise statistics or attribute quotes to real people; if unsure, use qualitative wording.
- Each slide must be rich in information: concrete facts, explanations, examples and causes, in complete sentences. No vague slogans or filler.
- Write natural, correct Uzbek (Latin) with simple, common words. Double-check every spelling, especially names: Ulug'bek, Gur-Emir, Amir Temur, Temuriylar, Samarqand, Buxoro. Use o' and g' correctly everywhere. Do not translate English terms word-for-word and never use Russian spellings.
- You MUST return exactly {k} content slides.
- Every text value must consist of COMPLETE sentences that end with a period. Never leave a sentence unfinished, never use an ellipsis (...) and never stop a thought in the middle. Prefer shorter complete sentences over long ones, and respect the word limits.
- Inside text values never use double quote characters; use « » instead. Output must be strictly valid JSON.
"""


# Bir nechta AI xizmati. .env da kaliti bor xizmatlar ishlatiladi; biri xato bersa, keyingisiga o'tadi.
# Tartibni o'zgartirish: .env ga AI_ORDER=groq,gemini,openrouter,github,mistral
# Modellarni o'zgartirish (vergul bilan): GROQ_MODELS, GEMINI_MODELS, OPENROUTER_MODELS, GITHUB_MODELS, MISTRAL_MODELS
try:
    from pathlib import Path
    from dotenv import load_dotenv
    load_dotenv()                                        # slides.py yonidagi yoki undan yuqoridagi .env
    load_dotenv(Path(__file__).resolve().parent / ".env")  # slides.py bilan bir papkadagi .env
    load_dotenv(Path.cwd() / ".env")                     # hozirgi papkadagi .env
except ImportError:
    pass


def _env_list(name: str, default: str) -> list:
    return [m.strip() for m in os.getenv(name, default).split(",") if m.strip()]


PROVIDERS = {
    "groq": {"url": "https://api.groq.com/openai/v1", "key": "GROQ_API_KEY",
             "models": _env_list("GROQ_MODELS", "openai/gpt-oss-120b,openai/gpt-oss-20b,qwen/qwen3.8-27b")},
    "openrouter": {"url": "https://openrouter.ai/api/v1", "key": "OPENROUTER_API_KEY",
                   "models": _env_list("OPENROUTER_MODELS",
                                       "baidu/ernie-5.5-flash-preview:free")},
    "mistral": {"url": "https://api.mistral.ai/v1", "key": "MISTRAL_API_KEY",
                "models": _env_list("MISTRAL_MODELS", "mistral-small-latest")},
    "gemini": {"url": "https://generativelanguage.googleapis.com/v1beta/openai/", "key": "GEMINI_API_KEY",
               "models": _env_list("GEMINI_MODELS", "gemini-3.7-flash,gemini-3.6-flash")},
    # GitHub Models: token (fine-grained PAT, "Models: Read-only" ruxsati) GITHUB_TOKEN ga yoziladi.
    # Bepul rejada javob uzunligi cheklangan, shuning uchun max_tokens kichikroq.
    "github": {"url": "https://models.github.ai/inference", "key": "GITHUB_TOKEN",
               "models": _env_list("GITHUB_MODELS", "openai/gpt-4.1,openai/gpt-4o"),
               "max_tokens": int(os.getenv("GITHUB_MAX_TOKENS", "4000"))},
}
# Cloudflare Workers AI: kuniga 10 000 neuron bepul. Kerak: CLOUDFLARE_API_TOKEN va CLOUDFLARE_ACCOUNT_ID.
# Token "Workers AI" ruxsatiga ega bo'lishi kerak. URL hisob ID siga bog'liq, shuning uchun _client() da yig'iladi.
PROVIDERS["cloudflare"] = {
    "url": "", "key": "CLOUDFLARE_API_TOKEN", "needs": "CLOUDFLARE_ACCOUNT_ID",
    "models": _env_list("CLOUDFLARE_MODELS", "@cf/meta/llama-3.3-70b-instruct-fp8-fast,@cf/openai/gpt-oss-120b"),
    "max_tokens": int(os.getenv("CLOUDFLARE_MAX_TOKENS", "6000")),
}
_clients: dict = {}
_dead_providers: set = set()  # kalit/billing xatosi bergan xizmatlar (qayta urinilmaydi)
_dead_models: set = set()     # mavjud bo'lmagan / noto'g'ri modellar


def _candidates() -> list:
    """[(xizmat_nomi, model), ...] - faqat kaliti bor va o'chirilmagan xizmatlar, tartib bo'yicha."""
    order = [x.strip() for x in os.getenv("AI_ORDER", "gemini,cloudflare,groq,openrouter,github,mistral").split(",") if x.strip()]
    out = []
    for name in order:
        p = PROVIDERS.get(name)
        if p and os.getenv(p["key"]) and (not p.get("needs") or os.getenv(p["needs"])) \
                and name not in _dead_providers:
            out += [(name, m) for m in p["models"] if (name, m) not in _dead_models]
    return out


def _client(name: str):
    from openai import OpenAI
    if name not in _clients:
        p = PROVIDERS[name]
        url = p["url"]
        if name == "cloudflare":
            acc = os.environ["CLOUDFLARE_ACCOUNT_ID"].strip()
            url = f"https://api.cloudflare.com/client/v4/accounts/{acc}/ai/v1"
        _clients[name] = OpenAI(api_key=os.environ[p["key"]].strip(), base_url=url, timeout=90, max_retries=1)
    return _clients[name]


def _extra(name: str, model: str) -> dict:
    """Mulohaza (reasoning) modellarda javob bo'sh qolmasligi uchun mulohazani kamaytiramiz."""
    if "gpt-oss" in model:
        if name == "groq":
            return {"extra_body": {"reasoning_effort": "low"}}
        if name == "openrouter":
            return {"extra_body": {"reasoning": {"effort": "low"}}}
    return {}


def _reply_text(resp) -> str:
    """Javob matnini olish. Ba'zi xizmatlar (masalan GitHub Models) JSON o'rniga oddiy matn qaytarishi mumkin."""
    if isinstance(resp, str):
        try:
            resp = json.loads(resp)
        except ValueError:
            raise RuntimeError(f"xizmat JSON emas, boshqa narsa qaytardi: {resp[:200]!r}")
    if isinstance(resp, dict):
        if resp.get("error"):
            raise RuntimeError(f"API xatosi: {str(resp['error'])[:200]}")
        return resp["choices"][0]["message"].get("content") or ""
    return resp.choices[0].message.content or ""


def _extract_slides(text: str):
    """Javob matnidan JSON ajratib oladi va {'slides': [...]} ko'rinishiga keltiradi."""
    text = re.sub(r"```.*?```", "", text or "", flags=re.S)
    a, b = text.find("{"), text.rfind("}")
    if a == -1 or b <= a:
        return None
    data = json.loads(text[a:b + 1])
    if not isinstance(data, dict):
        return None
    if isinstance(data.get("slides"), list) and data["slides"]:
        return data
    for v in list(data.values()):
        if isinstance(v, dict) and isinstance(v.get("slides"), list) and v["slides"]:
            return v
    for k, v in data.items():
        if isinstance(v, list) and v and isinstance(v[0], dict) and "layout" in v[0]:
            data["slides"] = v
            return data
    print("Javob kalitlari:", list(data.keys()))
    return None


def _ask(prompt: str) -> dict:
    import time
    if not any(os.getenv(p["key"]) for p in PROVIDERS.values()):
        raise RuntimeError("Hech bir AI kaliti topilmadi. .env ga GROQ_API_KEY (yoki boshqa) qo'shing.")
    last_err = None
    for rnd in range(3):
        cands = _candidates()
        if not cands:
            break
        for name, model in cands:
            try:
                resp = _client(name).chat.completions.create(
                    model=model,
                    messages=[{"role": "user", "content": prompt}],
                    temperature=0.6,
                    max_tokens=PROVIDERS[name].get("max_tokens", 12000),
                    **_extra(name, model),
                )
                data = _extract_slides(_reply_text(resp))
                if data:
                    print(f"[{name}/{model}] OK")
                    return data
                last_err = "JSON tuzilmasi noto'g'ri"
                print(f"[{name}/{model}] javob noto'g'ri tuzilmada edi")
            except Exception as e:  # noqa: BLE001
                last_err = e
                code = getattr(e, "status_code", None)
                print(f"[{name}/{model}] xato ({code}): {str(e)[:200]}")
                if code in (401, 402, 403):  # kalit yoki billing muammosi: butun xizmatni o'tkazib yuboramiz
                    _dead_providers.add(name)
                    print(f"   -> {name} o'chirildi (kalit yoki billing muammosi)")
                elif code in (400, 404):  # model mavjud emas / mos emas
                    _dead_models.add((name, model))
        time.sleep(3)
    raise RuntimeError(f"AI javob bermadi: {last_err}")


def _more_prompt(topic: str, need: int, titles: list, plan: list | None = None) -> str:
    plan_txt = ""
    if plan:
        plan_txt = (f"\nThe presentation plan (agenda) is: {json.dumps(plan, ensure_ascii=False)}. "
                    "Prefer plan items that the existing slides do not cover yet, and keep the plan order.\n")
    return f"""Create {need} ADDITIONAL content slides for a presentation on the topic: "{topic}".
Write in the same language as the topic (Uzbek -> Latin alphabet), natural and correct, simple common words.
Uzbek spelling is CRITICAL: correct apostrophes o' and g' (o'sish, g'oya), correctly spelled capitalized names (Ulug'bek, Gur-Emir, Amir Temur, Temuriylar, Samarqand, Buxoro, Xiva), never Russian transliterations, never lowercase names.
These slides already exist, do NOT repeat or overlap them: {json.dumps(titles, ensure_ascii=False)}
{plan_txt}
Return ONLY valid JSON: {{"slides": [ exactly {need} slide objects ]}}
Every slide object has "layout", "title" (max 7 words), plus:
- "image": 2-4 simple ENGLISH keywords naming the real, specific, photographable subject of THIS slide (a place, building, object, tool or process; for example "solar panels field"). Never abstract words such as concept, success or idea. Omit only if nothing visual fits.
- layout "split":      "points": exactly 3 objects {{"heading": max 5 words, "text": 22-28 words, exactly 2 complete sentences}}
- layout "cards":      "points": exactly 3 objects {{"heading": max 5 words, "text": 20-26 words, exactly 2 complete sentences}}
- layout "two_column": "left": {{"title": max 4 words, "points": [4 strings, each 8-13 words, each one complete sentence ending with a period]}}, "right": same shape
- layout "detail":     "paragraph": 38-50 words, exactly 3 complete sentences explaining the topic of the slide, "side_title": max 3 words, "key_points": [3-4 strings, each max 10 words, each a complete short sentence ending with a period]
- layout "timeline":   "steps": exactly 4 objects {{"step_title": max 4 words, "text": 15-22 words, exactly one complete sentence}} - for processes, stages or step-by-step development
- layout "flow":       "steps": exactly 4 objects {{"step_title": max 5 words, "text": max 12 words, exactly one complete sentence}} - for cause-and-effect chains; at most once
- layout "quote":      "quote": a short key insight, max 25 words, "author": "—"
Use a mix of "split", "detail", "cards", "two_column" and (once at most each) "timeline" and "flow". NEVER use "stats", "table" or "section". Never create divider or transition slides: every slide must give concrete information. Never invent statistics.
- Every text value must consist of COMPLETE sentences that end with a period. Never leave a sentence unfinished, never use an ellipsis (...) and never stop a thought in the middle. Prefer shorter complete sentences over long ones, and respect the word limits.
Inside text values never use double quote characters; use « » instead. Output must be strictly valid JSON.
"""


def _conclusion_prompt(topic: str, titles: list) -> str:
    return f"""Write the CONCLUSION slide for a presentation on the topic: "{topic}".
Write in the same language as the topic (Uzbek -> Latin alphabet), natural and correct, simple common words. Use correct apostrophes (o', g') and correctly spelled capitalized names.
The slides of the presentation are titled: {json.dumps(titles, ensure_ascii=False)}
The conclusion only summarizes the main takeaways of these slides (no new facts).
Return ONLY valid JSON: {{"slides": [ {{"layout": "cards", "title": "the word for 'Conclusion' in that language", "points": [ exactly 3 objects {{"heading": max 5 words, "text": 20-26 words, exactly 2 complete sentences}} ]}} ]}}
Every text value must consist of COMPLETE sentences that end with a period. Inside text values never use double quote characters; use « » instead. Output must be strictly valid JSON.
"""


_BAD_LAYOUTS = ("section", "stats")  # bo'lim ajratuvchi va statistik slaydlar kerak emas
_CONCL_RX = re.compile(r"xulosa|yakun|natija|conclusion|summary|итог|вывод|заключ", re.I)


def _usable(raw) -> list:
    """AI qaytargan slaydlardan faqat yaroqlilarini (section/stats'siz) qoldiradi."""
    return [s for s in (raw or []) if isinstance(s, dict) and s.get("layout") not in _BAD_LAYOUTS]


def _mk_conclusion(c):
    """Xulosani {'title', 'points': [{'heading','text'}, ...]} ko'rinishiga keltiradi (yaroqsiz bo'lsa None)."""
    if not isinstance(c, dict):
        return None
    pts = [p for p in _pts(c.get("points")) if p.get("text")]
    if len(pts) < 2:
        return None
    return {"title": str(c.get("title") or "Xulosa"), "points": pts[:3]}


def _first_text(s: dict) -> str:
    """Slayddagi birinchi to'liq jumlani qaytaradi (zaxira xulosa uchun)."""
    cand = [s.get("paragraph")]
    pts = s.get("points")
    if isinstance(pts, list) and pts and isinstance(pts[0], dict):
        cand.append(pts[0].get("text"))
    for side in ("left", "right"):
        d = s.get(side)
        if isinstance(d, dict) and d.get("points"):
            cand.append(d["points"][0])
    steps = s.get("steps")
    if isinstance(steps, list) and steps and isinstance(steps[0], dict):
        cand.append(steps[0].get("text"))
    cand.append(s.get("quote"))
    for t in cand:
        t = str(t or "").strip()
        if t:
            return _sent(_SENT.split(t)[0], 200)
    return ""


def _synth_conclusion(slides: list) -> dict:
    """Oxirgi zaxira: AI xulosa bermasa, mavjud slaydlardan 3 ta asosiy fikr yig'iladi."""
    body = [s for s in slides if isinstance(s, dict) and s.get("title")]
    pick = [body[int(i * len(body) / 3)] for i in range(3)] if len(body) >= 3 else body
    pts = [{"heading": _head(s.get("title"), 40), "text": _first_text(s)} for s in pick]
    pts = [p for p in pts if p["text"]]
    while len(pts) < 2:
        pts.append({"heading": "Asosiy xulosa", "text": "Mavzu bo'yicha asosiy fikrlar yuqoridagi slaydlarda keltirildi."})
    return {"title": "Xulosa", "points": pts[:3]}


def _call_gemini(topic: str, n: int) -> dict:
    r = n - 4  # asosiy (reja bo'yicha) slaydlar soni; xulosa alohida, kodda oxiriga qo'yiladi
    data = _ask(_prompt(topic, n))
    slides = _usable(data.get("slides"))

    # AI xulosani "slides" oxirida bergan bo'lsa, uni ajratib olamiz (oddiy slayd bo'lib qolmasin)
    concl = _mk_conclusion(data.get("conclusion"))
    if not concl and slides and slides[-1].get("layout") in ("cards", "split") \
            and _CONCL_RX.search(str(slides[-1].get("title") or "")):
        cand = _mk_conclusion({"title": slides[-1].get("title"), "points": slides[-1].get("points")})
        if cand:
            concl = cand
            slides.pop()

    print(f"AI {len(slides)} ta asosiy slayd qaytardi, kerak: {r}")
    slides = slides[:r]  # ortiqchasi kesiladi (xulosa alohida saqlanadi, shuning uchun u yo'qolmaydi)
    plan = [str(x) for x in (data.get("agenda") or []) if str(x).strip()]

    for _ in range(5):  # yetishmasa, qo'shimcha so'raymiz (aniq son kafolati uchun 5 davra)
        need = r - len(slides)
        if need <= 0:
            break
        print(f"Yetishmayapti: {need} ta slayd qo'shimcha so'raladi")
        try:
            extra = _ask(_more_prompt(topic, need, [s.get("title", "") for s in slides], plan))
            new = _usable(extra.get("slides"))[:need]
        except Exception as e:  # noqa: BLE001
            print("Qo'shimcha slaydlar olinmadi:", str(e)[:200])
            break
        slides.extend(new)
    if len(slides) < r:
        print(f"OGOHLANTIRISH: faqat {len(slides)} ta asosiy slayd olindi (kerak: {r}).")

    if not concl:  # xulosa kelmagan bo'lsa, alohida so'raymiz
        try:
            extra = _ask(_conclusion_prompt(topic, [s.get("title", "") for s in slides]))
            first = (_usable(extra.get("slides")) or [{}])[0]
            concl = _mk_conclusion(first)
        except Exception as e:  # noqa: BLE001
            print("Xulosa olinmadi:", str(e)[:200])
    if not concl:
        concl = _synth_conclusion(slides)

    data["slides"] = slides
    data["conclusion"] = concl
    return data


# ----------------------------------------------------------------------------
# YORDAMCHI FUNKSIYALAR
# ----------------------------------------------------------------------------
_SENT = re.compile(r"(?<=[.!?])\s+")

# AI ko'p uchraydigan imlo xatolarini avtomatik tuzatish (PPTX ga xato yozuv boramasligi uchun).
# slide_diversifier.py algoritmidan olingan kuchaytirilgan qoidalar.
_APOS_VARIANTS = r"[‘’ʻʼ`´′ʹ]"
_NAME_RULES = [
    (r"\bUlu[g]h?'?\s?Be[kg]", "Ulug'bek"),
    (r"\bGur(?:i|-e|e)?[\s\-–—]*[EA]mir", "Go'ri-Amir"),
    (r"\bAm[iu]r\s+T[aei]m[iuo]r(?!iy)", "Amir Temur"),
    (r"\bT[aei]m[iuo]r(?:iyy|iy|y|i)lar", "Temuriylar"),
    (r"\bSamar[kq][aeo]n[dt]", "Samarqand"),
    (r"\bBu(?:kh|x|k|h)[aoe]r[aoe]", "Buxoro"),
    (r"\bxiv[ao]\b", "Xiva"), (r"\bregiston\b", "Registon"),
    (r"\bbibi\s?xon[ai]m\b", "Bibi-Xonim"), (r"\bshoh[- ]?i\s?zinda\b", "Shohi Zinda"),
]
_NAME_RULES = [(re.compile(p, re.I), r) for p, r in _NAME_RULES]


def _case_like(orig: str, repl: str) -> str:
    return repl.upper() if len(orig) > 1 and orig.isupper() else repl


def _fix_uz(t: str) -> str:
    if not isinstance(t, str) or not t:
        return t
    s = re.sub(rf"(?<=[A-Za-z]){_APOS_VARIANTS}+(?=[A-Za-z])", "'", t)  # barcha apostrof turlari -> '
    s = re.sub(r"(?<=[A-Za-z])'{2,}(?=[A-Za-z])", "'", s)
    s = re.sub(r"\b([Oo])zbek", r"\1'zbek", s)                           # Ozbek -> O'zbek
    for rx, repl in _NAME_RULES:
        s = rx.sub(lambda m, r=repl: _case_like(m.group(0), r), s)
    s = re.sub(r"[ \t]{2,}", " ", s)
    s = re.sub(r"[ \t]+([,.;:!?])", r"\1", s)
    return s


# Mavzu raqamli/statistik ekanini aniqlaydi (table faqat shunday mavzuda ruxsat etiladi)
_NUMERIC_KEYWORDS = [
    "statistik", "raqam", "foiz", "ko'rsatkich", "aholi", "daromad", "sanoat", "iqtisod", "narx",
    "hajm", "indeks", "dinamika", "o'sish", "eksport", "import", "bozor", "byudjet", "inflyatsiya",
    "moliya", "bank", "investitsiya", "ishlab chiqarish", "mlrd", "mln", "demografiya",
    "soliq", "tahlil", "monitoring", "reyting", "%",
]


def is_numeric_topic(topic: str) -> bool:
    t = _fix_uz(str(topic or "")).lower().replace("'", "")
    if any(k.replace("'", "") in t for k in _NUMERIC_KEYWORDS):
        return True
    return len(re.findall(r"\d+", t)) >= 2


def _end(t: str) -> str:
    return t if t and t[-1] in ".!?»”)\")" else t + "."


def _sent(text, limit=320) -> str:
    """Matnni faqat TO'LIQ jumlalar bilan qisqartiradi (so'z o'rtasida kesmaydi, '...' qo'ymaydi)."""
    t = _fix_uz(re.sub(r"\s+", " ", str(text or "")).replace("…", "").replace("...", "").strip())
    if not t:
        return ""
    if len(t) <= limit:
        return _end(t)
    out = ""
    for p in _SENT.split(t):
        cand = (out + " " + p).strip()
        if len(cand) <= limit or not out:
            out = cand
        else:
            break
    return _end(out)


def _head(text, limit=80) -> str:
    """Sarlavha: oxiridagi tinish belgilarsiz, juda uzun bo'lsa so'z chegarasida qisqartiriladi."""
    t = _fix_uz(re.sub(r"\s+", " ", str(text or "")).replace("…", "").replace("...", "").strip())
    if len(t) > limit:
        t = t[:limit].rsplit(" ", 1)[0]
    return t.rstrip(" .,;:-–—")


def _rgb(h):
    return RGBColor.from_string(h)


def _lines(text, size, width_in, font) -> int:
    cpl = max(1, int(width_in * 72 / (size * CW.get(font, 0.56))))
    total = 0
    for para in str(text).split("\n"):
        cur, ln = 0, 1
        for w in para.split():
            wl = len(w)
            if cur == 0:
                cur = wl
            elif cur + 1 + wl <= cpl:
                cur += 1 + wl
            else:
                ln += 1
                cur = wl
        total += ln
    return total


def _fit(paras, width_in, height_in, mx, mn, font, gap_pt=0) -> int:
    """Matn berilgan joyga sig'adigan eng katta shrift o'lchamini topadi."""
    paras = paras if isinstance(paras, list) else [paras]
    s = mx
    while s > mn:
        need = sum(_lines(p, s, width_in, font) for p in paras) * s * 1.25 / 72 + gap_pt * len(paras) / 72
        if need <= height_in:
            return s
        s -= 1
    return mn


def _grad(fill, c1, c2, angle=45):
    fill.gradient()
    fill.gradient_angle = angle
    fill.gradient_stops[0].color.rgb = _rgb(c1)
    fill.gradient_stops[1].color.rgb = _rgb(c2)


def _alpha(shape, opacity):
    sf = shape._element.spPr.find(qn("a:solidFill"))
    if sf is None:
        return
    clr = sf[0]
    for old in clr.findall(qn("a:alpha")):
        clr.remove(old)
    el = etree.SubElement(clr, qn("a:alpha"))
    el.set("val", str(int(opacity * 100000)))


def _box(slide, kind, x, y, w, h, fill=None, line=None, radius=None, grad=None, alpha=None, line_w=1.0):
    s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    if grad:
        _grad(s.fill, *grad)
    elif fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = _rgb(fill)
        if alpha is not None:
            _alpha(s, alpha)
    if line:
        s.line.color.rgb = _rgb(line)
        s.line.width = Pt(line_w)
    else:
        s.line.fill.background()
    if radius is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    return s


_XML_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _xml_ok(t) -> str:
    return _XML_BAD.sub("", str(t))


def _text(slide, x, y, w, h, content, size=18, color="000000", font=BODY, bold=False, italic=False,
          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, space_after=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    items = content if isinstance(content, list) else [content]
    for i, t in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if space_after:
            p.space_after = Pt(space_after)
        r = p.add_run()
        r.text = _xml_ok(t)
        f = r.font
        f.name, f.size, f.bold, f.italic = font, Pt(size), bold, italic
        f.color.rgb = _rgb(color)
    return tb


def _ftext(slide, x, y, w, h, content, mx, mn, color, font=BODY, bold=False, italic=False,
           align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, gap=0):
    """Matn qutiga sig'guncha shrift o'lchamini avtomatik tanlaydi."""
    size = _fit(content, w, h, mx, mn, font, gap)
    return _text(slide, x, y, w, h, content, size=size, color=color, font=font, bold=bold,
                 italic=italic, align=align, anchor=anchor, space_after=gap or None)


def _badge(slide, th, x, y, d, label, size=18, rounded=False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.OVAL
    _box(slide, kind, x, y, d, d, grad=(th["accent"], th["accent2"], 45), radius=0.28 if rounded else None)
    _text(slide, x, y, d, d, label, size=size, color="FFFFFF", font=BODY, bold=True,
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _dots(slide, th, x, y, n=3, d=0.1, gap=0.16):
    """Kichik dekorativ nuqtalar qatori (tarkib slaydlarining yon chetida)."""
    for i in range(n):
        _box(slide, MSO_SHAPE.OVAL, x + i * gap, y, d, d, fill=th["accent"], alpha=0.45 - i * 0.12)


# ----------------------------------------------------------------------------
# MAVZUGA DOIR RASMLAR (kalit talab qilinmaydi)
#   Manbalar (tartib bilan): Wikipedia -> Wikimedia Commons -> Openverse.
#   Internet bo'lmasa yoki rasm topilmasa, hech narsa buzilmaydi (dekorativ dizayn qoladi).
#   Har bir taqdimotda 3-6 ta rasm: reja slaydi + split/detail/flow slaydlari.
# ----------------------------------------------------------------------------
_UA = {"User-Agent": os.getenv("IMG_USER_AGENT", "SlideBot/1.0 (educational presentation generator; Telegram bot)")}
_net = {"fails": 0, "until": 0.0}  # tarmoq ketma-ket ishlamasa, rasm qidirish 2 daqiqaga o'chiriladi
_BAD_URL = re.compile(r"flag|map[_\-. ]|[_\-. ]map|coat[_\- ]of|logo|icon|locator|symbol|signature|seal[_\-. ]",
                      re.I)


_TRUSTED = (".wikipedia.org", ".wikimedia.org", ".openverse.org")  # ishonchli xostlar
_MAX_BYTES = 8 * 1024 * 1024


def _safe_url(u: str) -> bool:
    """SSRF himoyasi: faqat https, standart port, ichki/maxsus IP manzillarsiz."""
    try:
        p = urllib.parse.urlsplit(str(u or ""))
        host = (p.hostname or "").lower()
        if p.scheme != "https" or not host or p.username or p.password or p.port not in (None, 443):
            return False
        if host.endswith(_TRUSTED):
            return True
        for info in socket.getaddrinfo(host, 443, proto=socket.IPPROTO_TCP):
            ip = ipaddress.ip_address(info[4][0])
            if not ip.is_global or ip.is_multicast:
                return False
        return True
    except (ValueError, OSError):
        return False


class _SafeRedirect(urllib.request.HTTPRedirectHandler):
    """Yo'naltirishlar ham tekshiriladi (ichki tarmoqqa / file: ga o'tib ketmasin)."""
    max_redirections = 3

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not _safe_url(newurl):
            raise urllib.error.URLError("xavfsiz bo'lmagan yo'naltirish")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


_opener = urllib.request.OpenerDirector()  # faqat HTTPS: file:, ftp:, data: sxemalari yo'q
for _h in (urllib.request.ProxyHandler(), urllib.request.HTTPSHandler(), _SafeRedirect(),
           urllib.request.HTTPErrorProcessor(), urllib.request.UnknownHandler()):
    _opener.add_handler(_h)


def _http_get(url: str, timeout: int = 12) -> bytes | None:
    import time
    if time.time() < _net["until"] or not _safe_url(url):
        return None
    for attempt in (1, 2):
        try:
            req = urllib.request.Request(url, headers=_UA)
            with _opener.open(req, timeout=timeout) as r:
                buf, deadline = bytearray(), time.time() + timeout * 2  # umumiy vaqt cheklovi
                while True:
                    chunk = r.read(65536)
                    if not chunk:
                        break
                    buf += chunk
                    if len(buf) > _MAX_BYTES or time.time() > deadline:
                        return None
            _net["fails"] = 0
            return bytes(buf)
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503, 504) and attempt == 1:
                time.sleep(1.5)
                continue
            return None  # 4xx: manzil yaroqsiz, tarmoq esa ishlayapti
        except Exception:  # noqa: BLE001
            _net["fails"] += 1
            if _net["fails"] >= 6:
                _net["until"] = time.time() + 120
            return None
    return None


def _json_get(url: str) -> dict:
    raw = _http_get(url, timeout=10)
    if not raw:
        return {}
    try:
        d = json.loads(raw)
        return d if isinstance(d, dict) else {}
    except ValueError:
        return {}


def _good_url(u: str) -> bool:
    low = urllib.parse.unquote(str(u or "")).lower()
    return low.startswith("http") and not _BAD_URL.search(low.rsplit("/", 1)[-1]) \
        and low.rsplit(".", 1)[-1].split("?")[0] in ("jpg", "jpeg", "png", "webp")


def _src_wikipedia(q: str) -> list:
    """Wikipedia maqolalarining bosh rasmlari (eng mavzuga mos va sifatli)."""
    url = ("https://en.wikipedia.org/w/api.php?action=query&format=json&generator=search&gsrlimit=6"
           "&prop=pageimages&piprop=thumbnail&pithumbsize=1200&pilimit=6&gsrsearch=" + urllib.parse.quote(q))
    pages = (_json_get(url).get("query") or {}).get("pages") or {}
    items = sorted(pages.values(), key=lambda p: p.get("index", 99))
    return [p["thumbnail"]["source"] for p in items
            if isinstance(p.get("thumbnail"), dict) and _good_url(p["thumbnail"].get("source"))]


def _src_commons(q: str) -> list:
    """Wikimedia Commons: fayl qidiruvi (faqat rastrli rasmlar)."""
    url = ("https://commons.wikimedia.org/w/api.php?action=query&format=json&generator=search&gsrnamespace=6"
           "&gsrlimit=8&prop=imageinfo&iiprop=url|mime|size&iiurlwidth=1200&gsrsearch="
           + urllib.parse.quote(q + " filetype:bitmap"))
    pages = (_json_get(url).get("query") or {}).get("pages") or {}
    out = []
    for p in sorted(pages.values(), key=lambda p: p.get("index", 99)):
        info = (p.get("imageinfo") or [{}])[0]
        if info.get("mime") not in ("image/jpeg", "image/png") or (info.get("width") or 0) < 800:
            continue
        u = info.get("thumburl") or info.get("url")
        if _good_url(u):
            out.append(u)
    return out


def _src_openverse(q: str) -> list:
    url = ("https://api.openverse.org/v1/images/?q=" + urllib.parse.quote(q)
           + "&license_type=commercial&page_size=6&mature=false")
    out = []
    for r in (_json_get(url).get("results") or []):
        for u in (r.get("url"), r.get("thumbnail")):
            if _good_url(u):
                out.append(u)
                break
    return out


_SOURCES = (_src_wikipedia, _src_commons, _src_openverse)


def _prep_image(raw: bytes | None) -> bytes | None:
    """Rasmni tekshiradi (juda kichik / g'alati nisbatli bo'lsa rad etadi) va yengil JPEG ga o'tkazadi."""
    if not raw or len(raw) < 12_000:
        return None
    try:
        from PIL import Image
        Image.MAX_IMAGE_PIXELS = 30_000_000
        im = Image.open(io.BytesIO(raw))
        w, h = im.size
        if w * h > 25_000_000:  # yuklashdan OLDIN tekshiramiz (xotira to'lib ketmasin)
            return None
        im.load()
        if w < 500 or h < 330 or not (0.35 <= w / h <= 3.2):
            return None
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[-1])
            im = bg
        else:
            im = im.convert("RGB")
        if max(im.size) > 1500:
            im.thumbnail((1500, 1500))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=86, optimize=True)
        return out.getvalue()
    except Exception:  # noqa: BLE001
        return None


def _search_image(q: str, used: set, lock) -> bytes | None:
    """Bitta so'rov bo'yicha manbalarni ketma-ket sinaydi; bu taqdimotda ishlatilmagan birinchi yaroqli rasmni qaytaradi."""
    import hashlib
    for src in _SOURCES:
        try:
            urls = src(q)
        except Exception:  # noqa: BLE001
            urls = []
        for u in urls:
            with lock:
                if u in used:
                    continue
            img = _prep_image(_http_get(u))
            if not img:
                continue
            h = hashlib.md5(img).hexdigest()
            with lock:
                if u in used or h in used:
                    continue
                used.update((u, h))
            return img
    return None


def _query_variants(slide_q, topic_q, topic) -> list:
    """Qidiruv so'rovlari: slaydniki -> qisqartirilgani -> butun mavzuniki (rasm tushib qolmasligi uchun)."""
    out: list = []

    def add(q, ascii_only=True):
        pat = r"[^A-Za-z0-9 ]" if ascii_only else r"[^\w\s]"
        q = re.sub(r"\s+", " ", re.sub(pat, " ", str(q or ""))).strip()
        if len(q) >= 3 and q.lower() not in [x.lower() for x in out]:
            out.append(q)

    add(slide_q)
    words = str(slide_q or "").split()
    if len(words) > 2:
        add(" ".join(words[:2]))
    add(topic_q)
    add(_fix_uz(topic), ascii_only=False)
    return out


def _find_image(queries: list, used: set, lock) -> bytes | None:
    for q in queries:
        img = _search_image(q, used, lock)
        if img:
            return img
    return None


_IMG_LAYOUTS = ("split", "detail", "flow")  # rasm chiqaradigan maketlar


def _image_slots(content: list, need: int) -> list:
    """Rasm joylanadigan kontent slaydlari indekslari (oxirgi - xulosa - hisobga olinmaydi).
    Yetarli bo'lmasa, 'cards' slaydlari 'split' ga o'tkaziladi (ikkalasi ham 'points' tuzilmasida)."""
    body = content[:-1]
    cand = [i for i, c in enumerate(body) if c["layout"] in _IMG_LAYOUTS]
    if len(cand) < need:
        for i, c in enumerate(body):
            if len(cand) >= need:
                break
            if i not in cand and c["layout"] == "cards" and len(c.get("points") or []) >= 2:
                c["layout"] = "split"
                cand.append(i)
        cand.sort()
    return cand


def _spread(cand: list, k: int) -> list:
    """nomzodlardan k tasini taqdimot bo'ylab bir tekis tanlaydi."""
    if k <= 0:
        return []
    if k >= len(cand):
        return list(cand)
    step = len(cand) / k
    return [cand[int(step * i + step / 2)] for i in range(k)]


def _fetch_images(topic: str, data: dict, content: list, n: int) -> dict:
    """{'agenda': bayt, slayd_indeksi: bayt, ...} - jami 3 dan 6 gacha rasm (internet bo'lsa)."""
    import threading
    from concurrent.futures import ThreadPoolExecutor
    want = max(3, min(6, (n + 1) // 3))  # 10 -> 3, 15 -> 5, 20 -> 6
    use_agenda = n <= 10  # reja slaydida rasm faqat bitta ustunli (5 bandli) variantda bor
    need = want - 1 if use_agenda else want
    cand = _image_slots(content, need)
    picks = _spread(cand, need)
    topic_q = str(data.get("topic_image") or "").strip()
    used: set = set()
    lock = threading.Lock()

    def job(key, s):
        qs = _query_variants((s or {}).get("image"), topic_q, topic)
        return key, _find_image(qs, used, lock)

    tasks = ([("agenda", None)] if use_agenda else []) + [(i, content[i]) for i in picks]
    got: dict = {}
    with ThreadPoolExecutor(max_workers=3) as ex:
        for key, img in ex.map(lambda t: job(*t), tasks):
            if img:
                got[key] = img
    if len(got) < 3:  # kamida 3 ta bo'lishi uchun qolgan nomzod slaydlarni ham sinaymiz
        for i in cand:
            if len(got) >= 3:
                break
            if i in got or i in picks:
                continue
            _, img = job(i, content[i])
            if img:
                got[i] = img
    print(f"Rasmlar: {len(got)} ta (kerak: {want} gacha)")
    return got


def _place_image(slide, img: bytes, x, y, w, h, th):
    """Rasmni to'rtburchakka 'cover' usulida qirqib joylaydi: yumaloq burchak + ofsetli aksent ramka."""
    if not img:
        return None
    frame = _box(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.09, y + 0.09, w, h,
                 fill=th["accent"], alpha=0.40, radius=0.09)
    try:
        pic = slide.shapes.add_picture(io.BytesIO(img), Inches(x), Inches(y), Inches(w), Inches(h))
    except Exception:  # noqa: BLE001
        frame._element.getparent().remove(frame._element)
        return None
    try:
        iw, ih = pic.image.size
        src, target = iw / ih, w / h
        if src > target:
            f = (1 - target / src) / 2
            pic.crop_left, pic.crop_right = f, f
        elif src < target:
            f = (1 - src / target) / 2
            pic.crop_top, pic.crop_bottom = f, f
    except Exception:  # noqa: BLE001
        pass
    try:  # yumaloq burchaklar
        pic.auto_shape_type = MSO_SHAPE.ROUNDED_RECTANGLE
        geom = pic._element.spPr.find(qn("a:prstGeom"))
        av = geom.find(qn("a:avLst"))
        if av is None:
            av = etree.SubElement(geom, qn("a:avLst"))
        for g in list(av):
            av.remove(g)
        gd = etree.SubElement(av, qn("a:gd"))
        gd.set("name", "adj")
        gd.set("fmla", "val 9000")
    except Exception:  # noqa: BLE001
        pass
    pic.line.color.rgb = _rgb(th["accent2"])
    pic.line.width = Pt(2)
    return pic


def _new_slide(prs, bg):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.background.fill.solid()
    sl.background.fill.fore_color.rgb = _rgb(bg)
    return sl


def _dark_slide(prs, th):
    sl = _new_slide(prs, th["dark"])
    f = sl.background.fill
    _grad(f, th["dark"], th["dark2"], 135)
    return sl


def _content_base(prs, th, title, idx, total, name):
    sl = _new_slide(prs, th["light"])
    _box(sl, MSO_SHAPE.OVAL, 10.6, -2.9, 5.8, 5.8, fill=th["accent"], alpha=0.10)
    _box(sl, MSO_SHAPE.OVAL, 12.05, 0.55, 0.42, 0.42, fill=th["accent2"], alpha=0.55)
    _dots(sl, th, 12.35, 6.4)
    _box(sl, MSO_SHAPE.RECTANGLE, 0, 1.02, 0.14, 5.5, fill=th["accent"], alpha=0.85)  # yon aksent chizig'i
    t = _head(title, 80)
    size = _fit([t], 9.6, 0.95, 34, 22, th["head"])
    _text(sl, 0.8, 0.45, 9.6, 0.95, t, size=size, color=th["text"], font=th["head"], bold=th["hb"],
          anchor=MSO_ANCHOR.MIDDLE)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 1.5, 1.2, 0.09, fill=th["accent"], radius=0.5)
    _text(sl, 0.8, 6.93, 9, 0.3, _head(name, 70), size=11, color=th["muted"])
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 11.0, 6.86, 1.55, 0.4, fill=th["accent"], alpha=0.14, radius=0.5)
    _text(sl, 11.0, 6.86, 1.55, 0.4, f"{idx} / {total}", size=11, color=th["text"], bold=True,
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    _box(sl, MSO_SHAPE.RECTANGLE, 0, 7.36, W, 0.14, fill=th["line"])
    _box(sl, MSO_SHAPE.RECTANGLE, 0, 7.36, W * idx / total, 0.14, grad=(th["accent"], th["accent2"], 0))
    return sl


# ----------------------------------------------------------------------------
# SLAYD TURLARI
# ----------------------------------------------------------------------------
def _title_slide(prs, th, title, subtitle, author):
    sl = _dark_slide(prs, th)
    _box(sl, MSO_SHAPE.OVAL, 8.7, -2.5, 7.4, 7.4, fill=th["accent"], alpha=0.20)
    _box(sl, MSO_SHAPE.OVAL, -1.9, 4.2, 4.9, 4.9, line=th["accent2"], line_w=2.25)
    _box(sl, MSO_SHAPE.OVAL, 10.9, 0.55, 1.6, 1.6, fill=th["accent2"], alpha=0.85)
    _box(sl, MSO_SHAPE.OVAL, 2.1, 1.25, 0.26, 0.26, fill=th["accent2"])
    _box(sl, MSO_SHAPE.OVAL, 11.4, 4.2, 0.18, 0.18, fill=th["accent"])
    _dots(sl, th, 1.0, 1.0, n=4)

    if author:  # o'ng pastki burchak: taqdimotni tayyorlagan foydalanuvchi
        label = f"Tayyorladi: {author}"
        pw = min(7.4, 0.6 + len(label) * 0.108)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, W - 0.55 - pw, H - 0.5 - 0.52, pw, 0.52, fill="FFFFFF", alpha=0.14,
             line=th["accent2"], radius=0.5)
        _text(sl, W - 0.55 - pw, H - 0.5 - 0.52, pw, 0.52, label, size=14, color="FFFFFF", font=BODY,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    t = _head(title, 120)
    size = _fit([t], 10.4, 2.4, 56, 30, th["head"])
    _text(sl, 1.45, 2.0, 10.43, 2.6, t, size=size, color="FFFFFF", font=th["head"], bold=th["hb"],
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, (W - 1.7) / 2, 4.85, 1.7, 0.09, fill=th["accent2"], radius=0.5)
    sub = _head(subtitle, 150)
    if sub:
        _ftext(sl, 2.0, 5.15, 9.33, 1.0, sub, 22, 14, "CBD5E1", font=SERIF, italic=True,
               align=PP_ALIGN.CENTER)


def _agenda_slide(prs, th, title, items, idx, total, name, img=None):
    sl = _content_base(prs, th, title, idx, total, name)
    k = len(items)
    if k <= 5:  # 10 talik taqdimot: bitta ustun
        rowh = 0.9
        for i, it in enumerate(items):
            y = 2.0 + i * rowh
            _badge(sl, th, 0.8, y + 0.13, 0.62, str(i + 1), size=18)
            _ftext(sl, 1.75, y, 6.6, rowh - 0.06, _head(it, 60), 24, 16, th["text"], font=th["head"],
                   bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
            if i < k - 1:
                _box(sl, MSO_SHAPE.RECTANGLE, 1.75, y + rowh - 0.03, 6.6, 0.015, fill=th["line"])
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 8.9, 1.95, 3.63, 4.75, grad=(th["dark"], th["dark2"], 60), radius=0.05)
        if img:  # dekorativ doiralar o'rniga mavzuga doir rasm
            _place_image(sl, img, 9.18, 2.5, 3.07, 3.65, th)
        else:
            _box(sl, MSO_SHAPE.OVAL, 9.5, 3.0, 2.4, 2.4, fill=th["accent"], alpha=0.35)
            _box(sl, MSO_SHAPE.OVAL, 10.7, 2.3, 0.7, 0.7, fill=th["accent2"], alpha=0.9)
            _box(sl, MSO_SHAPE.OVAL, 9.2, 5.3, 1.1, 1.1, line=th["accent2"], line_w=2)
    else:  # 15-20 talik: ikki ustun, jami 8 ta
        per = math.ceil(k / 2)
        rowh = min(1.15, 4.75 / per)
        for i, it in enumerate(items):
            c, r = divmod(i, per)
            x = 0.8 + c * 6.0
            y = 2.0 + r * rowh
            _badge(sl, th, x, y + (rowh - 0.62) / 2 - 0.03, 0.62, str(i + 1), size=18)
            _ftext(sl, x + 0.9, y, 4.75, rowh - 0.08, _head(it, 60), 21, 14, th["text"], font=th["head"],
                   bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)


def _split_slide(prs, th, s, idx, total, name, num, img=None):
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    pts = s["points"][:4]
    n = len(pts)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 1.95, 3.5, 4.75, grad=(th["dark"], th["dark2"], 60), radius=0.05)
    if img:  # panel yuqorisida mavzuga doir rasm
        _place_image(sl, img, 1.08, 2.23, 2.94, 1.95, th)
        _box(sl, MSO_SHAPE.OVAL, 2.95, 5.5, 1.05, 1.05, fill=th["accent"], alpha=0.30)
        _text(sl, 0.8, 4.28, 3.5, 1.15, f"{num:02d}", size=62, color=th["accent2"], font=BODY,
              bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2.15, 5.42, 0.8, 0.07, fill=th["accent"], radius=0.5)
        _ftext(sl, 1.2, 5.6, 2.7, 1.0, _head(name, 70), 16, 11, "E2E8F0", align=PP_ALIGN.CENTER)
    else:
        _box(sl, MSO_SHAPE.OVAL, 3.0, 5.35, 1.15, 1.15, fill=th["accent"], alpha=0.30)
        _text(sl, 0.8, 2.35, 3.5, 1.5, f"{num:02d}", size=80, color=th["accent2"], font=BODY,
              bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2.15, 4.05, 0.8, 0.07, fill=th["accent"], radius=0.5)
        _ftext(sl, 1.2, 4.35, 2.7, 1.9, _head(name, 70), 17, 12, "E2E8F0", align=PP_ALIGN.CENTER)
    rowh = 4.75 / n
    for j, p in enumerate(pts):
        y = 1.95 + j * rowh
        _badge(sl, th, 4.8, y + 0.1, 0.56, str(j + 1), size=16)
        _ftext(sl, 5.6, y + 0.02, 6.93, 0.42, _head(p["heading"], 60), 21, 15, th["text"], font=th["head"],
               bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        _ftext(sl, 5.6, y + 0.48, 6.93, rowh - 0.6, _sent(p["text"]), 16, 12, th["muted"],
               align=PP_ALIGN.JUSTIFY)
        if j < n - 1:
            _box(sl, MSO_SHAPE.RECTANGLE, 5.6, y + rowh - 0.03, 6.93, 0.015, fill=th["line"])


def _cards_slide(prs, th, s, idx, total, name):
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    pts = s["points"][:4]
    n = len(pts)
    gap = 0.35
    cw = (11.73 - gap * (n - 1)) / n
    for j, p in enumerate(pts):
        x = 0.8 + j * (cw + gap)
        y = 1.95
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, 4.75, fill=th["card"], line=th["line"], radius=0.05)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, 0.16,
             fill=th["accent"] if j % 2 == 0 else th["accent2"], radius=0.5)  # ustma-ust rangli yon band
        _badge(sl, th, x + 0.35, y + 0.4, 0.72, str(j + 1), size=22, rounded=True)
        _ftext(sl, x + 0.35, y + 1.35, cw - 0.7, 1.0, _head(p["heading"], 60), 22 if n <= 3 else 19, 15,
               th["text"], font=th["head"], bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.35, y + 2.45, 0.6, 0.06, fill=th["accent"], radius=0.5)
        _ftext(sl, x + 0.35, y + 2.65, cw - 0.7, 1.9, _sent(p["text"]), 16, 11, th["muted"],
               align=PP_ALIGN.JUSTIFY)


def _two_col_slide(prs, th, s, idx, total, name):
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    for k, side in enumerate(("left", "right")):
        d = s[side]
        x = 0.8 + k * 6.03
        dark = k == 1
        if dark:
            _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.95, 5.7, 4.75, grad=(th["dark"], th["dark2"], 60), radius=0.04)
        else:
            _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.95, 5.7, 4.75, fill=th["card"], line=th["line"], radius=0.04)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.45, 2.4, 0.8, 0.07, fill=th["accent2"] if dark else th["accent"], radius=0.5)
        _ftext(sl, x + 0.45, 2.6, 4.8, 0.7, _head(d["title"], 40), 26, 18,
               th["accent2"] if dark else th["text"], font=th["head"], bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        pts = ["•  " + _sent(p, 170) for p in d["points"][:4]]
        _ftext(sl, x + 0.45, 3.5, 4.8, 3.0, pts, 18, 12, "F1F5F9" if dark else th["text"], gap=10)


def _detail_slide(prs, th, s, idx, total, name, img=None):
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 1.95, 7.5, 4.75, fill=th["card"], line=th["line"], radius=0.04)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 1.3, 2.4, 0.8, 0.07, fill=th["accent"], radius=0.5)
    _ftext(sl, 1.3, 2.75, 6.5, 3.75, _sent(s.get("paragraph"), 480), 21, 13, th["text"],
           align=PP_ALIGN.JUSTIFY)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 8.6, 1.95, 3.93, 4.75, grad=(th["dark"], th["dark2"], 60), radius=0.05)
    if img:  # o'ng panel yuqorisida rasm, ostida sarlavha va nuqtalar
        _place_image(sl, img, 8.88, 2.23, 3.37, 1.8, th)
        _ftext(sl, 9.0, 4.15, 3.2, 0.6, _head(s.get("side_title") or "", 30), 22, 15, th["accent2"],
               font=th["head"], bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        pts = ["•  " + _sent(p, 110) for p in s["key_points"][:3]]
        _ftext(sl, 9.0, 4.8, 3.2, 1.8, pts, 16, 11, "FFFFFF", gap=8)
    else:
        _box(sl, MSO_SHAPE.OVAL, 11.05, 5.3, 1.2, 1.2, fill=th["accent"], alpha=0.30)
        _ftext(sl, 9.0, 2.35, 3.2, 0.7, _head(s.get("side_title") or "", 30), 24, 16, th["accent2"],
               font=th["head"], bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        pts = ["•  " + _sent(p, 120) for p in s["key_points"][:4]]
        _ftext(sl, 9.0, 3.25, 3.2, 3.3, pts, 17, 12, "FFFFFF", gap=10)


def _timeline_slide(prs, th, s, idx, total, name):
    """4 qadamli gorizontal jarayon: doiralar + ulovchi chiziq + qadam sarlavhalari."""
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    steps = s["steps"][:4]
    n = len(steps)
    cy = 3.15            # doiralar markazi (y)
    d = 0.95             # doira diametri
    x0, x1 = 1.5, 11.83  # birinchi va oxirgi doira markazlari
    step = (x1 - x0) / (n - 1) if n > 1 else 0
    # ulovchi chiziq
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x0, cy - 0.045, x1 - x0, 0.09,
         fill=th["line"], radius=0.5)
    for j, st in enumerate(steps):
        cx = x0 + j * step
        # qadam doirasi
        _box(sl, MSO_SHAPE.OVAL, cx - d / 2, cy - d / 2, d, d, grad=(th["accent"], th["accent2"], 45))
        _box(sl, MSO_SHAPE.OVAL, cx - d / 2 - 0.14, cy - d / 2 - 0.14, d + 0.28, d + 0.28,
             fill=th["accent"], alpha=0.15)
        _text(sl, cx - d / 2, cy - d / 2, d, d, str(j + 1), size=26, color="FFFFFF", font=BODY,
              bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # tepada: qadam sarlavhasi
        _ftext(sl, cx - 1.35, cy - d / 2 - 1.15, 2.7, 0.9, _head(st.get("step_title"), 40), 18, 13,
               th["text"], font=th["head"], bold=th["hb"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        # pastda: izoh matni
        _ftext(sl, cx - 1.35, cy + d / 2 + 0.28, 2.7, 1.55, _sent(st.get("text"), 150), 14, 11,
               th["muted"], align=PP_ALIGN.CENTER)


def _flow_slide(prs, th, s, idx, total, name, img=None):
    """Sabab -> oqibat zanjiri: vertikal qutilar va ular orasida pastga yo'nalgan strelkalar."""
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    steps = s["steps"][:4]
    n = len(steps)
    # o'ng tomonda dekorativ panel
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 9.75, 1.95, 2.78, 4.75, grad=(th["dark"], th["dark2"], 60), radius=0.05)
    if img:  # panelda mavzuga doir rasm
        _place_image(sl, img, 10.0, 2.55, 2.28, 3.55, th)
    else:
        _box(sl, MSO_SHAPE.OVAL, 10.5, 3.1, 1.9, 1.9, fill=th["accent"], alpha=0.30)
        _box(sl, MSO_SHAPE.OVAL, 10.15, 5.1, 0.9, 0.9, line=th["accent2"], line_w=2)
        _dots(sl, th, 10.05, 2.4, n=3)
        _text(sl, 9.75, 3.55, 2.78, 1.0, "\u21C9", size=60, color=th["accent2"], font=BODY,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # chap tomonda zanjir qutilari
    x0, tw = 0.8, 8.6
    bh, gap = 0.92, 0.34
    y = 1.95 + (4.75 - (n * bh + (n - 1) * gap)) / 2
    for j, st in enumerate(steps):
        dark = j % 2 == 1
        if dark:
            _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x0, y, tw, bh, grad=(th["dark"], th["dark2"], 0), radius=0.14)
            tcol, bcol = th["accent2"], "E2E8F0"
        else:
            _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x0, y, tw, bh, fill=th["card"], line=th["line"], radius=0.14)
            tcol, bcol = th["text"], th["muted"]
        _badge(sl, th, x0 + 0.22, y + (bh - 0.52) / 2, 0.52, str(j + 1), size=15)
        _ftext(sl, x0 + 0.95, y, 2.6, bh, _head(st.get("step_title"), 45), 17, 12, tcol,
               font=th["head"], bold=th["hb"], anchor=MSO_ANCHOR.MIDDLE)
        _ftext(sl, x0 + 3.7, y, tw - 3.9, bh, _sent(st.get("text"), 110), 14, 11, bcol,
               anchor=MSO_ANCHOR.MIDDLE)
        if j < n - 1:
            _box(sl, MSO_SHAPE.DOWN_ARROW, x0 + 0.32, y + bh + 0.04, 0.32, gap - 0.08,
                 fill=th["accent"], alpha=0.85)
        y += bh + gap


def _table_slide(prs, th, s, idx, total, name):
    """Statistika / taqqoslash jadvali: to'q rangli sarlavha qatori va zebrali qatorlar."""
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    cols = [_head(c, 30) for c in s["columns"]]
    rows = [[str(c) for c in r] for r in s["rows"]]
    ncol, nrow = len(cols), len(rows)
    x0, y0, tw = 0.8, 1.95, 11.73
    cw = tw / ncol
    hh = 0.6
    rh = min(0.8, (4.6 - hh) / max(1, nrow))
    # sarlavha qatori
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x0, y0, tw, hh, grad=(th["dark"], th["dark2"], 0), radius=0.12)
    for j, c in enumerate(cols):
        _text(sl, x0 + j * cw + 0.2, y0, cw - 0.4, hh, c, size=16, color="FFFFFF", font=BODY,
              bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # ma'lumot qatorlari (zebra: har ikkinchi qator och aksent fon bilan)
    for i, r in enumerate(rows):
        y = y0 + hh + i * rh
        if i % 2 == 1:
            _box(sl, MSO_SHAPE.RECTANGLE, x0, y, tw, rh, fill=th["accent"], alpha=0.08)
        _box(sl, MSO_SHAPE.RECTANGLE, x0, y + rh - 0.012, tw, 0.012, fill=th["line"])
        for j in range(ncol):
            cell = r[j] if j < len(r) else ""
            bold = j == 0  # birinchi ustun - qalin (mamlakat/yonalish nomi)
            col = th["text"] if j == 0 else th["muted"]
            _ftext(sl, x0 + j * cw + 0.2, y, cw - 0.4, rh, _head(cell, 45), 15, 10, col,
                   bold=bold, align=PP_ALIGN.CENTER if j else PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def _stats_slide(prs, th, s, idx, total, name):
    sl = _content_base(prs, th, s.get("title"), idx, total, name)
    st = s["stats"][:3]
    n = len(st)
    gap = 0.35
    bw = (11.73 - gap * (n - 1)) / n
    for j, it in enumerate(st):
        x = 0.8 + j * (bw + gap)
        _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.95, bw, 2.7, fill=th["card"], line=th["line"], radius=0.05)
        _ftext(sl, x + 0.2, 2.2, bw - 0.4, 1.2, _head(it["value"], 12), 46, 28, th["accent"],
               font=th["head"], bold=th["hb"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        _ftext(sl, x + 0.3, 3.5, bw - 0.6, 1.0, _head(it["label"], 60), 16, 12, th["text"], align=PP_ALIGN.CENTER)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.8, 4.95, 11.73, 1.75, grad=(th["dark"], th["dark2"], 0), radius=0.08)
    _ftext(sl, 1.3, 4.95, 10.7, 1.75, _sent(s.get("takeaway"), 200), 22, 14, "FFFFFF", anchor=MSO_ANCHOR.MIDDLE)


def _quote_slide(prs, th, s, idx, total, name):
    sl = _dark_slide(prs, th)
    _box(sl, MSO_SHAPE.OVAL, -1.6, -1.6, 4.8, 4.8, fill=th["accent"], alpha=0.20)
    _box(sl, MSO_SHAPE.OVAL, 11.0, 5.0, 3.2, 3.2, fill=th["accent2"], alpha=0.18)
    _text(sl, 1.3, 0.8, 2.5, 2.2, "\u201C", size=150, color=th["accent2"], font=SERIF, bold=True)
    _ftext(sl, 1.7, 2.45, 9.9, 3.1, _sent(s.get("quote"), 220), 34, 20, "FFFFFF", font=SERIF, italic=True,
           anchor=MSO_ANCHOR.MIDDLE)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 1.7, 5.8, 1.3, 0.08, fill=th["accent2"], radius=0.5)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 11.0, 6.86, 1.55, 0.4, fill="FFFFFF", alpha=0.14, radius=0.5)
    _text(sl, 11.0, 6.86, 1.55, 0.4, f"{idx} / {total}", size=11, color="FFFFFF", bold=True,
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _thanks_slide(prs, th):
    sl = _dark_slide(prs, th)
    _box(sl, MSO_SHAPE.OVAL, 3.8, 0.4, 5.8, 5.8, fill=th["accent"], alpha=0.20)
    _box(sl, MSO_SHAPE.OVAL, 10.9, 0.5, 1.5, 1.5, fill=th["accent2"], alpha=0.85)
    _box(sl, MSO_SHAPE.OVAL, 0.9, 5.2, 1.0, 1.0, fill=th["accent2"], alpha=0.85)
    _box(sl, MSO_SHAPE.OVAL, -1.2, -1.2, 3.6, 3.6, line=th["accent2"], line_w=2.25)
    _dots(sl, th, 11.2, 1.0, n=4)
    txt = "E'TIBORINGIZ UCHUN RAHMAT!"
    size = _fit([txt], 10.6, 3.0, 64, 36, th["head"])
    _text(sl, 1.35, 1.9, 10.63, 3.0, txt, size=size, color="FFFFFF", font=th["head"], bold=th["hb"],
          align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    _box(sl, MSO_SHAPE.ROUNDED_RECTANGLE, (W - 1.7) / 2, 5.1, 1.7, 0.09, fill=th["accent2"], radius=0.5)


def _pts(raw):
    out = []
    for p in raw or []:
        if isinstance(p, dict):
            h, t = p.get("heading") or p.get("title") or "", p.get("text") or ""
        else:
            h, t = "", str(p)
        if h or t:
            out.append({"heading": str(h) or str(t)[:30], "text": str(t) if h else ""})
    return out


def _normalize(s):
    s = dict(s) if isinstance(s, dict) else {}
    s.setdefault("image", "")
    lay = s.get("layout")
    if lay in ("split", "cards"):
        s["points"] = _pts(s.get("points"))
        if len(s["points"]) < 2:
            lay = None
    elif lay == "two_column":
        for side in ("left", "right"):
            d = s.get(side) if isinstance(s.get(side), dict) else {}
            d["points"] = [str(x) for x in d.get("points", []) if x]
            d.setdefault("title", "")
            s[side] = d
        if not (s["left"]["points"] and s["right"]["points"]):
            lay = None
    elif lay == "detail":
        s["key_points"] = [str(x) for x in s.get("key_points", []) if x]
        if not s.get("paragraph") or not s["key_points"]:
            lay = None
    elif lay == "timeline":
        s["steps"] = [x for x in (s.get("steps") or [])
                      if isinstance(x, dict) and (x.get("step_title") or x.get("text"))]
        if len(s["steps"]) < 3:
            lay = None
    elif lay == "flow":
        s["steps"] = [x for x in (s.get("steps") or [])
                      if isinstance(x, dict) and (x.get("step_title") or x.get("text"))]
        if len(s["steps"]) < 3:
            lay = None
    elif lay == "table":
        s["columns"] = [str(c).strip() for c in (s.get("columns") or []) if str(c).strip()][:4]
        s["rows"] = [[str(c) for c in r] for r in s.get("rows", [])
                     if isinstance(r, (list, tuple)) and any(str(c).strip() for c in r)][:7]
        if len(s["columns"]) < 2 or len(s["rows"]) < 3:
            lay = None
    elif lay == "stats":
        s["stats"] = [x for x in s.get("stats", []) if isinstance(x, dict) and x.get("value")]
        if len(s["stats"]) < 2:
            lay = None
    elif lay == "quote":
        if not s.get("quote"):
            lay = None
    else:
        lay = None
    if lay is None:  # zaxira: eng oddiy maket
        pts = _pts(s.get("points")) or [{"heading": s.get("title", "—"), "text": ""}] * 2
        s["points"], lay = pts, "split"
    s["layout"] = lay
    return s


# ----------------------------------------------------------------------------
# ASOSIY FUNKSIYALAR
# ----------------------------------------------------------------------------
def _agenda_items(data, content, a):
    """Reja bandlari: 10 talikda 5 ta, 15-20 talikda 8 ta."""
    items = [_head(x, 60) for x in (data.get("agenda") or []) if str(x).strip()]
    if len(items) != a:
        titles = [_head(c.get("title"), 60) for c in content if c.get("title")]
        pool = items if len(items) > a else titles
        if len(pool) > a:
            step = len(pool) / a
            pool = [pool[int(i * step)] for i in range(a)]
        items = pool
    return items[:a]


def _diversify(content):
    """Ketma-ket bir xil maket bo'lmasligi uchun split <-> cards almashtiriladi.
    Slaydlar TARTIBI O'ZGARMAYDI: ular reja (agenda) tartibida qolishi shart."""
    swap = {"split": "cards", "cards": "split"}
    for i in range(1, len(content)):
        c, p = content[i], content[i - 1]
        if c["layout"] == p["layout"] and c["layout"] in swap and len(c.get("points") or []) >= 2:
            c["layout"] = swap[c["layout"]]
    return content


def build_presentation(topic: str, data: dict, n: int, author: str = "") -> bytes:
    th = _pick_theme(topic)  # mavzuga mos rang mavzusi
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)

    content = [_normalize(s) for s in _usable(data["slides"])][: n - 4]
    # table faqat raqamli/statistik mavzuda (diversifier qoidasi); aks holda cards'ga aylantiriladi
    if not is_numeric_topic(topic):
        for c in content:
            if c.get("layout") == "table":
                c["layout"] = "cards"
                pts = [{"heading": _head(r[0], 40), "text": ", ".join(str(x) for x in r[1:])}
                       for r in c.get("rows", [])][:3]
                c["points"] = pts or [{"heading": _head(c.get("title"), 40), "text": ""}] * 2
    content = _diversify(content)

    # XULOSA: har doim oxirgi kontent slayd ("E'tiboringiz uchun rahmat" dan oldin); hech qachon surilmaydi
    cc = _mk_conclusion(data.get("conclusion")) or _synth_conclusion(content)
    concl = _normalize({"layout": "cards", "title": cc["title"], "points": cc["points"]})
    concl["image"] = ""
    content.append(concl)
    total = len(content) + 3  # + sarlavha, reja, rahmat

    imgs = _fetch_images(topic, data, content, n)  # {'agenda': bayt, indeks: bayt}
    name = _head(data.get("title") or topic, 100)
    a = 5 if n <= 10 else 8

    _title_slide(prs, th, name, data.get("subtitle"), (author or "").strip())
    _agenda_slide(prs, th, _head(data.get("agenda_title") or "Reja", 30),
                  _agenda_items(data, content, a), 2, total, name, img=imgs.get("agenda"))
    for i, s in enumerate(content):
        idx, num = i + 3, i + 1
        lay = s["layout"]
        if lay == "split":
            _split_slide(prs, th, s, idx, total, name, num, img=imgs.get(i))
        elif lay == "cards":
            _cards_slide(prs, th, s, idx, total, name)
        elif lay == "two_column":
            _two_col_slide(prs, th, s, idx, total, name)
        elif lay == "detail":
            _detail_slide(prs, th, s, idx, total, name, img=imgs.get(i))
        elif lay == "timeline":
            _timeline_slide(prs, th, s, idx, total, name)
        elif lay == "flow":
            _flow_slide(prs, th, s, idx, total, name, img=imgs.get(i))
        elif lay == "table":
            _table_slide(prs, th, s, idx, total, name)
        elif lay == "stats":
            _stats_slide(prs, th, s, idx, total, name)
        else:
            _quote_slide(prs, th, s, idx, total, name)
    _thanks_slide(prs, th)

    prs.core_properties.title = _xml_ok(name)[:200]
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def generate_presentation(topic: str, n: int, author: str = "") -> bytes:
    """Bot shu funksiyani chaqiradi (bloklovchi - asyncio.to_thread ichida ishlating)."""
    data = _call_gemini(topic, n)
    return build_presentation(topic, data, n, author)
