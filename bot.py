"""
bot.py  -  AI taqdimot boti.
 - 1-taqdimot bepul, keyingilari 5 000 so'm (10/15/20 slayd - narx bir xil)
 - foydalanuvchi Telegram ID bo'yicha bazada eslab qolinadi (db.py)
 - to'lov: kartaga o'tkazma -> chek rasmi -> admin tasdiqlaydi -> taqdimot avtomatik tayyorlanadi
Ishga tushirish:  python bot.py
"""
import asyncio
import logging
import os
import re
import time
from collections import defaultdict
from html import escape

from aiogram import BaseMiddleware, Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest, TelegramForbiddenError
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.types import ErrorEvent
from aiogram.types import (BotCommand, BotCommandScopeChat, BufferedInputFile, CallbackQuery,
                           InlineKeyboardButton, InlineKeyboardMarkup, KeyboardButton, Message,
                           ReplyKeyboardMarkup)
from dotenv import load_dotenv

import db
from slides import generate_presentation

load_dotenv()
logging.basicConfig(level=logging.INFO)
for _n in ("httpx", "httpx2", "httpcore", "openai", "aiogram.event"):
    logging.getLogger(_n).setLevel(logging.WARNING)   # ortiqcha shovqin va tafsilotlar logga tushmasin
log = logging.getLogger("slidebot")

# ---------------------------------------------------------------- SOZLAMALAR
PRICE = int(os.getenv("PRICE", "5000"))                     # bitta taqdimot narxi (so'm)
CARD = os.getenv("CARD_NUMBER", "9860170109646142")         # karta raqami
CARD_OWNER = os.getenv("CARD_OWNER", "").strip()            # karta egasi (ixtiyoriy)
ADMIN_CONTACT = os.getenv("ADMIN_CONTACT", "").strip()      # masalan @username (ixtiyoriy)
# ADMIN_IDS (.env) — asosiy egalar. Qo'shimcha adminlar /addadmin bilan bazaga yoziladi.
OWNERS = {int(x) for x in re.split(r"[,\s]+", os.getenv("ADMIN_IDS", "")) if x.strip().isdigit()}


def _int_env(name: str, default: int, lo: int, hi: int) -> int:
    try:
        v = int(os.getenv(name, str(default)))
    except ValueError:
        v = default
    return max(lo, min(hi, v))


CARD = re.sub(r"\s+", "", CARD)
if not re.fullmatch(r"\d{16}", CARD):
    raise SystemExit("CARD_NUMBER 16 ta raqamdan iborat bo'lishi kerak (.env ni tekshiring).")
PRICE = max(1000, PRICE)

# Suiiste'moldan himoya (hammasi .env orqali o'zgartiriladi)
FREE_DAILY_LIMIT = _int_env("FREE_DAILY_LIMIT", 100, 0, 100000)  # kuniga jami nechta BEPUL taqdimot (soxta akkauntlardan himoya)
USER_DAILY_MAX = _int_env("USER_DAILY_MAX", 15, 1, 1000)         # bitta foydalanuvchi kuniga ko'pi bilan
GEN_COOLDOWN = _int_env("GEN_COOLDOWN", 20, 0, 3600)             # ketma-ket taqdimotlar orasidagi pauza (soniya)
QUEUE_MAX = _int_env("QUEUE_MAX", 25, 1, 1000)                   # bir vaqtda navbatdagi/ishlayotgan ishlar
GEN_TIMEOUT = _int_env("GEN_TIMEOUT", 420, 60, 1800)             # bitta taqdimot uchun maksimal vaqt (soniya)

bot = Bot(os.environ["BOT_TOKEN"], default=DefaultBotProperties(parse_mode=ParseMode.HTML))
dp = Dispatcher()

busy: set[int] = set()            # hozir taqdimot tayyorlanayotganlar
user_locks: dict[int, asyncio.Lock] = defaultdict(asyncio.Lock)  # bir foydalanuvchining mavzu xabarlari ketma-ket
limit = asyncio.Semaphore(3)      # bir vaqtda ko'pi bilan 3 ta AI so'rovi
tasks: set = set()                # fon vazifalarini ushlab turish uchun
jobs = 0                          # hozir ishlayotgan/navbatdagi taqdimotlar soni
last_gen: dict[int, float] = {}   # foydalanuvchining oxirgi taqdimot boshlangan vaqti
prompts: dict[int, int] = {}      # botning 'mavzuni yozing' xabari (mavzu kelgach o'chiriladi)
notes: dict[int, int] = {}        # vaqtinchalik ogohlantirish xabari (yangisi chiqsa, eskisi o'chadi)


def money(n: int) -> str:
    return f"{n:,}".replace(",", " ")


def card_fmt() -> str:
    return " ".join(CARD[i:i + 4] for i in range(0, len(CARD), 4))


def admin_ids() -> set[int]:
    return OWNERS | db.admin_ids_db()


def is_admin_id(uid: int) -> bool:
    return uid in OWNERS or uid in db.admin_ids_db()


def is_admin(event) -> bool:
    return is_admin_id(event.from_user.id)


def is_owner(event) -> bool:
    return event.from_user.id in OWNERS


def clean_topic(t: str) -> str:
    """Boshqaruv belgilari, qator ko'chirish va qo'shtirnoqlarni olib tashlaydi (AI so'roviga 'inyeksiya' qilishni qiyinlashtiradi)."""
    t = re.sub(r"[\x00-\x1f\x7f\u200b-\u200f\u202a-\u202e\u2066-\u2069]+", " ", t)
    t = t.replace('"', "'").replace("“", "'").replace("”", "'").replace("`", "'")
    return re.sub(r"\s+", " ", t).strip()


async def safe_send(chat_id: int, text: str, **kw):
    """Foydalanuvchiga xabar: u botni bloklagan bo'lsa ham dastur yiqilmaydi."""
    try:
        return await bot.send_message(chat_id, text, **kw)
    except TelegramForbiddenError:
        return None
    except Exception:  # noqa: BLE001
        log.warning("Xabar yuborilmadi: %s", chat_id)
        return None


async def del_msg(chat_id: int, mid) -> None:
    if mid:
        try:
            await bot.delete_message(chat_id, mid)
        except Exception:  # noqa: BLE001
            pass


async def clear_transients(uid: int) -> None:
    """Bot yozgan vaqtinchalik xabarlar ('mavzuni yozing', ogohlantirishlar) chatni to'ldirmasin."""
    await del_msg(uid, prompts.pop(uid, None))
    await del_msg(uid, notes.pop(uid, None))


async def note(uid: int, text: str, **kw):
    """Qisqa vaqtinchalik xabar: yangisi chiqsa, eskisi o'chadi."""
    await del_msg(uid, notes.pop(uid, None))
    sent = await safe_send(uid, text, **kw)
    if sent:
        if len(notes) > 50000:
            notes.clear()
        notes[uid] = sent.message_id
    return sent


class Throttle(BaseMiddleware):
    """Bir foydalanuvchidan juda tez-tez keladigan xabar/tugma bosishlarni to'xtatadi (spamdan himoya)."""

    def __init__(self, gap: float = 0.7):
        self.gap, self.last = gap, {}

    async def __call__(self, handler, event, data):
        user = data.get("event_from_user")
        if user and not is_admin_id(user.id):
            if db.is_banned(user.id):  # bloklangan foydalanuvchiga umuman javob berilmaydi
                if isinstance(event, CallbackQuery):
                    await event.answer("Kirish cheklangan.", show_alert=True)
                return
            now = time.monotonic()
            if now - self.last.get(user.id, 0) < self.gap:
                if isinstance(event, CallbackQuery):
                    await event.answer("Biroz sekinroq ⏳")
                return
            if len(self.last) > 20000:
                self.last.clear()
            self.last[user.id] = now
        return await handler(event, data)


dp.message.filter(F.chat.type == "private")
dp.callback_query.filter(F.message.chat.type == "private")
dp.message.outer_middleware(Throttle())
dp.callback_query.outer_middleware(Throttle(0.5))


# ---------------------------------------------------------------- TUGMALAR
BTN_NEW, BTN_PRICE, BTN_ME, BTN_HELP = "📊 Taqdimot yaratish", "💳 Narxlar va to'lov", "👤 Hisobim", "ℹ️ Yordam"
BTN_ADMIN = "🛠 Admin panel"
BUTTON_TEXTS = {BTN_NEW, BTN_PRICE, BTN_ME, BTN_HELP, BTN_ADMIN}


def menu_for(uid: int) -> ReplyKeyboardMarkup:
    rows = [[KeyboardButton(text=BTN_NEW)],
            [KeyboardButton(text=BTN_PRICE), KeyboardButton(text=BTN_ME)],
            [KeyboardButton(text=BTN_HELP)]]
    if is_admin_id(uid):
        rows.append([KeyboardButton(text=BTN_ADMIN)])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


COUNT_KB = InlineKeyboardMarkup(inline_keyboard=[[
    InlineKeyboardButton(text="📊 10 ta slayd", callback_data="n:10"),
    InlineKeyboardButton(text="📊 15 ta slayd", callback_data="n:15"),
    InlineKeyboardButton(text="📊 20 ta slayd", callback_data="n:20"),
], [InlineKeyboardButton(text="✖️ Bekor qilish", callback_data="cancel")]])
PAY_KB = InlineKeyboardMarkup(inline_keyboard=[[
    InlineKeyboardButton(text="📤 Chek yuborish", callback_data="pay:send"),
]])


def status_line(u) -> str:
    if u is not None and is_admin_id(u["user_id"]):
        return "♾ Siz adminsiz — taqdimotlar <b>cheksiz</b>."
    if u is None:
        return f"🎁 Birinchi taqdimot <b>bepul</b>."
    if not u["free_used"]:
        return "🎁 Sizda <b>1 ta bepul</b> taqdimot bor."
    if u["credits"] > 0:
        return f"✅ Balansingizda <b>{u['credits']} ta</b> taqdimot bor."
    return f"ℹ️ Bepul imkoniyat ishlatilgan. Har bir yangi taqdimot — <b>{money(PRICE)} so'm</b>."


def welcome_text(name: str, u) -> str:
    return (
        f"👋 <b>Salom, {escape(name)}!</b>\n\n"
        "Men AI yordamida <b>avtomatik taqdimot (PowerPoint slayd)</b> yasab beradigan botman.\n\n"
        "<b>Qanday ishlaydi?</b>\n"
        "1️⃣ Menga taqdimot <b>mavzusini</b> yozing\n"
        "2️⃣ Slayd sonini tanlang: 10, 15 yoki 20 ta\n"
        "3️⃣ 1–2 daqiqada tayyor <b>.pptx</b> faylni oling\n\n"
        "<b>Narxlar:</b>\n"
        "🎁 Birinchi taqdimot — <b>bepul</b>\n"
        f"💳 Keyingilari — har biri <b>{money(PRICE)} so'm</b> (10, 15 yoki 20 slayd — narx bir xil)\n\n"
        f"{status_line(u)}\n\n"
        "👤 Muqovada ismingiz chiqadi (o'zgartirish: <code>/ism Ism Familiya</code>)\n\n"
        "✍️ Boshlash uchun mavzuni yozing, masalan:\n"
        "<i>Sun'iy intellekt va kelajak kasblari</i>"
    )


def pay_text(topic: str, n: int, free_blocked: bool = False) -> str:
    why = ("Bugungi bepul taqdimotlar limiti tugadi. " if free_blocked
           else "Bepul taqdimotingizdan foydalangansiz. ")
    owner = f"\n👤 Karta egasi: <b>{escape(CARD_OWNER)}</b>" if CARD_OWNER else ""
    return (
        "💳 <b>To'lov kerak</b>\n\n"
        f"{why}Keyingi taqdimot — "
        f"<b>{money(PRICE)} so'm</b> (10, 15 yoki 20 slayd uchun bir xil).\n\n"
        f"📌 Mavzu: <b>{escape(topic)}</b> ({n} slayd)\n\n"
        f"💳 Karta raqami (bosib nusxalang):\n<code>{CARD}</code>{owner}\n"
        f"💰 Summa: <b>{money(PRICE)} so'm</b>\n\n"
        "To'lovni qilgach, <b>chek skrinshotini rasm qilib shu yerga yuboring</b>. "
        "Admin tasdiqlagach, taqdimotingiz <b>avtomatik tayyorlanadi</b>."
    )


# ---------------------------------------------------------------- ASOSIY BUYRUQLAR
def pending_note(uid: int) -> str:
    """Foydalanuvchi qaytib kelganda: bazada saqlangan, to'lov kutayotgan mavzu haqida eslatma."""
    pend = db.get_pending(uid)
    if not pend:
        return ""
    if db.has_pending_payment(uid):
        return (f"\n\n⏳ <b>{escape(pend[0])}</b> ({pend[1]} slayd) uchun chekingiz tekshirilmoqda. "
                "Admin tasdiqlagach, taqdimot avtomatik tayyorlanadi.")
    return (f"\n\n📌 Kutilayotgan mavzu: <b>{escape(pend[0])}</b> ({pend[1]} slayd).\n"
            "To'lov <b>chekini rasm qilib</b> yuboring — tasdiqlangach, taqdimot tayyorlanadi.")


def touch(m) -> None:
    db.upsert_user(m.from_user.id, m.from_user.username, m.from_user.first_name, m.from_user.last_name)


@dp.message(CommandStart())
@dp.message(Command("help"))
@dp.message(F.text == BTN_HELP)
async def start(m: Message):
    touch(m)
    uid = m.from_user.id
    await clear_transients(uid)
    await m.answer(welcome_text(m.from_user.first_name or "do'st", db.get_user(uid)) + pending_note(uid),
                   reply_markup=menu_for(uid))


@dp.message(Command("ism"))
async def set_name(m: Message, command: CommandObject):
    touch(m)
    name = clean_topic(command.args or "")
    if not 2 <= len(name) <= 40:
        cur = escape(db.author_for(m.from_user.id) or "-")
        return await m.answer(f"Taqdimot muqovasida chiqadigan ism: <b>{cur}</b>\n\n"
                              "O'zgartirish: <code>/ism Ism Familiya</code>")
    db.set_author(m.from_user.id, name)
    await m.answer(f"✅ Endi taqdimotlar muqovasida <b>«Tayyorladi: {escape(name)}»</b> deb chiqadi.")


@dp.message(Command("id"))
async def my_id(m: Message):
    await m.answer(f"🆔 Sizning Telegram ID: <code>{m.from_user.id}</code>")


@dp.message(F.text == BTN_NEW)
async def new(m: Message):
    uid = m.from_user.id
    touch(m)
    await clear_transients(uid)
    sent = await m.answer("✍️ Taqdimot <b>mavzusini</b> yozib yuboring:\n<i>(bekor qilish: /cancel)</i>")
    prompts[uid] = sent.message_id
    await del_msg(uid, m.message_id)  # bosilgan tugma xabari chatda qolmasin


@dp.message(F.text == BTN_PRICE)
async def price(m: Message):
    owner = f"\n👤 Karta egasi: <b>{escape(CARD_OWNER)}</b>" if CARD_OWNER else ""
    await m.answer(
        "💳 <b>Narxlar</b>\n\n"
        "🎁 Birinchi taqdimot — <b>bepul</b>\n"
        f"📊 Keyingi har bir taqdimot — <b>{money(PRICE)} so'm</b>\n"
        "   (10, 15 yoki 20 slayd — narx bir xil)\n\n"
        f"<b>To'lov:</b>\n<code>{CARD}</code>{owner}\n\n"
        "To'lagach, chek skrinshotini shu yerga rasm qilib yuboring. "
        "Admin tasdiqlagach, taqdimot tayyorlanadi." + pending_note(m.from_user.id)
    )


@dp.message(F.text == BTN_ME)
async def me(m: Message):
    touch(m)
    uid = m.from_user.id
    u = db.get_user(uid)
    if is_admin_id(uid):
        free, credits = "♾ cheklanmagan (admin)", "♾ cheksiz"
    else:
        free = "ishlatilmagan ✅" if not u["free_used"] else "ishlatilgan"
        credits = f"<b>{u['credits']} ta</b>"
    await m.answer(
        "👤 <b>Hisobingiz</b>\n\n"
        f"🆔 ID: <code>{u['user_id']}</code>\n"
        f"🏷 Muqovadagi ism: <b>{escape(db.author_for(uid) or '-')}</b> (/ism)\n"
        f"🎁 Bepul taqdimot: {free}\n"
        f"💼 Sotib olingan (ishlatilmagan): {credits}\n"
        f"📊 Jami yasalgan: <b>{u['total_made']} ta</b>" + pending_note(uid)
    )


# ---------------------------------------------------------------- ADMIN PANEL
def admin_kb() -> InlineKeyboardMarkup:
    n = db.stats()["pending"]
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"⏳ Kutilayotgan cheklar ({n})", callback_data="adm:pend")],
        [InlineKeyboardButton(text="📜 Oxirgi cheklar (hammasi)", callback_data="adm:hist")],
        [InlineKeyboardButton(text="👥 Foydalanuvchilar", callback_data="adm:users:0"),
         InlineKeyboardButton(text="🧾 Buyurtmalar", callback_data="adm:orders")],
        [InlineKeyboardButton(text="📈 Statistika", callback_data="adm:stats"),
         InlineKeyboardButton(text="🗂 Admin jurnali", callback_data="adm:audit")],
    ])


BACK_KB = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="⬅️ Admin panel", callback_data="adm:home")]])

ADMIN_TEXT = (
    "🛠 <b>Admin panel</b>\n\n"
    "♾ Siz uchun taqdimot <b>cheksiz</b> va bepul.\n\n"
    "<b>Buyruqlar:</b>\n"
    "/user <code>ID</code> — foydalanuvchi va u yasaganlar\n"
    "/ban <code>ID</code>, /unban <code>ID</code> — foydalanuvchini bloklash / ochish\n"
    "/give <code>ID soni</code> — kredit qo'shish (manfiy — ayirish) <i>[faqat asosiy egalar]</i>\n"
    "/broadcast <code>matn</code> — hammaga xabar <i>[faqat asosiy egalar]</i>\n"
    "/addadmin <code>ID</code>, /deladmin <code>ID</code> — adminlar <i>[faqat asosiy egalar]</i>\n"
    "/id — ID ni ko'rish"
)


@dp.message(Command("admin"), is_admin)
@dp.message(F.text == BTN_ADMIN, is_admin)
async def admin_home(m: Message):
    await m.answer(ADMIN_TEXT, reply_markup=admin_kb())


@dp.callback_query(F.data == "adm:home", is_admin)
async def adm_home(cb: CallbackQuery):
    await cb.answer()
    await cb.message.edit_text(ADMIN_TEXT, reply_markup=admin_kb())


def fmt_stats() -> str:
    s = db.stats()
    return ("📈 <b>Statistika</b>\n\n"
            f"👥 Foydalanuvchilar: <b>{s['users']}</b>\n"
            f"🎁 Bepulni ishlatganlar: <b>{s['free_used']}</b>\n"
            f"📊 Jami taqdimotlar: <b>{s['orders']}</b> (pullik: {s['paid_orders']}, admin: {s['admin_orders']})\n"
            f"💰 Tasdiqlangan tushum: <b>{money(s['revenue'])} so'm</b>\n"
            f"⏳ Kutilayotgan cheklar: <b>{s['pending']}</b>\n"
            f"❌ Rad etilgan cheklar: <b>{s['rejected']}</b>")


@dp.callback_query(F.data == "adm:stats", is_admin)
async def adm_stats(cb: CallbackQuery):
    await cb.answer()
    await cb.message.edit_text(fmt_stats(), reply_markup=BACK_KB)


@dp.message(Command("stats"), is_admin)
async def stats_cmd(m: Message):
    await m.answer(fmt_stats())


PAGE = 15


@dp.callback_query(F.data.regexp(r"^adm:users:\d{1,6}$"), is_admin)
async def adm_users(cb: CallbackQuery):
    await cb.answer()
    page = int(cb.data.split(":")[2])
    total = db.count_users()
    rows = db.list_users(page * PAGE, PAGE)
    lines = [f"👥 <b>Foydalanuvchilar</b> (jami {total}) — {page + 1}-sahifa\n<i>ID · ism · yasagan slaydlar · kredit</i>\n"]
    for r in rows:
        name = escape((r["first_name"] or r["username"] or "-")[:20])
        lines.append(f"<code>{r['user_id']}</code> · {name} · <b>{r['total_made']}</b> ta · {r['credits']}")
    if not rows:
        lines.append("Bo'sh.")
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️", callback_data=f"adm:users:{page - 1}"))
    if (page + 1) * PAGE < total:
        nav.append(InlineKeyboardButton(text="➡️", callback_data=f"adm:users:{page + 1}"))
    kb = InlineKeyboardMarkup(inline_keyboard=[nav, [InlineKeyboardButton(text="⬅️ Admin panel", callback_data="adm:home")]]
                              if nav else [[InlineKeyboardButton(text="⬅️ Admin panel", callback_data="adm:home")]])
    await cb.message.edit_text("\n".join(lines), reply_markup=kb)


def fmt_orders(rows) -> str:
    out = []
    for o in rows:
        mark = {"free": "🎁", "credit": "💳", "admin": "🛠"}.get(o["kind"], "•")
        out.append(f"{mark} <code>{o['user_id']}</code> · {o['slides']} slayd · {escape((o['topic'] or '')[:45])}")
    return "\n".join(out) or "Hali buyurtma yo'q."


@dp.callback_query(F.data == "adm:orders", is_admin)
async def adm_orders(cb: CallbackQuery):
    await cb.answer()
    await cb.message.edit_text("🧾 <b>Oxirgi 20 ta buyurtma</b>\n<i>kim · slayd soni · mavzu</i>\n\n"
                               + fmt_orders(db.recent_orders(20)), reply_markup=BACK_KB)


@dp.message(Command("user"), is_admin)
async def user_info(m: Message, command: CommandObject):
    arg = (command.args or "").strip()
    if not arg.isdigit():
        return await m.answer("Foydalanish: /user <code>ID</code>")
    u = db.get_user(int(arg))
    if not u:
        return await m.answer("Bunday foydalanuvchi topilmadi.")
    await m.answer(
        f"👤 <b>{escape(u['first_name'] or '-')}</b> @{escape(u['username'] or '-')}\n"
        f"🆔 <code>{u['user_id']}</code>\n"
        f"🎁 Bepul ishlatilgan: {'ha' if u['free_used'] else 'yo`q'}\n"
        f"💼 Kredit: {u['credits']}\n📊 Jami yasagan: {u['total_made']}\n"
        f"🚫 Bloklangan: {'ha' if u['banned'] else 'yo`q'}\n\n"
        "<b>Oxirgi 10 ta:</b>\n" + fmt_orders(db.user_orders(u["user_id"], 10))
    )


@dp.message(Command("give"), is_owner)
async def give(m: Message, command: CommandObject):
    parts = (command.args or "").split()
    if len(parts) != 2 or not all(re.fullmatch(r"-?\d{1,12}", p) for p in parts):
        return await m.answer("Foydalanish: /give <code>ID soni</code>")
    uid, n = int(parts[0]), int(parts[1])
    if n == 0 or not -100 <= n <= 1000:
        return await m.answer("Son -100 dan 1000 gacha bo'lishi kerak (0 emas).")
    if not db.get_user(uid):
        return await m.answer("Bunday foydalanuvchi topilmadi (u avval botga /start yozishi kerak).")
    db.add_credits(uid, n)
    db.audit(m.from_user.id, "give", uid, f"{n:+d}")
    log.info("ADMIN %s: give %s -> %s", m.from_user.id, n, uid)
    await m.answer(f"✅ {uid}: {n:+d} ta. Hozirgi kredit: {db.get_user(uid)['credits']}")
    if n > 0:
        try:
            await bot.send_message(uid, f"🎁 Hisobingizga <b>{n} ta</b> taqdimot qo'shildi. Mavzu yozib boshlang!")
        except Exception:  # noqa: BLE001
            pass


@dp.message(Command("addadmin"), is_owner)
@dp.message(Command("deladmin"), is_owner)
async def admin_manage(m: Message, command: CommandObject):
    arg = (command.args or "").strip()
    if not arg.isdigit():
        return await m.answer("Foydalanish: /addadmin <code>ID</code> yoki /deladmin <code>ID</code>")
    uid = int(arg)
    if command.command == "addadmin":
        db.add_admin(uid, m.from_user.id)
        db.audit(m.from_user.id, "addadmin", uid)
        log.info("ADMIN %s: addadmin %s", m.from_user.id, uid)
        return await m.answer(f"✅ {uid} admin qilindi.")
    if uid in OWNERS:
        return await m.answer("Asosiy egani (.env ADMIN_IDS) bu yerdan o'chirib bo'lmaydi.")
    removed = db.del_admin(uid)
    if removed:
        db.audit(m.from_user.id, "deladmin", uid)
    await m.answer("✅ O'chirildi." if removed else "Bunday admin yo'q.")


@dp.message(Command("broadcast"), is_owner)
async def broadcast(m: Message, command: CommandObject):
    text = (command.args or "").strip()
    if not text:
        return await m.answer("Foydalanish: /broadcast <code>xabar matni</code>")
    if len(text) > 3500:
        return await m.answer("Matn juda uzun (3500 belgigacha).")
    ids = db.all_user_ids()
    db.audit(m.from_user.id, "broadcast", None, text[:100])
    await m.answer(f"📣 {len(ids)} ta foydalanuvchiga yuborilmoqda...")
    ok = 0
    for uid in ids:
        try:
            await bot.send_message(uid, text, parse_mode=None)  # oddiy matn: HTML xatolari/inyeksiyasi yo'q
            ok += 1
        except Exception:  # noqa: BLE001
            pass
        await asyncio.sleep(0.05)
    await m.answer(f"✅ Yuborildi: {ok}/{len(ids)}")


@dp.message(Command("ban"), is_admin)
@dp.message(Command("unban"), is_admin)
async def ban_cmd(m: Message, command: CommandObject):
    arg = (command.args or "").strip()
    if not re.fullmatch(r"\d{1,15}", arg):
        return await m.answer("Foydalanish: /ban <code>ID</code> yoki /unban <code>ID</code>")
    uid = int(arg)
    if is_admin_id(uid):
        return await m.answer("Adminni bloklab bo'lmaydi.")
    if not db.get_user(uid):
        return await m.answer("Bunday foydalanuvchi topilmadi.")
    flag = command.command == "ban"
    db.set_banned(uid, flag)
    db.audit(m.from_user.id, "ban" if flag else "unban", uid)
    log.info("ADMIN %s: %s %s", m.from_user.id, command.command, uid)
    await m.answer(f"{'🚫 Bloklandi' if flag else '✅ Blok ochildi'}: <code>{uid}</code>")


@dp.callback_query(F.data == "adm:audit", is_admin)
async def adm_audit(cb: CallbackQuery):
    await cb.answer()
    rows = db.recent_audit(20)
    lines = [f"🗂 <b>Admin jurnali</b> (oxirgi {len(rows)})\n<i>vaqt · admin · harakat · nishon · tafsilot</i>\n"]
    for r in rows:
        t = time.strftime("%d.%m %H:%M", time.localtime(r["created_at"]))
        lines.append(f"{t} · <code>{r['admin_id']}</code> · {escape(r['action'])} · {r['target'] or '-'}"
                     f" · {escape((r['detail'] or '')[:40])}")
    if not rows:
        lines.append("Bo'sh.")
    await cb.message.edit_text("\n".join(lines), reply_markup=BACK_KB)


# ---------------------------------------------------------------- CHEKLAR (admin ko'rinishi)
STATUS_LABEL = {"pending": "⏳ Kutilmoqda", "approved": "✅ Tasdiqlangan", "rejected": "❌ Rad etilgan",
                "revoked": "↩️ Bekor qilingan"}


def receipt_caption(p) -> str:
    u = db.get_user(p["user_id"])
    name = escape((u["first_name"] if u else None) or "-")
    uname = escape((u["username"] if u else None) or "-")
    topic = f"\n📌 Mavzu: {escape(p['topic'])} ({p['slides']} slayd)" if p["topic"] else ""
    extra = f" — {p['qty']} ta, {money(p['amount'])} so'm" if p["status"] == "approved" else ""
    return (f"💳 <b>Chek #{p['id']}</b> — {STATUS_LABEL.get(p['status'], p['status'])}{extra}\n"
            f"👤 {name} @{uname}\n🆔 <code>{p['user_id']}</code>{topic}\n"
            f"Summa: {money(PRICE)} so'm")


def _qty_row(pid: int, prefix: str = "✅") -> list:
    return [InlineKeyboardButton(text=f"{prefix} {q} ta ({money(PRICE * q)})", callback_data=f"pay:ok:{pid}:{q}")
            for q in (1, 2, 3)]


def receipt_kb(p) -> InlineKeyboardMarkup | None:
    pid, st = p["id"], p["status"]
    if st == "pending":
        return InlineKeyboardMarkup(inline_keyboard=[
            _qty_row(pid), [InlineKeyboardButton(text="❌ Rad etish", callback_data=f"pay:no:{pid}")]])
    if st == "rejected":  # noto'g'ri bosilgan bo'lsa, qayta tasdiqlash mumkin
        return InlineKeyboardMarkup(inline_keyboard=[_qty_row(pid, "↩️ Qayta")])
    if st == "approved":  # noto'g'ri tasdiqlangan bo'lsa, bekor qilish mumkin
        return InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="↩️ Tasdiqni bekor qilish", callback_data=f"pay:rv:{pid}")]])
    return None


async def send_receipt(chat_id: int, p):
    cap, kb = receipt_caption(p), receipt_kb(p)
    if p["file_id"] and p["ftype"] == "doc":
        return await bot.send_document(chat_id, p["file_id"], caption=cap, reply_markup=kb)
    if p["file_id"]:
        return await bot.send_photo(chat_id, p["file_id"], caption=cap, reply_markup=kb)
    return await bot.send_message(chat_id, cap + "\n<i>(chek rasmi saqlanmagan — eski yozuv)</i>", reply_markup=kb)


async def refresh_receipt(msg: Message, p):
    cap, kb = receipt_caption(p), receipt_kb(p)
    try:
        if msg.photo or msg.document:
            await msg.edit_caption(caption=cap, reply_markup=kb)
        else:
            await msg.edit_text(cap, reply_markup=kb)
    except TelegramBadRequest:
        pass


@dp.callback_query(F.data.in_({"adm:pend", "adm:hist"}), is_admin)
async def adm_receipts(cb: CallbackQuery):
    await cb.answer()
    if cb.data == "adm:pend":
        rows = db.payments_by_status(("pending",), 20)
        head = f"⏳ Kutilayotgan cheklar: <b>{len(rows)}</b>" if rows else "✅ Kutilayotgan cheklar yo'q."
    else:
        rows = db.recent_payments(10)
        head = f"📜 Oxirgi {len(rows)} ta chek (holati bilan). Xato bosilgan bo'lsa, shu yerdan tuzatish mumkin."
    await cb.message.answer(head)
    for p in reversed(rows):  # eskisi tepada, yangisi pastda
        try:
            await send_receipt(cb.message.chat.id, p)
        except Exception:  # noqa: BLE001
            log.exception("Chek ko'rsatilmadi #%s", p["id"])
        await asyncio.sleep(0.05)


def confirm_kb(act: str, pid: int, qty: int | None = None) -> InlineKeyboardMarkup:
    tail = f"{pid}:{qty}" if qty else f"{pid}"
    yes = {"ok": f"✅ Ha, {qty} ta tasdiqlansin", "no": "❌ Ha, rad etilsin", "rv": "↩️ Ha, bekor qilinsin"}[act]
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=yes, callback_data=f"pay:{act}c:{tail}")],
        [InlineKeyboardButton(text="⬅️ Yo'q, orqaga", callback_data=f"pay:bk:{pid}")]])


def start_pending_generation(uid: int) -> bool:
    """Tasdiqlangandan so'ng, bazada saqlangan mavzuni avtomatik yasashni boshlaydi."""
    pend = db.get_pending(uid)
    if not pend or uid in busy:
        return False
    busy.add(uid)  # await dan oldin — poyga bo'lmasligi uchun
    kind = db.claim(uid, False, allow_free=False)  # tasdiqdan keyin faqat sotib olingan kredit ishlatiladi
    if not kind:
        busy.discard(uid)
        return False
    t = asyncio.create_task(run_generation(uid, uid, pend[0], pend[1], kind))
    tasks.add(t)
    t.add_done_callback(tasks.discard)
    return True


@dp.callback_query(F.data.regexp(r"^pay:(ok|okc|no|noc|rv|rvc|bk):"), is_admin)
async def pay_action(cb: CallbackQuery):
    mt = re.fullmatch(r"pay:(ok|okc|no|noc|rv|rvc|bk):(\d{1,9})(?::([1-3]))?", cb.data or "")
    if not mt:
        return await cb.answer("Noto'g'ri so'rov", show_alert=True)
    act, pid, qty = mt.group(1), int(mt.group(2)), int(mt.group(3) or 0)
    admin = cb.from_user.id
    p = db.get_payment(pid)
    if not p:
        return await cb.answer("Chek topilmadi.", show_alert=True)

    if act == "bk":
        await cb.answer()
        return await refresh_receipt(cb.message, p)

    # 1-bosqich: tasdiqlash so'rovi (tasodifan bosilib ketishdan himoya)
    if act in ("ok", "no", "rv"):
        allowed = {"ok": ("pending", "rejected"), "no": ("pending",), "rv": ("approved",)}[act]
        if p["status"] not in allowed:
            await cb.answer("Holat o'zgargan. Yangilandi.", show_alert=True)
            return await refresh_receipt(cb.message, p)
        await cb.answer("Aniq tasdiqlaysizmi?")
        try:
            return await cb.message.edit_reply_markup(reply_markup=confirm_kb(act, pid, qty or None))
        except TelegramBadRequest:
            return

    uid = p["user_id"]
    if act == "okc":
        if not qty:
            return await cb.answer("Noto'g'ri so'rov", show_alert=True)
        p2 = db.approve_payment(pid, qty, qty * PRICE, admin, allowed=("pending", "rejected"))  # kredit ham shu yerda (atomik)
        if not p2:
            await cb.answer("Bu chek allaqachon ko'rib chiqilgan.", show_alert=True)
            return await refresh_receipt(cb.message, db.get_payment(pid))
        db.audit(admin, "approve", uid, f"#{pid} x{qty}")
        log.info("ADMIN %s: approve #%s (%s ta) -> %s", admin, pid, qty, uid)
        await cb.answer("Tasdiqlandi ✅")
        await refresh_receipt(cb.message, p2)
        if start_pending_generation(uid):
            await safe_send(uid, "✅ To'lov tasdiqlandi! Saqlangan mavzuingiz bo'yicha taqdimot tayyorlanmoqda...")
        else:
            await safe_send(uid, f"✅ To'lov tasdiqlandi! Hisobingizda <b>{db.get_user(uid)['credits']} ta</b> "
                                        "taqdimot bor. Mavzuni yozib boshlang ✍️")
        return

    if act == "noc":
        p2 = db.decide_payment(pid, "rejected", 0, 0, admin)
        if not p2:
            await cb.answer("Bu chek allaqachon ko'rib chiqilgan.", show_alert=True)
            return await refresh_receipt(cb.message, db.get_payment(pid))
        db.audit(admin, "reject", uid, f"#{pid}")
        log.info("ADMIN %s: reject #%s", admin, pid)
        await cb.answer("Rad etildi")
        await refresh_receipt(cb.message, p2)
        contact = f" Savol bo'lsa: {escape(ADMIN_CONTACT)}" if ADMIN_CONTACT else ""
        await safe_send(uid, "❌ To'lovingiz tasdiqlanmadi. Chek aniq ko'rinishini va summa to'g'riligini "
                                    f"tekshirib, qayta yuboring.{contact}")
        return

    if act == "rvc":
        old_qty = p["qty"] or 0
        p2 = db.revoke_payment(pid, admin)  # holat va kredit bitta tranzaksiyada
        if not p2:
            await cb.answer("Holat o'zgargan.", show_alert=True)
            return await refresh_receipt(cb.message, db.get_payment(pid))
        db.audit(admin, "revoke", uid, f"#{pid} -{old_qty}")
        log.info("ADMIN %s: revoke #%s (-%s) -> %s", admin, pid, old_qty, uid)
        await cb.answer("Bekor qilindi")
        await refresh_receipt(cb.message, p2)
        await safe_send(uid, "ℹ️ Oldingi to'lovingiz tasdig'i bekor qilindi. "
                                    f"Savol bo'lsa admin bilan bog'laning.{(' ' + escape(ADMIN_CONTACT)) if ADMIN_CONTACT else ''}")


# ---------------------------------------------------------------- MAVZU VA SLAYD SONI
@dp.message(F.text & ~F.text.startswith("/"))
async def got_topic(m: Message):
    if m.text in BUTTON_TEXTS:  # tugma matni mavzu bo'lib ketmasin
        return
    touch(m)
    uid = m.from_user.id
    topic = clean_topic(m.text)
    if len(topic) < 3:
        await del_msg(uid, m.message_id)
        return await note(uid, "Mavzu juda qisqa. Iltimos, to'liqroq yozing ✍️")
    if len(topic) > 150:
        await del_msg(uid, m.message_id)
        return await note(uid, f"Mavzu juda uzun ({len(topic)} belgi). 150 belgigacha yozing ✍️")
    if uid in busy:
        await del_msg(uid, m.message_id)
        return await note(uid, "⏳ Oldingi taqdimotingiz hali tayyorlanmoqda. Tugagach, yangi mavzu yuboring.")
    async with user_locks[uid]:  # ikki mavzu bir vaqtda kelsa ham, faqat bittasi faol qoladi
        await clear_transients(uid)  # 'mavzuni yozing' va ogohlantirishlar chatdan tozalanadi
        old = db.get_draft(uid)
        sent = await m.answer(f"📌 Mavzu: <b>{escape(topic)}</b>\n\nNechta slayd kerak?", reply_markup=COUNT_KB)
        db.set_draft(uid, topic, sent.message_id)
        await del_msg(uid, m.message_id)  # foydalanuvchi yozgan mavzu xabari: mavzu kartada ko'rinadi
        if old:
            await del_msg(uid, old[1])    # eski (almashtirilgan) karta o'chadi
    if len(user_locks) > 20000:  # xotira to'lib ketmasin
        for k in [k for k, lk in user_locks.items() if not lk.locked()]:
            user_locks.pop(k, None)


@dp.message(Command("cancel"))
async def cancel_cmd(m: Message):
    uid = m.from_user.id
    touch(m)
    d = db.get_draft(uid)
    db.clear_draft(uid)
    if d:
        await del_msg(uid, d[1])
    if not db.has_pending_payment(uid):  # chek tekshirilayotgan bo'lsa, tegmaymiz
        await del_msg(uid, db.get_pending_msg(uid))
        db.clear_pending(uid)
    await del_msg(uid, m.message_id)
    await clear_transients(uid)
    await note(uid, "✅ Bekor qilindi. Yangi mavzu yozishingiz mumkin ✍️")


@dp.callback_query(F.data == "cancel")
async def cancel_cb(cb: CallbackQuery):
    uid = cb.from_user.id
    d = db.get_draft(uid)
    if d and d[1] == cb.message.message_id:
        db.clear_draft(uid)
    await cb.answer("Bekor qilindi")
    await del_msg(uid, cb.message.message_id)


async def run_generation(chat_id: int, uid: int, topic: str, n: int, kind: str, status=None):
    """Chaqiruvchi busy ga uid ni oldindan qo'shgan bo'lishi kerak; bu yerda finally da olib tashlanadi."""
    global jobs
    jobs += 1
    delivered = False
    try:
        text = (f"⏳ <b>{escape(topic)}</b> mavzusida {n} ta slayd tayyorlanmoqda...\n"
                "Bu 1–2 daqiqa olishi mumkin.")
        if status:
            await status.edit_text(text)
        else:
            status = await bot.send_message(chat_id, text)
        async with limit:
            data = await asyncio.wait_for(  # osilib qolgan so'rov foydalanuvchini abadiy band qilmasin
                asyncio.to_thread(generate_presentation, topic, n, db.author_for(uid)), timeout=GEN_TIMEOUT)
        name = re.sub(r"[^\w\- ]+", "", topic, flags=re.UNICODE).strip()[:40] or "taqdimot"
        caption = f"✅ Tayyor! {n} ta slayd.\nℹ️ Muhim faktlarni taqdimot oldidan tekshirib chiqing."
        if kind == "free":
            caption += f"\n\n🎁 Bu bepul taqdimot edi. Keyingilari — {money(PRICE)} so'm."
        pay_msg = db.get_pending_msg(uid)
        await bot.send_document(chat_id, BufferedInputFile(data, filename=f"{name}.pptx"), caption=caption)
        delivered = True  # shundan keyin xato bo'lsa ham huquq qaytarilmaydi (ikki marta bepul olinmasin)
        try:
            db.record_order(uid, topic, n, kind)
            db.clear_pending(uid)
        except Exception:  # noqa: BLE001
            log.exception("Buyurtma yozilmadi")
        await del_msg(chat_id, status.message_id)  # 'tayyorlanmoqda' xabari
        await del_msg(chat_id, pay_msg)            # eski 'to'lov kerak' xabari
    except Exception:
        log.exception("Generatsiya xatosi")
        if not delivered:
            db.refund(uid, kind)  # xato bo'lsa, huquq (bepul yoki pullik) qaytariladi
            await safe_send(chat_id, "❌ Xatolik yuz berdi. Hisobingizdan hech narsa yechilmadi. "
                                     "Iltimos, mavzuni qayta yuboring.")
    finally:
        jobs -= 1
        busy.discard(uid)


@dp.callback_query(F.data.regexp(r"^n:(10|15|20)$"))
async def on_count(cb: CallbackQuery):
    uid = cb.from_user.id
    touch(cb)
    draft = db.get_draft(uid)
    # faqat eng so'nggi mavzu xabaridagi tugma ishlaydi (eski/ikkinchi tugmalar bekor)
    if not draft or draft[1] != cb.message.message_id:
        await del_msg(uid, cb.message.message_id)
        return await cb.answer("Bu so'rov eskirgan. Mavzuni qayta yuboring ✍️", show_alert=True)
    if uid in busy:
        return await cb.answer("Oldingi taqdimot hali tayyorlanmoqda ⏳", show_alert=True)
    admin = is_admin_id(uid)
    if not admin:
        wait = int(GEN_COOLDOWN - (time.monotonic() - last_gen.get(uid, -1e9)))
        if wait > 0:
            return await cb.answer(f"Iltimos, {wait} soniya kuting ⏳", show_alert=True)
        if db.orders_since(uid) >= USER_DAILY_MAX:
            return await cb.answer(f"Bugungi limit tugadi (kuniga {USER_DAILY_MAX} ta). Ertaga urinib ko'ring.",
                                   show_alert=True)
    if jobs >= QUEUE_MAX:
        return await cb.answer("Hozir bot juda band. 1–2 daqiqadan keyin urinib ko'ring ⏳", show_alert=True)
    busy.add(uid)  # darhol (await dan oldin): ikki marta bosilsa ham bitta buyruq o'tadi
    started = False
    try:
        topic, n = draft[0], int(cb.data.split(":")[1])
        db.clear_draft(uid)  # qoralama bir marta ishlatiladi
        await cb.answer()
        allow_free = db.free_orders_since() < FREE_DAILY_LIMIT  # kunlik umumiy bepul limit
        kind = db.claim(uid, admin, allow_free)
        if kind is None:  # bepul ham, kredit ham yo'q -> to'lov so'raymiz
            u = db.get_user(uid)
            blocked = bool(u and not u["free_used"] and not allow_free)
            db.set_pending(uid, topic, n, cb.message.message_id)
            if db.has_pending_payment(uid):
                return await cb.message.edit_text(
                    f"⏳ Oldingi chekingiz tekshirilmoqda.\n📌 Mavzu: <b>{escape(topic)}</b> ({n} slayd) saqlandi — "
                    "admin tasdiqlagach, avtomatik tayyorlanadi.")
            return await cb.message.edit_text(pay_text(topic, n, blocked), reply_markup=PAY_KB)
        last_gen[uid] = time.monotonic()
        if len(last_gen) > 50000:
            last_gen.clear()
        started = True
        await run_generation(cb.message.chat.id, uid, topic, n, kind, status=cb.message)  # busy ni o'zi tozalaydi
    finally:
        if not started:
            busy.discard(uid)


# ---------------------------------------------------------------- TO'LOV (CHEK)
# Xavfsizlik: faqat rasm (jpeg/png/webp) qabul qilinadi, hajmi cheklangan, bir chek ikki marta o'tmaydi.
@dp.callback_query(F.data == "pay:send")
async def pay_send(cb: CallbackQuery):
    await cb.answer()
    await note(cb.from_user.id, "📸 To'lov chekining <b>skrinshotini rasm sifatida</b> yuboring.")


MAX_RECEIPT = 10 * 1024 * 1024
RECEIPT_MIME = {"image/jpeg", "image/png", "image/webp"}


@dp.message(F.photo | (F.document & F.document.mime_type.in_(RECEIPT_MIME)))
async def got_receipt(m: Message):
    uid = m.from_user.id
    touch(m)
    if not admin_ids():
        return await note(uid, "⚠️ To'lovni qabul qilish hozircha sozlanmagan. Keyinroq urinib ko'ring.")
    u = db.get_user(uid)
    pend = db.get_pending(uid)  # bazada saqlangan mavzu (tarix tozalansa ham, bot qayta ishga tushsa ham)
    if not u["free_used"] and not pend and not is_admin_id(uid):
        return await note(uid, "🎁 Sizda hali <b>bepul</b> taqdimot bor — avval mavzu yozing, to'lov shart emas.")
    if m.photo:
        f, ftype = m.photo[-1], "photo"
    else:
        f, ftype = m.document, "doc"
    if (f.file_size or 0) > MAX_RECEIPT:
        return await note(uid, "⚠️ Rasm hajmi juda katta (10 MB gacha).")
    if db.has_pending_payment(uid):
        return await note(uid, "⏳ Oldingi chekingiz hali tekshirilmoqda. Iltimos, kuting.")
    if db.recent_payments_count(uid) >= 5:
        return await note(uid, "⚠️ Bugun juda ko'p chek yuborildi. Keyinroq urinib ko'ring yoki admin bilan bog'laning.")
    if db.receipt_used(f.file_unique_id):
        return await note(uid, "⚠️ Bu chek rasmi avval yuborilgan. Yangi to'lov chekini yuboring.")
    pid = db.create_payment(uid, f.file_id, f.file_unique_id, ftype,
                            pend[0] if pend else None, pend[1] if pend else None)
    p = db.get_payment(pid)
    sent = 0
    for admin in admin_ids():
        try:
            await send_receipt(admin, p)
            sent += 1
        except Exception:  # noqa: BLE001
            log.warning("Adminga chek yuborilmadi: %s", admin)
    if sent:
        await del_msg(uid, notes.pop(uid, None))  # '📸 chekni yuboring' ko'rsatmasi endi kerak emas
        pm = db.get_pending_msg(uid)
        if pm and pend:  # 'to'lov kerak' kartasi 'tekshirilmoqda' ga aylanadi (tugmasiz)
            try:
                await bot.edit_message_text(
                    f"⏳ Chekingiz tekshirilmoqda.\n📌 Mavzu: <b>{escape(pend[0])}</b> ({pend[1]} slayd) — "
                    "admin tasdiqlagach, avtomatik tayyorlanadi.", chat_id=uid, message_id=pm, reply_markup=None)
            except Exception:  # noqa: BLE001
                pass
        await note(uid, "✅ Chekingiz qabul qilindi. Admin tekshirgach, sizga xabar beraman.")
    else:
        db.decide_payment(pid, "rejected")
        await note(uid, "⚠️ Chekni adminga yetkazib bo'lmadi. Keyinroq qayta yuboring.")


@dp.message(F.document | F.video | F.audio | F.voice | F.video_note | F.animation)
async def reject_files(m: Message):
    await note(m.from_user.id, "⚠️ Chek faqat <b>rasm (skrinshot)</b> ko'rinishida qabul qilinadi.")


@dp.errors()
async def on_error(event: ErrorEvent):
    """Kutilmagan xatolar logga yoziladi; foydalanuvchiga ichki tafsilotlar ko'rsatilmaydi."""
    log.error("Kutilmagan xato: %r", event.exception, exc_info=event.exception)
    cb = getattr(event.update, "callback_query", None)
    if cb:
        try:
            await cb.answer("Xatolik yuz berdi. Qayta urinib ko'ring.", show_alert=True)
        except Exception:  # noqa: BLE001
            pass
    return True


# ---------------------------------------------------------------- ISHGA TUSHIRISH
def description_text() -> str:
    return ("🤖 AI yordamida mavzu bo'yicha tayyor PowerPoint (.pptx) taqdimot yasab beraman.\n\n"
            "✍️ Mavzuni yozing — 10, 15 yoki 20 slaydli taqdimotni 1–2 daqiqada oling\n"
            "🎁 Birinchi taqdimot — bepul\n"
            f"💳 Keyingilari — {money(PRICE)} so'm (slayd soni farqi yo'q)\n"
            "👤 Muqovada ismingiz chiqadi\n\n"
            "Boshlash uchun START ni bosing 👇")


async def setup_bot():
    """Bot profilidagi 'What can this bot do?' matni va buyruqlar menyusi."""
    try:
        await bot.set_my_description(description=description_text()[:512])
        await bot.set_my_short_description(short_description="AI yordamida mavzu bo'yicha tayyor taqdimot (PPTX) yasaydi. 1-taqdimot bepul!")
        user_cmds = [BotCommand(command="start", description="Botni boshlash"),
                     BotCommand(command="ism", description="Muqovadagi ismni o'zgartirish"),
                     BotCommand(command="id", description="Telegram ID ni ko'rish"),
                     BotCommand(command="help", description="Yordam")]
        await bot.set_my_commands(user_cmds)
        admin_cmds = user_cmds + [BotCommand(command="admin", description="Admin panel"),
                                  BotCommand(command="user", description="Foydalanuvchi ma'lumoti"),
                                  BotCommand(command="give", description="Kredit qo'shish")]
        for a in admin_ids():
            try:
                await bot.set_my_commands(admin_cmds, scope=BotCommandScopeChat(chat_id=a))
            except Exception:  # noqa: BLE001
                pass
    except Exception:  # noqa: BLE001
        log.exception("Bot profilini sozlab bo'lmadi")


async def main():
    if not OWNERS:
        log.warning("ADMIN_IDS sozlanmagan! To'lovlarni qabul qilib bo'lmaydi. .env ga ADMIN_IDS=... qo'shing.")
    for a in OWNERS:  # egalar bazada ham saqlanadi
        db.add_admin(a, 0)
    await bot.delete_webhook(drop_pending_updates=True)
    await setup_bot()
    await dp.start_polling(bot, allowed_updates=["message", "callback_query"])


if __name__ == "__main__":
    asyncio.run(main())
