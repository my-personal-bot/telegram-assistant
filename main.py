import ast
import asyncio
import io
import logging
import os
import re
from datetime import datetime, date, timedelta
from typing import Optional
from zoneinfo import ZoneInfo

import aiosqlite
import dateparser
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.exceptions import TelegramBadRequest
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    BotCommand,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
    FSInputFile,
)
from apscheduler.schedulers.asyncio import AsyncIOScheduler
from apscheduler.triggers.date import DateTrigger
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font

# -------------------- ENV & BASIC SETUP --------------------
load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_ID_RAW = os.getenv("ADMIN_ID", "").strip()

if not BOT_TOKEN:
    raise RuntimeError("BOT_TOKEN is not set. Put it into environment variables.")
if not ADMIN_ID_RAW.isdigit():
    raise RuntimeError("ADMIN_ID is not set or not a number. Put it into environment variables.")
ADMIN_ID = int(ADMIN_ID_RAW)

DB_PATH = os.getenv("DB_PATH", "data/bot.db")
_db_dir = os.path.dirname(DB_PATH)
if _db_dir:
    os.makedirs(_db_dir, exist_ok=True)

TZ = ZoneInfo("Europe/Samara")


def now_local() -> datetime:
    return datetime.now(TZ)


def now_local_iso() -> str:
    return now_local().isoformat()


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger("tg_personal_bot")

router = Router()
scheduler = AsyncIOScheduler(timezone=TZ)


# -------------------- HELPERS: ACCESS & UI --------------------
RUS_NUMBER_WORDS = {
    "одну": "1",
    "один": "1",
    "одно": "1",
    "две": "2",
    "два": "2",
    "три": "3",
    "четыре": "4",
    "пять": "5",
    "десять": "10",
    "пятнадцать": "15",
    "двадцать": "20",
    "тридцать": "30",
}


def normalize_russian_numerals(text: str) -> str:
    s = text
    # special phrases first
    s = re.sub(r"\bполчаса\b", "30 минут", s, flags=re.IGNORECASE)
    for word, num in RUS_NUMBER_WORDS.items():
        s = re.sub(rf"\b{re.escape(word)}\b", num, s, flags=re.IGNORECASE)
    return s


def eval_math_amount(expr: str) -> Optional[float]:
    s = (expr or "").strip().replace(",", ".")
    if not s:
        return None
    try:
        tree = ast.parse(s, mode="eval")
    except SyntaxError:
        return None

    allowed_nodes = (
        ast.Expression,
        ast.BinOp,
        ast.UnaryOp,
        ast.Constant,
        ast.Add,
        ast.Sub,
        ast.Mult,
        ast.Div,
        ast.UAdd,
        ast.USub,
    )

    for node in ast.walk(tree):
        if not isinstance(node, allowed_nodes):
            return None
        if isinstance(node, ast.Constant):
            if not isinstance(node.value, (int, float)):
                return None

    try:
        val = eval(compile(tree, "<expr>", "eval"), {"__builtins__": {}}, {})
    except Exception:
        return None
    if isinstance(val, bool):
        return None
    try:
        out = float(val)
    except (TypeError, ValueError):
        return None
    if not (out == out and out not in (float("inf"), float("-inf"))):
        return None
    return out


def parse_expense_line(raw: str) -> Optional[tuple[float, str, Optional[str]]]:
    s = (raw or "").strip()
    if not s:
        return None
    # number/expression at start
    m1 = re.match(r"^\((.+?)\)\s+(.+)$", s)
    if m1:
        amount = eval_math_amount(m1.group(1))
        rest = m1.group(2).strip()
    else:
        m1b = re.match(r"^(\d[\d\s]*[.,]?\d*|\d+(?:[.,]\d+)?)([+\-*/](?:.+))?\s+(.+)$", s)
        # simpler: try split on first whitespace, evaluate first token if math
        parts = s.split(maxsplit=1)
        if len(parts) >= 2:
            amount = eval_math_amount(parts[0])
            rest = parts[1].strip() if amount is not None else None
        else:
            amount = None
            rest = None
    if amount is not None and rest:
        rp = rest.split(maxsplit=1)
        category = rp[0]
        note = rp[1] if len(rp) > 1 else None
        return amount, category, note
    # number/expression at end
    m2 = re.match(r"^(.+?)\s+\((.+?)\)$", s)
    if m2:
        rest_parts = m2.group(1).strip()
        amount = eval_math_amount(m2.group(2))
    else:
        m2b = re.match(r"^(.+?)\s+(\d[\d\s]*[.,]?\d*(?:[+\-*/].+))$", s)
        if m2b:
            rest_parts = m2b.group(1).strip()
            amount = eval_math_amount(m2b.group(2))
        else:
            # try last token as number
            parts2 = s.rsplit(maxsplit=1)
            if len(parts2) == 2:
                amount = eval_math_amount(parts2[1])
                rest_parts = parts2[0].strip()
            else:
                amount = None
                rest_parts = None
    if amount is not None and rest_parts:
        rp = rest_parts.split(maxsplit=1)
        category = rp[0]
        note = rp[1] if len(rp) > 1 else None
        return amount, category, note
    return None


# Match the time indication in a reminder message, e.g. "завтра в 10:00", "через 5 минут".
# The remaining text is treated as the task itself (e.g. "позвонить").
REMIND_TIME_RE = re.compile(
    r"\b(?:"
    r"(?:завтра|сегодня|послезавтра)\s+в\s+\d{1,2}:\d{2}"
    r"|через\s+\d+(?:\s+(?:минуты?|минут|часы?|часов|час))?"
    r"|\d{1,2}:\d{2}"
    r")\b",
    flags=re.IGNORECASE,
)

DATEPARSER_SETTINGS = {
    "PREFER_DATES_FROM": "future",
    "TIMEZONE": "Europe/Samara",
    "RETURN_AS_TIMEZONE_AWARE": True,
}


def parse_reminder(raw: str) -> tuple[str, datetime]:
    """Return (task_text, run_at) from a reminder message.

    Separates the time expression from the task text before calling dateparser,
    normalizes Russian numeral words, is case-insensitive and supports 8:00 / 08:00.
    If no time expression is found, defaults to 1 hour from now.
    """
    normalized = normalize_russian_numerals(raw.strip())
    match = REMIND_TIME_RE.search(normalized)
    if match:
        time_part = match.group(0)
        # task text: remove the 'напомни' prefix (any case) and the time expression
        task_text = normalized[match.end():].strip(" ,.-") or normalized[:match.start()].strip(" ,.-")
        task_text = re.sub(r"^напомни\b\s*", "", task_text, flags=re.IGNORECASE).strip(" ,.-")
    else:
        time_part = "через 1 час"
        task_text = re.sub(r"^напомни\b\s*", "", normalized, flags=re.IGNORECASE).strip(" ,.-")

    parsed = dateparser.parse(time_part, languages=["ru"], settings=DATEPARSER_SETTINGS)
    if parsed is None:
        # last resort: try the whole normalized message without prefix
        cleaned = re.sub(r"^напомни\b\s*", "", normalized, flags=re.IGNORECASE)
        parsed = dateparser.parse(cleaned, languages=["ru"], settings=DATEPARSER_SETTINGS)
    if parsed is None:
        raise ValueError("Не удалось распознать время")
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=TZ)
    if not task_text:
        task_text = "Напоминание"
    return task_text, parsed


def is_admin(user_id: int) -> bool:
    return user_id == ADMIN_ID


def admin_only_filter():
    async def _filter(event) -> bool:
        if isinstance(event, Message):
            return is_admin(event.from_user.id)
        if isinstance(event, CallbackQuery):
            return is_admin(event.from_user.id)
        return False

    return _filter


def back_kb(target: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⬅️ Назад", callback_data=f"nav:{target}")]
        ]
    )


def home_button_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🏠 В меню", callback_data="nav:home")]
        ]
    )


def home_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="💰 Финансы", callback_data="nav:finance"),
                InlineKeyboardButton(text="✅ Привычки", callback_data="nav:habits"),
            ],
            [
                InlineKeyboardButton(text="📝 Заметки", callback_data="nav:notes"),
                InlineKeyboardButton(text="⏰ Напоминания", callback_data="nav:remind"),
            ],
            [
                InlineKeyboardButton(text="🔄 Обновить сводку", callback_data="nav:home"),
                InlineKeyboardButton(text="💾 Бэкап БД", callback_data="nav:backup"),
            ],
        ]
    )


def finance_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="➕ Добавить расход", callback_data="finance:add")],
            [InlineKeyboardButton(text="📊 Итоги за месяц", callback_data="finance:summary")],
            [InlineKeyboardButton(text="🧾 Последние расходы", callback_data="finance:recent")],
            [InlineKeyboardButton(text="📥 Выгрузить в Excel", callback_data="finance:excel")],
            [InlineKeyboardButton(text="🎯 Лимит на месяц", callback_data="finance:limit")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:home")],
        ]
    )


def habits_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="➕ Добавить привычку", callback_data="habits:add")],
            [InlineKeyboardButton(text="📋 Мои привычки", callback_data="habits:list")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:home")],
        ]
    )


def notes_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="➕ Добавить заметку", callback_data="notes:add")],
            [InlineKeyboardButton(text="📚 Список заметок", callback_data="notes:list")],
            [InlineKeyboardButton(text="🔍 Поиск заметок", callback_data="notes:search")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:home")],
        ]
    )


def remind_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="➕ Добавить напоминание", callback_data="remind:add")],
            [InlineKeyboardButton(text="📌 Активные", callback_data="remind:list")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:home")],
        ]
    )


WEEKDAYS_RU = [
    "Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота", "Воскресенье",
]
MONTHS_RU_SHORT = [
    "янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек",
]


def progress_bar(percent: int, length: int = 10) -> str:
    percent = max(0, min(100, percent))
    filled = int(round((percent / 100) * length))
    empty = length - filled
    return "🟩" * filled + "⬜" * empty


def budget_bar(percent: int, length: int = 10) -> str:
    percent = max(0, min(100, percent))
    color = "🟩" if percent < 70 else "🟨" if percent < 90 else "🟥"
    filled = int(round((percent / 100) * length))
    return color * filled + "⬜" * (length - filled)


def money_fmt(value: float) -> str:
    return f"<code>{value:,.2f}</code>".replace(",", " ")


def escape_html(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


async def get_monthly_limit(user_id: int) -> float:
    if DB is None:
        return 50000.0
    cur = await DB.execute("SELECT monthly_limit FROM settings WHERE user_id = ?", (user_id,))
    row = await cur.fetchone()
    return float(row["monthly_limit"]) if row else 50000.0


async def set_prompt(
    call: CallbackQuery,
    state: FSMContext,
    text: str,
    reply_markup: Optional[InlineKeyboardMarkup] = None,
) -> None:
    """Show an FSM prompt and remember its message_id for later cleanup."""
    try:
        prompt = await call.message.edit_text(
            text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
        )
    except Exception:
        prompt = await call.message.answer(
            text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
        )
    prompt_id = getattr(prompt, "message_id", call.message.message_id)
    await state.update_data(prompt_msg_id=prompt_id)
    await call.answer()


async def cleanup_flow_messages(message: Message, state: FSMContext) -> None:
    """Remove the FSM prompt and the user's answer after a successful result."""
    data = await state.get_data()
    prompt_msg_id = data.get("prompt_msg_id")
    if prompt_msg_id:
        try:
            await message.bot.delete_message(
                chat_id=message.chat.id, message_id=int(prompt_msg_id)
            )
        except Exception:
            pass
    try:
        await message.delete()
    except Exception:
        pass


def short_card(
    title: str,
    lines: list[str],
    undo_callback: Optional[str] = None,
    with_home_btn: bool = True,
) -> tuple[str, Optional[InlineKeyboardMarkup]]:
    body = "\n".join(lines)
    text = f"✨ <b>{escape_html(title)}</b>\n{body}"
    row: list[InlineKeyboardButton] = []
    if undo_callback:
        row.append(InlineKeyboardButton(text="❌ Отменить", callback_data=undo_callback))
    if with_home_btn:
        row.append(InlineKeyboardButton(text="🏠 В меню", callback_data="nav:home"))
    kb = InlineKeyboardMarkup(inline_keyboard=[row]) if row else None
    return text, kb


# -------------------- FSM STATES --------------------
class FinanceStates(StatesGroup):
    waiting_amount_category = State()
    waiting_limit = State()


class HabitStates(StatesGroup):
    waiting_name = State()


class NoteStates(StatesGroup):
    waiting_text = State()
    waiting_search = State()


class RemindStates(StatesGroup):
    waiting_text_time = State()


# -------------------- DB --------------------
DB: Optional[aiosqlite.Connection] = None


async def db_init():
    global DB
    DB = await aiosqlite.connect(DB_PATH)
    DB.row_factory = aiosqlite.Row
    await DB.execute("PRAGMA journal_mode=WAL;")
    await DB.execute("PRAGMA synchronous=NORMAL;")
    await DB.executescript(
        """
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            amount REAL NOT NULL,
            category TEXT NOT NULL,
            note TEXT,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS habits (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS habit_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            habit_id INTEGER NOT NULL,
            log_date TEXT NOT NULL,
            UNIQUE(habit_id, log_date)
        );

        CREATE TABLE IF NOT EXISTS notes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            text TEXT NOT NULL,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS reminders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            chat_id INTEGER NOT NULL,
            text TEXT NOT NULL,
            run_at TEXT NOT NULL,
            job_id TEXT NOT NULL,
            is_sent INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS settings (
            user_id INTEGER PRIMARY KEY,
            monthly_limit REAL NOT NULL DEFAULT 50000.0
        );
        """
    )
    await DB.commit()


async def db_close():
    global DB
    if DB:
        await DB.close()
        DB = None


# -------------------- REMINDERS (APSCHEDULER) --------------------
async def send_reminder_job(reminder_id: int):
    if DB is None:
        return
    cur = await DB.execute("SELECT * FROM reminders WHERE id = ?", (reminder_id,))
    row = await cur.fetchone()
    if not row:
        return
    if int(row["is_sent"]) == 1:
        return

    bot: Bot = scheduler._event_loop  # not used; we'll use global bot via app
    # send via stored chat_id
    try:
        from __main__ import bot as global_bot  # fallback not reliable
    except Exception:
        global_bot = None

    # Better: use scheduler's configured bot by storing in app state; simpler: re-create send by importing later.
    # We'll handle sending by passing bot instance through job args carefully.
    pass


# We'll store bot instance for scheduler jobs
BOT_INSTANCE: Optional[Bot] = None


async def _job_send_reminder(reminder_id: int):
    if DB is None or BOT_INSTANCE is None:
        return
    cur = await DB.execute("SELECT * FROM reminders WHERE id = ?", (reminder_id,))
    row = await cur.fetchone()
    if not row:
        return
    if int(row["is_sent"]) == 1:
        return
    chat_id = int(row["chat_id"])
    text = str(row["text"])
    msg = (
        "⏰ <b>Напоминание</b>\n"
        f"<blockquote>{escape_html(text)}</blockquote>"
    )
    try:
        await BOT_INSTANCE.send_message(chat_id=chat_id, text=msg, parse_mode=ParseMode.HTML)
    except Exception as e:
        logger.exception("Failed to send reminder %s: %s", reminder_id, e)
    await DB.execute("UPDATE reminders SET is_sent = 1 WHERE id = ?", (reminder_id,))
    await DB.commit()


def schedule_reminder_job(reminder_id: int, run_at: datetime):
    job_id = f"reminder_{reminder_id}"
    scheduler.add_job(
        _job_send_reminder,
        trigger=DateTrigger(run_date=run_at),
        id=job_id,
        args=[reminder_id],
        replace_existing=True,
        misfire_grace_time=60,
    )
    return job_id


async def load_pending_reminders():
    if DB is None:
        return
    now = now_local()
    cur = await DB.execute(
        "SELECT id, run_at, is_sent FROM reminders WHERE is_sent = 0"
    )
    rows = await cur.fetchall()
    for r in rows:
        run_at_raw = str(r["run_at"])
        try:
            run_at = datetime.fromisoformat(run_at_raw)
        except Exception:
            continue
        # Normalize naive datetimes to TZ for safety
        if run_at.tzinfo is None:
            run_at = run_at.replace(tzinfo=TZ)
        if run_at <= now:
            schedule_reminder_job(int(r["id"]), now + timedelta(seconds=2))
        else:
            schedule_reminder_job(int(r["id"]), run_at)


# -------------------- UI RENDERERS --------------------
async def render_home(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    today = now_local().date()
    month_prefix = today.strftime("%Y-%m")
    date_label = f"📅 {WEEKDAYS_RU[today.weekday()]}, {today.day} {MONTHS_RU_SHORT[today.month - 1]}"

    spent = 0.0
    habits_total = 0
    habits_done = 0
    reminders_today = 0

    if DB is not None:
        cur = await DB.execute(
            "SELECT COALESCE(SUM(amount), 0) AS s FROM expenses "
            "WHERE user_id = ? AND substr(created_at, 1, 7) = ?",
            (user_id, month_prefix),
        )
        row = await cur.fetchone()
        spent = float(row["s"]) if row else 0.0

        cur = await DB.execute("SELECT COUNT(*) AS c FROM habits WHERE user_id = ?", (user_id,))
        row = await cur.fetchone()
        habits_total = int(row["c"]) if row else 0
        if habits_total:
            cur = await DB.execute(
                "SELECT COUNT(*) AS c FROM habit_logs hl "
                "JOIN habits h ON h.id = hl.habit_id "
                "WHERE h.user_id = ? AND hl.log_date = ?",
                (user_id, today.isoformat()),
            )
            row = await cur.fetchone()
            habits_done = int(row["c"]) if row else 0

        cur = await DB.execute(
            "SELECT COUNT(*) AS c FROM reminders "
            "WHERE user_id = ? AND is_sent = 0 AND substr(run_at, 1, 10) = ?",
            (user_id, today.isoformat()),
        )
        row = await cur.fetchone()
        reminders_today = int(row["c"]) if row else 0

    limit = await get_monthly_limit(user_id)
    percent = int(min(100, (spent / limit) * 100)) if limit > 0 else 0
    bar = budget_bar(percent, 10)

    if habits_total:
        habits_line = f"✅ Привычки сегодня: <code>{habits_done} из {habits_total}</code>"
    else:
        habits_line = "✅ Привычки сегодня: пока не добавлены"

    text = (
        f"👋 <b>Привет, Андрей!</b>\n"
        f"{date_label}\n\n"
        f"💰 <b>Бюджет месяца</b>\n"
        f"Потрачено: {money_fmt(spent)} / {money_fmt(limit)}\n"
        f"{bar} <code>{percent}%</code>\n\n"
        f"{habits_line}\n"
        f"⏰ Напоминаний на сегодня: <code>{reminders_today}</code>\n\n"
        "Выбери раздел:"
    )
    return text, home_kb()


async def render_finance_home() -> tuple[str, InlineKeyboardMarkup]:
    text = (
        "💰 <b>Финансы</b>\n"
        "Быстро добавляй расходы и смотри итоги."
    )
    return text, finance_kb()


async def render_finance_summary(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("finance")
    today = now_local().date()
    month_start = today.replace(day=1).isoformat()
    cur = await DB.execute(
        "SELECT category, SUM(amount) as s FROM expenses WHERE user_id = ? AND date(created_at) >= date(?) GROUP BY category ORDER BY s DESC",
        (user_id, month_start),
    )
    rows = await cur.fetchall()
    total = sum(float(r["s"]) for r in rows) if rows else 0.0
    soft_goal = await get_monthly_limit(user_id)
    percent = int(min(100, (total / soft_goal) * 100)) if soft_goal > 0 else 0
    bar = progress_bar(percent, 10)

    lines = ["📊 <b>Итоги за месяц</b>", f"Потрачено: {money_fmt(total)}", f"Лимит: {money_fmt(soft_goal)}", f"{bar} <code>{percent}%</code>", ""]
    if not rows:
        lines.append("Пока нет расходов за этот месяц.")
    else:
        lines.append("<b>По категориям:</b>")
        for r in rows:
            cat = escape_html(str(r["category"]))
            lines.append(f"• <b>{cat}</b>: {money_fmt(float(r['s']))}")
    return "\n".join(lines), back_kb("finance")


async def render_finance_recent(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("finance")
    cur = await DB.execute(
        "SELECT id, amount, category, note, created_at FROM expenses WHERE user_id = ? ORDER BY id DESC LIMIT 10",
        (user_id,),
    )
    rows = await cur.fetchall()
    lines = ["🧾 <b>Последние расходы</b>", ""]
    if not rows:
        lines.append("Записей пока нет.")
    else:
        for r in rows:
            dt = str(r["created_at"])[:16].replace("T", " ")
            cat = escape_html(str(r["category"]))
            note = escape_html(str(r["note"])) if r["note"] else ""
            note_part = f' — <blockquote>{note}</blockquote>' if note else ""
            lines.append(f"• {dt} • <b>{cat}</b> • {money_fmt(float(r['amount']))}{note_part}")
    return "\n".join(lines), back_kb("finance")


def build_expenses_xlsx(rows: list, month_prefix: str) -> tuple[bytes, str]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Расходы"

    headers = ["Дата и время", "Категория", "Сумма", "Заметка"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for r in rows:
        dt = str(r["created_at"])[:16].replace("T", " ")
        ws.append([dt, str(r["category"]), float(r["amount"]), str(r["note"]) if r["note"] else ""])

    # Place the total row after all data rows; if there is no data, keep row 2 blank.
    total_row = max(len(rows) + 2, 3)
    while ws.max_row < total_row - 1:
        ws.append([None, None, None, None])
    ws.cell(row=total_row, column=1, value="Итого").font = Font(bold=True)
    total_cell = ws.cell(row=total_row, column=3, value=f"=SUM(C2:C{total_row - 1})")
    total_cell.font = Font(bold=True)
    total_cell.number_format = '#,##0.00'

    for row in ws.iter_rows(min_row=2, max_row=len(rows) + 1, min_col=3, max_col=3):
        for cell in row:
            cell.number_format = '#,##0.00'

    # Auto-ish column widths based on content, with reasonable caps.
    widths = {i: len(str(headers[i - 1])) for i in range(1, 5)}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            value = str(cell.value)
            if cell.data_type == "f":
                continue
            widths[cell.column] = max(widths.get(cell.column, 0), min(len(value), 80))
    for col, width in widths.items():
        ws.column_dimensions[chr(64 + col)].width = max(12, width + 2)

    buffer = io.BytesIO()
    wb.save(buffer)
    filename = f"expenses_{month_prefix.replace('-', '_')}.xlsx"
    return buffer.getvalue(), filename


async def render_habits_home() -> tuple[str, InlineKeyboardMarkup]:
    text = "✅ <b>Привычки</b>\nОтмечай выполнение и следи за прогрессом."
    return text, habits_kb()


async def render_habits_list(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("habits")
    cur = await DB.execute("SELECT id, name FROM habits WHERE user_id = ? ORDER BY id DESC", (user_id,))
    habits = await cur.fetchall()
    if not habits:
        return "✅ <b>Привычки</b>\nПока нет привычек. Добавь первую!", back_kb("habits")

    today = now_local().date().isoformat()
    # last 7 days window
    days = [(now_local().date() - timedelta(days=i)).isoformat() for i in range(6, -1, -1)]
    lines = ["✅ <b>Привычки</b>", "За последние 7 дней:", ""]
    for h in habits:
        hid = int(h["id"])
        name = escape_html(str(h["name"]))
        cur2 = await DB.execute(
            "SELECT log_date FROM habit_logs WHERE habit_id = ? AND log_date IN ({seq})".format(seq=",".join(["?"] * len(days))),
            (hid, *days),
        )
        done_set = {str(x["log_date"]) for x in await cur2.fetchall()}
        done_count = len(done_set)
        percent = int(round((done_count / 7) * 100))
        bar = progress_bar(percent, 7)
        mark = "✅" if today in done_set else "⬜"
        lines.append(f"<b>{name}</b> {mark}")
        lines.append(f"{bar} <code>{done_count}/7</code>")
        # toggle button
    # Build keyboard with toggles
    buttons = []
    for h in habits:
        hid = int(h["id"])
        name = str(h["name"])
        # check today
        cur3 = await DB.execute("SELECT 1 FROM habit_logs WHERE habit_id = ? AND log_date = ?", (hid, today))
        exists = await cur3.fetchone()
        label = f"{'✅' if exists else '➕'} {name[:18]}"
        buttons.append([InlineKeyboardButton(text=label, callback_data=f"habit:toggle:{hid}")])
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:habits")])
    kb = InlineKeyboardMarkup(inline_keyboard=buttons)
    return "\n".join(lines), kb


async def render_notes_home() -> tuple[str, InlineKeyboardMarkup]:
    text = "📝 <b>Заметки</b>\nХрани короткие мысли и важное."
    return text, notes_kb()


def notes_delete_kb(rows: list, per_row: int = 3) -> InlineKeyboardMarkup:
    buttons = []
    row: list[InlineKeyboardButton] = []
    for r in rows:
        nid = int(r["id"])
        row.append(InlineKeyboardButton(text=f"🗑 Удалить #{nid}", callback_data=f"note:del:{nid}"))
        if len(row) >= per_row:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:notes")])
    return InlineKeyboardMarkup(inline_keyboard=buttons)


async def render_notes_list(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("notes")
    cur = await DB.execute("SELECT id, text, created_at FROM notes WHERE user_id = ? ORDER BY id DESC LIMIT 15", (user_id,))
    rows = await cur.fetchall()
    lines = ["📚 <b>Список заметок</b>", ""]
    if not rows:
        return "\n".join(lines + ["Пока нет заметок."]), back_kb("notes")
    for r in rows:
        dt = str(r["created_at"])[:10]
        t = escape_html(str(r["text"]))
        lines.append(f"• <b>#{r['id']}</b> <code>{dt}</code>\n  <blockquote>{t}</blockquote>")
    return "\n".join(lines), notes_delete_kb(rows)


async def render_notes_search(user_id: int, query: str) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("notes")
    cur = await DB.execute("SELECT id, text, created_at FROM notes WHERE user_id = ? ORDER BY id DESC", (user_id,))
    rows = await cur.fetchall()
    needle = query.strip().lower()
    found = [r for r in rows if needle in str(r["text"]).lower()] if needle else []
    lines = [f"🔍 <b>Результаты поиска</b>: <code>{escape_html(query)}</code>", ""]
    if not found:
        lines.append("Совпадений нет.")
        return "\n".join(lines), back_kb("notes")
    lines.append(f"Найдено: <code>{len(found)}</code>")
    for r in found[:30]:
        dt = str(r["created_at"])[:10]
        t = escape_html(str(r["text"]))
        lines.append(f"• <b>#{r['id']}</b> <code>{dt}</code>\n  <blockquote>{t}</blockquote>")
    if len(found) > 30:
        lines.append("Показаны первые 30 совпадений.")
    return "\n".join(lines), notes_delete_kb(found[:30])


async def render_remind_home() -> tuple[str, InlineKeyboardMarkup]:
    text = "⏰ <b>Напоминания</b>\nСоздавай напоминания в свободной форме."
    return text, remind_kb()


async def render_remind_list(user_id: int) -> tuple[str, InlineKeyboardMarkup]:
    if DB is None:
        return "Ошибка БД.", back_kb("remind")
    cur = await DB.execute(
        "SELECT id, text, run_at, is_sent FROM reminders WHERE user_id = ? ORDER BY id DESC LIMIT 20",
        (user_id,),
    )
    rows = await cur.fetchall()
    lines = ["📌 <b>Активные/последние напоминания</b>", ""]
    active_found = False
    for r in rows:
        if int(r["is_sent"]) == 1:
            continue
        active_found = True
        run_at = str(r["run_at"])[:16].replace("T", " ")
        t = escape_html(str(r["text"]))
        lines.append(f"• <code>{run_at}</code> — <blockquote>{t}</blockquote>")
    if not active_found:
        lines.append("Активных напоминаний нет.")
    return "\n".join(lines), back_kb("remind")


# -------------------- HANDLERS: COMMANDS --------------------
@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    text, kb = await render_home(message.from_user.id)
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("finance"))
async def cmd_finance(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    text, kb = await render_finance_home()
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("habits"))
async def cmd_habits(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    text, kb = await render_habits_home()
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("notes"))
async def cmd_notes(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    text, kb = await render_notes_home()
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("find"))
async def cmd_find(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    parts = (message.text or "").split(maxsplit=1)
    query = parts[1].strip() if len(parts) > 1 else ""
    if not query:
        await state.set_state(NoteStates.waiting_search)
        prompt = await message.answer(
            "🔍 <b>Поиск заметок</b>\nОтправь слово или <code>#тег</code> для поиска.",
            parse_mode=ParseMode.HTML,
            reply_markup=back_kb("notes"),
        )
        await state.update_data(prompt_msg_id=prompt.message_id)
        return
    await state.set_state(NoteStates.waiting_search)
    await state.update_data(note_search_query=query)
    text, kb = await render_notes_search(message.from_user.id, query)
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("remind"))
async def cmd_remind(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    text, kb = await render_remind_home()
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.message(Command("backup"))
async def cmd_backup(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await message.answer("Доступ запрещён.")
        return
    await state.clear()
    try:
        await message.answer_document(FSInputFile(DB_PATH), caption="📦 <b>Бэкап базы</b>", parse_mode=ParseMode.HTML)
    except Exception as e:
        await message.answer(f"Не удалось отправить файл: <code>{escape_html(str(e))}</code>", parse_mode=ParseMode.HTML)


# -------------------- CALLBACK NAV --------------------
@router.callback_query(F.data.startswith("nav:"))
async def on_nav(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    target = call.data.split("nav:", 1)[1]
    is_home = target == "home"

    if target == "home":
        text, kb = await render_home(call.from_user.id)
    elif target == "finance":
        text, kb = await render_finance_home()
    elif target == "habits":
        text, kb = await render_habits_home()
    elif target == "notes":
        text, kb = await render_notes_home()
    elif target == "remind":
        text, kb = await render_remind_home()
    elif target == "backup":
        try:
            await call.message.answer_document(FSInputFile(DB_PATH), caption="📦 <b>Бэкап базы</b>", parse_mode=ParseMode.HTML)
        except Exception as e:
            await call.message.answer(f"Не удалось отправить файл: <code>{escape_html(str(e))}</code>", parse_mode=ParseMode.HTML)
        await call.answer()
        return
    else:
        text, kb = "Неизвестный раздел.", home_kb()

    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except TelegramBadRequest:
        if is_home:
            await call.answer("Сводка актуальна ✅")
        else:
            await call.answer()
        return
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


# -------------------- FINANCE FLOW --------------------
@router.callback_query(F.data == "finance:add")
async def finance_add_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(FinanceStates.waiting_amount_category)
    text = (
        "➕ <b>Добавить расход</b>\n"
        "Отправь сообщение в формате:\n"
        "<code>450 кофе</code> или <code>1200 такси заметка</code>"
    )
    await set_prompt(call, state, text, back_kb("finance"))


@router.message(FinanceStates.waiting_amount_category)
async def finance_add_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    raw = (message.text or "").strip()
    if not raw:
        await message.answer("Сообщение пустое.", parse_mode=ParseMode.HTML)
        return
    parsed_one = parse_expense_line(raw)
    if not parsed_one:
        await message.answer(
            "Нужно минимум: <code>сумма категория</code>. Пример: <code>450 кофе</code> или <code>1500+350 такси</code>",
            parse_mode=ParseMode.HTML,
        )
        return
    amount, category, note = parsed_one
    cur = await DB.execute(
        "INSERT INTO expenses (user_id, amount, category, note, created_at) VALUES (?, ?, ?, ?, ?)",
        (message.from_user.id, amount, category, note, now_local_iso()),
    )
    await DB.commit()
    exp_id = cur.lastrowid
    await cleanup_flow_messages(message, state)

    lines = [
        f"Сумма: {money_fmt(amount)}",
        f"Категория: <b>{escape_html(category)}</b>",
    ]
    if note:
        lines.append(f"Заметка: <blockquote>{escape_html(note)}</blockquote>")
    text, kb = short_card("Расход добавлен", lines, undo_callback=f"undo:expense:{exp_id}")
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await state.clear()


@router.callback_query(F.data == "finance:summary")
async def finance_summary_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    text, kb = await render_finance_summary(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data == "finance:recent")
async def finance_recent_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    text, kb = await render_finance_recent(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data == "finance:excel")
async def finance_excel_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    if DB is None:
        await call.answer("Ошибка БД.", show_alert=True)
        return
    month_prefix = now_local().strftime("%Y-%m")
    cur = await DB.execute(
        "SELECT amount, category, note, created_at FROM expenses "
        "WHERE user_id = ? AND substr(created_at, 1, 7) = ? ORDER BY created_at ASC, id ASC",
        (call.from_user.id, month_prefix),
    )
    rows = await cur.fetchall()
    file_bytes, filename = build_expenses_xlsx(rows, month_prefix)
    caption = f"📥 <b>Расходы за {month_prefix}</b> • записей: <code>{len(rows)}</code>"
    await call.message.answer_document(
        BufferedInputFile(file_bytes, filename=filename),
        caption=caption,
        parse_mode=ParseMode.HTML,
    )
    await call.answer()


@router.callback_query(F.data == "finance:limit")
async def finance_limit_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(FinanceStates.waiting_limit)
    current = await get_monthly_limit(call.from_user.id)
    text = (
        "🎯 <b>Лимит на месяц</b>\n"
        f"Текущий лимит: {money_fmt(current)}\n"
        "Отправь новое число (например, <code>60000</code> или <code>60000.50</code>)."
    )
    await set_prompt(call, state, text, back_kb("finance"))


@router.message(FinanceStates.waiting_limit)
async def finance_limit_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    raw = (message.text or "").strip().replace(",", ".")
    try:
        limit = float(raw)
    except ValueError:
        await message.answer("Нужно число. Пример: <code>60000</code>", parse_mode=ParseMode.HTML)
        return
    if limit <= 0:
        await message.answer("Лимит должен быть больше нуля.", parse_mode=ParseMode.HTML)
        return
    await DB.execute(
        "INSERT INTO settings (user_id, monthly_limit) VALUES (?, ?) "
        "ON CONFLICT(user_id) DO UPDATE SET monthly_limit = excluded.monthly_limit",
        (message.from_user.id, limit),
    )
    await DB.commit()
    await cleanup_flow_messages(message, state)
    text, kb = short_card("Лимит обновлён", [f"Новый лимит: {money_fmt(limit)}"])
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await state.clear()


# -------------------- HABITS FLOW --------------------
@router.callback_query(F.data == "habits:add")
async def habits_add_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(HabitStates.waiting_name)
    text = "➕ <b>Добавить привычку</b>\nОтправь название привычки одним сообщением."
    await set_prompt(call, state, text, back_kb("habits"))


@router.message(HabitStates.waiting_name)
async def habits_add_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    name = (message.text or "").strip()
    if not name:
        await message.answer("Название не может быть пустым.")
        return
    await DB.execute(
        "INSERT INTO habits (user_id, name, created_at) VALUES (?, ?, ?)",
        (message.from_user.id, name, now_local_iso()),
    )
    await DB.commit()
    await cleanup_flow_messages(message, state)
    text, kb = short_card("Привычка добавлена", [f"Название: <b>{escape_html(name)}</b>"])
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await state.clear()


@router.callback_query(F.data == "habits:list")
async def habits_list_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    text, kb = await render_habits_list(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data.startswith("habit:toggle:"))
async def habit_toggle_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    hid = int(call.data.split(":")[2])
    today = now_local().date().isoformat()
    # check ownership
    cur = await DB.execute("SELECT id FROM habits WHERE id = ? AND user_id = ?", (hid, call.from_user.id))
    if not await cur.fetchone():
        await call.answer("Не найдено.", show_alert=True)
        return
    cur2 = await DB.execute("SELECT id FROM habit_logs WHERE habit_id = ? AND log_date = ?", (hid, today))
    existing = await cur2.fetchone()
    if existing:
        await DB.execute("DELETE FROM habit_logs WHERE id = ?", (existing["id"],))
        await DB.commit()
        await call.answer("Снято за сегодня.")
    else:
        try:
            await DB.execute("INSERT INTO habit_logs (habit_id, log_date) VALUES (?, ?)", (hid, today))
            await DB.commit()
            await call.answer("Отмечено ✅")
        except Exception:
            await call.answer("Уже отмечено.")
    # refresh list
    text, kb = await render_habits_list(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        pass


# -------------------- NOTES FLOW --------------------
@router.callback_query(F.data == "notes:add")
async def notes_add_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(NoteStates.waiting_text)
    text = "➕ <b>Добавить заметку</b>\nОтправь текст заметки одним сообщением."
    await set_prompt(call, state, text, back_kb("notes"))


@router.message(NoteStates.waiting_text)
async def notes_add_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    text_note = (message.text or "").strip()
    if not text_note:
        await message.answer("Заметка не может быть пустой.")
        return
    cur = await DB.execute(
        "INSERT INTO notes (user_id, text, created_at) VALUES (?, ?, ?)",
        (message.from_user.id, text_note, now_local_iso()),
    )
    await DB.commit()
    note_id = cur.lastrowid
    await cleanup_flow_messages(message, state)
    text, kb = short_card(
        "Заметка сохранена",
        [f"<blockquote>{escape_html(text_note)}</blockquote>"],
        undo_callback=f"undo:note:{note_id}",
    )
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await state.clear()


@router.callback_query(F.data == "notes:list")
async def notes_list_cb(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    text, kb = await render_notes_list(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data == "notes:search")
async def notes_search_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(NoteStates.waiting_search)
    text = "🔍 <b>Поиск заметок</b>\nОтправь слово или <code>#тег</code> для поиска."
    await set_prompt(call, state, text, back_kb("notes"))


@router.message(NoteStates.waiting_search)
async def notes_search_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    query = (message.text or "").strip()
    if not query:
        await message.answer("Отправь слово или <code>#тег</code>.", parse_mode=ParseMode.HTML)
        return
    await state.update_data(note_search_query=query)
    await cleanup_flow_messages(message, state)
    text, kb = await render_notes_search(message.from_user.id, query)
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


@router.callback_query(F.data.startswith("note:del:"))
async def note_delete_cb(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    try:
        nid = int(call.data.split(":", 2)[2])
    except (ValueError, IndexError):
        await call.answer("Некорректный ID.", show_alert=True)
        return
    cur = await DB.execute("DELETE FROM notes WHERE id = ? AND user_id = ?", (nid, call.from_user.id))
    await DB.commit()
    if cur.rowcount == 0:
        await call.answer("Не найдено или уже удалено.", show_alert=True)
        return
    await call.answer("Заметка удалена.")
    data = await state.get_data()
    query = data.get("note_search_query")
    if query:
        text, kb = await render_notes_search(call.from_user.id, str(query))
    else:
        text, kb = await render_notes_list(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)


# -------------------- REMINDERS FLOW --------------------
@router.callback_query(F.data == "remind:add")
async def remind_add_start(call: CallbackQuery, state: FSMContext):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(RemindStates.waiting_text_time)
    text = (
        "➕ <b>Добавить напоминание</b>\n"
        "Отправь в формате:\n"
        "<code>напомни завтра в 10:00 позвонить маме</code>"
    )
    await set_prompt(call, state, text, back_kb("remind"))


@router.message(RemindStates.waiting_text_time)
async def remind_add_receive(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    raw = (message.text or "").strip()
    if not raw:
        await message.answer("Сообщение пустое.")
        return

    try:
        reminder_text, parsed = parse_reminder(raw)
    except ValueError:
        await message.answer(
            "Не удалось распознать дату/время. Пример:\n<code>напомни завтра в 10:00 позвонить маме</code>",
            parse_mode=ParseMode.HTML,
        )
        return

    if parsed <= now_local():
        await message.answer("Время должно быть в будущем. Попробуй ещё раз.", parse_mode=ParseMode.HTML)
        return

    cur = await DB.execute(
        "INSERT INTO reminders (user_id, chat_id, text, run_at, job_id, is_sent, created_at) VALUES (?, ?, ?, ?, ?, 0, ?)",
        (message.from_user.id, message.chat.id, reminder_text, parsed.isoformat(), "", now_local_iso()),
    )
    await DB.commit()
    rid = cur.lastrowid
    job_id = schedule_reminder_job(rid, parsed)
    await DB.execute("UPDATE reminders SET job_id = ? WHERE id = ?", (job_id, rid))
    await DB.commit()
    await cleanup_flow_messages(message, state)

    lines = [
        f"Когда: <code>{parsed.strftime('%Y-%m-%d %H:%M')}</code>",
        f"Текст: <blockquote>{escape_html(reminder_text)}</blockquote>",
    ]
    text, kb = short_card("Напоминание создано", lines, undo_callback=f"undo:reminder:{rid}")
    await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await state.clear()


@router.callback_query(F.data == "remind:list")
async def remind_list_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    text, kb = await render_remind_list(call.from_user.id)
    try:
        await call.message.edit_text(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    except Exception:
        await call.message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
    await call.answer()


# -------------------- UNDO HANDLERS --------------------
@router.callback_query(F.data.startswith("undo:"))
async def undo_cb(call: CallbackQuery):
    if not is_admin(call.from_user.id):
        await call.answer("Нет доступа.", show_alert=True)
        return
    parts = call.data.split(":")
    if len(parts) != 3:
        await call.answer("Некорректная операция.")
        return
    kind, sid = parts[1], parts[2]
    try:
        rid = int(sid)
    except ValueError:
        await call.answer("Некорректный ID.")
        return

    if kind == "expense":
        cur = await DB.execute("DELETE FROM expenses WHERE id = ? AND user_id = ?", (rid, call.from_user.id))
        await DB.commit()
        if cur.rowcount > 0:
            await call.answer("Расход удалён.")
            try:
                await call.message.edit_text(
                    "↩️ <b>Расход отменён</b>",
                    parse_mode=ParseMode.HTML,
                    reply_markup=home_button_kb(),
                )
            except Exception:
                pass
        else:
            await call.answer("Не найдено или уже удалено.")
    elif kind == "expenses_batch":
        raw_ids = sid
        try:
            ids = [int(x.strip()) for x in raw_ids.split(",") if x.strip()]
        except ValueError:
            await call.answer("Некорректный список.", show_alert=True)
            return
        if not ids:
            await call.answer("Нет записей.", show_alert=True)
            return
        placeholders = ",".join(["?"] * len(ids))
        params = [*ids, call.from_user.id]
        cur = await DB.execute(
            f"DELETE FROM expenses WHERE id IN ({placeholders}) AND user_id = ?",
            params,
        )
        await DB.commit()
        removed = cur.rowcount
        await call.answer(f"Отменено: {removed} шт.")
        try:
            await call.message.edit_text(
                f"↩️ <b>Пакет расходов отменён</b> ({removed} шт.)",
                parse_mode=ParseMode.HTML,
                reply_markup=home_button_kb(),
            )
        except Exception:
            pass
    elif kind == "note":
        cur = await DB.execute("DELETE FROM notes WHERE id = ? AND user_id = ?", (rid, call.from_user.id))
        await DB.commit()
        if cur.rowcount > 0:
            await call.answer("Заметка удалена.")
            try:
                await call.message.edit_text(
                    "↩️ <b>Заметка удалена</b>",
                    parse_mode=ParseMode.HTML,
                    reply_markup=home_button_kb(),
                )
            except Exception:
                pass
        else:
            await call.answer("Не найдено или уже удалено.")
    elif kind == "reminder":
        cur = await DB.execute("SELECT job_id FROM reminders WHERE id = ? AND user_id = ?", (rid, call.from_user.id))
        row = await cur.fetchone()
        if not row:
            await call.answer("Не найдено.")
            return
        job_id = str(row["job_id"])
        try:
            if job_id:
                scheduler.remove_job(job_id)
        except Exception:
            pass
        await DB.execute("DELETE FROM reminders WHERE id = ? AND user_id = ?", (rid, call.from_user.id))
        await DB.commit()
        await call.answer("Напоминание отменено.")
        try:
            await call.message.edit_text(
                "↩️ <b>Напоминание отменено</b>",
                parse_mode=ParseMode.HTML,
                reply_markup=home_button_kb(),
            )
        except Exception:
            pass
    else:
        await call.answer("Неизвестный тип.")


# -------------------- FALLBACK: QUICK INPUTS (optional convenience) --------------------
@router.message(F.text)
async def fallback_quick_inputs(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        return
    if await state.get_state() is not None:
        return  # let state handlers process

    text_raw = (message.text or "").strip()

    if text_raw.lower().startswith("напомни"):
        try:
            reminder_text, parsed = parse_reminder(text_raw)
        except ValueError:
            await message.answer(
                "Не понял время. Пример: <code>напомни завтра в 10:00 позвонить</code>",
                parse_mode=ParseMode.HTML,
            )
            return
        if parsed <= now_local():
            await message.answer("Время должно быть в будущем.", parse_mode=ParseMode.HTML)
            return
        cur = await DB.execute(
            "INSERT INTO reminders (user_id, chat_id, text, run_at, job_id, is_sent, created_at) VALUES (?, ?, ?, ?, ?, 0, ?)",
            (message.from_user.id, message.chat.id, reminder_text, parsed.isoformat(), "", now_local_iso()),
        )
        await DB.commit()
        rid = cur.lastrowid
        job_id = schedule_reminder_job(rid, parsed)
        await DB.execute("UPDATE reminders SET job_id = ? WHERE id = ?", (job_id, rid))
        await DB.commit()
        lines = [
            f"Когда: <code>{parsed.strftime('%Y-%m-%d %H:%M')}</code>",
            f"Текст: <blockquote>{escape_html(reminder_text)}</blockquote>",
        ]
        text, kb = short_card("Напоминание создано", lines, undo_callback=f"undo:reminder:{rid}")
        await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
        return

    # Multi-line: try batch expenses if >=2 non-empty lines, or split by comma (not decimal comma)
    candidates: list[str] = []
    non_empty_lines = [ln.strip() for ln in text_raw.splitlines() if ln.strip()]
    if len(non_empty_lines) >= 2:
        candidates = non_empty_lines
    else:
        # split by comma only when followed by space + non-digit (avoid decimal like 450,50)
        parts_by_comma = [p.strip() for p in re.split(r",\s*(?!\d)", text_raw) if p.strip()]
        if len(parts_by_comma) >= 2:
            candidates = parts_by_comma

    if len(candidates) >= 2:
        parsed_lines: list[tuple[float, str, Optional[str], str]] = []
        all_expense = True
        for ln in candidates:
            pe = parse_expense_line(ln)
            if pe is None:
                all_expense = False
                break
            parsed_lines.append((pe[0], pe[1], pe[2], ln))
        if all_expense and parsed_lines:
            ids: list[int] = []
            total = 0.0
            for amount, category, note, _ln in parsed_lines:
                cur = await DB.execute(
                    "INSERT INTO expenses (user_id, amount, category, note, created_at) VALUES (?, ?, ?, ?, ?)",
                    (message.from_user.id, amount, category, note, now_local_iso()),
                )
                await DB.commit()
                ids.append(int(cur.lastrowid))
                total += float(amount)
            lines_out = [f"Добавлено позиций: <code>{len(ids)}</code>", f"Итого: {money_fmt(total)}", ""]
            for (amount, category, note, _ln), eid in zip(parsed_lines, ids):
                cat_show = escape_html(category)
                note_show = f' <blockquote>{escape_html(note)}</blockquote>' if note else ""
                lines_out.append(f"• #{eid} <b>{cat_show}</b> — {money_fmt(amount)}{note_show}")
            batch_key = ",".join(str(x) for x in ids)
            text, kb = short_card(
                "Расходы добавлены",
                lines_out,
                undo_callback=f"undo:expenses_batch:{batch_key}",
            )
            await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
            return
        # if not all parsed as expenses, fall through to note/single parsing below
        if len(non_empty_lines) >= 2:
            # original multi-line that is not expenses -> save as note
            cur = await DB.execute(
                "INSERT INTO notes (user_id, text, created_at) VALUES (?, ?, ?)",
                (message.from_user.id, text_raw, now_local_iso()),
            )
            await DB.commit()
            note_id = cur.lastrowid
            text, kb = short_card(
                "Заметка сохранена",
                [f"<blockquote>{escape_html(text_raw)}</blockquote>"],
                undo_callback=f"undo:note:{note_id}",
            )
            await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
            return

    # Single-line expense with parser
    pe = parse_expense_line(text_raw)
    if pe is not None:
        amount, category, note = pe
        cur = await DB.execute(
            "INSERT INTO expenses (user_id, amount, category, note, created_at) VALUES (?, ?, ?, ?, ?)",
            (message.from_user.id, amount, category, note, now_local_iso()),
        )
        await DB.commit()
        exp_id = cur.lastrowid
        lines = [f"Сумма: {money_fmt(amount)}", f"Категория: <b>{escape_html(category)}</b>"]
        if note:
            lines.append(f"Заметка: <blockquote>{escape_html(note)}</blockquote>")
        text, kb = short_card("Расход добавлен", lines, undo_callback=f"undo:expense:{exp_id}")
        await message.answer(text, parse_mode=ParseMode.HTML, reply_markup=kb)
        return


# -------------------- MAIN --------------------
async def set_commands(bot: Bot):
    commands = [
        BotCommand(command="start", description="Главный экран"),
        BotCommand(command="finance", description="Финансы"),
        BotCommand(command="habits", description="Привычки"),
        BotCommand(command="notes", description="Заметки"),
        BotCommand(command="remind", description="Напоминания"),
        BotCommand(command="backup", description="Скачать базу"),
    ]
    await bot.set_my_commands(commands)


async def main():
    global BOT_INSTANCE
    await db_init()

    bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    BOT_INSTANCE = bot

    dp = Dispatcher()
    dp.include_router(router)

    await set_commands(bot)
    scheduler.start()
    await load_pending_reminders()

    logger.info("Bot started (long polling). Admin ID: %s", ADMIN_ID)
    try:
        await dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())
    finally:
        scheduler.shutdown(wait=False)
        await db_close()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())