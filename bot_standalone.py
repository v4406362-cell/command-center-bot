"""
Telegram Command Center Bot — Standalone version for VPS/Railway/Render.

Two modes of Google Sheets authentication:
  1. Service Account (GOOGLE_CREDENTIALS_JSON env var — base64 encoded JSON key)
  2. OAuth2 (credentials.json file — run `python bot_standalone.py --auth` first)

Required env vars:
  TELEGRAM_BOT_TOKEN  — Telegram bot token from @BotFather
  OPENAI_API_KEY      — OpenAI API key

For Service Account mode:
  GOOGLE_CREDENTIALS_JSON — Base64-encoded service account JSON key

For OAuth2 mode:
  Place credentials.json (OAuth client) in the bot directory
  Run: python bot_standalone.py --auth
  This creates token.json for subsequent runs

Optional:
  SPREADSHEET_ID      — Google Sheets spreadsheet ID (default: your spreadsheet)
  ALLOWED_USERS       — Comma-separated Telegram user IDs (for security)
"""

import asyncio
import base64
import json
import logging
import os
import re
import sys
import tempfile
from datetime import date
from pathlib import Path
from typing import Optional

import gspread
from openai import AsyncOpenAI
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Update,
)
from telegram.constants import ParseMode
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
)

# ─────────────────────────────────────────────
# Logging
# ─────────────────────────────────────────────
logging.basicConfig(
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# ─────────────────────────────────────────────
# Constants
# ─────────────────────────────────────────────
SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID", "1XqgMo0ZFTYSCaK5XXoNkzI5cfeq48Vm5JaBuHEK4b9I")
PROJECTS = ["Эксперт Дима", "Эксперт Влада", "Онлайн-школа"]
AWAITING_PROJECT = 1

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]

STATUS_EMOJI = {
    "backlog": "⚪", "todo": "🔵", "in progress": "🟡",
    "done": "🟢", "cancelled": "🔴",
}
PRIORITY_EMOJI = {"high": "🔴", "medium": "🟡", "low": "🟢"}

# Allowed users (empty = everyone)
ALLOWED_USERS = set()
_allowed_str = os.environ.get("ALLOWED_USERS", "")
if _allowed_str:
    ALLOWED_USERS = {int(uid.strip()) for uid in _allowed_str.split(",") if uid.strip()}


# ─────────────────────────────────────────────
# MarkdownV2 escaping
# ─────────────────────────────────────────────
_MD2_SPECIAL = r"\_*[]()~`>#+-=|{}.!"

def esc(text: str) -> str:
    if not text:
        return ""
    for ch in _MD2_SPECIAL:
        text = text.replace(ch, f"\\{ch}")
    return text

def md_link(title: str, url: str) -> str:
    safe_title = esc(title)
    safe_url = url.replace("(", "\\(").replace(")", "\\)")
    return f"[{safe_title}]({safe_url})"


# ─────────────────────────────────────────────
# Access control
# ─────────────────────────────────────────────
def check_user(update: Update) -> bool:
    if not ALLOWED_USERS:
        return True
    user_id = update.effective_user.id if update.effective_user else None
    return user_id in ALLOWED_USERS


# ─────────────────────────────────────────────
# Google Sheets via gspread
# ─────────────────────────────────────────────
_gc: Optional[gspread.Client] = None
_spreadsheet: Optional[gspread.Spreadsheet] = None


def init_google_sheets():
    """Initialize Google Sheets client."""
    global _gc, _spreadsheet

    creds_b64 = os.environ.get("GOOGLE_CREDENTIALS_JSON", "")
    bot_dir = Path(__file__).parent

    if creds_b64:
        # Mode 1: Service Account (env var — base64 or raw JSON)
        logger.info("Using Service Account authentication")
        # Try raw JSON first, then base64
        if creds_b64.strip().startswith("{"):
            creds_data = json.loads(creds_b64)
        else:
            # Fix padding if needed
            padded = creds_b64 + "=" * (-len(creds_b64) % 4)
            creds_json = base64.b64decode(padded).decode("utf-8")
            creds_data = json.loads(creds_json)

        # Write to temp file for gspread
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            json.dump(creds_data, f)
            creds_path = f.name

        _gc = gspread.service_account(filename=creds_path, scopes=SCOPES)
        os.unlink(creds_path)

    elif (bot_dir / "token.json").exists():
        # Mode 2: OAuth2 with saved token
        logger.info("Using OAuth2 authentication (token.json)")
        from google.oauth2.credentials import Credentials
        from google.auth.transport.requests import Request

        creds = Credentials.from_authorized_user_file(
            str(bot_dir / "token.json"), SCOPES
        )
        if creds.expired and creds.refresh_token:
            creds.refresh(Request())
            # Save refreshed token
            with open(bot_dir / "token.json", "w") as f:
                f.write(creds.to_json())

        _gc = gspread.authorize(creds)

    else:
        raise RuntimeError(
            "No Google credentials found!\n"
            "Either set GOOGLE_CREDENTIALS_JSON env var (base64 service account key)\n"
            "or run: python bot_standalone.py --auth"
        )

    _spreadsheet = _gc.open_by_key(SPREADSHEET_ID)
    logger.info(f"Connected to spreadsheet: {_spreadsheet.title}")


def get_sheet(name: str) -> gspread.Worksheet:
    """Get a worksheet by name."""
    return _spreadsheet.worksheet(name)


async def read_all_tasks() -> list[dict]:
    """Read all tasks from TASKS sheet."""
    loop = asyncio.get_event_loop()
    sheet = get_sheet("TASKS")
    records = await loop.run_in_executor(None, sheet.get_all_records)
    return records


async def read_file_index() -> list[dict]:
    """Read all files from FILE_INDEX sheet."""
    loop = asyncio.get_event_loop()
    sheet = get_sheet("FILE_INDEX")
    records = await loop.run_in_executor(None, sheet.get_all_records)
    return records


async def append_task(task_data: dict):
    """Append a new task row."""
    loop = asyncio.get_event_loop()
    sheet = get_sheet("TASKS")
    headers = ["ID", "Task", "Project", "Status", "Priority", "Deadline", "Created", "Link"]
    row = [task_data.get(h, "") for h in headers]
    await loop.run_in_executor(None, lambda: sheet.append_row(row, value_input_option="USER_ENTERED"))


async def update_task_status(row_number: int, new_status: str):
    """Update status of a task by row number."""
    loop = asyncio.get_event_loop()
    sheet = get_sheet("TASKS")
    await loop.run_in_executor(None, lambda: sheet.update_cell(row_number, 4, new_status))


# ─────────────────────────────────────────────
# OpenAI client
# ─────────────────────────────────────────────
_openai_client: Optional[AsyncOpenAI] = None

def get_openai() -> AsyncOpenAI:
    global _openai_client
    if _openai_client is None:
        _openai_client = AsyncOpenAI(api_key=os.environ["OPENAI_API_KEY"])
    return _openai_client


# ─────────────────────────────────────────────
# Text parsing helpers
# ─────────────────────────────────────────────
def _parse_date(text: str) -> Optional[str]:
    month_map = {
        "января": "01", "февраля": "02", "марта": "03", "апреля": "04",
        "мая": "05", "июня": "06", "июля": "07", "августа": "08",
        "сентября": "09", "октября": "10", "ноября": "11", "декабря": "12",
    }
    m = re.search(r"\b(\d{1,2})[./](\d{1,2})[./](\d{4})\b", text)
    if m:
        return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}.{m.group(3)}"
    m = re.search(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", text)
    if m:
        return f"{int(m.group(3)):02d}.{int(m.group(2)):02d}.{m.group(1)}"
    m = re.search(r"\b(\d{1,2})\s+(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)\b", text, re.IGNORECASE)
    if m:
        day = int(m.group(1))
        month = month_map[m.group(2).lower()]
        year = date.today().year
        return f"{day:02d}.{month}.{year}"
    if "завтра" in text.lower():
        from datetime import timedelta
        tmrw = date.today() + timedelta(days=1)
        return tmrw.strftime("%d.%m.%Y")
    return None


def _detect_project(text: str) -> Optional[str]:
    text_lower = text.lower()
    for proj in PROJECTS:
        if proj.lower() in text_lower:
            return proj
        words = proj.lower().split()
        if any(w in text_lower for w in words if len(w) > 3):
            return proj
    return None


def _detect_priority(text: str) -> str:
    text_lower = text.lower()
    if any(w in text_lower for w in ["срочно", "высокий", "high", "важно", "критично", "горит"]):
        return "High"
    if any(w in text_lower for w in ["низкий", "low", "потом", "нескоро", "когда-нибудь"]):
        return "Low"
    return "Medium"


# ─────────────────────────────────────────────
# /help & /start
# ─────────────────────────────────────────────
async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    text = (
        "🤖 *Команды бота*\n\n"
        "📝 `/task [текст]` — создать задачу\\. Автоматически определяет проект, дедлайн, приоритет\\.\n\n"
        "📅 `/today` — задачи на сегодня\\.\n\n"
        "✅ `/done [id]` — отметить задачу выполненной\\.\n\n"
        "🔎 `/search [запрос]` — AI\\-поиск файлов\\.\n\n"
        "📊 `/projects` — статистика по проектам\\.\n\n"
        "📂 `/files [проект]` — список файлов по проекту\\.\n\n"
        "❓ `/help` — эта справка\\.\n\n"
        "_Примеры:_\n"
        "`/task Снять 3 рилса для Дима до 20.04.2026`\n"
        "`/done 5`\n"
        "`/search сценарий рилс похудение`\n"
        "`/files Эксперт Дима`"
    )
    await update.message.reply_text(text, parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /task
# ─────────────────────────────────────────────
async def cmd_task(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if not check_user(update):
        return ConversationHandler.END
    args = context.args
    if not args:
        await update.message.reply_text(
            "✏️ Введите текст задачи после команды\\.\n"
            "_Пример:_ `/task Снять 3 рилса для Дима до 20\\.04\\.2026`",
            parse_mode=ParseMode.MARKDOWN_V2,
        )
        return ConversationHandler.END

    task_text = " ".join(args)
    context.user_data["pending_task"] = {
        "text": task_text,
        "project": _detect_project(task_text),
        "deadline": _parse_date(task_text),
        "priority": _detect_priority(task_text),
    }

    if context.user_data["pending_task"]["project"]:
        await _create_task_and_reply(update, context)
        return ConversationHandler.END
    else:
        keyboard = [
            [InlineKeyboardButton(proj, callback_data=f"proj:{proj}")]
            for proj in PROJECTS
        ]
        await update.message.reply_text(
            f"📋 Задача: _{esc(task_text)}_\n\nВыберите проект:",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode=ParseMode.MARKDOWN_V2,
        )
        return AWAITING_PROJECT


async def task_project_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()
    project = query.data[5:]
    context.user_data["pending_task"]["project"] = project
    await query.edit_message_text(
        f"📁 Проект: *{esc(project)}*",
        parse_mode=ParseMode.MARKDOWN_V2,
    )
    await _create_task_and_reply(query, context)
    return ConversationHandler.END


async def _create_task_and_reply(update_or_query, context: ContextTypes.DEFAULT_TYPE) -> None:
    pending = context.user_data.get("pending_task", {})
    task_text = pending.get("text", "")
    project = pending.get("project", "")
    deadline = pending.get("deadline", "")
    priority = pending.get("priority", "Medium")
    today_str = date.today().strftime("%d.%m.%Y")

    try:
        tasks = await read_all_tasks()
        ids = []
        for t in tasks:
            try:
                ids.append(int(t.get("ID", 0)))
            except (ValueError, TypeError):
                pass
        new_id = max(ids) + 1 if ids else 1

        await append_task({
            "ID": str(new_id),
            "Task": task_text,
            "Project": project,
            "Status": "Backlog",
            "Priority": priority,
            "Deadline": deadline or "",
            "Created": today_str,
            "Link": "",
        })

        deadline_line = f"⏰ Дедлайн: {esc(deadline)}\n" if deadline else ""
        prio_e = PRIORITY_EMOJI.get(priority.lower(), "🟡")
        text = (
            f"✅ *Задача создана\\!*\n\n"
            f"📋 \\#{new_id}: {esc(task_text)}\n"
            f"📁 Проект: {esc(project)}\n"
            f"{deadline_line}"
            f"{prio_e} Приоритет: {esc(priority)}"
        )
    except Exception as e:
        logger.exception("Error creating task")
        text = f"❌ Ошибка: {esc(str(e))}"

    if hasattr(update_or_query, "message") and update_or_query.message:
        await update_or_query.message.reply_text(text, parse_mode=ParseMode.MARKDOWN_V2)
    elif hasattr(update_or_query, "effective_message") and update_or_query.effective_message:
        await update_or_query.effective_message.reply_text(text, parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /today
# ─────────────────────────────────────────────
async def cmd_today(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    today_str = date.today().strftime("%d.%m.%Y")
    try:
        tasks = await read_all_tasks()
        today_tasks = [
            t for t in tasks
            if t.get("Deadline", "").strip() == today_str
            and t.get("Status", "").lower() not in ("done", "cancelled")
        ]

        if not today_tasks:
            active = [t for t in tasks if t.get("Status", "").lower() not in ("done", "cancelled")]
            if active:
                lines = [f"📅 *Задач на {esc(today_str)} нет\\.*\n\n*Активные задачи:*\n"]
                for t in active[:10]:
                    se = STATUS_EMOJI.get(t.get("Status", "").lower(), "⚪")
                    pe = PRIORITY_EMOJI.get(t.get("Priority", "").lower(), "🟡")
                    lines.append(
                        f"{se} \\#{esc(str(t.get('ID', '')))} {esc(t.get('Task', ''))}\n"
                        f"   📁 {esc(t.get('Project', ''))} \\| {pe} {esc(t.get('Priority', ''))} \\| ⏰ {esc(t.get('Deadline', '—'))}\n"
                    )
                await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN_V2)
            else:
                await update.message.reply_text(
                    f"📅 Задач на {esc(today_str)} нет\\. Отличный день\\!",
                    parse_mode=ParseMode.MARKDOWN_V2,
                )
            return

        lines = [f"📅 *Задачи на сегодня \\({esc(today_str)}\\):*\n"]
        for t in today_tasks:
            se = STATUS_EMOJI.get(t.get("Status", "").lower(), "⚪")
            pe = PRIORITY_EMOJI.get(t.get("Priority", "").lower(), "🟡")
            lines.append(
                f"{se} \\#{esc(str(t.get('ID', '')))} {esc(t.get('Task', ''))}\n"
                f"   📁 {esc(t.get('Project', ''))} \\| {pe} {esc(t.get('Priority', ''))}\n"
            )
        count = len(today_tasks)
        noun = "задача" if count == 1 else ("задачи" if 2 <= count <= 4 else "задач")
        lines.append(f"\nВсего: {count} {noun}")
        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN_V2)

    except Exception as e:
        logger.exception("Error in /today")
        await update.message.reply_text(f"❌ Ошибка: {esc(str(e))}", parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /done
# ─────────────────────────────────────────────
async def cmd_done(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    args = context.args
    if not args or not args[0].isdigit():
        await update.message.reply_text(
            "❓ Укажите ID задачи\\. _Пример:_ `/done 5`",
            parse_mode=ParseMode.MARKDOWN_V2,
        )
        return

    task_id = args[0]
    try:
        tasks = await read_all_tasks()
        target = None
        row_num = None
        for i, t in enumerate(tasks):
            if str(t.get("ID", "")).strip() == task_id:
                target = t
                row_num = i + 2
                break

        if not target:
            await update.message.reply_text(
                f"❌ Задача \\#{esc(task_id)} не найдена\\.",
                parse_mode=ParseMode.MARKDOWN_V2,
            )
            return

        await update_task_status(row_num, "Done")

        await update.message.reply_text(
            f"✅ Задача \\#{esc(task_id)} *{esc(target.get('Task', ''))}* выполнена\\!",
            parse_mode=ParseMode.MARKDOWN_V2,
        )

    except Exception as e:
        logger.exception("Error in /done")
        await update.message.reply_text(f"❌ Ошибка: {esc(str(e))}", parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /search
# ─────────────────────────────────────────────
async def cmd_search(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    args = context.args
    if not args:
        await update.message.reply_text(
            "🔎 Введите запрос\\. _Пример:_ `/search сценарий рилс похудение`",
            parse_mode=ParseMode.MARKDOWN_V2,
        )
        return

    query = " ".join(args)
    msg = await update.message.reply_text(
        f"🔍 Ищу: _{esc(query)}_\\.\\.\\.",
        parse_mode=ParseMode.MARKDOWN_V2,
    )

    try:
        files = await read_file_index()
        if not files:
            await msg.edit_text("📂 Индекс файлов пуст\\.", parse_mode=ParseMode.MARKDOWN_V2)
            return

        files_text = "\n".join(
            f"{i+1}. {f.get('File Name','')} | {f.get('Project','')} | {f.get('Folder','')} | {f.get('Link','')}"
            for i, f in enumerate(files)
        )

        openai = get_openai()
        response = await openai.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": (
                    "Ты помощник по поиску файлов. Тебе дают список файлов (Имя | Проект | Папка | Ссылка) "
                    "и поисковый запрос. Выбери топ-5 релевантных файлов. "
                    'Верни ТОЛЬКО JSON-массив: [{"file_name":"...","project":"...","folder":"...","link":"...","relevance":"..."}]'
                )},
                {"role": "user", "content": f"Запрос: {query}\n\nФайлы:\n{files_text}"},
            ],
            temperature=0.2,
            max_tokens=1000,
        )

        raw = response.choices[0].message.content.strip()
        json_match = re.search(r"```(?:json)?\s*([\s\S]*?)```", raw)
        if json_match:
            raw = json_match.group(1).strip()
        results = json.loads(raw)

        if not results:
            await msg.edit_text(f"🔎 По запросу *{esc(query)}* ничего не найдено\\.", parse_mode=ParseMode.MARKDOWN_V2)
            return

        lines = [f"🔎 *Результаты:* \"{esc(query)}\"\n"]
        for i, item in enumerate(results[:5], 1):
            fn = item.get("file_name", "—")
            proj = item.get("project", "—")
            folder = item.get("folder", "—")
            lnk = item.get("link", "")
            if lnk and lnk.startswith("http"):
                display = md_link(fn, lnk)
            else:
                display = f"📄 {esc(fn)}"
            lines.append(f"{i}\\. {display}\n   📁 {esc(proj)} → {esc(folder)}\n")

        await msg.edit_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN_V2, disable_web_page_preview=True)

    except json.JSONDecodeError:
        await msg.edit_text("❌ AI вернул некорректный ответ\\. Попробуйте ещё раз\\.", parse_mode=ParseMode.MARKDOWN_V2)
    except Exception as e:
        logger.exception("Error in /search")
        await msg.edit_text(f"❌ Ошибка: {esc(str(e))}", parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /projects
# ─────────────────────────────────────────────
async def cmd_projects(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    try:
        tasks = await read_all_tasks()
        lines = ["📊 *Проекты:*\n"]

        for project in PROJECTS:
            proj_tasks = [t for t in tasks if t.get("Project", "") == project]
            total = len(proj_tasks)

            if not proj_tasks:
                lines.append(f"📁 *{esc(project)}*\n   _Задач нет_\n")
                continue

            counts = {}
            for t in proj_tasks:
                s = t.get("Status", "Backlog").strip() or "Backlog"
                counts[s] = counts.get(s, 0) + 1

            parts = []
            for status, count in sorted(counts.items()):
                emoji = STATUS_EMOJI.get(status.lower(), "⚪")
                parts.append(f"{emoji} {esc(status)}: {count}")

            lines.append(
                f"📁 *{esc(project)}* — {total}\n"
                + "   " + " \\| ".join(parts) + "\n"
            )

        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN_V2)

    except Exception as e:
        logger.exception("Error in /projects")
        await update.message.reply_text(f"❌ Ошибка: {esc(str(e))}", parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# /files
# ─────────────────────────────────────────────
async def cmd_files(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not check_user(update):
        return
    args = context.args
    try:
        files = await read_file_index()
        
        if args:
            query = " ".join(args).lower()
            files = [f for f in files if query in f.get("Project", "").lower() or query in f.get("Folder", "").lower()]

        if not files:
            await update.message.reply_text("📂 Файлы не найдены\\.", parse_mode=ParseMode.MARKDOWN_V2)
            return

        lines = ["📂 *Файлы:*\n"]
        current_project = ""
        for f in files[:20]:
            proj = f.get("Project", "—")
            if proj != current_project:
                current_project = proj
                lines.append(f"\n📁 *{esc(proj)}*")
            
            fn = f.get("File Name", "—")
            folder = f.get("Folder", "—")
            lnk = f.get("Link", "")
            
            if lnk and lnk.startswith("http"):
                display = md_link(fn, lnk)
            else:
                display = f"📄 {esc(fn)}"
            lines.append(f"  {display} _{esc(folder)}_")

        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN_V2, disable_web_page_preview=True)

    except Exception as e:
        logger.exception("Error in /files")
        await update.message.reply_text(f"❌ Ошибка: {esc(str(e))}", parse_mode=ParseMode.MARKDOWN_V2)


# ─────────────────────────────────────────────
# Error handler
# ─────────────────────────────────────────────
async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    logger.error("Unhandled exception", exc_info=context.error)
    if isinstance(update, Update) and update.effective_message:
        await update.effective_message.reply_text(
            "⚠️ Произошла ошибка\\. Попробуйте позже\\.",
            parse_mode=ParseMode.MARKDOWN_V2,
        )


# ─────────────────────────────────────────────
# OAuth2 interactive auth flow
# ─────────────────────────────────────────────
def run_oauth_flow():
    """Interactive OAuth2 flow — run once to get token.json."""
    from google_auth_oauthlib.flow import InstalledAppFlow

    bot_dir = Path(__file__).parent
    creds_file = bot_dir / "credentials.json"

    if not creds_file.exists():
        print("❌ Файл credentials.json не найден!")
        print("\nКак получить credentials.json:")
        print("1. Откройте https://console.cloud.google.com/apis/credentials")
        print("2. Создайте OAuth 2.0 Client ID → Desktop app")
        print("3. Скачайте JSON и положите рядом с этим скриптом как credentials.json")
        return

    flow = InstalledAppFlow.from_client_secrets_file(str(creds_file), SCOPES)
    creds = flow.run_local_server(port=0)

    token_file = bot_dir / "token.json"
    with open(token_file, "w") as f:
        f.write(creds.to_json())

    print(f"✅ Авторизация успешна! Токен сохранён: {token_file}")
    print("Теперь можете запускать бота: python bot_standalone.py")


# ─────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────
def main():
    if "--auth" in sys.argv:
        run_oauth_flow()
        return

    # Check required env vars
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "")
    if not token:
        logger.error("TELEGRAM_BOT_TOKEN is not set!")
        sys.exit(1)

    openai_key = os.environ.get("OPENAI_API_KEY", "")
    if not openai_key:
        logger.warning("OPENAI_API_KEY is not set — /search will not work")

    creds_b64 = os.environ.get("GOOGLE_CREDENTIALS_JSON", "")
    logger.info(f"GOOGLE_CREDENTIALS_JSON length: {len(creds_b64)}")
    logger.info(f"SPREADSHEET_ID: {SPREADSHEET_ID}")

    # Initialize Google Sheets
    try:
        init_google_sheets()
    except Exception as e:
        logger.error(f"Failed to init Google Sheets: {e}")
        logger.exception("Full traceback:")
        sys.exit(1)

    app = Application.builder().token(token).build()

    task_conv = ConversationHandler(
        entry_points=[CommandHandler("task", cmd_task)],
        states={
            AWAITING_PROJECT: [CallbackQueryHandler(task_project_callback, pattern=r"^proj:")],
        },
        fallbacks=[],
        per_message=False,
    )

    app.add_handler(task_conv)
    app.add_handler(CommandHandler("today", cmd_today))
    app.add_handler(CommandHandler("done", cmd_done))
    app.add_handler(CommandHandler("search", cmd_search))
    app.add_handler(CommandHandler("projects", cmd_projects))
    app.add_handler(CommandHandler("files", cmd_files))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("start", cmd_help))
    app.add_error_handler(error_handler)

    logger.info("🚀 Bot starting in polling mode...")
    app.run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)


if __name__ == "__main__":
    main()
