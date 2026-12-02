"""Telegram bot: pick a department, upload the filled Excel form, finance reads it in Google Sheets."""
from __future__ import annotations

import asyncio
import logging
import tempfile
from datetime import datetime
from pathlib import Path

from aiogram import Bot, Dispatcher, F, Router
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardMarkup,
    Message,
)
from aiogram.utils.keyboard import InlineKeyboardBuilder

from config import DEPARTMENTS, Config, dept_title, load_config
from db import Database
from excel_io import build_template, parse_submission
from sheets import PaymentSheet
from suppliers import SupplierBook

log = logging.getLogger("payment_bot")


class Flow(StatesGroup):
    waiting_file = State()


def money(x: float) -> str:
    return f"{x:,.0f} sum"


def dept_keyboard() -> InlineKeyboardMarkup:
    kb = InlineKeyboardBuilder()
    for d in DEPARTMENTS:
        kb.button(text=dept_title(d), callback_data=f"dept:{d}")
    kb.adjust(2)
    return kb.as_markup()


def build_router(cfg: Config, db: Database, sheet: PaymentSheet, book: SupplierBook) -> Router:
    router = Router()
    private = F.chat.type == "private"

    def today() -> tuple[str, datetime]:
        now = datetime.now(cfg.timezone)
        return now.date().isoformat(), now

    async def show_menu(message: Message, state: FSMContext, text: str = "Choose your department:") -> None:
        await state.clear()
        await message.answer(text, reply_markup=dept_keyboard())

    @router.message(CommandStart(), private)
    async def start(message: Message, state: FSMContext) -> None:
        await show_menu(message, state)

    @router.callback_query(F.data.startswith("dept:"))
    async def choose_dept(call: CallbackQuery, state: FSMContext) -> None:
        dept = call.data.split(":", 1)[1]
        try:
            await call.answer()
        except TelegramBadRequest:  # a button tapped while the bot was offline is "too old" to acknowledge
            pass
        if dept not in DEPARTMENTS:
            return
        await state.set_state(Flow.waiting_file)
        await state.update_data(dept=dept)
        await call.message.answer_document(
            BufferedInputFile(build_template(book.names()), f"{dept}_payment_request.xlsx"),
            caption=(f"{dept_title(dept)}. Fill in this form and send it back to me as a file.\n"
                     "• Supplier Uz: pick the supplier from the dropdown\n"
                     "• Sum: the amount\n"
                     "• for What: Zakup, Qarz or Avans\n"
                     "• Perechesleniya: choose it if this is paid by bank transfer\n"
                     "• Berilishi kerak bo'lgan sana: the date it must be paid"))

    @router.message(private, F.document)
    async def on_document(message: Message, bot: Bot, state: FSMContext) -> None:
        dept = (await state.get_data()).get("dept")
        if not dept:
            await show_menu(message, state, "First choose your department:")
            return
        doc = message.document
        if not (doc.file_name or "").lower().endswith(".xlsx"):
            await message.answer("Please send the Excel form as an .xlsx file.")
            return
        if doc.file_size and doc.file_size > cfg.max_file_bytes:
            await message.answer("File is too large.")
            return
        day, now = today()
        status = await message.answer("⏳ Checking…")
        try:
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "input.xlsx"
                await bot.download(doc, destination=path)
                result = await asyncio.to_thread(parse_submission, path, book)
        except Exception:
            log.exception("Could not read file")
            await status.edit_text("❌ Could not read the file. Is it a valid .xlsx without a password?")
            return
        rows = result.rows
        if result.errors:
            await status.edit_text("❌ Nothing was uploaded. Please fix and send the file again:\n"
                                   + "\n".join(result.errors))
            return
        if not rows:
            await status.edit_text("❌ The file has no suppliers. Fill in the form and send it again.")
            return
        total = round(sum(r.amount for r in rows), 2)
        user = message.from_user
        who = user.full_name + (f" (@{user.username})" if user.username else "")
        try:
            await asyncio.to_thread(sheet.publish, dept, rows, who, now)
        except Exception:
            log.exception("Publishing failed")
            await status.edit_text("❌ Could not write to Google Sheets. Nothing was saved; please try again.")
            return
        replaced = db.get_submission(day, dept) is not None
        db.save_submission(day, dept, total, user.id, now.isoformat(timespec="seconds"), len(rows))
        summary_ok = True
        try:
            await asyncio.to_thread(sheet.update_summary, day, dept, total, len(rows), now)
        except Exception:
            log.exception("Summary update failed")
            summary_ok = False
        await state.clear()
        await status.edit_text(
            f"✅ {dept_title(dept)}: {len(rows)} suppliers, total {money(total)} uploaded."
            + (" Replaced the earlier file for today." if replaced else "")
            + ("" if summary_ok else "\n(Summary tab could not be updated.)")
            + "".join(f"\n⚠️ {w}" for w in result.warnings))
        await message.answer("Send another department?", reply_markup=dept_keyboard())
        for pid in cfg.payment_manager_ids:
            try:
                await bot.send_message(pid, f"📥 {dept_title(dept)} by {who}: {len(rows)} suppliers, "
                                            f"{money(total)}." + "".join(f"\n⚠️ {w}" for w in result.warnings))
            except Exception:
                log.warning("Could not notify payment manager %s", pid)

    @router.message(private)
    async def fallback(message: Message, state: FSMContext) -> None:
        if (await state.get_data()).get("dept"):
            await message.answer("Please send the filled Excel file (.xlsx). To change department, send /start.")
        else:
            await show_menu(message, state)

    return router


async def main() -> None:
    cfg = load_config()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    db = Database(cfg.db_path)
    sheet = PaymentSheet(cfg.credentials_file, cfg.spreadsheet_id)
    book = SupplierBook(cfg.suppliers_file)
    log.info("Loaded %d suppliers", len(book.names()))
    await asyncio.to_thread(sheet.ensure_tabs)
    bot = Bot(cfg.bot_token)
    await bot.set_my_commands([BotCommand(command="start", description="Choose department")])
    dp = Dispatcher()
    dp.include_router(build_router(cfg, db, sheet, book))
    await dp.start_polling(bot, allowed_updates=["message", "callback_query"])


if __name__ == "__main__":
    asyncio.run(main())
