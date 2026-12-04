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
from sheets import PaymentSheet, to_usd
from suppliers import SupplierBook

log = logging.getLogger("payment_bot")


class Flow(StatesGroup):
    waiting_file = State()


def money(x: float) -> str:
    return f"{x:,.0f} so'm"


def yuan(x: float) -> str:
    return f"¥{x:,.0f}"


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

    async def show_menu(message: Message, state: FSMContext, text: str = "Bo'limingizni tanlang:") -> None:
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
            BufferedInputFile(build_template(book), f"{dept}_payment_request.xlsx"),
            parse_mode="HTML",
            caption=(f"{dept_title(dept)}. Ushbu shaklni to'ldirib, botga fayl sifatida yuboring.\n"
                     "• <b>Supplier Uz: 1C DAGI BILAN BIR XIL NOM BO'LISHI SHART!!!</b>\n"
                     "• Sum: summa\n"
                     "• for What: Zakup, Qarz yoki Avans\n"
                     "• Commentariya: perechesleniya va qaysi viloyatdan ekanligi\n"
                     "• Berilishi kerak bo'lgan sana: kalendar bo'yicha to'lov qilinishi kerak bo'lgan sana\n"
                     "• <b>China</b> varag'i: Xitoy ta'minotchilari (Supplier Uz, Invoice, Yuan). "
                     "Sana avtomatik bugungi kun bilan yoziladi."))

    @router.message(private, F.document)
    async def on_document(message: Message, bot: Bot, state: FSMContext) -> None:
        dept = (await state.get_data()).get("dept")
        if not dept:
            await show_menu(message, state, "Avval bo'limingizni tanlang:")
            return
        doc = message.document
        if not (doc.file_name or "").lower().endswith(".xlsx"):
            await message.answer("Iltimos, shaklni botga .xlsx fayl sifatida yuboring.")
            return
        if doc.file_size and doc.file_size > cfg.max_file_bytes:
            await message.answer("Fayl juda katta.")
            return
        day, now = today()
        status = await message.answer("⏳ Tekshirilmoqda…")
        try:
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "input.xlsx"
                await bot.download(doc, destination=path)
                result = await asyncio.to_thread(parse_submission, path, book)
        except Exception:
            log.exception("Could not read file")
            await status.edit_text("❌ Faylni o'qib bo'lmadi. U parolsiz, to'g'ri .xlsx fayl ekanini tekshiring.")
            return
        rows, china = result.rows, result.china
        if result.errors:
            await status.edit_text("❌ Hech narsa yuklanmadi. Iltimos, tuzatib, faylni botga qayta yuboring:\n"
                                   + "\n".join(result.errors))
            return
        if not rows and not china:
            await status.edit_text("❌ Faylda ta'minotchilar yo'q. Shaklni to'ldirib, botga qayta yuboring.")
            return
        total = round(sum(r.amount for r in rows), 2)
        china_total = round(sum(r.yuan for r in china), 2)
        user = message.from_user
        who = user.full_name + (f" (@{user.username})" if user.username else "")
        try:
            rate = await asyncio.to_thread(sheet.publish, dept, rows, who, now, china)
        except Exception:
            log.exception("Publishing failed")
            await status.edit_text("❌ Google Sheets'ga yozib bo'lmadi. Hech narsa saqlanmadi; iltimos, qayta urinib ko'ring.")
            return
        replaced, summary_ok = False, True
        if rows:
            replaced = db.get_submission(day, dept) is not None
            db.save_submission(day, dept, total, user.id, now.isoformat(timespec="seconds"), len(rows))
            try:
                await asyncio.to_thread(sheet.update_summary, day, dept, total, len(rows), now)
            except Exception:
                log.exception("Summary update failed")
                summary_ok = False
        parts = []
        if rows:
            parts.append(f"Uzb: {len(rows)} ta ta'minotchi, jami {money(total)}")
        if china:
            usd = round(sum(to_usd(r.yuan, rate) for r in china), 2) if rate else None
            parts.append(f"China: {len(china)} ta ta'minotchi, jami {yuan(china_total)}"
                         + (f" (${usd:,.0f}, kurs {rate:g})" if rate else
                            "\n⚠️ China varag'idagi kurs (H1) noto'g'ri, USD yozilmadi."))
        await state.clear()
        await status.edit_text(
            f"✅ {dept_title(dept)} yuklandi.\n" + "\n".join(parts)
            + ("\nBugungi avvalgi ma'lumotlar almashtirildi." if replaced else "")
            + ("" if summary_ok else "\n(Summary varag'ini yangilab bo'lmadi.)")
            + "".join(f"\n⚠️ {w}" for w in result.warnings))
        await message.answer("Boshqa bo'limni ham yuborasizmi?", reply_markup=dept_keyboard())
        for pid in cfg.payment_manager_ids:
            try:
                await bot.send_message(pid, f"📥 {dept_title(dept)}, {who}:\n" + "\n".join(parts) + "".join(f"\n⚠️ {w}" for w in result.warnings))
            except Exception:
                log.warning("Could not notify payment manager %s", pid)

    @router.message(private)
    async def fallback(message: Message, state: FSMContext) -> None:
        if (await state.get_data()).get("dept"):
            await message.answer("Iltimos, to'ldirilgan Excel faylni (.xlsx) botga yuboring. Bo'limni almashtirish uchun /start yuboring.")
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
    try:
        await asyncio.to_thread(sheet.ensure_tabs)
    except Exception:  # e.g. Google's per-minute quota; tabs are also made on the first upload
        log.exception("Could not prepare the tabs now; continuing")
    bot = Bot(cfg.bot_token)
    await bot.set_my_commands([BotCommand(command="start", description="Bo'limni tanlash")])
    dp = Dispatcher()
    dp.include_router(build_router(cfg, db, sheet, book))
    await dp.start_polling(bot, allowed_updates=["message", "callback_query"])


if __name__ == "__main__":
    asyncio.run(main())
