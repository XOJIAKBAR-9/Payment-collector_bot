"""Telegram bot: category managers upload daily payment requests, finance reads them in Google Sheets."""
from __future__ import annotations

import asyncio
import logging
import tempfile
from datetime import datetime
from pathlib import Path

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command, CommandObject
from aiogram.types import BufferedInputFile, Message

from config import DEPARTMENTS, Config, dept_title, load_config
from db import Database
from excel_io import build_template, parse_amount, parse_submission
from sheets import PaymentSheet

log = logging.getLogger("payment_bot")

DEPT_LIST = ", ".join(DEPARTMENTS)

CM_HELP = (
    "Category manager:\n"
    "/template - get the Excel form to fill in\n"
    "/mylimit - today's limit for your department\n"
    "Send the filled .xlsx here. A new file replaces your department's earlier file for today.\n"
    "/myid - show your Telegram id"
)
PM_HELP = (
    "Payment manager:\n"
    "/setlimit boys 10000 - set today's limit (several lines allowed, one department per line)\n"
    "/limits - today's limits and what was requested\n"
    "/addcm <user_id> <department> [name] - register a category manager\n"
    "/removecm <user_id>\n"
    "/managers - who is registered\n"
    f"Departments: {DEPT_LIST}"
)


def money(x: float) -> str:
    return f"${x:,.2f}"


def parse_dept(text: str) -> str | None:
    t = text.strip().lower().replace(" ", "")
    return t if t in DEPARTMENTS else None


def build_router(cfg: Config, db: Database, sheet: PaymentSheet) -> Router:
    router = Router()
    private = F.chat.type == "private"
    is_pm = F.from_user.id.in_(cfg.payment_manager_ids)

    def today() -> tuple[str, datetime]:
        now = datetime.now(cfg.timezone)
        return now.date().isoformat(), now

    async def push_summary(day: str, dept: str) -> None:
        limit = db.get_limit(day, dept)
        if limit is None:
            return
        sub = db.get_submission(day, dept)
        await asyncio.to_thread(sheet.update_summary, day, dept, limit, sub[0] if sub else 0.0)

    @router.message(Command("myid"), private)
    async def myid(message: Message) -> None:
        await message.answer(f"Your Telegram id: {message.from_user.id}")

    @router.message(Command("start", "help"), private)
    async def start(message: Message) -> None:
        uid = message.from_user.id
        parts = []
        if uid in cfg.payment_manager_ids:
            parts.append(PM_HELP)
        dept = db.department_of(uid)
        if dept:
            parts.append(f"You are the {dept_title(dept)} category manager.\n{CM_HELP}")
        if not parts:
            parts.append(f"You are not registered yet. Send this id to the payment manager: {uid}")
        await message.answer("\n\n".join(parts))

    # ---- payment manager ----
    @router.message(Command("setlimit"), private, is_pm)
    async def setlimit(message: Message, command: CommandObject, bot: Bot) -> None:
        lines = [ln.strip() for ln in (command.args or "").replace(";", "\n").splitlines() if ln.strip()]
        if not lines:
            await message.answer(f"Usage: /setlimit boys 10000\nDepartments: {DEPT_LIST}")
            return
        day, _ = today()
        report: list[str] = []
        for ln in lines:
            bits = ln.split(None, 1)
            dept = parse_dept(bits[0]) if bits else None
            amount = parse_amount(bits[1]) if len(bits) == 2 else None
            if dept is None or amount is None or amount <= 0:
                report.append(f"❌ {ln} - expected: <department> <amount>")
                continue
            db.set_limit(day, dept, amount)
            report.append(f"✅ {dept_title(dept)}: {money(amount)}")
            for uid in db.managers_of(dept):
                try:
                    await bot.send_message(uid, f"Today's {dept_title(dept)} limit: {money(amount)}. "
                                                "Send your filled Excel file when ready.")
                except Exception:
                    log.warning("Could not notify %s", uid)
            try:
                await push_summary(day, dept)
            except Exception:
                log.exception("Summary update failed")
                report.append("   (limit saved, but the Summary tab could not be updated)")
        await message.answer("\n".join(report))

    @router.message(Command("limits"), private, is_pm)
    async def limits(message: Message) -> None:
        day, _ = today()
        out = [f"Limits for {day}:"]
        for d in DEPARTMENTS:
            lim = db.get_limit(day, d)
            sub = db.get_submission(day, d)
            if lim is None:
                out.append(f"• {dept_title(d)}: no limit set")
                continue
            got = f"requested {money(sub[0])}, left {money(lim - sub[0])}" if sub else "not submitted yet"
            out.append(f"• {dept_title(d)}: limit {money(lim)}, {got}")
        await message.answer("\n".join(out))

    @router.message(Command("addcm"), private, is_pm)
    async def addcm(message: Message, command: CommandObject) -> None:
        bits = (command.args or "").split(None, 2)
        dept = parse_dept(bits[1]) if len(bits) >= 2 else None
        if len(bits) < 2 or not bits[0].lstrip("-").isdigit() or dept is None:
            await message.answer(f"Usage: /addcm <user_id> <department> [name]\nDepartments: {DEPT_LIST}")
            return
        db.add_manager(int(bits[0]), dept, bits[2] if len(bits) > 2 else "")
        await message.answer(f"✅ {bits[0]} is now the {dept_title(dept)} category manager.")

    @router.message(Command("removecm"), private, is_pm)
    async def removecm(message: Message, command: CommandObject) -> None:
        arg = (command.args or "").strip()
        if not arg.lstrip("-").isdigit():
            await message.answer("Usage: /removecm <user_id>")
            return
        await message.answer("Removed." if db.remove_manager(int(arg)) else "No such manager.")

    @router.message(Command("managers"), private, is_pm)
    async def managers(message: Message) -> None:
        rows = db.managers()
        if not rows:
            await message.answer("No category managers yet. Use /addcm.")
            return
        await message.answer("\n".join(f"{dept_title(d)}: {uid} {name}".strip() for uid, d, name in rows))

    # ---- category manager ----
    @router.message(Command("template"), private)
    async def template(message: Message) -> None:
        await message.answer_document(BufferedInputFile(build_template(), "payment_request.xlsx"),
                                      caption="Fill in Supplier and Amount (USD), then send the file back here.")

    @router.message(Command("mylimit"), private)
    async def mylimit(message: Message) -> None:
        dept = db.department_of(message.from_user.id)
        if not dept:
            await message.answer("You are not registered as a category manager.")
            return
        day, _ = today()
        lim = db.get_limit(day, dept)
        if lim is None:
            await message.answer(f"No {dept_title(dept)} limit has been set for today yet.")
            return
        sub = db.get_submission(day, dept)
        extra = f"\nSubmitted: {money(sub[0])} ({sub[1]} rows)" if sub else "\nNothing submitted yet."
        await message.answer(f"{dept_title(dept)} limit today: {money(lim)}{extra}")

    @router.message(private, F.document)
    async def on_document(message: Message, bot: Bot) -> None:
        uid = message.from_user.id
        dept = db.department_of(uid)
        if not dept:
            await message.answer(f"You are not registered as a category manager. "
                                 f"Send this id to the payment manager: {uid}")
            return
        doc = message.document
        if not (doc.file_name or "").lower().endswith(".xlsx"):
            await message.answer("Please send an .xlsx file (get the form with /template).")
            return
        if doc.file_size and doc.file_size > cfg.max_file_bytes:
            await message.answer("File is too large.")
            return
        day, now = today()
        limit = db.get_limit(day, dept)
        if limit is None:
            await message.answer(f"The payment manager has not set the {dept_title(dept)} limit for today yet. "
                                 "Try again after they do.")
            return
        status = await message.answer("⏳ Checking…")
        try:
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "input.xlsx"
                await bot.download(doc, destination=path)
                rows, errors = await asyncio.to_thread(parse_submission, path)
        except Exception:
            log.exception("Could not read file from %s", uid)
            await status.edit_text("❌ Could not read the file. Is it a valid .xlsx without a password?")
            return
        if errors:
            await status.edit_text("❌ Nothing was uploaded. Please fix and resend:\n" + "\n".join(errors))
            return
        if not rows:
            await status.edit_text("❌ The file has no suppliers. Fill in the form and resend.")
            return
        total = round(sum(r.amount for r in rows), 2)
        if total > limit:
            await status.edit_text(
                f"❌ Nothing was uploaded: total {money(total)} is over your {dept_title(dept)} limit "
                f"{money(limit)} by {money(total - limit)}. Reduce the amounts and resend.")
            return
        who = message.from_user.full_name
        try:
            await asyncio.to_thread(sheet.publish, day, dept, rows, who, now)
        except Exception:
            log.exception("Publishing failed")
            await status.edit_text("❌ Could not write to Google Sheets. Nothing was saved; please try again.")
            return
        replaced = db.get_submission(day, dept) is not None
        db.save_submission(day, dept, total, uid, now.isoformat(timespec="seconds"), len(rows))
        summary_ok = True
        try:
            await push_summary(day, dept)
        except Exception:
            log.exception("Summary update failed")
            summary_ok = False
        await status.edit_text(
            f"✅ {dept_title(dept)}: {len(rows)} suppliers, total {money(total)} of {money(limit)} "
            f"(left {money(limit - total)})." + (" Replaced your earlier file for today." if replaced else "")
            + ("" if summary_ok else "\n(Summary tab could not be updated.)"))
        for pid in cfg.payment_manager_ids:
            try:
                await bot.send_message(pid, f"📥 {dept_title(dept)} by {who}: {len(rows)} suppliers, "
                                            f"{money(total)} of {money(limit)}.")
            except Exception:
                log.warning("Could not notify payment manager %s", pid)

    @router.message(private)
    async def fallback(message: Message) -> None:
        await start(message)

    return router


async def main() -> None:
    cfg = load_config()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    db = Database(cfg.db_path)
    sheet = PaymentSheet(cfg.credentials_file, cfg.spreadsheet_id)
    await asyncio.to_thread(sheet.ensure_tabs)
    bot = Bot(cfg.bot_token)
    dp = Dispatcher()
    dp.include_router(build_router(cfg, db, sheet))
    await dp.start_polling(bot, allowed_updates=["message"])


if __name__ == "__main__":
    asyncio.run(main())
