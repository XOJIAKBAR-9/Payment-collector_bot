# Daily payment requests bot

Category managers send the payment manager, once a day, a list of suppliers and how much to pay each. This bot collects those Excel forms from all departments into one Google Sheet, in the same format finance already uses ("Payment Priority" sheet).

Limits are agreed verbally between the payment manager and the category managers; the bot does not check or store them.

## How people use it

The bot speaks Uzbek only (buttons, form instructions, errors and confirmations).

1. Send `/start` and tap your department: Bottom, Boys, Girls, Footwear, NewBorn or Accessories.
2. The bot sends the Excel form. Fill in:
   - **Supplier Uz**: pick the supplier from the dropdown (names only; managers never see codes). To find one quickly, type the start of any word of the name (e.g. `ava kids`), press Enter, then open the arrow: matching suppliers are listed first; with no match the full A-Z list shows. Typing is not blocked; the bot checks on upload that the name is exactly the 1C name.
   - **Sum**: the amount in sum
   - **for What**: Zakup, Qarz or Avans
   - **Commentariya**: pick `Perechesleniya` from the dropdown if it is a bank transfer (so it is never misspelled), and add which region (viloyat) it is from by typing. A comment containing `Perechesleniya` marks a bank transfer
   - **Berilishi kerak bo'lgan sana**: the date it must be paid
3. Send the file back. The bot looks up each supplier's **Код контрагента** and writes the rows to the department's tab. Payment managers get a Telegram message with the department and total.

If a supplier is not in the supplier list (or a sum is not a number), nothing is uploaded and the bot lists the rows to fix, suggesting the closest names. The bot never guesses: "G-83" is not accepted for "G-38".

Sending a new file for the same department on the same day **replaces** its earlier rows for that day. Other days are never touched.

## Google Sheet layout

One tab per department, with the same columns as the old "Uzb" tab:

| A | B | C | D | E | F | G | H | I | J | K | L |
|---|---|---|---|---|---|---|---|---|---|---|---|
| | Day | Код контрагента | Supplier Uz | Sum | for What | | KM | Berilishi kerak bo'lgan sana | | Priority | |

- Row 1 holds the total of Sum (`E1`), row 2 the headers, data starts on row 3.
- Filled by the bot: Day (`2-December`), the code, the official supplier name, Sum, for What, column G, KM (the department), the due date. Columns J and K (Priority) are left empty for the payment manager.
- **Comment:** the Commentariya text goes to column G as typed. If it mentions `Perechesleniya`, the department in KM gets `-Pr`, e.g. `Footwear-Pr`.
- **Colors, copied from the old sheet** (as conditional formatting, so they also apply when someone types the value later): for What = `Zakup` is blue `#0000FF` with white text, `Оплачено` is green `#8ED873`; a column G comment containing `Perechesleniya` is yellow `#FFFF00`.
- Two hidden columns (M, N) hold the date key the bot needs to replace a day's rows, and who submitted.
- A **Summary** tab shows one row per department per day: total, number of suppliers and time.

If the same supplier name appears twice in the supplier list with different codes, the bot cannot know which one is meant. It writes both codes in the code cell (`A00-1 / A00-2`) and warns the category manager and the payment managers.

## Supplier list

`suppliers.xlsx` (path set by `SUPPLIERS_FILE`) has two columns: **Код контрагента** and **Наименование контрагента**. It is re-read automatically when the file changes, so to update the list just replace the file; no restart is needed. It is not uploaded to GitHub.

## Setup

1. Create a bot with [@BotFather](https://t.me/BotFather) and copy the token.
2. In [Google Cloud Console](https://console.cloud.google.com): create a project, enable the **Google Sheets API**, create a service account and download a JSON key. Save it here as `service_account.json`.
3. Create a Google Spreadsheet and share it with the service account's `client_email` as **Editor**. Share it with finance as viewers.
4. Put the supplier list here as `suppliers.xlsx`.
5. Copy `.env.example` to `.env` and fill in `BOT_TOKEN`, `SPREADSHEET_ID` and `PAYMENT_MANAGER_IDS` (Telegram user ids that get a message for every upload, comma-separated).
6. Run:

```powershell
pip install -r requirements.txt
python bot.py
```

Anyone who finds the bot can pick a department and submit, so keep the bot's username within your team. Tests: `python -m pytest tests`
