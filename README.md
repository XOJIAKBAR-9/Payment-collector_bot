# Daily payment requests bot

Category managers (CMs) tell the payment manager, once a day, how much they want to pay each supplier. This bot replaces the back-and-forth: CMs fill one Excel form, send it to the bot, and finance and the payment manager read everything in one Google Sheet.

## Daily flow

1. The payment manager divides the day's money: `/setlimit boys 10000` (several departments at once, one per line). Each department's CM gets a message with their limit.
2. The CM gets the form with `/template`, fills in **Supplier**, **Amount (USD)** and an optional **Comment**, and sends the file to the bot.
3. The bot checks the file. If any amount is invalid, or the total is **over the department's limit**, nothing is uploaded and the CM is told why. Otherwise the rows go to the department's tab in the Google Sheet, and the payment manager is notified.
4. Re-sending a file the same day **replaces** that department's earlier rows for the day. Other days are never touched.

The department comes from who the sender is, not from the file, so a CM cannot post into another department.

## Google Sheet layout

- One tab per department: Bottom, Boys, Girls, Footwear, Newborn, Accessories. Columns: Date, Supplier, Amount (USD), Comment, Submitted by, Submitted at. New days are appended below.
- A **Summary** tab: Date, Department, Limit, Requested, Remaining.

Tabs are created automatically when the bot starts. Currency is USD.

## Setup

1. Create a bot with [@BotFather](https://t.me/BotFather) and copy the token.
2. In [Google Cloud Console](https://console.cloud.google.com): create a project, enable the **Google Sheets API**, create a service account and download a JSON key. Save it here as `service_account.json`.
3. Create an empty Google Spreadsheet and share it with the service account's `client_email` as **Editor**. Share it with finance as viewers.
4. Copy `.env.example` to `.env`. Fill in `BOT_TOKEN`, `SPREADSHEET_ID` and `PAYMENT_MANAGER_IDS`. Anyone can learn their Telegram id by sending `/myid` to the bot.
5. Run:

```powershell
pip install -r requirements.txt
python bot.py
```

6. The payment manager registers each CM: `/addcm 111222333 boys Ann` (the CM first sends `/myid` to get the number). `/managers` lists them, `/removecm <id>` removes one.

## Commands

| Who | Command | What |
|---|---|---|
| Payment manager | `/setlimit <dept> <amount>` | Today's limit (limits are per day; no limit set = uploads are refused) |
| Payment manager | `/limits` | Limit, requested and remaining for every department today |
| Payment manager | `/addcm`, `/removecm`, `/managers` | Manage category managers |
| Category manager | `/template`, `/mylimit`, send `.xlsx` | Get the form, see the limit, submit |
| Anyone | `/myid`, `/help` | Telegram id, help |

Tests: `python -m pytest tests`
