# Data-Clean Bot (Telegram + Discord)

Send a messy CSV/Excel file, get back a cleaned one. Send a photo of a
table/receipt/form, get back a CSV extracted from it via OCR.

## Feature 1: File cleaning (`cleaner.py`)

Cleans:
- Removes fully empty rows/columns
- Removes exact duplicate rows
- Standardizes column names (lowercase, underscores, no symbols)
- Strips stray whitespace from text cells
- Detects and standardizes inconsistent date formats to YYYY-MM-DD
- Reports any remaining missing values (does not guess-fill them — that's a
  judgment call left to the client, not something to silently invent)

For `.xlsx` files, cleaning updates the original workbook in place before
saving the cleaned copy. This preserves the active sheet's existing cell
styles, colors, borders, number formats, row heights, sensible column widths,
filters/tables, freeze panes, formulas, and other worksheets where possible.
CSV files use the normal data-only path. Legacy `.xls` files remain supported
for data cleaning, but cannot provide the same formatting-preservation
guarantees as `.xlsx`.

## Feature 2: Image text extraction (`extractor.py`)

Takes a photo of a printed table, receipt, or form and produces a CSV.
Uses Tesseract OCR plus a column-detection layer built on word position
(not just raw text spacing, which is unreliable) — tested against several
different table layouts and font sizes, including multi-word cells like
full names, and correctly falls back to one-line-per-row if the image isn't
actually tabular.

**Honest limitations** (say this to clients — don't oversell it):
- Built for printed/typed text, not handwriting
- Only tested against clean, computer-generated table images — real photos
  of receipts (thermal-printer fading, skew, bad lighting, crumpled paper)
  will likely perform worse. Test on a real receipt before pitching this
  specifically for receipts.
- Side-by-side multi-column layouts (two tables next to each other) won't
  separate correctly — OCR reads left-to-right, top-to-bottom as one stream
- Always tell the client to spot-check the output against the original

## Feature 3: Validation flags (built into `clean_file`)

Beyond formatting, the cleaner now flags (never silently fixes or deletes —
these are judgment calls for the client):
- Emails that don't match a valid `name@domain.tld` shape
- Phone numbers with too few/many digits or invalid characters
- Statistical outliers in numeric columns (IQR method — values far outside
  the normal spread for that column)

Column detection for email/phone checks is name-based (looks for "email",
"phone", "mobile", etc. in the column header) with a content-based fallback
for email. Tested against a file with deliberately broken emails, phones,
and a planted outlier — all three caught correctly.

## Feature 4: Multi-file merge (`merge_files`)

Combines 2+ CSV/Excel files into one, cleaning each individually first (so
column names align even across files with different casing/spacing), then
deduplicating across the combined set. Files don't need identical columns —
mismatched columns are kept, not dropped.

Note: rows that look like duplicates but have different completeness (one
file has a column the other doesn't) are NOT collapsed together, since doing
so could silently discard real data. This is intentional, not a bug — worth
explaining to a client if they ask why a near-duplicate wasn't merged.

- Telegram: `/merge`, send files one at a time, then `/done`
- Discord: `!merge` with 2+ files attached to the same message

## Feature 5: Google Sheets output (`sheets_output.py`) — UNTESTED

Writes cleaned data directly to a Google Sheet instead of a downloaded file
— useful for the "recurring cleaning" pitch (client's sheet updates
automatically instead of them re-downloading a file each time).

**This one has not been run end-to-end** — it needs a live Google Cloud
service account and network access neither of which were available while
building this. The code is written correctly against gspread's documented
API, but verify it yourself before demoing it to a client. Setup
instructions are in the file's docstring (Google Cloud project, service
account JSON key, sharing the sheet with the service account's email).

## A note on "recurring automation" as a feature

This wasn't built as a code feature because it isn't really one for a
request/response bot — the bot is already repeatable (send a file anytime,
get a result). What actually makes something "recurring" is the business
arrangement (a retainer, a standing weekly drop) plus the bot running on a
server instead of your laptop (see Known Limitation below) so it's always
available, not the code itself doing anything different.

## Files

- `cleaner.py` — file-cleaning engine (Features 1 & 3) + merge (Feature 4)
- `extractor.py` — OCR extraction engine (Feature 2)
- `sheets_output.py` — Google Sheets output (Feature 5, untested)
- `telegram_bot.py` — Telegram wrapper (Features 1-4)
- `discord_bot.py` — Discord wrapper (Features 1-4)
- `requirements.txt` — dependencies

## Setup (do this once)

```bash
cd data-clean-bot
pip install -r requirements.txt
```

Tesseract OCR itself must also be installed on the machine (separate from
the Python package):
- Windows: download the installer from
  github.com/UB-Mannheim/tesseract/wiki, and make sure it's added to PATH
- Mac: `brew install tesseract`
- Linux: `sudo apt install tesseract-ocr`

## Running the Telegram bot

1. You already have a bot token from @BotFather.
2. Set it as an environment variable:
   - Windows CMD: `set TELEGRAM_BOT_TOKEN=your_token_here`
   - Windows PowerShell: `$env:TELEGRAM_BOT_TOKEN="your_token_here"`
   - Mac/Linux: `export TELEGRAM_BOT_TOKEN=your_token_here`
3. Run it:
   ```bash
   python telegram_bot.py
   ```
4. Send `/start`, then send either a `.csv`/`.xlsx` file OR a photo. The bot
   auto-detects which feature to use based on what you send.

## Running the Discord bot

1. Go to discord.com/developers/applications -> New Application -> Bot tab ->
   copy the token.
2. Under "Privileged Gateway Intents", turn ON "Message Content Intent" —
   without this the bot cannot read attachments or commands.
3. Use the OAuth2 URL Generator (scope: `bot`; permissions: Send Messages,
   Attach Files, Read Message History) to get an invite link, and add the bot
   to a server you control.
4. Set the token as an environment variable (same pattern as above, but
   `DISCORD_BOT_TOKEN`).
5. Run it:
   ```bash
   python discord_bot.py
   ```
6. Use `!clean` + attached file for cleaning, `!extract` + attached photo
   for OCR extraction.

## Demo tip for pitching this

Run the bot in your own test server/chat first. For cleaning: deliberately
upload a messy file. For extraction: snap a photo of a real receipt or
printed table. Screen-record both results coming back in ~5 seconds each.
That recording is your Upwork/DM proof — nobody needs to trust the concept,
they can just watch it work.

## Known limitation

Both bots run as long as your terminal session is open (`python
telegram_bot.py` / `python discord_bot.py` must keep running). For a real
client using this daily, this needs to run on a server (Railway/Render, same
idea as the Twilio project) instead of your laptop — fine for demos, not for
production use yet.
