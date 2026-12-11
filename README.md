# Statement reader

A private, offline alternative to Mint and Rocket Money. It reads the transaction
exports your bank and credit card sites already give you (CSV, OFX, QFX, QBO)
or their PDF statements,
merges them, skips duplicates, and lets you label every merchant descriptor with a
clean name, a category and flags: recurring, transfer, business or hidden.

No accounts, no server, no data sharing.

## Desktop app (Python)

```
python statement_reader.py
```

Needs Python 3.8+ with tkinter. It's included with the python.org installers for
Windows and macOS; on Linux install `python3-tk`.

For PDF statements, install one extra package once:

```
pip install -r requirements.txt
```

PDF reading works on statements that have real text in them (almost all
downloaded statements do). Scanned or photographed statements can't be read.
If a PDF comes in with charges as money in, select it on the Files tab and use
**Columns…** to flip its signs. When your bank offers a CSV or QFX export, use
that instead; it's always more exact than a PDF.

Your rules and imported transactions are saved in `~/.statement_reader/` on your
computer. Use **File → Back up rules** to move your labels to another machine.

## Web version

`docs/index.html` is the same tool as a single page that runs in the browser.
Open it directly, or turn on GitHub Pages for this repo (Settings → Pages →
Deploy from a branch → `main`, folder `/docs`) and open the Pages link.
Files you drop in are read in the browser and never uploaded.

## Getting exports from your bank

Look for "Download transactions" or "Export" on the account activity page and
pick CSV, or Quicken/QuickBooks (QFX/QBO). PDF statements work in the desktop app.
Excel files need saving as CSV first.

The `.gitignore` blocks `.csv`, `.ofx`, `.qfx`, `.qbo` and `.pdf` files so bank exports
can't be committed by accident.
