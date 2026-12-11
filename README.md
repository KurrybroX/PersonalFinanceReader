# Statement reader

A private, offline alternative to Mint and Rocket Money. It reads the transaction
exports your bank and credit card sites already give you (CSV, OFX, QFX, QBO),
merges them, skips duplicates, and lets you label every merchant descriptor with a
clean name, a category and flags: recurring, transfer, business or hidden.

No accounts, no server, no data sharing.

## Desktop app (Python)

```
python statement_reader.py
```

Needs Python 3.8+ with tkinter. It's included with the python.org installers for
Windows and macOS; on Linux install `python3-tk`. Nothing else to install.

Your rules and imported transactions are saved in `~/.statement_reader/` on your
computer. Use **File → Back up rules** to move your labels to another machine.

## Web version

`docs/index.html` is the same tool as a single page that runs in the browser.
Open it directly, or turn on GitHub Pages for this repo (Settings → Pages →
Deploy from a branch → `main`, folder `/docs`) and open the Pages link.
Files you drop in are read in the browser and never uploaded.

## Getting exports from your bank

Look for "Download transactions" or "Export" on the account activity page and
pick CSV, or Quicken/QuickBooks (QFX/QBO). Excel and PDF statements need saving as
CSV first.

The `.gitignore` blocks `.csv`, `.ofx`, `.qfx` and `.qbo` files so bank exports
can't be committed by accident.
