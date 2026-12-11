#!/usr/bin/env python3
"""
Statement reader - a private, offline reader for bank and credit card exports.

Reads CSV, OFX, QFX and QBO exports and PDF statements, merges them, skips duplicates, and lets you
label every merchant descriptor with a clean name, a category and flags
(recurring, transfer, business, hidden). Nothing is sent anywhere.

Run:   python statement_reader.py
Needs: Python 3.8+ with tkinter (included with the python.org installers for
       Windows and macOS; on Linux install the python3-tk package).
       For PDF statements also:  pip install pdfplumber

Your data is kept in ~/.statement_reader/ (rules.json and files.json).
"""

import csv
import io
import json
import os
import random
import re
import subprocess
import sys
import uuid
from collections import Counter
from datetime import date, datetime, timedelta
from functools import lru_cache
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import tkinter.font as tkfont

DATA_DIR = Path.home() / ".statement_reader"

# --------------------------------------------------------------------------
# Categories and automatic guesses
# --------------------------------------------------------------------------

CATS = ["Groceries", "Dining", "Gas", "Transport", "Shopping", "Subscriptions",
        "Utilities", "Housing", "Insurance", "Health", "Income", "Transfer",
        "Cash", "Fees", "Bills", "Friends & family"]

KW = [(c, re.compile(p, re.I)) for c, p in [
    ("Transfer", r"transfer|payment thank|thank you|autopay|online payment|e-?payment|payment to (credit )?card|card payment|credit card (pmt|payment)|crcardpmt|zelle|venmo|cash app|paypal inst"),
    ("Income", r"payroll|dir dep|direct dep|salary|interest paid|dividend"),
    ("Housing", r"mortgage|\brent\b|\bhoa\b|property tax|loan servicing"),
    ("Utilities", r"eversource|electric|energy|water|sewer|internet|comcast|xfinity|spectrum|verizon|at&t|t-mobile|consolidated comm|propane|heating oil|national grid|unitil"),
    ("Groceries", r"market basket|hannaford|shaw'?s|whole foods|trader joe|aldi|kroger|safeway|stop & shop|price chopper|wegmans|grocery|supermarket|costco|bj'?s whole"),
    ("Dining", r"restaurant|cafe|coffee|starbucks|dunkin|mcdonald|burger|pizza|taco|chipotle|subway|wendy|doordash|grubhub|uber ?eats|diner|grill|bakery|\bpub\b|tst\*"),
    ("Gas", r"shell|exxon|mobil|irving|sunoco|citgo|gulf|cumberland|speedway|circle k|getty|\bbp\b|\bgas\b|fuel"),
    ("Transport", r"uber|lyft|ez-?pass|toll|parking|amtrak|transit|airline|delta air|jetblue|united air|southwest"),
    ("Subscriptions", r"netflix|spotify|hulu|disney|hbo|max\.com|youtube|apple\.com|itunes|google \*|audible|patreon|paramount|peacock|adobe|microsoft"),
    ("Shopping", r"amazon|amzn|target|walmart|best buy|home depot|lowe'?s|ebay|etsy|tj ?maxx|marshalls|kohl|macy|ikea|wayfair"),
    ("Health", r"cvs|walgreens|rite aid|pharmacy|dental|medical|clinic|hospital|doctor|optical|vision"),
    ("Insurance", r"insurance|geico|progressive|allstate|state farm|liberty mutual"),
    ("Cash", r"\batm\b|cash withdrawal|withdrawal"),
    ("Fees", r"\bfee\b|interest charge|finance charge|overdraft|late charge"),
]]

BANK_MAP = [(re.compile(p, re.I), c) for p, c in [
    ("groc", "Groceries"), ("food|drink|dining|restaur", "Dining"), ("gas|fuel", "Gas"),
    ("travel|transport|auto", "Transport"), ("bill|util", "Utilities"),
    ("health|medic|pharm", "Health"), ("payment|transfer", "Transfer"),
    ("entertain|subscri", "Subscriptions"), ("fee|interest", "Fees"),
    ("insur", "Insurance"), ("shop|merch|home|gift", "Shopping"),
]]


def new_id():
    return uuid.uuid4().hex[:8]


def money(n, cents=2):
    return "{}${:,.{}f}".format("−" if n < 0 else "", abs(n), cents)


def nice_date(iso, year=None):
    d = date.fromisoformat(iso)
    show_year = year if year is not None else d.year != date.today().year
    return d.strftime("%b %d, %Y" if show_year else "%b %d").replace(" 0", " ")


# --------------------------------------------------------------------------
# Parsing
# --------------------------------------------------------------------------

def _ok(y, m, d):
    try:
        if 1970 < y < 2100:
            return date(y, m, d).isoformat()
    except ValueError:
        pass
    return ""


def parse_date(s):
    if not s:
        return ""
    s = str(s).strip()
    m = re.match(r"^(\d{4})-?(\d{2})-?(\d{2})", s)
    if m:
        return _ok(int(m[1]), int(m[2]), int(m[3]))
    m = re.match(r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})\b", s)
    if m:
        a, b, y = int(m[1]), int(m[2]), int(m[3])
        if y < 100:
            y += 2000
        return _ok(y, b, a) if a > 12 else _ok(y, a, b)
    if re.search(r"[a-z]{3}", s, re.I):
        t = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", s).strip()
        for fmt in ("%b %d, %Y", "%B %d, %Y", "%b %d %Y", "%d %b %Y", "%d %B %Y",
                    "%d-%b-%Y", "%d-%b-%y", "%a %b %d %Y"):
            try:
                return datetime.strptime(t, fmt).date().isoformat()
            except ValueError:
                continue
    return ""


def parse_num(s):
    if s is None:
        return None
    t = str(s).strip()
    if not t or not re.search(r"\d", t):
        return None
    neg = bool(re.match(r"^\(.*\)$", t)) or "-" in t or bool(re.search(r"\bDR\b", t, re.I))
    t = re.sub(r"[^0-9.,]", "", t)
    if re.search(r",\d{2}$", t) and not re.search(r"\.\d{2}$", t):
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", "")
    try:
        v = float(t)
    except ValueError:
        return None
    return -v if neg else v


def read_csv_text(text):
    text = text.lstrip("﻿")
    sample = "\n".join(text.splitlines()[:20])
    delim = max([",", ";", "\t"], key=sample.count)
    rows = [[c.strip() for c in r] for r in csv.reader(io.StringIO(text), delimiter=delim)]
    return [r for r in rows if any(c for c in r)]


def header_row(rows):
    for i, r in enumerate(rows[:25]):
        joined = "|".join(r)
        if (re.search("date", joined, re.I)
                and re.search("amount|debit|credit|withdraw|deposit|value", joined, re.I)
                and not parse_date(r[0] if r else "")):
            return i
    return -1


def guess_map(head, rows):
    H = [h.lower() for h in head]

    def find(*patterns):
        for p in patterns:
            for i, h in enumerate(H):
                if re.search(p, h):
                    return i
        return -1

    m = {
        "date": find(r"^(transaction|trans\.?|txn)\s*date", r"^date$", r"post(ed|ing)?\s*date", r"date"),
        "desc": find(r"description|payee|merchant|narrative|details", r"^name$", r"memo"),
        "amount": find(r"^amount$|transaction amount|^amount", r"amount", r"^value$"),
        "debit": find(r"^debits?$|withdraw|money out|^charges?$|paid out"),
        "credit": find(r"^credits?$|deposit|money in|paid in"),
        "cat": find(r"category"),
        "type": find(r"^(transaction )?type$|debit/credit|cr/dr|indicator"),
    }
    sample = rows[:40]
    cols = list(range(len(head)))

    def share(i, fn):
        return sum(1 for r in sample if i < len(r) and fn(r[i])) / (len(sample) or 1)

    def has_cents(v):
        return bool(re.search(r"\d\.\d\d\b", v or ""))

    if m["date"] < 0 and cols:
        m["date"] = max(cols, key=lambda i: share(i, parse_date))
    if m["amount"] < 0 and m["debit"] < 0 and m["credit"] < 0:
        c = [i for i in cols if i != m["date"]]
        if c:
            m["amount"] = max(c, key=lambda i: share(i, has_cents))
    if m["desc"] < 0:
        def textlen(i):
            total = 0
            for r in sample:
                v = r[i] if i < len(r) else ""
                if parse_num(v) is None or re.search(r"[a-z]{3}", v, re.I):
                    total += len(v)
            return total
        c = [i for i in cols if i not in (m["date"], m["amount"])]
        if c:
            m["desc"] = max(c, key=textlen)
    return m


def _cell(r, i):
    return r[i] if 0 <= i < len(r) else ""


def from_csv(f):
    m, out, skip = f["map"], [], 0
    for r in f["rows"]:
        d = parse_date(_cell(r, m["date"]))
        a = parse_num(_cell(r, m["amount"])) if m["amount"] >= 0 else None
        if a is None and (m["debit"] >= 0 or m["credit"] >= 0):
            db, cr = parse_num(_cell(r, m["debit"])), parse_num(_cell(r, m["credit"]))
            if db is not None or cr is not None:
                a = abs(cr or 0) - abs(db or 0)
        if not d or a is None:
            skip += 1
            continue
        if m.get("type", -1) >= 0 and a > 0 and re.match(r"^(debit|dr|withdrawal)", _cell(r, m["type"]), re.I):
            a = -a
        out.append({
            "d": d,
            "desc": re.sub(r"\s+", " ", _cell(r, m["desc"])),
            "amt": round(-a if f["flip"] else a, 2),
            "bank": _cell(r, m["cat"]) if m["cat"] >= 0 else "",
        })
    f["skip"] = skip
    return out


def parse_ofx(text):
    def dec(s):
        return s.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")

    def tag(src, t):
        mm = re.search("<" + t + r">([^<\r\n]*)", src, re.I)
        return dec(mm[1].strip()) if mm else ""

    acct, org = tag(text, "ACCTID"), tag(text, "ORG")
    cc = bool(re.search("<CCSTMTRS>", text, re.I))
    out = []
    for b in re.split("<STMTTRN>", text, flags=re.I)[1:]:
        d, a = parse_date(tag(b, "DTPOSTED")), parse_num(tag(b, "TRNAMT"))
        if not d or a is None:
            continue
        n, memo = tag(b, "NAME"), tag(b, "MEMO")
        desc = n + " " + memo if n and memo and not memo.upper().startswith(n.upper()) else (n or memo)
        out.append({"d": d, "desc": desc, "amt": round(a, 2), "bank": "", "fid": tag(b, "FITID")})
    label = (org + " " if org else "") + ("card" if cc else "account") + (" ··" + acct[-4:] if acct else "")
    return out, label


# --------------------------------------------------------------------------
# PDF statements
# --------------------------------------------------------------------------

class PdfError(Exception):
    pass


def pdf_text(path):
    """Text of a PDF, page by page, with line breaks kept. Uses pdfplumber, else pypdf."""
    try:
        import pdfplumber
        with pdfplumber.open(str(path)) as pdf:
            return "\n".join((p.extract_text(x_tolerance=1.5, y_tolerance=3) or "") for p in pdf.pages)
    except ImportError:
        pass
    try:
        from pypdf import PdfReader
    except ImportError:
        raise PdfError("reading PDFs needs one extra package. In a terminal run:  pip install pdfplumber")
    try:
        return "\n".join((p.extract_text() or "") for p in PdfReader(str(path)).pages)
    except Exception as e:  # damaged or password-protected files
        raise PdfError("couldn't be opened (%s)." % e)


_MON = "(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?"
_D_NUM = r"\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?"
_D_TXT = _MON + r"\s+\d{1,2}(?:,?\s+\d{4})?"
_DATE = "(?:%s|%s)" % (_D_NUM, _D_TXT)
_AMT = r"\(?-?\$?\s?-?\d{1,3}(?:,\d{3})*\.\d{2}\)?-?(?:\s?(?:CR|DR))?"
_TX_LINE = re.compile(r"^(%s)\s+(?:(%s)\s+)?(.+?)\s+(%s)(?:\s+(%s))?\s*$" % (_DATE, _DATE, _AMT, _AMT), re.I)
_PERIOD = re.compile(r"(%s|%s)\s*(?:-|–|to|through|thru)\s*(%s|%s)" % (
    r"\d{1,2}/\d{1,2}/\d{2,4}", _MON + r"\s+\d{1,2},?\s+\d{4}", r"\d{1,2}/\d{1,2}/\d{2,4}", _MON + r"\s+\d{1,2},?\s+\d{4}"), re.I)

_CARD_HINT = re.compile(r"minimum payment due|credit (limit|line)|available credit|payment due date|cash advance limit", re.I)
_BANK_HINT = re.compile(r"deposits and (other )?additions|checks paid|beginning balance on|withdrawals and|"
                        r"total deposits|daily (ending )?balance|checking|savings account", re.I)
_SEC_IN = re.compile(r"deposits|additions|credits|money in|incoming|payments?,? (and )?(other )?credits|refunds", re.I)
_SEC_OUT = re.compile(r"withdrawals|debits|checks paid|purchase|new charges|card transactions|electronic payments|"
                      r"fees|interest charged|cash advances|money out|outgoing|atm", re.I)
_IN_WORDS = re.compile(r"deposit|payroll|dir dep|direct dep|salary|refund|interest paid|transfer from|credit\b|reversal", re.I)
_SKIP = re.compile(r"^(sub)?total\b|^(beginning|ending|opening|closing|previous|new|statement) balance|"
                   r"balance (forward|brought)", re.I)


def _pdf_date(s, end):
    """Date on a statement line. Lines without a year take it from the statement period end."""
    s = s.strip().rstrip(",")
    d = parse_date(s)
    if d and (re.search(r"\d{4}", s) or re.search(r"\d+[/-]\d+[/-]\d+", s)):
        return d
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})$", s)
    if m:
        mo, dy = int(m[1]), int(m[2])
    else:
        try:
            t = datetime.strptime(re.sub(r"\.", "", s)[:3].title() + " " + s.split()[-1], "%b %d")
        except ValueError:
            return ""
        mo, dy = t.month, t.day
    y = end.year if end else date.today().year
    if end and mo > end.month:
        y -= 1  # a December charge on a January statement
    return _ok(y, mo, dy)


_BAL = r"[^$\n]{0,40}?\$?\s?(-?\$?[\d,]+\.\d{2})"
_BAL_START = re.compile(r"(?:beginning|opening|previous|starting) balance" + _BAL, re.I)
_BAL_END = re.compile(r"(?:ending|closing|new|statement) balance" + _BAL, re.I)


def balance_check(text, rows, is_card):
    """Compares what was read with the statement's own opening and closing balances.
    Returns the difference in dollars (0.0 means every dollar is accounted for), or None if
    the statement doesn't show both balances."""
    a, b = _BAL_START.search(text), _BAL_END.search(text)
    if not (a and b):
        return None
    start, end = parse_num(a[1]), parse_num(b[1])
    if start is None or end is None:
        return None
    expected = (start - end) if is_card else (end - start)  # card balances grow with spending
    return round(sum(t["amt"] for t in rows) - expected, 2) + 0.0


def parse_pdf_text(text):
    """Returns (transactions, is_card, last4, check). Each transaction has its sign settled.
    check is the gap between what was read and the statement's balances (see balance_check)."""
    end = None
    m = _PERIOD.search(text)
    if m:
        e = parse_date(m[2])
        end = date.fromisoformat(e) if e else None
    if not end:
        m = re.search(r"(?:closing|statement|ending)\s+date[:\s]+(%s)" % _DATE, text, re.I)
        if m and parse_date(m[1]):
            end = date.fromisoformat(parse_date(m[1]))
    is_card = bool(_CARD_HINT.search(text)) and not _BANK_HINT.search(text)
    m = re.search(r"account(?:\s+number|\s+ending(?:\s+in)?|\s+no\.?|\s*#)?[:\s]*[\dxX*•\-\s]{0,20}(\d{4})\b", text, re.I)
    last4 = m[1] if m else ""

    found, section = [], 0  # +1 money in, -1 money out, 0 unknown
    for raw in text.splitlines():
        line = re.sub(r"\s+", " ", raw).strip()
        if not line:
            continue
        tm = _TX_LINE.match(line)
        if not tm:
            if len(line) < 70 and not re.search(r"\d+\.\d{2}", line):
                if _SEC_IN.search(line) and not _SEC_OUT.search(line):
                    section = 1
                elif _SEC_OUT.search(line):
                    section = -1
            continue
        d = _pdf_date(tm[1], end)
        desc = tm[3].strip(" -*")
        if not d or _SKIP.search(desc) or not re.search(r"[A-Za-z]", desc):
            continue
        amt_s = tm[4]
        v = parse_num(amt_s)
        if v is None:
            continue
        if abs(v) < 0.005:
            continue  # cancelled or zero lines
        found.append((d, desc, v, v < 0 or bool(re.search(r"\bCR\b", amt_s, re.I)), section))

    # A statement that prints most amounts with minus signs already says which way the money went.
    signed = sum(1 for f in found if f[3]) > 0.3 * len(found) if found else False
    if signed:
        is_card = False
    out = []
    for d, desc, v, printed_neg, section in found:
        mag = abs(v)
        if is_card:
            # card statements print charges as positive and credits as negative
            amt = mag if (printed_neg or section == 1) else -mag
        elif printed_neg:
            amt = -mag
        elif section:
            amt = mag * section
        else:
            amt = mag if _IN_WORDS.search(desc) else -mag
        out.append({"d": d, "desc": desc, "amt": round(amt, 2), "bank": ""})
    return out, is_card, last4, balance_check(text, out, is_card)


# --------------------------------------------------------------------------
# Names, rules, recurring
# --------------------------------------------------------------------------

_PREFIX = re.compile(r"^((POS|DEBIT CARD PURCHASE|DEBIT CARD|CHECKCARD|PURCHASE AUTHORIZED ON \S+|"
                     r"PURCHASE|RECURRING|ACH DEBIT|ACH CREDIT|DBT CRD \d+|SQ \*|TST\* ?|PAYPAL \*|PP\*)\s*)+")


_STATES = set("AL AK AZ AR CA CO CT DE DC FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM NY "
              "NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY".split())
_PROCESSOR = re.compile(r"^(?:PAYPAL|PP|SQ|TST|SP|FSP|CTLP|KLARNA|AFFIRM|CKO|BT|IN|PY)\s?\*\s?([A-Z0-9][^*]*)")


def titlecase(w):
    return re.sub(r"(^|[\s&.-])([a-z])", lambda m: m[1] + m[2].upper(), w.lower())


def _person(name):
    """'MICHELLE P HAMILTON' -> 'Michelle Hamilton' (middle initials dropped so one person stays one name)."""
    words = [w for w in re.sub(r"[^A-Za-z' -]", " ", name).split() if len(w) > 1]
    return titlecase(" ".join(words[:4]))


_P2P = [
    # Zelle payment to MICHAEL COALSON Conf# ...   /   Zelle payment from X for "stuff"; Conf# ...
    (re.compile(r"\bzelle\b(?:\s+(?:payment|transfer))?\s+(to|from)\s+(.+?)(?:\s+for\s+\S.*|;.*|\s+conf(?:irmation)?#?.*|\s+on\s+\d.*)?$", re.I),
     lambda m: "Zelle %s %s" % (m[1].lower(), _person(m[2]))),
    # VENMO *JANE DOE / VENMO*RILEY K 12/07 ... PMNT RCVD
    (re.compile(r"\bvenmo\s*\*\s*([a-z][a-z .'-]*?)(?=\s+\d|\s+pmnt|\s+payment|\s*$)", re.I),
     lambda m: "Venmo %s" % _person(m[1])),
    # CASH APP*JOHN SMITH
    (re.compile(r"\bcash\s?app\s*\*\s*([a-z][a-z .'-]*?)(?=\s+\d|\s*$)", re.I),
     lambda m: "Cash App %s" % _person(m[1])),
    # Online Banking transfer from SAV 0565 / Mobile Banking payment to CRD 7270
    (re.compile(r"\b(?:online|mobile)\s+banking\s+(transfer|payment)\s+(to|from)\s+([a-z]{2,4})\s+(\d{4})", re.I),
     lambda m: "%s %s %s %s" % (m[1].title(), m[2].lower(), m[3].upper(), m[4])),
    # ACH transfer to KEVIN RILEY Requested on ...
    (re.compile(r"\bach\s+transfer\s+(to|from)\s+(.+?)(?=\s+requested|\s+on\s+\d|\s+conf|$)", re.I),
     lambda m: "ACH transfer %s %s" % (m[1].lower(), _person(m[2]))),
]


@lru_cache(maxsize=None)
def merchant(s):
    for rx, fmt in _P2P:
        m = rx.search(s)
        if m:
            name = fmt(m).strip()
            if len(name.split()) >= 3 or "Venmo" in name or "Cash App" in name:
                return name
    t = s.upper()
    # "PURCHASE 0514 PAYPAL *TICKETMAS 888..." -> the merchant is the part after the processor's star
    pm = _PROCESSOR.search(re.sub(r"^(PURCHASE|CHECKCARD|RECURRING|POS)\s+\d{4}\s+", "", t))
    if pm:
        t = pm[1]
    t = _PREFIX.sub("", t, count=1)
    t = re.sub(r"[#*]\S*", " ", t)
    t = re.sub(r"\b\d{1,2}/\d{1,2}(/\d{2,4})?\b", " ", t)
    t = re.sub(r"\d{3,}", " ", t)
    t = re.sub(r"[^A-Z&'. ]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    words = [x for x in t.split(" ") if len(x) > 1 or x == "&"]
    while len(words) > 1 and words[-1] in _STATES:
        words.pop()  # trailing state code: "PATREON 888... CA"
    w = " ".join(words[:3])
    w = re.sub(r"[.&]+$", "", w).strip()
    return titlecase(w) if w else (s[:28] or "Unknown")


def auto_cat(t):
    for c, rx in KW:
        if rx.search(t["desc"]):
            return c
    if t.get("bank"):
        for rx, c in BANK_MAP:
            if rx.search(t["bank"]):
                return c
    return "Income" if t["amt"] > 0 else "Other"


def rule_hits(r, t):
    if r["dir"] == "out" and t["amt"] >= 0:
        return False
    if r["dir"] == "in" and t["amt"] <= 0:
        return False
    if r["mode"] == "exact":
        return t["key"] == r["match"]
    return r["match"].upper() in t["up"]


def cadence(tx):
    o = sorted((t for t in tx if t["amt"] < 0), key=lambda t: t["d"])
    if len(o) < 2:
        return None
    amounts = sorted(-t["amt"] for t in o)
    med = amounts[len(amounts) // 2]
    first, last = date.fromisoformat(o[0]["d"]), date.fromisoformat(o[-1]["d"])
    gap = (last - first).days / (len(o) - 1)
    steady = sum(1 for a in amounts if abs(a - med) <= med * 0.10 + 1) / len(amounts)
    months = len({t["d"][:7] for t in o})
    label = ("Weekly" if gap < 10 else "Every 2 weeks" if gap < 20 else "Monthly" if gap < 45
             else "Quarterly" if gap < 120 else "Yearly")
    return {"med": med, "gap": gap, "steady": steady, "months": months, "label": label,
            "monthly": med * 30.44 / gap if gap >= 1 else med, "last": o[-1]["d"], "n": len(o)}


def looks_recurring(c):
    return bool(c and c["n"] >= 3 and c["months"] >= 3 and c["steady"] >= 0.75 and 6 <= c["gap"] <= 400)


def clean_rule(r):
    return {
        "id": str(r.get("id") or new_id()),
        "match": str(r.get("match", "")),
        "mode": "contains" if r.get("mode") == "contains" else "exact",
        "dir": r.get("dir") if r.get("dir") in ("in", "out") else "any",
        "name": str(r.get("name") or r.get("match", "")),
        "cat": str(r.get("cat") or "Other"),
        "rec": bool(r.get("rec")), "xfer": bool(r.get("xfer")),
        "ign": bool(r.get("ign")), "biz": bool(r.get("biz")),
        "note": str(r.get("note") or ""),
    }


# --------------------------------------------------------------------------
# Model
# --------------------------------------------------------------------------

class Model:
    def __init__(self, data_dir=DATA_DIR):
        self.dir = Path(data_dir)
        self.files, self.rules, self.extra_cats, self.overrides = [], [], [], {}
        self.all, self.groups, self.dups = [], {}, 0

    # storage --------------------------------------------------------------
    def _read(self, name, default):
        try:
            return json.loads((self.dir / name).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return default

    def _write(self, name, data):
        self.dir.mkdir(parents=True, exist_ok=True)
        tmp = self.dir / (name + ".tmp")
        tmp.write_text(json.dumps(data, indent=1), encoding="utf-8")
        os.replace(tmp, self.dir / name)

    def load(self):
        r = self._read("rules.json", {})
        self.rules = [clean_rule(x) for x in r.get("rules", []) if x.get("match")]
        self.extra_cats = [str(c) for c in r.get("categories", [])]
        self.overrides = {str(k): v for k, v in r.get("overrides", {}).items() if isinstance(v, dict)}
        self.files = [f for f in self._read("files.json", []) if isinstance(f, dict) and "base" in f]
        self.sort_rules()

    def save_rules(self):
        self.sort_rules()
        self._write("rules.json", {"rules": self.rules, "categories": self.extra_cats,
                                   "overrides": self.overrides})

    def save_files(self):
        self._write("files.json", [f for f in self.files if not f.get("sample")])

    def sort_rules(self):
        self.rules.sort(key=lambda r: (0 if r["mode"] == "exact" else 1, -len(r["match"])))

    def all_cats(self):
        return CATS + [c for c in self.extra_cats if c not in CATS] + ["Other"]

    # importing ------------------------------------------------------------
    def add_paths(self, paths):
        warnings = []
        self.files = [f for f in self.files if not f.get("sample")]
        for p in paths:
            p = Path(p)
            if p.suffix.lower() == ".pdf":
                w = self.add_pdf(p)
                if w:
                    warnings.append(w)
                continue
            if p.suffix.lower() in (".xls", ".xlsx", ".numbers"):
                warnings.append(f"{p.name}: save it as CSV from your bank's site or a spreadsheet app, then add it again.")
                continue
            try:
                raw = p.read_bytes()
            except OSError as e:
                warnings.append(f"{p.name}: couldn't be read ({e}).")
                continue
            for enc in ("utf-8-sig", "cp1252", "latin-1"):
                try:
                    text = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            w = self.add_text(p.name, text)
            if w:
                warnings.append(w)
        self.save_files()
        return warnings

    def add_pdf(self, path):
        try:
            text = pdf_text(path)
        except PdfError as e:
            return "%s: %s" % (path.name, e)
        if len(re.sub(r"\s", "", text)) < 40:
            return ("%s: this PDF is a scanned image with no text in it, so it can't be read. "
                    "Download the CSV or QFX export from your bank instead." % path.name)
        rows, is_card, last4, check = parse_pdf_text(text)
        acct = re.sub(r"_+", " ", path.stem)[:28] + (" ··" + last4 if last4 else "")
        f = {"id": new_id(), "name": path.name, "kind": "pdf", "acct": acct, "on": True, "raw": rows,
             "flip": False, "card": is_card, "skip": 0, "sample": False, "check": check}
        f["base"] = [dict(t) for t in rows]
        self.files.append(f)
        if not rows:
            return ("%s: no transaction lines were found. This statement's layout isn't one the reader "
                    "recognises yet; the CSV or QFX export from the same bank will work." % path.name)
        if check:
            return ("%s: read %d transactions, but they come to %s %s than the statement's balances say. "
                    "Some lines were probably missed; check this file against the paper statement, or use the "
                    "bank's CSV or QFX export." % (path.name, len(rows), money(abs(check)),
                                                     "more" if check > 0 else "less"))
        return None

    def add_text(self, name, text, sample=False):
        fid = new_id()
        if re.search(r"\.(ofx|qfx|qbo)$", name, re.I) or re.search(r"<OFX>|OFXHEADER", text[:5000], re.I):
            base, label = parse_ofx(text)
            f = {"id": fid, "name": name, "kind": "ofx", "acct": label, "on": True, "base": base, "skip": 0}
        else:
            rows = read_csv_text(text)
            hi = header_row(rows)
            head = rows[hi] if hi >= 0 else ["Column %d" % (i + 1) for i in range(len(rows[0]) if rows else 0)]
            body = [r for r in rows[hi + 1:] if len(r) > 1]
            acct = re.sub(r"_+", " ", re.sub(r"\.[^.]+$", "", name))[:32]
            f = {"id": fid, "name": name, "kind": "csv", "acct": acct, "on": True,
                 "head": head, "rows": body, "flip": False, "auto": False}
            f["map"] = guess_map(head, body)
            f["base"] = from_csv(f)
            pos = sum(1 for t in f["base"] if t["amt"] > 0)
            if f["map"]["amount"] >= 0 and len(f["base"]) > 3 and pos / len(f["base"]) > 0.7:
                f["flip"] = f["auto"] = True
                f["base"] = from_csv(f)
        f["sample"] = sample
        self.files.append(f)
        if not f["base"]:
            return f"{name}: no transactions found. Use Columns… on the Files tab to point at the right ones."
        return None

    # derived data -----------------------------------------------------------
    def rule_for(self, t):
        for r in self.rules:
            if rule_hits(r, t):
                return r
        return None

    def compute(self):
        seen, self.all, self.dups = set(), [], 0
        for f in self.files:
            if not f.get("on", True):
                continue
            n = {}
            for t in f["base"]:
                k0 = "%s|%.2f|%s" % (t["d"], t["amt"], t["desc"].lower())
                n[k0] = n.get(k0, 0) + 1
                k = "%s#%d" % (k0, n[k0])
                if k in seen:
                    self.dups += 1
                    continue
                seen.add(k)
                x = dict(t, acct=f["acct"], key=merchant(t["desc"]), up=t["desc"].upper())
                r = self.rule_for(x)
                ac = auto_cat(x)
                x.update(rule=r, auto=ac, name=r["name"] if r else x["key"], cat=r["cat"] if r else ac,
                         rec=bool(r and r["rec"]), biz=bool(r and r["biz"]), ign=bool(r and r["ign"]),
                         g=("r:" + r["id"]) if r else ("k:" + x["key"]))
                x["xfer"] = (r["xfer"] or r["cat"] == "Transfer") if r else ac == "Transfer"
                x["tid"] = k
                ov = self.overrides.get(k)
                x["ov"] = ov
                if ov:
                    if ov.get("name"):
                        x["name"] = ov["name"]
                    if ov.get("cat"):
                        x["cat"] = ov["cat"]
                        x["xfer"] = ov["cat"] == "Transfer"
                    if "ign" in ov:
                        x["ign"] = bool(ov["ign"])
                self.all.append(x)
        self.groups = {}
        for t in self.all:
            g = self.groups.get(t["g"])
            if g is None:
                r = t["rule"]
                g = self.groups[t["g"]] = {"k": t["g"], "rule": r, "name": r["name"] if r else t["key"],
                                           "cat": r["cat"] if r else t["auto"],
                                           "key": t["key"], "auto": t["auto"], "tx": [], "out": 0.0,
                                           "inn": 0.0, "raws": Counter()}
            g["tx"].append(t)
            if t["amt"] < 0:
                g["out"] -= t["amt"]
            else:
                g["inn"] += t["amt"]
            g["raws"][t["desc"]] += 1

    def upsert(self, g, **patch):
        if g["rule"]:
            g["rule"].update(patch)
        else:
            r = {"id": new_id(), "match": g["key"], "mode": "exact", "dir": "any", "name": g["name"],
                 "cat": g["cat"], "rec": False, "xfer": g["cat"] == "Transfer", "ign": False,
                 "biz": False, "note": ""}
            r.update(patch)
            self.rules.append(r)
        self.save_rules()

    def is_xfer_group(self, g):
        r = g["rule"]
        return (r["xfer"] or r["cat"] == "Transfer") if r else g["auto"] == "Transfer"


# --------------------------------------------------------------------------
# Sample data
# --------------------------------------------------------------------------

def sample_files():
    rnd = random.Random(11)
    today = date.today()
    ck = [["Posting Date", "Description", "Amount"]]
    cd = [["Transaction Date", "Post Date", "Description", "Category", "Amount"]]

    def day(i):
        return (today - timedelta(days=i)).strftime("%m/%d/%Y")

    def card(i, desc, cat, a):
        cd.append([day(i), day(max(0, i - 1)), desc, cat, "%.2f" % a])

    for i in range(95, -1, -1):
        t = today - timedelta(days=i)
        dom, dow = t.day, (t.weekday() + 1) % 7
        if i % 14 == 3:
            ck.append([day(i), "ACME CORP PAYROLL DIR DEP PPD", "2412.37"])
        if dom == 1:
            ck.append([day(i), "LAKEVIEW LOAN SERVICING MORTGAGE PMT", "-1412.00"])
        if dom == 8:
            ck.append([day(i), "EVERSOURCE ELECTRIC WEB PMT", "-%.2f" % (110 + rnd.random() * 60)])
        if dom == 12:
            ck.append([day(i), "CONSOLIDATED COMM INTERNET", "-79.99"])
        if dom == 15:
            ck.append([day(i), "ATM WITHDRAWAL 004211", "-60.00"])
        if dom == 20:
            p = 800 + rnd.random() * 400
            ck.append([day(i), "ONLINE PAYMENT TO CREDIT CARD 4417", "-%.2f" % p])
            card(i, "PAYMENT THANK YOU", "Payment", -p)
        if dow == 2 and rnd.random() < 0.5:
            ck.append([day(i), "POS MARKET BASKET #34", "-%.2f" % (20 + rnd.random() * 40)])
        if dow == 6:
            card(i, "HANNAFORD #8134", "Groceries", 85 + rnd.random() * 70)
        if rnd.random() < 0.35:
            card(i, "DUNKIN #339211", "Food & Drink", 3 + rnd.random() * 9)
        if rnd.random() < 0.12:
            card(i, "AMZN Mktp US*" + format(rnd.randrange(10 ** 8), "X"), "Shopping", 12 + rnd.random() * 80)
        if dom == 4:
            card(i, "NETFLIX.COM", "Entertainment", 15.49)
        if dom == 9:
            card(i, "SPOTIFY USA", "Entertainment", 11.99)
        if dom == 17:
            card(i, "PLANET FIT CLUB FEES", "Health & Wellness", 24.99)
        if rnd.random() < 0.11:
            card(i, "SHELL OIL 57442133", "Gas", 38 + rnd.random() * 25)
        if rnd.random() < 0.08:
            card(i, "SQ *LAKESIDE CAFE", "Food & Drink", 18 + rnd.random() * 30)
        if rnd.random() < 0.04:
            card(i, "THE HOME DEPOT #3405", "Home", 25 + rnd.random() * 140)
        if rnd.random() < 0.03:
            card(i, "CVS/PHARMACY #01234", "Health & Wellness", 9 + rnd.random() * 30)

    def to_csv(rows):
        buf = io.StringIO()
        csv.writer(buf).writerows(rows)
        return buf.getvalue()

    return [("Sample checking.csv", to_csv(ck)), ("Sample card.csv", to_csv(cd))]


# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------

ACCENT, ACCENT_DK, INK, PINK, MUTE, RED, BG, CARD = (
    "#00a86b", "#007a4d", "#0b0b0b", "#ffd6e0", "#5f5f5f", "#c8102e", "#ffffff", "#f4f4f4")
DIRS = [("any", "Money in and out"), ("out", "Only money out"), ("in", "Only money in")]
TABS = [("todo", "To review"), ("all", "All"), ("rec", "Recurring"), ("xfer", "Transfers"),
        ("biz", "Business"), ("ign", "Hidden")]
FLAGS = [("", "Any flag"), ("rec", "Recurring"), ("biz", "Business"), ("xfer", "Transfers"), ("todo", "Not reviewed")]
DIRF = [("", "In and out"), ("out", "Money out"), ("in", "Money in")]


class App(tk.Tk):
    def __init__(self, model):
        super().__init__()
        self.m = model
        self.title("Statement reader")
        self.geometry("1320x860")
        self.minsize(1040, 700)
        self.configure(bg=BG)
        self.sel = None
        self._loaded_sel = None
        self._quiet = False
        self.ctx_tid = None
        self.loading = False
        self.tx_sort = ("d", True)
        self.tx_rows = []
        self.cat_filter = None
        self._chart_data = {"months": [], "cats": [], "merch": []}

        self._fonts()
        self._styles()
        self._menu()
        self._header()
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self._build_overview()
        self._build_transactions()
        self._build_descriptors()
        self._build_files()
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.refresh_views())

        for seq in ("<Control-Return>", "<Command-Return>"):
            try:
                self.bind_all(seq, self._ctrl_enter)
            except tk.TclError:
                pass

        if not self.m.files:
            self.load_sample(quiet=True)
        self.refresh_all()

    # look -------------------------------------------------------------------
    def _fonts(self):
        base = tkfont.nametofont("TkDefaultFont")
        base.configure(size=10)
        fam = base.actual("family")
        for name in ("TkTextFont", "TkHeadingFont", "TkMenuFont"):
            try:
                tkfont.nametofont(name).configure(family=fam, size=10)
            except tk.TclError:
                pass
        self.f_base = base
        self.f_b = tkfont.Font(family=fam, size=10, weight="bold")
        self.f_s = tkfont.Font(family=fam, size=9)
        self.f_h = tkfont.Font(family=fam, size=13, weight="bold")
        self.f_title = tkfont.Font(family=fam, size=18, weight="bold")
        self.f_big = tkfont.Font(family=fam, size=26, weight="bold")

    def _styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", background=BG, foreground=INK, font=self.f_base)
        s.configure("TFrame", background=BG)
        s.configure("Card.TFrame", background=CARD)
        s.configure("TLabel", background=BG, foreground=INK)
        s.configure("Muted.TLabel", foreground=MUTE, font=self.f_s)
        s.configure("H.TLabel", font=self.f_h)
        s.configure("Title.TLabel", font=self.f_title)
        s.configure("B.TLabel", font=self.f_b)
        s.configure("Warn.TLabel", foreground=RED, font=self.f_b)
        s.configure("TButton", padding=(12, 5), background=CARD)
        s.configure("Accent.TButton", background=ACCENT, foreground="white", padding=(14, 6), font=self.f_b)
        s.map("Accent.TButton", background=[("active", ACCENT_DK), ("pressed", ACCENT_DK)])
        s.configure("Treeview", rowheight=26, background=BG, fieldbackground=BG)
        s.configure("Treeview.Heading", font=self.f_b, background=CARD, relief="flat")
        s.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "white")])
        s.configure("TNotebook", background=BG, borderwidth=0)
        s.configure("TNotebook.Tab", padding=(18, 8), font=self.f_b, background=CARD)
        s.map("TNotebook.Tab", background=[("selected", INK)], foreground=[("selected", "white")])
        s.configure("Green.Horizontal.TProgressbar", background=ACCENT, troughcolor=PINK, borderwidth=0)
        s.configure("Seg.Toolbutton", padding=(8, 4), background=CARD)
        s.map("Seg.Toolbutton", background=[("selected", INK)], foreground=[("selected", "white")])
        s.configure("TCheckbutton", background=BG)
        s.configure("TRadiobutton", background=BG)
        s.configure("Card.TCheckbutton", background=CARD)

    def _menu(self):
        mb = tk.Menu(self)
        fm = tk.Menu(mb, tearoff=False)
        fm.add_command(label="Add files…", command=self.add_files, accelerator="Ctrl+O")
        fm.add_command(label="Load sample data", command=self.load_sample)
        fm.add_separator()
        fm.add_command(label="Export transactions as CSV…", command=self.export_tx)
        fm.add_command(label="Back up rules…", command=self.export_rules)
        fm.add_command(label="Restore rules from backup…", command=self.import_rules)
        fm.add_command(label="Open data folder", command=self.open_data_folder)
        fm.add_separator()
        fm.add_command(label="Quit", command=self.destroy)
        mb.add_cascade(label="File", menu=fm)
        self.config(menu=mb)
        self.bind_all("<Control-o>", lambda e: self.add_files())

    def _header(self):
        top = tk.Frame(self, bg=INK)
        top.pack(fill="x")
        tk.Label(top, text="Statement reader", bg=INK, fg="white", font=self.f_title).pack(side="left", padx=16, pady=12)
        tk.Label(top, text="Offline · nothing leaves this computer", bg=INK, fg="#9fd9c0",
                 font=self.f_s).pack(side="left", padx=6)
        ttk.Button(top, text="Add files…", style="Accent.TButton", command=self.add_files).pack(side="right", padx=14)

        bar = ttk.Frame(self, padding=(14, 10))
        bar.pack(fill="x")
        ttk.Label(bar, text="Account").pack(side="left")
        self.v_acct = tk.StringVar(value="All accounts")
        self.cb_acct = ttk.Combobox(bar, textvariable=self.v_acct, state="readonly", width=26)
        self.cb_acct.pack(side="left", padx=(6, 16))
        self.cb_acct.bind("<<ComboboxSelected>>", lambda e: self.refresh_views())
        ttk.Label(bar, text="From").pack(side="left")
        self.v_from = tk.StringVar()
        e1 = ttk.Entry(bar, textvariable=self.v_from, width=12)
        e1.pack(side="left", padx=(6, 10))
        ttk.Label(bar, text="To").pack(side="left")
        self.v_to = tk.StringVar()
        e2 = ttk.Entry(bar, textvariable=self.v_to, width=12)
        e2.pack(side="left", padx=(6, 4))
        ttk.Label(bar, text="dates like 2026-09-01 or 9/1/2026", style="Muted.TLabel").pack(side="left", padx=(4, 16))
        for e in (e1, e2):
            e.bind("<Return>", lambda ev: self.refresh_views())
            e.bind("<FocusOut>", lambda ev: self.refresh_views())
        self.v_xfer = tk.BooleanVar(value=False)
        ttk.Checkbutton(bar, text="Count transfers and card payments in totals", variable=self.v_xfer,
                        command=self.refresh_views).pack(side="left")
        ttk.Button(bar, text="Reset", command=self.reset_filters).pack(side="right")

    # overview -----------------------------------------------------------------
    def _build_overview(self):
        ov = ttk.Frame(self.nb, padding=(0, 12, 0, 0))
        self.nb.add(ov, text="Overview")
        self.tab_ov = ov

        band = tk.Frame(ov, bg=ACCENT)
        band.pack(fill="x")
        self.l_range = tk.Label(band, bg=ACCENT, fg="white", anchor="w", font=self.f_b)
        self.l_range.grid(row=0, column=0, columnspan=4, sticky="w", padx=20, pady=(14, 4))
        self.stat = {}
        for i, (k, t) in enumerate([("out", "Spent"), ("in", "Came in"), ("net", "Net"), ("rec", "Recurring bills")]):
            band.columnconfigure(i, weight=1, uniform="s")
            box = tk.Frame(band, bg=ACCENT)
            box.grid(row=1, column=i, sticky="w", padx=20, pady=(0, 12))
            tk.Label(box, text=t, bg=ACCENT, fg="white", font=self.f_b).pack(anchor="w")
            self.stat[k] = tk.Label(box, text="$0", bg=ACCENT, fg="white", font=self.f_big)
            self.stat[k].pack(anchor="w")

        self.l_note = ttk.Label(ov, style="Muted.TLabel")
        self.l_note.pack(fill="x", pady=(8, 0))

        rec = ttk.Frame(ov)
        rec.pack(side="bottom", fill="x", pady=(8, 0))
        charts = ttk.Frame(ov)
        charts.pack(fill="both", expand=True, pady=(6, 0))
        self.cv = {}
        for i, (k, t, w) in enumerate([("months", "Money out and in by month", 3),
                                       ("cats", "Where it went  (click to filter)", 2),
                                       ("merch", "Top merchants  (click to search)", 2)]):
            charts.columnconfigure(i, weight=w, uniform="c")
            fr = ttk.Frame(charts, padding=(0, 0, 24, 0))
            fr.grid(row=0, column=i, sticky="nsew")
            ttk.Label(fr, text=t, style="H.TLabel").pack(anchor="w", pady=(0, 8))
            cv = tk.Canvas(fr, bg=BG, highlightthickness=0, height=170)
            cv.pack(fill="both", expand=True)
            cv.bind("<Configure>", lambda e, k=k: self.draw_chart(k))
            self.cv[k] = cv
        charts.rowconfigure(0, weight=1)

        rec.columnconfigure(0, weight=3, uniform="r")
        rec.columnconfigure(1, weight=2, uniform="r")
        rec.rowconfigure(1, weight=1)
        ttk.Label(rec, text="Recurring bills  (double-click to edit)", style="H.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Label(rec, text="Looks recurring", style="H.TLabel").grid(row=0, column=1, sticky="w", padx=(20, 0), pady=(0, 6))
        self.t_rec = self._tree(rec, [("name", "Name", 200), ("cat", "Category", 110), ("cad", "How often", 110),
                                      ("amt", "Usually", 90), ("mo", "Per month", 90), ("last", "Last charged", 100)], height=4)
        self.t_rec.master.grid(row=1, column=0, sticky="nsew")
        self.t_rec.bind("<Double-1>", lambda e: self._open_from(self.t_rec))
        right = ttk.Frame(rec, padding=(20, 0, 0, 0))
        right.grid(row=1, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)
        self.t_sug = self._tree(right, [("name", "Name", 170), ("cad", "How often", 100), ("amt", "Usually", 80)], height=4)
        self.t_sug.master.grid(row=0, column=0, sticky="nsew")
        b = ttk.Frame(right)
        b.grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Button(b, text="Mark selected as recurring", command=self.mark_suggested).pack(side="left")
        ttk.Label(b, text="  Steady schedule, steady amount", style="Muted.TLabel").pack(side="left")

    def _tree(self, parent, cols, height=10):
        fr = ttk.Frame(parent)
        fr.columnconfigure(0, weight=1)
        fr.rowconfigure(0, weight=1)
        t = ttk.Treeview(fr, columns=[c[0] for c in cols], show="headings", height=height, selectmode="browse")
        for c, label, w in cols:
            right = c in ("amt", "mo", "total", "n")
            t.heading(c, text=label, anchor="e" if right else "w")
            t.column(c, width=w, minwidth=40, anchor="e" if right else "w", stretch=c in ("name", "desc"))
        sb = ttk.Scrollbar(fr, orient="vertical", command=t.yview)
        t.configure(yscrollcommand=sb.set)
        t.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        t.tag_configure("xfer", foreground="#8a8a8a")
        t.tag_configure("pos", foreground=ACCENT_DK)
        t.tag_configure("todo", foreground=INK)
        t.tag_configure("done", foreground=ACCENT_DK)
        return t

    # transactions -------------------------------------------------------------
    def _build_transactions(self):
        tx = ttk.Frame(self.nb, padding=(0, 12, 0, 0))
        self.nb.add(tx, text="Transactions")
        self.tab_tx = tx
        bar = ttk.Frame(tx)
        bar.pack(fill="x", pady=(0, 10))
        ttk.Label(bar, text="Search").pack(side="left")
        self.v_q = tk.StringVar()
        ent = ttk.Entry(bar, textvariable=self.v_q, width=32)
        ent.pack(side="left", padx=(6, 14))
        self._q_after = None
        self.v_q.trace_add("write", lambda *a: self._debounce(self.refresh_tx))
        self.v_cat = tk.StringVar(value="All categories")
        self.cb_cat = ttk.Combobox(bar, textvariable=self.v_cat, state="readonly", width=18)
        self.cb_cat.pack(side="left", padx=(0, 10))
        self.v_flag = tk.StringVar(value=FLAGS[0][1])
        cb = ttk.Combobox(bar, textvariable=self.v_flag, state="readonly", width=14, values=[f[1] for f in FLAGS])
        cb.pack(side="left", padx=(0, 10))
        self.v_dirf = tk.StringVar(value=DIRF[0][1])
        cb2 = ttk.Combobox(bar, textvariable=self.v_dirf, state="readonly", width=12, values=[f[1] for f in DIRF])
        cb2.pack(side="left")
        for c in (self.cb_cat, cb, cb2):
            c.bind("<<ComboboxSelected>>", lambda e: self.refresh_tx())
        ttk.Button(bar, text="Export CSV…", command=self.export_tx).pack(side="right")

        cols = [("d", "Date", 100), ("name", "Name", 200), ("desc", "Bank description", 320), ("acct", "Account", 140),
                ("cat", "Category", 120), ("flags", "Flags", 130), ("amt", "Amount", 110)]
        self.t_tx = self._tree(tx, cols, height=20)
        self.t_tx.master.pack(fill="both", expand=True)
        for c, label, _ in cols:
            if c in ("d", "name", "cat", "amt", "acct"):
                self.t_tx.heading(c, command=lambda c=c: self._sort_tx(c))
        self.t_tx.bind("<Double-1>", lambda e: self._open_tx())
        for seq in ("<Button-3>", "<Button-2>"):
            self.t_tx.bind(seq, self._tx_menu)
        self.l_tx = ttk.Label(tx, style="Muted.TLabel")
        self.l_tx.pack(fill="x", pady=(8, 0))
        ttk.Label(tx, text="Double-click a row to label its descriptor. Right-click to change its category, for every "
                           "transaction like it or for just that one.",
                  style="Muted.TLabel").pack(fill="x")

    def _debounce(self, fn):
        if self._q_after:
            self.after_cancel(self._q_after)
        self._q_after = self.after(220, fn)

    # descriptors -----------------------------------------------------------------
    def _build_descriptors(self):
        de = ttk.Frame(self.nb, padding=(0, 12, 0, 0))
        self.nb.add(de, text="Descriptors")
        self.tab_de = de

        band = tk.Frame(de, bg=PINK)
        band.pack(fill="x")
        band.columnconfigure(0, weight=3)
        band.columnconfigure(1, weight=2)
        tk.Label(band, text="What does each descriptor mean?", bg=PINK, fg=INK, font=self.f_title,
                 anchor="w").grid(row=0, column=0, sticky="w", padx=20, pady=(12, 2))
        tk.Label(band, bg=PINK, fg=INK, anchor="w", justify="left", wraplength=760,
                 text="Banks label charges with codes like “SQ *LAKESIDE CAFE 0423 NH”. Give each one a name, a "
                      "category and any flags. Every past and future transaction that matches gets the same treatment.",
                 ).grid(row=1, column=0, sticky="w", padx=20, pady=(0, 12))
        pf = tk.Frame(band, bg=PINK)
        pf.grid(row=0, column=1, rowspan=2, sticky="ew", padx=20)
        self.l_prog = tk.Label(pf, bg=PINK, fg=INK, font=self.f_b, anchor="w")
        self.l_prog.pack(fill="x")
        self.pb = ttk.Progressbar(pf, style="Green.Horizontal.TProgressbar", maximum=100)
        self.pb.pack(fill="x", pady=4)
        self.l_prog2 = tk.Label(pf, bg=PINK, fg=MUTE, font=self.f_s, anchor="w")
        self.l_prog2.pack(fill="x")

        pw = ttk.PanedWindow(de, orient="horizontal")
        pw.pack(fill="both", expand=True, pady=(10, 0))
        left = ttk.Frame(pw)
        right = ttk.Frame(pw, padding=(18, 0, 0, 0))
        pw.add(left, weight=2)
        pw.add(right, weight=3)

        seg = ttk.Frame(left)
        seg.pack(fill="x")
        self.v_dtab = tk.StringVar(value="todo")
        self.seg_btns = {}
        for k, label in TABS:
            b = ttk.Radiobutton(seg, text=label, value=k, variable=self.v_dtab, style="Seg.Toolbutton",
                                command=self._dtab_changed)
            b.pack(side="left", padx=(0, 4))
            self.seg_btns[k] = b
        self.v_dq = tk.StringVar()
        dq = ttk.Entry(left, textvariable=self.v_dq)
        dq.pack(fill="x", pady=8)
        self.v_dq.trace_add("write", lambda *a: None if self._quiet else self._debounce(self._dtab_changed))
        self.t_de = self._tree(left, [("st", "", 26), ("name", "Name", 160), ("cat", "Category", 100),
                                      ("n", "Count", 56), ("total", "Total", 96)], height=12)
        self.t_de.master.pack(fill="both", expand=True)
        self.t_de.bind("<<TreeviewSelect>>", self._de_select)

        # editor
        r = right
        r.columnconfigure(1, weight=1)
        self.e_status = ttk.Label(r, style="Muted.TLabel")
        self.e_status.grid(row=0, column=0, columnspan=3, sticky="w")
        self.e_title = ttk.Label(r, style="Title.TLabel")
        self.e_title.grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 6))
        self.e_raws = tk.Listbox(r, height=4, relief="flat", bg=CARD, fg=INK, highlightthickness=0,
                                 activestyle="none", selectbackground=CARD, selectforeground=INK, font=self.f_s)
        self.e_raws.grid(row=2, column=0, columnspan=3, sticky="ew")
        sf = ttk.Frame(r)
        sf.grid(row=3, column=0, columnspan=3, sticky="ew", pady=6)
        self.e_stats = ttk.Label(sf)
        self.e_stats.pack(anchor="w")
        self.e_ctx = tk.Label(sf, bg=PINK, fg=INK, anchor="w", justify="left", padx=10, pady=5, font=self.f_b)
        self.e_hint = tk.Label(r, bg=ACCENT, fg="white", anchor="w", padx=10, pady=6, font=self.f_b)
        self.e_hint.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(0, 8))

        self.v_name, self.v_ecat, self.v_mode = tk.StringVar(), tk.StringVar(), tk.StringVar(value="exact")
        self.v_match, self.v_edir = tk.StringVar(), tk.StringVar(value=DIRS[0][1])
        self.v_rec, self.v_xf, self.v_biz, self.v_ign = (tk.BooleanVar() for _ in range(4))

        ttk.Label(r, text="Name", style="B.TLabel").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(r, textvariable=self.v_name).grid(row=5, column=1, columnspan=2, sticky="ew", pady=4)
        ttk.Label(r, text="Category", style="B.TLabel").grid(row=6, column=0, sticky="w", pady=4)
        self.cb_ecat = ttk.Combobox(r, textvariable=self.v_ecat)
        self.cb_ecat.grid(row=6, column=1, sticky="ew", pady=4)
        ttk.Label(r, text="Type a new name to make a category", style="Muted.TLabel").grid(row=6, column=2, sticky="w", padx=8)

        ttk.Label(r, text="Covers", style="B.TLabel").grid(row=7, column=0, sticky="nw", pady=4)
        cov = ttk.Frame(r)
        cov.grid(row=7, column=1, columnspan=2, sticky="ew", pady=4)
        cov.columnconfigure(1, weight=1)
        self.rb_exact = ttk.Radiobutton(cov, value="exact", variable=self.v_mode, command=self.live_count)
        self.rb_exact.grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Radiobutton(cov, text="Any description containing", value="contains", variable=self.v_mode,
                        command=self.live_count).grid(row=1, column=0, sticky="w")
        ttk.Entry(cov, textvariable=self.v_match).grid(row=1, column=1, sticky="ew", padx=(8, 0))
        self.l_count = ttk.Label(cov, style="Muted.TLabel")
        self.l_count.grid(row=2, column=0, columnspan=2, sticky="w")
        self.v_match.trace_add("write", self._match_typed)

        ttk.Label(r, text="Applies to", style="B.TLabel").grid(row=8, column=0, sticky="w", pady=4)
        cbd = ttk.Combobox(r, textvariable=self.v_edir, state="readonly", values=[d[1] for d in DIRS], width=20)
        cbd.grid(row=8, column=1, sticky="w", pady=4)
        cbd.bind("<<ComboboxSelected>>", lambda e: self.live_count())

        ttk.Label(r, text="Flags", style="B.TLabel").grid(row=9, column=0, sticky="nw", pady=4)
        fl = ttk.Frame(r)
        fl.grid(row=9, column=1, columnspan=2, sticky="ew", pady=4)
        fl.columnconfigure(0, weight=1, uniform="f")
        fl.columnconfigure(1, weight=1, uniform="f")
        for i, (var, t, sub) in enumerate([
                (self.v_rec, "Recurring bill or subscription", "Listed under Recurring bills"),
                (self.v_xf, "Transfer between my accounts", "Left out of spending and income"),
                (self.v_biz, "Business or tax", "Filter and export these together"),
                (self.v_ign, "Hide everywhere", "Pending, test or duplicate charges")]):
            box = ttk.Frame(fl, style="Card.TFrame", padding=(8, 6))
            box.grid(row=i // 2, column=i % 2, sticky="ew", padx=(0, 6), pady=(0, 6))
            ttk.Checkbutton(box, text=t, variable=var, style="Card.TCheckbutton").pack(anchor="w")
            tk.Label(box, text=sub, bg=CARD, fg=MUTE, font=self.f_s).pack(anchor="w", padx=(22, 0))
        self.v_xf.trace_add("write", self._xfer_ticked)

        ttk.Label(r, text="Note", style="B.TLabel").grid(row=10, column=0, sticky="nw", pady=4)
        self.t_note = tk.Text(r, height=2, wrap="word", relief="solid", borderwidth=1, font=self.f_base)
        self.t_note.grid(row=10, column=1, columnspan=2, sticky="ew", pady=4)

        acts = ttk.Frame(r)
        acts.grid(row=11, column=0, columnspan=3, sticky="w", pady=(10, 8))
        ttk.Button(acts, text="Save and next", style="Accent.TButton", command=lambda: self.save_editor(True)).pack(side="left")
        ttk.Button(acts, text="Save", command=lambda: self.save_editor(False)).pack(side="left", padx=8)
        self.b_forget = ttk.Button(acts, text="Forget this rule", command=self.forget_rule)
        self.b_forget.pack(side="left")
        ttk.Label(acts, text="   Ctrl+Enter saves and moves on", style="Muted.TLabel").pack(side="left")

        self.t_recent = self._tree(r, [("d", "Date", 80), ("desc", "Bank description", 250),
                                       ("one", "Just this one", 170), ("acct", "Account", 110),
                                       ("amt", "Amount", 85)], height=3)
        self.t_recent.bind("<Double-1>", self._recent_edit)
        for seq in ("<Button-3>", "<Button-2>"):
            self.t_recent.bind(seq, self._recent_edit)
        self.t_recent.master.grid(row=12, column=0, columnspan=3, sticky="nsew")
        r.rowconfigure(12, weight=1)

    # files -----------------------------------------------------------------------
    def _build_files(self):
        fl = ttk.Frame(self.nb, padding=(0, 12, 0, 0))
        self.nb.add(fl, text="Files")
        self.tab_fl = fl
        bar = ttk.Frame(fl)
        bar.pack(fill="x", pady=(0, 10))
        ttk.Button(bar, text="Add files…", style="Accent.TButton", command=self.add_files).pack(side="left")
        for t, cmd in [("Rename account…", self.rename_file), ("Columns…", self.columns_dialog),
                       ("Include / exclude", self.toggle_file), ("Remove", self.remove_file),
                       ("Load sample data", self.load_sample)]:
            ttk.Button(bar, text=t, command=cmd).pack(side="left", padx=(8, 0))
        self.t_fl = self._tree(fl, [("on", "Included", 70), ("acct", "Account", 200), ("name", "File", 240),
                                    ("n", "Count", 70), ("range", "Dates", 210), ("info", "Notes", 300)], height=14)
        self.t_fl.master.pack(fill="both", expand=True)
        self.t_fl.bind("<Double-1>", lambda e: self.columns_dialog())
        self.l_fl = ttk.Label(fl, style="Muted.TLabel", justify="left",
                              text="CSV, OFX, QFX, QBO and PDF statements from most US banks and card issuers work. "
                                   "Exports beat PDFs when your bank offers both. Excel files need saving as CSV first.\nImported transactions and your rules are kept in "
                                   + str(self.m.dir) + " on this computer only.")
        self.l_fl.pack(fill="x", pady=(10, 0))

    # data views ------------------------------------------------------------------
    def base_rows(self):
        acct = self.v_acct.get()
        f, t = parse_date(self.v_from.get()), parse_date(self.v_to.get())
        return [x for x in self.m.all if not x["ign"]
                and (acct in ("", "All accounts") or x["acct"] == acct)
                and (not f or x["d"] >= f) and (not t or x["d"] <= t)]

    def refresh_all(self):
        self.m.compute()
        accts = ["All accounts"] + list(dict.fromkeys(f["acct"] for f in self.m.files if f.get("on", True)))
        self.cb_acct["values"] = accts
        if self.v_acct.get() not in accts:
            self.v_acct.set("All accounts")
        self.refresh_files()
        self.refresh_views(force_editor=True)

    def refresh_views(self, force_editor=False):
        self.refresh_overview()
        self.refresh_tx()
        self.refresh_descriptors(force_editor)
        todo = sum(1 for g in self.m.groups.values() if not g["rule"])
        self.nb.tab(self.tab_de, text="Descriptors (%d to review)" % todo if todo else "Descriptors")

    def refresh_overview(self):
        vis = self.base_rows()
        cnt = [t for t in vis if self.v_xfer.get() or not t["xfer"]]
        out = -sum(t["amt"] for t in cnt if t["amt"] < 0)
        inn = sum(t["amt"] for t in cnt if t["amt"] > 0)
        self.stat["out"]["text"] = money(out, 0)
        self.stat["in"]["text"] = money(inn, 0)
        self.stat["net"]["text"] = ("+" if inn - out > 0 else "") + money(inn - out, 0)
        if vis:
            ds = sorted(t["d"] for t in vis)
            n_acct = len({t["acct"] for t in vis})
            self.l_range["text"] = "%s – %s  ·  %s transactions  ·  %d account%s" % (
                nice_date(ds[0], True), nice_date(ds[-1], True), format(len(vis), ","), n_acct, "" if n_acct == 1 else "s")
        else:
            self.l_range["text"] = "No transactions yet. Use Add files… to open a bank or card export."
        notes = []
        if any(f.get("sample") for f in self.m.files):
            notes.append("Showing sample data. Add your own files to replace it.")
        if self.m.dups:
            notes.append("%d duplicate transaction%s across files skipped." % (self.m.dups, "" if self.m.dups == 1 else "s"))
        hidden = sum(1 for t in self.m.all if t["ign"])
        if hidden:
            notes.append("%d hidden by your descriptor rules." % hidden)
        self.l_note["text"] = "  ".join(notes)

        mo = {}
        for t in cnt:
            k = t["d"][:7]
            o, i = mo.get(k, (0.0, 0.0))
            mo[k] = (o - t["amt"], i) if t["amt"] < 0 else (o, i + t["amt"])
        self._chart_data["months"] = [(date.fromisoformat(k + "-01").strftime("%b %y"), o, i)
                                      for k, (o, i) in sorted(mo.items())]
        cs = Counter()
        for t in cnt:
            if t["amt"] < 0:
                cs[t["cat"]] -= t["amt"]
        self._chart_data["cats"] = [(c, v, "") for c, v in cs.most_common()]
        ms, mn = Counter(), Counter()
        for t in cnt:
            if t["amt"] < 0 and not t["xfer"]:
                ms[t["name"]] -= t["amt"]
                mn[t["name"]] += 1
        self._chart_data["merch"] = [(n, v, "×%d" % mn[n]) for n, v in ms.most_common(12)]
        for k in self.cv:
            self.draw_chart(k)

        groups = [g for g in self.m.groups.values() if not (g["rule"] and g["rule"]["ign"])]
        rec = [(g, cadence(g["tx"])) for g in groups if g["rule"] and g["rule"]["rec"]]
        rec.sort(key=lambda x: -(x[1]["monthly"] if x[1] else 0))
        total = sum(c["monthly"] for _, c in rec if c)
        self.stat["rec"]["text"] = money(total, 0) + " /mo"
        self.t_rec.delete(*self.t_rec.get_children())
        for g, c in rec:
            self.t_rec.insert("", "end", iid=g["k"], values=(
                g["name"], g["cat"], c["label"] if c else "One charge so far", money(c["med"]) if c else "",
                money(c["monthly"], 0) if c else "", nice_date(c["last"]) if c else ""))
        if not rec:
            self.t_rec.insert("", "end", iid="__none", values=("Nothing marked recurring yet", "", "", "", "", ""))
        sug = []
        for g in groups:
            if (g["rule"] and (g["rule"]["rec"] or g["rule"]["xfer"])) or g["cat"] in ("Transfer", "Income"):
                continue
            c = cadence(g["tx"])
            if looks_recurring(c):
                sug.append((g, c))
        sug.sort(key=lambda x: -x[1]["monthly"])
        self.t_sug.delete(*self.t_sug.get_children())
        for g, c in sug[:10]:
            self.t_sug.insert("", "end", iid=g["k"], values=(g["name"], c["label"], money(c["med"])))

    def draw_chart(self, k):
        cv = self.cv[k]
        cv.delete("all")
        w, h = max(cv.winfo_width(), 50), max(cv.winfo_height(), 50)
        data = self._chart_data[k]
        if not data:
            cv.create_text(0, 10, anchor="nw", text="Nothing to show yet.", fill=MUTE, font=self.f_s)
            return
        if k == "months":
            row = 34
            data = data[-max(1, h // row):]
            mx = max(max(o, i) for _, o, i in data) or 1
            lw, room = 56, max(10, w - 56 - 78)
            for n, (lab, o, i) in enumerate(data):
                y = n * row
                cv.create_text(0, y + 14, anchor="w", text=lab, fill=INK, font=self.f_s)
                for j, (v, col) in enumerate(((o, INK), (i, ACCENT))):
                    yy = y + 3 + j * 13
                    x2 = lw + v / mx * room
                    cv.create_rectangle(lw, yy, max(lw + 1, x2), yy + 10, fill=col, outline="")
                    cv.create_text(x2 + 6, yy + 5, anchor="w", text=money(v, 0), fill=INK, font=self.f_s)
            return
        row = 40
        data = data[:max(1, h // row)]
        mx = data[0][1] or 1
        for n, (lab, v, sub) in enumerate(data):
            y, tag = n * row, "i%d" % n
            cv.create_text(0, y + 2, anchor="nw", text=lab + ("  " + sub if sub else ""), fill=INK,
                           font=self.f_base, tags=tag)
            cv.create_text(w - 2, y + 2, anchor="ne", text=money(v, 0), fill=INK, font=self.f_b, tags=tag)
            cv.create_rectangle(0, y + 24, w - 2, y + 31, fill=PINK, outline="", tags=tag)
            cv.create_rectangle(0, y + 24, max(2, (w - 2) * v / mx), y + 31, fill=ACCENT, outline="", tags=tag)
            cv.create_rectangle(0, y, w, y + row - 2, fill="", outline="", tags=tag)
            cv.tag_bind(tag, "<Button-1>", lambda e, lab=lab, k=k: self._chart_click(k, lab))
            cv.tag_bind(tag, "<Enter>", lambda e: cv.configure(cursor="hand2"))
            cv.tag_bind(tag, "<Leave>", lambda e: cv.configure(cursor=""))

    def _chart_click(self, k, lab):
        if k == "cats":
            self.v_cat.set(lab)
            self.v_q.set("")
        else:
            self.v_cat.set("All categories")
            self.v_q.set(lab)
        self.nb.select(self.tab_tx)
        self.refresh_tx()

    def refresh_tx(self):
        rows = self.base_rows()
        cats = ["All categories"] + [c for c in self.m.all_cats() if any(t["cat"] == c for t in rows)]
        self.cb_cat["values"] = cats
        if self.v_cat.get() not in cats:
            self.v_cat.set("All categories")
        q = self.v_q.get().strip().lower()
        cat = self.v_cat.get()
        flag = dict((b, a) for a, b in FLAGS).get(self.v_flag.get(), "")
        dirf = dict((b, a) for a, b in DIRF).get(self.v_dirf.get(), "")

        def keep(t):
            if cat != "All categories" and t["cat"] != cat:
                return False
            if flag == "todo" and t["rule"]:
                return False
            if flag and flag != "todo" and not t[flag]:
                return False
            if dirf == "in" and t["amt"] <= 0 or dirf == "out" and t["amt"] >= 0:
                return False
            if q:
                hay = " ".join([t["desc"], t["name"], t["acct"], t["cat"], (t["rule"] or {}).get("note", ""),
                                (t["ov"] or {}).get("note", ""),
                                "%.2f" % abs(t["amt"])]).lower()
                return q in hay
            return True

        rows = [t for t in rows if keep(t)]
        k, desc = self.tx_sort
        keyf = {"d": lambda t: t["d"], "amt": lambda t: t["amt"], "name": lambda t: t["name"].lower(),
                "cat": lambda t: t["cat"], "acct": lambda t: t["acct"]}[k]
        rows.sort(key=keyf, reverse=desc)
        self.tx_rows = rows
        tv = self.t_tx
        tv.delete(*tv.get_children())
        for i, t in enumerate(rows):
            flags = ", ".join(x for x, on in (("Just this one", bool(t["ov"])), ("Recurring", t["rec"]), ("Business", t["biz"]),
                                              ("Transfer", t["xfer"]), ("Not reviewed", not t["rule"])) if on)
            tags = (("xfer",) if t["xfer"] else ()) + (("pos",) if t["amt"] > 0 else ())
            tv.insert("", "end", iid=str(i), tags=tags, values=(
                nice_date(t["d"]), t["name"], t["desc"], t["acct"], t["cat"], flags,
                ("+" if t["amt"] > 0 else "") + money(t["amt"])))
        for c, lab in (("d", "Date"), ("amt", "Amount"), ("name", "Name"), ("cat", "Category"), ("acct", "Account")):
            tv.heading(c, text=lab + ((" ↓" if desc else " ↑") if c == k else ""))
        out = -sum(t["amt"] for t in rows if t["amt"] < 0)
        inn = sum(t["amt"] for t in rows if t["amt"] > 0)
        self.l_tx["text"] = "%s transactions  ·  out %s  ·  in %s" % (format(len(rows), ","), money(out), money(inn))

    def _sort_tx(self, c):
        k, desc = self.tx_sort
        self.tx_sort = (c, not desc) if k == c else (c, c == "d")
        self.refresh_tx()

    def _tx_menu(self, e):
        iid = self.t_tx.identify_row(e.y)
        if not iid:
            return
        self.t_tx.selection_set(iid)
        t = self.tx_rows[int(iid)]
        g = self.m.groups[t["g"]]
        menu = tk.Menu(self, tearoff=False)
        menu.add_command(label="Label this descriptor…", command=lambda: self.open_descriptor(t["g"], t["tid"]))
        one = tk.Menu(menu, tearoff=False)
        cur = (t["ov"] or {}).get("cat")
        for c in self.m.all_cats():
            one.add_command(label=("✓ " if c == cur else "   ") + c, command=lambda c=c: self._one_cat(t, c))
        menu.add_command(label="Edit just this one (name, category, note)…", command=lambda: self.one_dialog(t))
        menu.add_cascade(label="Set category for just this one", menu=one)
        if t["ov"]:
            menu.add_command(label="Undo “just this one” (use %s again)" % (t["rule"] or {}).get("cat", t["auto"]),
                             command=lambda: self._one_cat(t, None))
        menu.add_separator()
        sub = tk.Menu(menu, tearoff=False)
        for c in self.m.all_cats():
            sub.add_command(label=("✓ " if c == t["cat"] else "   ") + c, command=lambda c=c: self._quick_cat(g, c))
        menu.add_cascade(label="Set category for all “%s”" % t["name"], menu=sub)
        menu.add_command(label=("Unmark" if t["rec"] else "Mark") + " as recurring",
                         command=lambda: self._quick(g, rec=not t["rec"]))
        menu.add_command(label=("Unmark" if t["biz"] else "Mark") + " as business",
                         command=lambda: self._quick(g, biz=not t["biz"]))
        try:
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            menu.grab_release()

    def _recent_edit(self, e):
        iid = self.t_recent.identify_row(e.y)
        t = next((x for x in self.m.all if x["tid"] == iid), None) if iid else None
        if t:
            self.t_recent.selection_set(iid)
            self.ctx_tid = iid
            self.one_dialog(t)

    def one_dialog(self, t):
        """Name, category, note or hide for one transaction, without changing its descriptor's rule."""
        ov = dict(t["ov"] or {})
        base_name = t["rule"]["name"] if t["rule"] else t["key"]
        base_cat = t["rule"]["cat"] if t["rule"] else t["auto"]
        win = tk.Toplevel(self)
        win.title("Just this transaction")
        win.configure(bg=BG)
        win.transient(self)
        fr = ttk.Frame(win, padding=18)
        fr.pack(fill="both", expand=True)
        fr.columnconfigure(1, weight=1)
        ttk.Label(fr, text="%s   %s" % (nice_date(t["d"], True), money(t["amt"])), style="H.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(fr, text=t["desc"], style="Muted.TLabel", wraplength=460).grid(row=1, column=0, columnspan=2,
                                                                             sticky="w", pady=(2, 4))
        ttk.Label(fr, text="Usually: %s · %s. Changes here apply to this one transaction only." % (base_name, base_cat),
                  style="Muted.TLabel", wraplength=460).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 12))
        v_name = tk.StringVar(value=ov.get("name") or base_name)
        v_cat = tk.StringVar(value=ov.get("cat") or base_cat)
        v_ign = tk.BooleanVar(value=bool(ov.get("ign")))
        ttk.Label(fr, text="Name", style="B.TLabel").grid(row=3, column=0, sticky="w", pady=4, padx=(0, 10))
        en = ttk.Entry(fr, textvariable=v_name, width=44)
        en.grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Label(fr, text="Category", style="B.TLabel").grid(row=4, column=0, sticky="w", pady=4, padx=(0, 10))
        ttk.Combobox(fr, textvariable=v_cat, values=self.m.all_cats()).grid(row=4, column=1, sticky="ew", pady=4)
        ttk.Label(fr, text="Note", style="B.TLabel").grid(row=5, column=0, sticky="nw", pady=4, padx=(0, 10))
        note = tk.Text(fr, height=3, width=44, wrap="word", relief="solid", borderwidth=1, font=self.f_base)
        note.grid(row=5, column=1, sticky="ew", pady=4)
        note.insert("1.0", ov.get("note", ""))
        ttk.Checkbutton(fr, text="Hide this transaction everywhere", variable=v_ign).grid(
            row=6, column=1, sticky="w", pady=(4, 0))

        def save():
            new = {}
            name, cat = v_name.get().strip(), v_cat.get().strip()
            if name and name != base_name:
                new["name"] = name
            if cat and cat != base_cat:
                new["cat"] = cat
                if cat not in self.m.all_cats():
                    self.m.extra_cats.append(cat)
            txt = note.get("1.0", "end").strip()
            if txt:
                new["note"] = txt
            if v_ign.get():
                new["ign"] = True
            if new:
                self.m.overrides[t["tid"]] = new
            else:
                self.m.overrides.pop(t["tid"], None)
            self.m.save_rules()
            win.destroy()
            self.refresh_all()

        def clear():
            self.m.overrides.pop(t["tid"], None)
            self.m.save_rules()
            win.destroy()
            self.refresh_all()

        b = ttk.Frame(fr)
        b.grid(row=7, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(b, text="Cancel", command=win.destroy).pack(side="right")
        if t["ov"]:
            ttk.Button(b, text="Back to usual", command=clear).pack(side="right", padx=8)
        ttk.Button(b, text="Save", style="Accent.TButton", command=save).pack(side="right", padx=(0, 8))
        win.bind("<Return>", lambda e: save() if e.widget is not note else None)
        win.bind("<Escape>", lambda e: win.destroy())
        en.focus_set()
        en.select_range(0, "end")
        win.grab_set()

    def _one_cat(self, t, c):
        if c is None:
            self.m.overrides.pop(t["tid"], None)
        else:
            self.m.overrides[t["tid"]] = dict(t["ov"] or {}, cat=c)
            if c not in self.m.all_cats():
                self.m.extra_cats.append(c)
        self.m.save_rules()
        self.refresh_all()

    def _quick_cat(self, g, c):
        patch = {"cat": c}
        if not g["rule"]:
            patch["xfer"] = c == "Transfer"
        self._quick(g, **patch)

    def _quick(self, g, **patch):
        self.m.upsert(g, **patch)
        self.refresh_all()

    def _open_tx(self):
        sel = self.t_tx.selection()
        if sel:
            t = self.tx_rows[int(sel[0])]
            self.open_descriptor(t["g"], t["tid"])

    def _open_from(self, tree):
        sel = tree.selection()
        if sel and sel[0] in self.m.groups:
            self.open_descriptor(sel[0])

    def open_descriptor(self, k, tid=None):
        self.sel = k
        self.ctx_tid = tid
        g = self.m.groups.get(k)
        self.v_dtab.set("todo" if g and not g["rule"] else "all")
        self._quiet = True  # clearing the search box must not reset the selection
        self.v_dq.set("")
        self._quiet = False
        if self._q_after:  # nor may a search that is still waiting to run
            self.after_cancel(self._q_after)
            self._q_after = None
        self.nb.select(self.tab_de)
        self.refresh_descriptors(force_editor=True)

    def mark_suggested(self):
        sel = self.t_sug.selection()
        if not sel:
            messagebox.showinfo("Statement reader", "Pick a row in “Looks recurring” first.", parent=self)
            return
        self._quick(self.m.groups[sel[0]], rec=True)

    # descriptors view ---------------------------------------------------------------
    def group_list(self):
        tab, q = self.v_dtab.get(), self.v_dq.get().strip().lower()
        out = []
        for g in self.m.groups.values():
            r = g["rule"]
            if tab == "todo":
                ok = not r
            elif tab == "all":
                ok = True
            elif tab == "xfer":
                ok = self.m.is_xfer_group(g)
            else:
                ok = bool(r and r[tab])
            if ok and q:
                hay = " ".join([g["name"], g["cat"], (r or {}).get("note", "")] + list(g["raws"])).lower()
                ok = q in hay
            if ok:
                out.append(g)
        out.sort(key=lambda g: -(g["out"] + g["inn"]))
        return out

    def _dtab_changed(self):
        self.sel = None
        self.ctx_tid = None
        self.refresh_descriptors(force_editor=True)

    def refresh_descriptors(self, force_editor=False):
        groups = list(self.m.groups.values())
        done = [g for g in groups if g["rule"]]
        t_out = sum(g["out"] for g in groups) or 1
        d_out = sum(g["out"] for g in done)
        if groups:
            self.l_prog["text"] = "%d of %d descriptors reviewed" % (len(done), len(groups))
            self.pb["value"] = d_out / t_out * 100
            self.l_prog2["text"] = "Reviewed descriptors cover %d%% of your spending" % round(d_out / t_out * 100)
        else:
            self.l_prog["text"], self.pb["value"], self.l_prog2["text"] = "Add files to see descriptors", 0, ""
        self.seg_btns["todo"]["text"] = "To review (%d)" % (len(groups) - len(done))

        lst = self.group_list()
        if not any(g["k"] == self.sel for g in lst):
            self.sel = lst[0]["k"] if lst else None
        tv = self.t_de
        tv.delete(*tv.get_children())
        for g in lst:
            amt = money(-g["out"], 0) if g["out"] else "+" + money(g["inn"], 0)
            tv.insert("", "end", iid=g["k"], tags=("done" if g["rule"] else "todo",),
                      values=("✓" if g["rule"] else "•", g["name"], g["cat"], len(g["tx"]), amt))
        if self.sel and tv.exists(self.sel):
            tv.selection_set(self.sel)
            tv.see(self.sel)
        if force_editor or self._loaded_sel != self.sel:
            self.load_editor()

    def _de_select(self, e):
        s = self.t_de.selection()
        if s and s[0] != self._loaded_sel:
            self.sel = s[0]
            self.ctx_tid = None
            self.load_editor()

    def load_editor(self):
        self._loaded_sel = self.sel
        g = self.m.groups.get(self.sel)
        self.loading = True
        try:
            self.e_raws.delete(0, "end")
            self.t_recent.delete(*self.t_recent.get_children())
            if not g:
                self.e_ctx.pack_forget()
                self.e_status["text"] = ""
                self.e_title["text"] = "Pick a descriptor on the left"
                self.e_stats["text"] = ""
                self.e_hint.grid_remove()
                return
            r = g["rule"] or {"match": g["key"], "mode": "exact", "dir": "any", "name": g["name"], "cat": g["cat"],
                              "rec": False, "xfer": g["auto"] == "Transfer", "ign": False, "biz": False, "note": ""}
            raws = g["raws"].most_common()
            self.e_status["text"] = "%s · %d descriptor%s matched" % (
                "Reviewed" if g["rule"] else "Not reviewed yet", len(raws), "" if len(raws) == 1 else "s")
            self.e_title["text"] = r["name"]
            for d, n in raws[:20]:
                self.e_raws.insert("end", "%s   ×%d" % (d, n))
            self.e_raws.configure(height=min(5, max(2, len(raws))))
            ds = sorted(t["d"] for t in g["tx"])
            parts = ["%d transactions" % len(g["tx"])]
            if g["out"]:
                parts.append("out " + money(g["out"]))
            if g["inn"]:
                parts.append("in " + money(g["inn"]))
            parts.append("%s – %s" % (nice_date(ds[0]), nice_date(ds[-1])))
            self.e_stats["text"] = "   ·   ".join(parts)
            ctx = next((t for t in g["tx"] if t["tid"] == self.ctx_tid), None) if self.ctx_tid else None
            if ctx:
                self.e_ctx["text"] = "You opened this from:  %s   %s   %s" % (
                    nice_date(ctx["d"], True), money(ctx["amt"]), ctx["desc"])
                self.e_ctx.pack(anchor="w", fill="x", pady=(6, 0))
            else:
                self.e_ctx.pack_forget()
            c = cadence(g["tx"])
            if not r["rec"] and looks_recurring(c):
                self.e_hint["text"] = "Looks recurring: %s, usually %s." % (c["label"].lower(), money(c["med"]))
                self.e_hint.grid()
            else:
                self.e_hint.grid_remove()
            cats = self.m.all_cats()
            if r["cat"] not in cats:
                cats.insert(-1, r["cat"])
            self.cb_ecat["values"] = cats
            self.v_name.set(r["name"])
            self.v_ecat.set(r["cat"])
            exact_key = r["match"] if r["mode"] == "exact" else g["key"]
            self.rb_exact["text"] = "Ones that clean up to “%s”" % exact_key
            self.v_mode.set(r["mode"])
            self.v_match.set(r["match"] if r["mode"] == "contains" else g["key"].upper())
            self.v_edir.set(dict(DIRS)[r["dir"]])
            self.v_rec.set(r["rec"])
            self.v_xf.set(r["xfer"])
            self.v_biz.set(r["biz"])
            self.v_ign.set(r["ign"])
            self.t_note.delete("1.0", "end")
            self.t_note.insert("1.0", r.get("note", ""))
            self.b_forget.state(["!disabled"] if g["rule"] else ["disabled"])
            recent = sorted(g["tx"], key=lambda t: t["d"], reverse=True)
            shown = recent[:40] + ([ctx] if ctx and ctx not in recent[:40] else [])
            for t in shown:
                ov = t["ov"] or {}
                one = " · ".join(x for x in (ov.get("name"), ov.get("cat"), ov.get("note"),
                                              "hidden" if ov.get("ign") else "") if x)
                self.t_recent.insert("", "end", iid=t["tid"], tags=("pos",) if t["amt"] > 0 else (),
                                     values=(nice_date(t["d"]), t["desc"], one, t["acct"], money(t["amt"])))
            if ctx:
                self.t_recent.selection_set(ctx["tid"])
                self.t_recent.see(ctx["tid"])
        finally:
            self.loading = False
        self.live_count()

    def _match_typed(self, *a):
        if self.loading:
            return
        self.v_mode.set("contains")
        self.live_count()

    def _xfer_ticked(self, *a):
        if not self.loading and self.v_xf.get() and self.v_ecat.get() != "Transfer":
            self.v_ecat.set("Transfer")

    def draft(self):
        g = self.m.groups.get(self.sel)
        mode = self.v_mode.get()
        if mode == "exact":
            match = g["rule"]["match"] if g["rule"] and g["rule"]["mode"] == "exact" else g["key"]
        else:
            match = self.v_match.get().strip()
        d = {v: k for k, v in DIRS}.get(self.v_edir.get(), "any")
        return {"mode": mode, "match": match, "dir": d}

    def live_count(self):
        if self.loading or self.sel not in self.m.groups:
            return
        d = self.draft()
        if not d["match"]:
            self.l_count["text"] = "Type some text to match."
            return
        hits = [t for t in self.m.all if rule_hits(d, t)]
        other = sum(1 for t in hits if t["g"] != self.sel)
        self.l_count["text"] = "Matches %d transaction%s%s." % (
            len(hits), "" if len(hits) == 1 else "s",
            (", including %d now under other descriptors" % other) if other else "")

    def save_editor(self, go_next):
        g = self.m.groups.get(self.sel)
        if not g:
            return
        d = self.draft()
        if not d["match"]:
            messagebox.showwarning("Statement reader", "Type some text to match, or pick the first option.", parent=self)
            return
        cat = self.v_ecat.get().strip() or "Other"
        if cat not in self.m.all_cats():
            self.m.extra_cats.append(cat)
        r = g["rule"] or {"id": new_id()}
        r.update(d, name=self.v_name.get().strip() or g["key"], cat=cat, rec=self.v_rec.get(), xfer=self.v_xf.get(),
                 biz=self.v_biz.get(), ign=self.v_ign.get(), note=self.t_note.get("1.0", "end").strip())
        if not g["rule"]:
            self.m.rules.append(r)
        order = [x["k"] for x in self.group_list()]
        pos = order.index(self.sel) if self.sel in order else -1
        self.m.save_rules()
        self.m.compute()
        new_k = "r:" + r["id"]
        if go_next:
            after = self.group_list()
            nxt = next((x for x in after if not x["rule"] and x["k"] != new_k
                        and x["k"] in order and order.index(x["k"]) > pos), None)
            nxt = nxt or next((x for x in after if not x["rule"]), None)
            self.sel = nxt["k"] if nxt else new_k
            if not nxt and self.v_dtab.get() == "todo":
                self.v_dtab.set("all")
        else:
            self.sel = new_k
            if self.v_dtab.get() == "todo":
                self.v_dtab.set("all")
        self.refresh_overview()
        self.refresh_tx()
        self.refresh_descriptors(force_editor=True)
        self.refresh_views_badge()

    def refresh_views_badge(self):
        todo = sum(1 for g in self.m.groups.values() if not g["rule"])
        self.nb.tab(self.tab_de, text="Descriptors (%d to review)" % todo if todo else "Descriptors")

    def forget_rule(self):
        g = self.m.groups.get(self.sel)
        if not g or not g["rule"]:
            return
        self.m.rules = [r for r in self.m.rules if r is not g["rule"]]
        self.m.save_rules()
        self.sel = "k:" + g["key"]
        self.refresh_all()

    def _ctrl_enter(self, e):
        if self.nb.select() == str(self.tab_de):
            self.save_editor(True)
            return "break"

    # files ---------------------------------------------------------------------------
    def refresh_files(self):
        tv = self.t_fl
        tv.delete(*tv.get_children())
        for f in self.m.files:
            ds = sorted(t["d"] for t in f["base"])
            info = []
            if f.get("sample"):
                info.append("sample data")
            if f["kind"] == "ofx":
                info.append("read from OFX")
            if f["kind"] == "pdf":
                info.append("read from PDF" + (" (card statement)" if f.get("card") else ""))
                ck = f.get("check")
                if ck is not None:
                    info.append("matches statement balances" if not ck else "OFF by %s vs statement" % money(abs(ck)))
            if f.get("skip"):
                info.append("%d rows skipped" % f["skip"])
            if f.get("flip"):
                info.append("signs flipped" + (" automatically" if f.get("auto") else ""))
            tv.insert("", "end", iid=f["id"], values=(
                "Yes" if f.get("on", True) else "No", f["acct"], f["name"], len(f["base"]),
                "%s – %s" % (nice_date(ds[0], True), nice_date(ds[-1], True)) if ds else "", ", ".join(info)))

    def _sel_file(self):
        s = self.t_fl.selection()
        if not s:
            messagebox.showinfo("Statement reader", "Pick a file in the list first.", parent=self)
            return None
        return next((f for f in self.m.files if f["id"] == s[0]), None)

    def add_files(self):
        paths = filedialog.askopenfilenames(parent=self, title="Add bank or card exports", filetypes=[
            ("Bank exports and statements", "*.csv *.CSV *.ofx *.OFX *.qfx *.QFX *.qbo *.QBO *.pdf *.PDF *.txt"), ("All files", "*.*")])
        if not paths:
            return
        warnings = self.m.add_paths(paths)
        self.refresh_all()
        if warnings:
            messagebox.showwarning("Statement reader", "\n\n".join(warnings), parent=self)

    def load_sample(self, quiet=False):
        self.m.files = [f for f in self.m.files if not f.get("sample")]
        for name, text in sample_files():
            self.m.add_text(name, text, sample=True)
        if not quiet:
            self.refresh_all()

    def rename_file(self):
        f = self._sel_file()
        if not f:
            return
        name = simpledialog.askstring("Rename account", "Account name:", initialvalue=f["acct"], parent=self)
        if name and name.strip():
            f["acct"] = name.strip()
            self.m.save_files()
            self.refresh_all()

    def toggle_file(self):
        f = self._sel_file()
        if f:
            f["on"] = not f.get("on", True)
            self.m.save_files()
            self.refresh_all()

    def remove_file(self):
        f = self._sel_file()
        if f and messagebox.askyesno("Remove file", "Remove %s and its %d transactions?\nYour descriptor rules stay."
                                     % (f["name"], len(f["base"])), parent=self):
            self.m.files.remove(f)
            self.m.save_files()
            self.refresh_all()

    def columns_dialog(self):
        f = self._sel_file()
        if not f:
            return
        if f["kind"] == "pdf":
            if messagebox.askyesno("Flip signs", "PDF statements are read automatically.\n\nIf charges from %s are "
                                   "showing up as money in (or deposits as money out), flip the signs for this file?"
                                   % f["name"], parent=self):
                f["flip"] = not f.get("flip")
                f["base"] = [dict(t, amt=-t["amt"]) if f["flip"] else dict(t) for t in f["raw"]]
                self.m.save_files()
                self.refresh_all()
            return
        if f["kind"] != "csv":
            messagebox.showinfo("Statement reader", "OFX, QFX and QBO files are read automatically.", parent=self)
            return
        win = tk.Toplevel(self)
        win.title("Columns for " + f["name"])
        win.configure(bg=BG)
        win.transient(self)
        fr = ttk.Frame(win, padding=16)
        fr.pack(fill="both", expand=True)
        opts = ["None"] + ["%d: %s" % (i + 1, h or "Column %d" % (i + 1)) for i, h in enumerate(f["head"])]
        roles = [("date", "Date"), ("desc", "Description"), ("amount", "Amount"), ("debit", "Debit / money out"),
                 ("credit", "Credit / money in"), ("cat", "Bank category")]
        vs = {}
        for i, (k, lab) in enumerate(roles):
            ttk.Label(fr, text=lab, style="B.TLabel").grid(row=i // 3 * 2, column=i % 3, sticky="w", padx=(0, 12))
            v = tk.StringVar(value=opts[f["map"][k] + 1] if 0 <= f["map"][k] < len(f["head"]) else "None")
            cb = ttk.Combobox(fr, textvariable=v, values=opts, state="readonly", width=26)
            cb.grid(row=i // 3 * 2 + 1, column=i % 3, sticky="w", padx=(0, 12), pady=(0, 10))
            vs[k] = v
        flip = tk.BooleanVar(value=f["flip"])
        ttk.Checkbutton(fr, text="Flip signs (use when charges show up as money in)", variable=flip).grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(4, 10))
        prev = self._tree(fr, [("d", "Date", 100), ("desc", "Description", 320), ("amt", "Amount", 100)], height=8)
        prev.master.grid(row=5, column=0, columnspan=3, sticky="nsew")
        status = ttk.Label(fr, style="Muted.TLabel")
        status.grid(row=6, column=0, columnspan=3, sticky="w", pady=(6, 0))

        def current():
            m = dict(f["map"])
            for k, v in vs.items():
                m[k] = opts.index(v.get()) - 1
            return dict(f, map=m, flip=flip.get())

        def preview(*a):
            g = current()
            rows = from_csv(g)
            prev.delete(*prev.get_children())
            for t in rows[:12]:
                prev.insert("", "end", values=(t["d"], t["desc"], money(t["amt"])))
            status["text"] = "%d transactions read, %d rows skipped" % (len(rows), g["skip"])

        for v in vs.values():
            v.trace_add("write", preview)
        flip.trace_add("write", preview)
        preview()

        def apply():
            g = current()
            f["map"], f["flip"], f["auto"] = g["map"], g["flip"], False if g["flip"] != f["flip"] else f.get("auto")
            f["base"] = from_csv(f)
            self.m.save_files()
            win.destroy()
            self.refresh_all()

        b = ttk.Frame(fr)
        b.grid(row=7, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(b, text="Cancel", command=win.destroy).pack(side="right")
        ttk.Button(b, text="Apply", style="Accent.TButton", command=apply).pack(side="right", padx=8)
        win.grab_set()

    # export / import ----------------------------------------------------------------
    def export_tx(self):
        if not self.tx_rows:
            messagebox.showinfo("Statement reader", "There are no transactions in the current view.", parent=self)
            return
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".csv", initialfile="transactions.csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["Date", "Account", "Name", "Description", "Category", "Amount", "Flags", "Note"])
            for t in sorted(self.tx_rows, key=lambda t: t["d"]):
                flags = " ".join(x for x, on in (("recurring", t["rec"]), ("transfer", t["xfer"]),
                                                 ("business", t["biz"])) if on)
                w.writerow([t["d"], t["acct"], t["name"], t["desc"], t["cat"], "%.2f" % t["amt"], flags,
                            (t["ov"] or {}).get("note") or (t["rule"] or {}).get("note", "")])
        messagebox.showinfo("Statement reader", "Saved %d transactions." % len(self.tx_rows), parent=self)

    def export_rules(self):
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".json",
                                            initialfile="statement-reader-rules.json", filetypes=[("JSON", "*.json")])
        if path:
            Path(path).write_text(json.dumps({"rules": self.m.rules, "categories": self.m.extra_cats}, indent=1),
                                  encoding="utf-8")

    def import_rules(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[("JSON", "*.json"), ("All files", "*.*")])
        if not path:
            return
        try:
            d = json.loads(Path(path).read_text(encoding="utf-8"))
            rules = [clean_rule(r) for r in d["rules"] if isinstance(r, dict) and r.get("match")]
        except (OSError, ValueError, KeyError, TypeError):
            messagebox.showerror("Statement reader", "That file isn't a rules backup.", parent=self)
            return
        if not messagebox.askyesno("Restore rules", "Replace your %d current rules with %d from the backup?"
                                   % (len(self.m.rules), len(rules)), parent=self):
            return
        self.m.rules = rules
        self.m.extra_cats = [str(c) for c in d.get("categories", [])]
        self.m.save_rules()
        self.refresh_all()

    def open_data_folder(self):
        self.m.dir.mkdir(parents=True, exist_ok=True)
        p = str(self.m.dir)
        try:
            if sys.platform.startswith("win"):
                os.startfile(p)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", p])
            else:
                subprocess.Popen(["xdg-open", p])
        except OSError:
            messagebox.showinfo("Statement reader", "Your data is in:\n" + p, parent=self)

    def reset_filters(self):
        self.v_acct.set("All accounts")
        self.v_from.set("")
        self.v_to.set("")
        self.v_q.set("")
        self.v_cat.set("All categories")
        self.v_flag.set(FLAGS[0][1])
        self.v_dirf.set(DIRF[0][1])
        self.refresh_views()


def main():
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    model = Model()
    model.load()
    app = App(model)
    if sys.platform.startswith("win"):
        try:
            app.state("zoomed")
        except tk.TclError:
            pass
    app.mainloop()


if __name__ == "__main__":
    main()
