import base64
import calendar
import csv
import datetime
import hashlib
import html as html_lib
import inspect
import io
import json
import math
import os
import queue
import re
import sqlite3
import sys
import threading
import urllib.error
import urllib.request
import zlib
from bisect import bisect_right

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import plotly.graph_objects as go
import pypdf
import streamlit as st
import streamlit.components.v1 as components

# ==============================================================================
# 0. VERSION
# ==============================================================================
APP_VERSION = "50.0"
APP_BUILD_DATE = "2026-12-11"

# Web3Forms access key for "Add a suggestion" (web3forms.com). It can only send mail to the
# address it was created for, so it is safe in the public phone app. Empty = not connected yet.
WEB3FORMS_KEY = "81bccb79-37cc-4d2d-9a38-172a73d60904"

# OKwallet moved to a new web app; this phone app is no longer updated. Shown each time the app opens.
NEW_APP_URL = "https://okwallet-web.pages.dev"

# Short update history for the "What's new" pop-up (newest first). Full details: CHANGELOG.md.
WHATS_NEW = [
    ("50.0", "2026-12-11", [
        "OKwallet has moved to a new, faster web app. This app will no longer be updated or supported.",
        "Each time this app opens, a window links to the new app and lets you download your data to open there.",
    ]),
    ("49.0", "2026-12-07", [
        "Goal cards, data sources and the category lists on Home and in trips open and close instantly, without waiting for the app.",
        "Category lists show the 25 biggest transactions, with a row that opens all of them in Activity.",
        "Screens redraw faster: card bills, forecasts and trip summaries are worked out once and kept until your data changes.",
        "Every tap answers at once: buttons press in, a thin bar runs along the top while the app works, and a new tab shows its title and an outline straight away.",
    ]),
    ("48.0", "2026-12-07", [
        "Drop-down menus no longer open the keyboard.",
        '"Month by category" now opens inside the month card, and the text sits right under the boxes. Text that doesn\'t fit in a box moves to a new line.',
        "Goal cards close straight to their final size.",
        "Hebrew: the menu and the title are where they are in English, swiping between months and trips is quick and goes the right way, and a swipe no longer opens the menu by mistake.",
        "Hebrew: tips, recurring amounts and lists line up properly, and screens redraw faster.",
    ]),
    ("47.0", "2026-12-07", [
        "Hebrew: switch the whole app to Hebrew (right to left) from the menu.",
        "The language choice is remembered, and your data stays as it is.",
    ]),
    ("46.0", "2026-12-07", [
        "New Categories window in the menu: see all your categories, add new ones, or erase one and choose where its transactions go.",
        "Add Transaction has the same currencies and exchange rates as Edit. The edit window starts fresh every time it opens.",
        "Month cards keep one size, the \"Month by category\" bar swipes with the card, and nothing jumps after a swipe.",
        "Categories by Month can be shown as columns or as a continuous chart.",
        "An arrow at the top takes you back up smoothly once you scroll down.",
        "Goals keep their tips every time you open them, and cards close and open without jumps.",
        "Recurring bills open as one card. Imports show a clear result with the number of new transactions.",
        "Info bubbles and menus always stay on screen.",
    ]),
    ("45.0", "2026-12-05", [
        "Hever orders PDFs saved with \"Microsoft Print to PDF\" can now be read. Each Hever charge is renamed to the first 30 letters of its item.",
        "Edit a transaction's name, date, amount and currency. For a foreign currency, enter the exchange rate; USD and EUR rates are filled in for you.",
        "Swiping between months or trips now drags the next card in with your finger.",
        "Drop-downs open with their animation every time, and fold back up when closed.",
        "Pinch-zoom is off inside the app.",
        "Goals info: the numbers in the list are black on amber in dark mode too.",
    ]),
    ("44.0", "2026-12-05", [
        "New \"What's new\" window: opens once after each update, and any time from the version button at the bottom of the menu.",
        "New \"Add a suggestion\" button in the menu: write an idea for a future update and send it to the developer.",
        "The bottom of the menu keeps clear of the phone's own buttons.",
    ]),
    ("43.0", "2026-12-05", [
        "Faster taps: months on Home, trips and Goals redraw only the part you touch.",
        "Recurring cards open instantly, without waiting for the server.",
        "Estimates are remembered until your data or settings change.",
        "Much less data is sent per tap.",
    ]),
    ("42.0", "2026-12-05", [
        "Data source cards open on tap, with their settings inside.",
        "Swiping between months or trips slides the card with your finger.",
        "Cards and lists open with a short drop-down animation.",
        "Bigger OKwallet title; number and date boxes fixed in dark mode.",
    ]),
    ("41.0", "2026-12-03", [
        "Credit card bills are no longer counted twice when the card's own statement is imported.",
        "Home: swipe the This month card to see past months, compared with their neighbours.",
        "Trips: swipe between trips; it wraps around.",
        "Readability fixes in dark mode, and the app keeps clear of the phone's bottom buttons.",
    ]),
    ("40.1", "2026-12-03", [
        "Recurring finds bills by name instead of by schedule, so uneven bills like electricity show up.",
        "Goal priority, edit and delete moved into the open goal card.",
    ]),
    ("40.0", "2026-12-03", [
        "FinTrack is now OKwallet.",
        "New offline phone app: installs from the home screen and keeps all data on the phone.",
        "One-file full backup and restore.",
    ]),
    ("39.1", "2026-12-02", [
        "Tabs keep their filters and settings when you come back.",
        "The app no longer falls asleep in the background.",
        "No more jumbled screen while switching tabs.",
    ]),
    ("39.0", "2026-12-02", [
        "Data sources: mark cards, set their payment day and credit ceiling.",
        "Card charges count on the card's payment day; enter your bank balance to see free cash.",
        "Home: new This month card with expected totals and certainty.",
    ]),
    ("38.0", "2026-11-30", [
        "Half-screen side menu with swipe gestures and small settings windows.",
        "Add any bank or card statement as a new data source.",
        "Error bars on forecasts come from your own data.",
    ]),
    ("37.0", "2026-11-29", [
        "Categories by Month shows every category.",
        "Activity: tap column headers to sort.",
        "Goals are funded strictly by priority; new budget history.",
    ]),
    ("36.1", "2026-11-29", [
        "Fixed a crash after using the chart range sliders.",
    ]),
    ("36.0", "2026-11-29", [
        "Side menu replaces the tab grid; tappable transaction cards.",
        "Goal priorities with a cash-flow simulation and ways to reach each goal.",
        "New Budgets and Recurring tabs, and CSV export.",
    ]),
]

# ==============================================================================
# 1. APP CONFIGURATION & STATE INITIALIZATION
# ==============================================================================
st.set_page_config(
    page_title="OKwallet",
    page_icon="💳",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ==============================================================================
# 1b. LANGUAGE (English / Hebrew)
# Every label, button, text block, message and chart passes through tr() on its way to the screen.
# In Hebrew, each text piece is looked up in HE (exact text) or HE_RULES (patterns with numbers and names);
# the app's own values (categories, settings, keys) stay in English underneath.
# ==============================================================================
HE = {}          # English text -> Hebrew (filled in section 1c at the end of this block)
HE_RULES = []    # (compiled full-match pattern, replacement string or function)
_I18N_CACHE = {}
_I18N_DONE = None      # whole texts already translated; kept between reruns (see tr)
_I18N_LATIN = re.compile(r"[A-Za-z]")
_I18N_TAGS = re.compile(r"(<style.*?</style>|<script.*?</script>|<!--.*?-->|<[^>]+>)", re.S | re.I)
_I18N_LOG = os.environ.get("FINTRACK_I18N_LOG", "")


def ui_lang():
    try:
        return "he" if st.session_state.get("lang") == "he" else "en"
    except Exception:
        return "en"


def is_he():
    return ui_lang() == "he"


def _bl():
    """The side a card's colour stripe sits on: the reading start (left in English, right in Hebrew)."""
    return "border-right" if is_he() else "border-left"


_I18N_QUIET = [0]   # > 0 while a pattern rule is only trying out a match


def _i18n_miss(text):
    if _I18N_LOG and not _I18N_QUIET[0]:
        try:
            with open(_I18N_LOG, "a", encoding="utf-8") as fp:
                fp.write(json.dumps(text, ensure_ascii=False) + "\n")
        except Exception:
            pass


def _tr_core(core, log=True):
    """Hebrew for one stripped text piece (exact text or a pattern rule), or None."""
    hit = _I18N_CACHE.get(core)
    if hit is not None:
        return hit
    hit = HE.get(core)
    if hit is None:
        for rx, rp in HE_RULES:
            m = rx.fullmatch(core)
            if m:
                try:
                    hit = rp(m) if callable(rp) else m.expand(rp)
                except Exception:
                    hit = None
                if hit is not None:
                    break
    if hit is not None:
        _I18N_CACHE[core] = hit
    elif log:
        _i18n_miss(core)
    return hit


_I18N_PLOTLY = re.compile(r"%\{[^}]*\}|(?<=\d)k\b")   # chart placeholders and ₪1.2k are not words
# Ways to cut a longer text into pieces that are translated one by one (tried in this order).
_I18N_SPLITS = [
    re.compile(r"(\n)"),
    re.compile(r"(?<=[.!?])(\s+)(?=[A-Z(\"'*])"),
    re.compile(r"(\s+[·•]\s+|\s+—\s+|\s+→\s+)"),
]
_I18N_EDGE = re.compile(r"([^\w(\"'*₪~≈+\-]*)(.*?)([\s:▴▾↑↓]*)", re.S)
_I18N_LABEL = re.compile(r"([A-Za-z][^:<>]{0,60}?):(\s+)(.*)", re.S)


def _tr_piece(core, depth=0):
    """Hebrew for one stripped piece. Falls back to splitting it into sentences / parts, a symbol prefix
    (·, •, ▸, emoji, #####) and 'Label: value'. Returns None when nothing in it could be translated."""
    if not _I18N_LATIN.search(_I18N_PLOTLY.sub("", core)):
        return core
    if "&" in core and ";" in core:
        un = html_lib.unescape(core)
        if un != core:
            h = _tr_piece(un, depth + 1)
            return None if h is None else html_lib.escape(h, quote=False)
    hit = _tr_core(core, log=False)
    if hit is None and core[-1:] in ".!?" and len(core) > 2:
        h = _tr_core(core[:-1], log=False)          # a sentence that ends with a full stop
        hit = None if h is None else h + core[-1]
    if hit is not None:
        return hit
    if depth > 8:
        _i18n_miss(core)
        return None
    m = _I18N_EDGE.fullmatch(core)
    if m and (m.group(1) or m.group(3)) and m.group(2):
        _I18N_QUIET[0] += 1
        try:
            h = _tr_piece(m.group(2), depth + 1)
        finally:
            _I18N_QUIET[0] -= 1
        if h is not None:
            res = m.group(1) + h + m.group(3)
            _I18N_CACHE[core] = res
            return res
    for rx in _I18N_SPLITS:
        parts = rx.split(core)
        if len(parts) > 1:
            out, any_hit = [], False
            for i, p in enumerate(parts):
                if i % 2 or not p.strip():
                    out.append(p)
                    continue
                h = _tr_piece(p.strip(), depth + 1)
                any_hit = any_hit or (h is not None and h != p.strip())
                out.append(p if h is None else p.replace(p.strip(), h))
            res = "".join(out)
            if any_hit:
                _I18N_CACHE[core] = res
                return res
            return None
    if ", " in core:
        # a list of names: "Dining, Health, Paycheck"
        hs = [_tr_core(x, log=False) for x in core.split(", ")]
        if all(h is not None for h in hs):
            res = ", ".join(hs)
            _I18N_CACHE[core] = res
            return res
    m = _I18N_LABEL.fullmatch(core)
    if m:
        lab = _tr_core(m.group(1), log=False)
        rest = _tr_piece(m.group(3), depth + 1) if m.group(3) else ""
        if lab is not None or (rest and rest != m.group(3)):
            res = (lab or m.group(1)) + ":" + m.group(2) + (m.group(3) if rest is None else rest)
            _I18N_CACHE[core] = res
            return res
    _i18n_miss(core)
    return None


# Amounts such as -₪18 or +₪2,661 are kept in one piece, left to right, inside Hebrew text.
_I18N_AMOUNT = re.compile(r"(?<![\w\u2066])([+\-−±~≈]?₪\d[\d,.]*k?|[+\-−±]\d[\d,.]*%?)")


def _he_nums(text):
    if "₪" in text or "-" in text or "+" in text or "±" in text:
        # isolate (U+2066 \u2026 U+2069); a word joiner keeps a sign on the same line as the \u20aa
        return _I18N_AMOUNT.sub(lambda m: "\u2066" + re.sub(r"^([+\-\u2212\u00b1~\u2248])\u20aa", "\\1\u2060\u20aa", m.group(1)) + "\u2069", text)
    return text


def _tr_text(seg):
    core = seg.strip()
    if not core or not _I18N_LATIN.search(core):
        return _he_nums(seg.replace("→", "←"))      # "01/09 → 30/09": the range reads right to left
    hit = _tr_piece(core)
    if hit is None or hit == core:
        return _he_nums(seg)
    if not _I18N_LATIN.search(hit):
        hit = re.sub(r"(?<=\S) → (?=\S)", " ← ", hit)      # a range between two values, not a leading arrow
    lead, trail = seg[:len(seg) - len(seg.lstrip())], seg[len(seg.rstrip()):]
    return lead + _he_nums(hit) + trail


def _he_rule(en, he):
    """('Page {p} / {n}', 'עמוד {p} מתוך {n}') -> a full-match pattern rule. {x} matches any text, which must
    translate too (or the rule does not apply); {x~} any text kept as it is when it is a name (merchant, trip,
    goal); {x#} only a number (digits, commas, dots, ₪, %, signs)."""
    rx, names, free = "", [], set()
    for lit, field in re.findall(r"([^{]*)(\{[^}]*\})?", en):
        rx += re.escape(lit)
        if field:
            nm = field[1:-1]
            if nm.endswith("~"):
                nm = nm[:-1]
                free.add(nm)
                rx += rf"(?P<{nm}>.+?)"
            elif nm.endswith("#"):
                nm = nm[:-1]
                rx += rf"(?P<{nm}>[-+~≈±▲▼]?₪?[\d.,]+[k%]?)"
            else:
                rx += rf"(?P<{nm}>.+?)"
            names.append(nm)
    he_t = he.replace("#}", "}").replace("~}", "}")

    def rep(m):
        vals = {}
        for k, v in m.groupdict().items():
            if _I18N_LATIN.search(v):
                _I18N_QUIET[0] += 1
                try:
                    h = _tr_piece(v.strip(), 5)
                finally:
                    _I18N_QUIET[0] -= 1
                if h is None and k not in free:
                    return None
                v = v if h is None else h
            vals[k] = v
        return he_t.format(**vals)
    HE_RULES.append((re.compile(rx, re.S), rep))


def tr(s, force=False):
    """Translates text (plain, markdown or HTML) into the current language (force: into Hebrew)."""
    if not isinstance(s, str) or not s or not (force or is_he()):
        return s
    global _I18N_DONE
    if _I18N_DONE is None:
        # Lives on the streamlit module, so it survives reruns; a new version or new translations start a fresh one
        _I18N_DONE = st.__dict__.setdefault(f"_ft_i18n_done_{APP_VERSION}_{len(HE)}_{len(HE_RULES)}", {})
    hit = _I18N_DONE.get(s)
    if hit is not None:
        return hit
    if "<" in s and ">" in s:
        parts = _I18N_TAGS.split(s)
        out = "".join(p if i % 2 else _tr_text(p) for i, p in enumerate(parts))
    else:
        out = _tr_text(s)
    out = out.replace("▸", "◂")      # a closed item points the reading way
    if len(_I18N_DONE) > 30000:
        _I18N_DONE.clear()
    _I18N_DONE[s] = out
    return out


def L(template, **kw):
    """A sentence with values in it: L("Paid on the {day} of the month", day="2nd"). The whole sentence is translated
    (word order differs in Hebrew), then the values are filled in (values are translated too when they are text)."""
    if is_he():
        t = HE.get(template)
        if t is None:
            _i18n_miss("{T} " + template)
            t = template
        kw = {k: (tr(v) if isinstance(v, str) else v) for k, v in kw.items()}
    else:
        t = template
    try:
        return t.format(**kw)
    except Exception:
        return template.format(**kw)


def _tr_fig(fig):
    """Chart texts: series names, hover texts, category labels, annotations."""
    if not is_he():
        return fig
    try:
        for t in fig.data:
            if getattr(t, "name", None):
                t.name = tr(t.name)
            if getattr(t, "hovertemplate", None):
                t.hovertemplate = tr(t.hovertemplate)
            for attr in ("x", "y", "labels", "text"):
                v = getattr(t, attr, None)
                if v is not None and len(v) and all(isinstance(x, str) for x in v):
                    setattr(t, attr, [tr(x) if _I18N_LATIN.search(x) else x for x in v])
        for a in (fig.layout.annotations or []):
            if a.text:
                a.text = tr(a.text)
    except Exception:
        pass
    return fig


def _i18n_patch_streamlit():
    """Wraps Streamlit's text-taking functions once per process so they translate what they show."""
    if getattr(st, "_ft_i18n", False):
        return
    from streamlit.delta_generator import DeltaGenerator as _DG

    TEXT_KW = ("label", "body", "text", "help", "placeholder", "title")

    def _fix(name, args, kwargs, first):
        tr = st._ft_tr            # the current run's translator (the script re-runs; this patch stays)
        is_he = st._ft_is_he
        _tr_fig = st._ft_tr_fig
        args = list(args)
        if len(args) > first and isinstance(args[first], str):
            args[first] = tr(args[first])
        for k in TEXT_KW:
            if isinstance(kwargs.get(k), str):
                kwargs[k] = tr(kwargs[k])
        if name in ("selectbox", "radio", "select_slider", "multiselect", "pills", "segmented_control") and is_he():
            ff = kwargs.get("format_func", str)
            kwargs["format_func"] = lambda v, _ff=ff, _t=tr: _t(_ff(v), True)   # Hebrew fixed now: Streamlit may call it later
            if isinstance(kwargs.get("captions"), (list, tuple)):
                kwargs["captions"] = [tr(c) for c in kwargs["captions"]]
        if name == "plotly_chart":
            fig = args[first] if len(args) > first else kwargs.get("figure_or_data")
            _tr_fig(fig)
        if name == "dataframe":
            df = args[first] if len(args) > first else kwargs.get("data")
            if isinstance(df, pd.DataFrame) and is_he():
                df = df.rename(columns=lambda c: tr(str(c)))
                if len(args) > first:
                    args[first] = df
                else:
                    kwargs["data"] = df
        return args, kwargs

    names = ("markdown", "caption", "info", "success", "warning", "error", "toast", "text", "button", "download_button",
             "text_input", "number_input", "date_input", "text_area", "checkbox", "toggle", "slider", "select_slider",
             "selectbox", "radio", "multiselect", "file_uploader", "expander", "plotly_chart", "dataframe", "spinner")
    for nm in names:
        f_cls = getattr(_DG, nm, None)
        if f_cls is not None:
            def w_cls(self, *a, __f=f_cls, __n=nm, **k):
                a, k = _fix(__n, a, k, 0)
                return __f(self, *a, **k)
            w_cls.__wrapped__ = f_cls      # keeps the real signature visible (the filter_mode check reads it)
            setattr(_DG, nm, w_cls)
        f_mod = getattr(st, nm, None)
        if f_mod is not None and nm != "spinner":
            def w_mod(*a, __f=f_mod, __n=nm, **k):
                a, k = _fix(__n, a, k, 0)
                return __f(*a, **k)
            w_mod.__wrapped__ = f_mod
            setattr(st, nm, w_mod)
    _sp = st.spinner

    def w_spin(text="In progress...", *a, **k):
        return _sp(st._ft_tr(text), *a, **k)
    st.spinner = w_spin
    _dlg = st.dialog

    def w_dialog(title, *a, **k):
        return _dlg(st._ft_tr(title), *a, **k)
    st.dialog = w_dialog
    st._ft_i18n = True



# ==============================================================================
# 1c. HEBREW TEXT
# Exact texts first (HE), then patterns with numbers and names (_he_rule: {x} = any text, {x#} = a number).
# Longer texts are also split into sentences and "·"-separated parts, which are looked up one by one.
# ==============================================================================
_HE_MONTHS = ["ינואר", "פברואר", "מרץ", "אפריל", "מאי", "יוני", "יולי", "אוגוסט", "ספטמבר", "אוקטובר", "נובמבר", "דצמבר"]
_HE_MONTHS_SHORT = ["ינו׳", "פבר׳", "מרץ", "אפר׳", "מאי", "יוני", "יולי", "אוג׳", "ספט׳", "אוק׳", "נוב׳", "דצמ׳"]
for _i, _m in enumerate(_HE_MONTHS):
    HE[calendar.month_name[_i + 1]] = _m
    HE[calendar.month_abbr[_i + 1]] = _HE_MONTHS_SHORT[_i]

HE.update({
    # ---- tabs, header, menu
    "Home": "בית",
    "Activity": "תנועות",
    "Wealth": "הון",
    "Trips": "טיולים",
    "Analytics": "ניתוח",
    "Goals": "יעדים",
    "Budgets": "תקציבים",
    "Recurring": "חיובים קבועים",
    "Menu": "תפריט",
    "Close menu": "סגירת התפריט",
    "Settings": "הגדרות",
    "English": "English",
    "🌐 English": "🌐 English",
    "Bank balance": "יתרה בבנק",
    "Import statements": "ייבוא דוחות",
    "Data sources": "מקורות נתונים",
    "Categories": "קטגוריות",
    "GitHub sync": "סנכרון GitHub",
    "Backup & restore": "גיבוי ושחזור",
    "What's new": "מה חדש",
    "Add a suggestion": "הצעה לשיפור",
    "Latest": "אחרון",

    # ---- categories (full and short names)
    "Dining & Entertainment": "מסעדות ובילויים",
    "Dining": "מסעדות",
    "Groceries & Household Food": "סופר ומזון לבית",
    "Groceries": "סופר",
    "Retail, Clothing & Home": "קניות, ביגוד ובית",
    "Retail": "קניות",
    "Housing & Utilities": "דיור וחשבונות",
    "Housing": "דיור",
    "Health, Hygiene & Beauty": "בריאות, היגיינה וטיפוח",
    "Health": "בריאות",
    "Travel, Transport & Aviation": "נסיעות, תחבורה ותעופה",
    "Travel": "נסיעות",
    "Education & Academics": "חינוך ולימודים",
    "Education": "לימודים",
    "IDF Canteens (Kaveret)": "קנטינות צה״ל (כוורת)",
    "Hever Services & Vouchers": "שירותי חבר ושוברים",
    "Hever Services": "שירותי חבר",
    "Foreign & Online Shopping": "קניות בחו״ל ואונליין",
    "Foreign": "חו״ל ואונליין",
    "Financial Transfers & Banking": "העברות ובנקאות",
    "Financial Transfers": "העברות ובנקאות",
    "Peer-to-Peer Transfers": "העברות לאנשים",
    "Savings & Investments": "חיסכון והשקעות",
    "Savings": "חיסכון",
    "Paycheck": "משכורת",
    "Other Income": "הכנסה אחרת",
    "Refunds & Reimbursements": "החזרים וזיכויים",
    "Refunds": "החזרים",
    "Other": "אחר",
    "Hever Item": "פריט חבר",
    "Manual Entry": "הזנה ידנית",
    "Income / Deposit": "הכנסה / הפקדה",
    "Bank Check / Wire / Tax": "צ׳ק / העברה / מס",
    "Deposit / Credit": "הפקדה / זיכוי",

    # ---- savings types
    "Emergency Fund": "קרן חירום",
    "Long-Term Investment (Stocks / ETFs)": "השקעה לטווח ארוך (מניות / קרנות סל)",
    "Pension & Provident (קופת גמל / השתלמות)": "פנסיה וגמל (קופת גמל / השתלמות)",
    "Short-Term Bank Deposit (פקדון)": "פיקדון בנקאי לטווח קצר",
    "Real Estate / Down Payment": "נדל״ן / הון עצמי לדירה",
    "General Savings": "חיסכון כללי",

    # ---- priorities, status
    "High": "גבוהה",
    "Medium": "בינונית",
    "Low": "נמוכה",
    "High priority": "עדיפות גבוהה",
    "Medium priority": "עדיפות בינונית",
    "Low priority": "עדיפות נמוכה",
    "On track": "בדרך ליעד",
    "At risk": "בסיכון",
    "Not met": "לא יושג",
    "Not met by due date": "לא יושג עד המועד",
    "even at the low end of the error bars": "גם בקצה הנמוך של טווח השגיאה",
    "at risk if cash flow lands low": "בסיכון אם תזרים המזומנים יהיה נמוך",
    "met only if cash flow lands high": "יושג רק אם תזרים המזומנים יהיה גבוה",
    "due today": "היום",
    "Final": "סופי",

    # ---- common words / buttons
    "Add": "הוספה",
    "Save": "שמירה",
    "Saved": "נחסך",
    "Cancel": "ביטול",
    "Delete": "מחיקה",
    "Edit": "עריכה",
    "Previous: {name}": "הקודם: {name}",
    "Next: {name}": "הבא: {name}",
    "Remove": "הסרה",
    "Erase": "מחיקה",
    "Clear": "ניקוי",
    "Search": "חיפוש",
    "Send": "שליחה",
    "Dismiss": "סגירה",
    "Yes, Delete": "כן, למחוק",
    "Yes, Delete Trip": "כן, למחוק את הטיול",
    "Yes, Delete Goal": "כן, למחוק את היעד",
    "Apply & Save": "החלה ושמירה",
    "Keep Current": "ללא שינוי",
    "Clear Selection": "ניקוי הבחירה",
    "Show all": "הצגת הכול",
    "Show as": "הצגה לפי",
    "Chart type": "סוג תרשים",
    "Columns": "עמודות",
    "Continuous": "רציף",
    "Pie": "עוגה",
    "Name": "שם",
    "Date": "תאריך",
    "Amount": "סכום",
    "Amount (₪)": "סכום (₪)",
    "Description": "תיאור",
    "Category": "קטגוריה",
    "Currency": "מטבע",
    "Type": "סוג",
    "Trip": "טיול",
    "trip": "טיול",
    "Account": "חשבון",
    "Month": "חודש",
    "Day": "יום",
    "Days": "ימים",
    "Page": "עמוד",
    "Start": "התחלה",
    "End": "סיום",
    "Notes": "הערות",
    "Status": "מצב",
    "Error": "שגיאה",
    "Total": "סה״כ",
    "Count": "מספר",
    "Pct": "אחוז",
    "Net": "נטו",
    "Spent": "הוצאה",
    "Income": "הכנסות",
    "Incomes": "הכנסות",
    "Expense": "הוצאה",
    "Expenses": "הוצאות",
    "None": "ללא",
    "`None`": "ללא",
    "File": "קובץ",
    "Ready": "מוכן",
    "Hever": "חבר",
    "Target": "יעד",
    "Buffer": "עודף",
    "Gap": "חוסר",
    "Buffer / Gap": "עודף / חוסר",
    "Timeline": "ציר זמן",
    "Priority": "עדיפות",
    "Credit card": "כרטיס אשראי",
    "Credit card (guessed)": "כרטיס אשראי (משוער)",
    "Account (guessed)": "חשבון (משוער)",
    "planned": "מתוכנן",
    "months": "חודשים",
    "active": "פעילים",
    "charges": "חיובים",
    "selected": "נבחרו",
    "budgets": "תקציבים",
    "over": "חריגה",
    "over budget": "חריגה מהתקציב",
    "Close to budget": "קרוב לתקציב",
    "Ended": "הסתיימו",
    "Per year": "לשנה",
    "/ mo": "/ חודש",
    "(steady)": "(יציב)",
    "certainty": "ודאות",
    "Low certainty": "ודאות נמוכה",
    "Medium certainty": "ודאות בינונית",
    "High certainty": "ודאות גבוהה",
    "i": "i",

    # ---- Home
    "This month": "החודש",
    "Month by month": "חודש אחר חודש",
    "Month by category": "החודש לפי קטגוריה",
    "now · swipe for past months": "עכשיו · החליקו לחודשים קודמים",
    "swipe or tap ‹ ›": "החליקו או הקישו ‹ ›",
    "No data yet": "אין עדיין נתונים",
    "Based on data through": "מבוסס על נתונים עד",
    "Month-end bank": "בנק בסוף החודש",
    "Arrows compare it with the month before and the month after.": "החיצים משווים לחודש הקודם ולחודש הבא.",
    "Arrows compare it with the month before.": "החיצים משווים לחודש הקודם.",
    "Arrows compare it with the month after.": "החיצים משווים לחודש הבא.",
    "Counted with your prediction settings.": "מחושב לפי הגדרות התחזית שלך.",
    "Initial baseline:": "יתרת פתיחה:",
    "Period flow:": "תזרים בתקופה:",
    "In the bank today:": "בבנק היום:",
    "Card bills to pay:": "חיובי כרטיס לתשלום:",
    "Liquid cash is shown for All Accounts": "המזומן הפנוי מוצג עבור כל החשבונות",
    "Cash Flow Trend": "מגמת תזרים המזומנים",
    "Cash Flow Month Range": "טווח החודשים של התזרים",
    "Hold the slider to see the full timeline": "החזיקו את המחוון כדי לראות את כל ציר הזמן",
    "Hold the slider to see the full timeline • * = projected": "החזיקו את המחוון כדי לראות את כל ציר הזמן • * = תחזית",
    "Categories by Month": "קטגוריות לפי חודש",
    "Spending by Category": "הוצאות לפי קטגוריה",
    "Tap a category to expand, then tap any transaction to jump to it in Activity.": "הקישו על קטגוריה כדי לפתוח אותה, ואז על עסקה כדי לעבור אליה בתנועות.",
    "Total Spend": "סך ההוצאות",
    "No expenses in this period.": "אין הוצאות בתקופה הזו.",
    "Time Interval": "טווח זמן",
    "Custom Range": "טווח מותאם",
    "Last 12 Months": "12 החודשים האחרונים",
    "Last 6 Months": "6 החודשים האחרונים",
    "Last 3 Months": "3 החודשים האחרונים",
    "All Time": "כל הזמן",
    "All Accounts": "כל החשבונות",
    "All Categories": "כל הקטגוריות",
    "All Activity": "כל התנועות",
    "NET LIQUID CASH": "מזומן פנוי נטו",
    "NET FLOW": "תזרים נטו",
    "Exp Trend": "מגמת הוצאות",
    "Inc Trend": "מגמת הכנסות",
    "Proj. Exp": "תחזית הוצאות",
    "Proj. Inc": "תחזית הכנסות",
    "Proj. Sav": "תחזית חיסכון",
    "Spent: ₪%{y:,.0f}": "הוצאה: ₪%{y:,.0f}",
    "Saved: ₪%{y:,.0f}": "נחסך: ₪%{y:,.0f}",
    "Income: ₪%{y:,.0f}": "הכנסות: ₪%{y:,.0f}",
    "Exp Trend: ₪%{y:,.0f}": "מגמת הוצאות: ₪%{y:,.0f}",
    "Inc Trend: ₪%{y:,.0f}": "מגמת הכנסות: ₪%{y:,.0f}",
    "Proj. Spent: ₪%{y:,.0f} ± ₪%{customdata:,.0f}": "תחזית הוצאות: ₪%{y:,.0f} ± ₪%{customdata:,.0f}",
    "Proj. Income: ₪%{y:,.0f} ± ₪%{customdata:,.0f}": "תחזית הכנסות: ₪%{y:,.0f} ± ₪%{customdata:,.0f}",
    "Proj. Savings: ₪%{y:,.0f}": "תחזית חיסכון: ₪%{y:,.0f}",
    "Total Portfolio: ₪%{y:,.0f}": "סך התיק: ₪%{y:,.0f}",

    # ---- Activity
    "Search merchant, category, trip...": "חיפוש בית עסק, קטגוריה, טיול...",
    "Show Expenses": "הצגת הוצאות",
    "Show Income": "הצגת הכנסות",
    "Show Savings": "הצגת חיסכון",
    "Trips Only": "טיולים בלבד",
    "Edit This Transaction": "עריכת העסקה",
    "Edit selected transactions": "עריכת העסקאות שנבחרו",
    "Edit Selected Transactions": "עריכת העסקאות שנבחרו",
    "No transactions match these filters.": "אין עסקאות שמתאימות לסינון.",
    "No transactions found for this period.": "לא נמצאו עסקאות בתקופה הזו.",
    "No transactions": "אין עסקאות",
    "No transactions yet.": "אין עדיין עסקאות.",
    "Add Transaction": "הוספת עסקה",
    "☐ None": "☐ ללא",
    "☑ Page": "☑ העמוד",
    "Or new category:": "או קטגוריה חדשה:",
    "Or new Trip:": "או טיול חדש:",
    "None (Remove Trip)": "ללא (הסרת הטיול)",
    "Route to Savings Account (Exclude from expenses)": "העברה לחשבון חיסכון (לא נספר בהוצאות)",
    "Route Reimbursement / Income to Savings Account": "העברת ההחזר / ההכנסה לחשבון חיסכון",
    "Savings Type:": "סוג חיסכון:",
    "Or new Savings Type:": "או סוג חיסכון חדש:",
    "Target Institution:": "גוף מנהל:",
    "this merchant": "בית העסק הזה",
    "New custom category (optional):": "קטגוריה חדשה (לא חובה):",
    "Please enter a description.": "נא להזין תיאור.",
    "Please enter an amount greater than 0.": "נא להזין סכום גדול מ-0.",
    "Delete Transaction": "מחיקת עסקה",
    "Delete this transaction?": "למחוק את העסקה?",
    "Delete <b>{n} transactions</b> (Total: <b>{total}</b>)?": "למחוק <b>{n} עסקאות</b> (סה״כ: <b>{total}</b>)?",
    "Cut <b>{cat}</b> by <b>{pct}</b> (≈{need}/mo of your {avg}/mo average)":
        "לקצץ את <b>{cat}</b> ב-<b>{pct}</b> (≈{need} לחודש מתוך ממוצע של {avg} לחודש)",
    "Trim {names} by <b>{pct}</b> each (≈{need}/mo together)": "לקצץ את {names} ב-<b>{pct}</b> כל אחת (≈{need} לחודש ביחד)",
    "It stays hidden even if you re-import the same statement.": "היא תישאר מוסתרת גם אם תייבאו שוב את אותו הדוח.",
    "transactions": "עסקאות",
    "(Total:": "(סה״כ:",
    "Offline: using that month's average rate. You can change it.": "אין חיבור: נעשה שימוש בשער הממוצע של אותו חודש. אפשר לשנות אותו.",

    # ---- Wealth
    "Wealth & Savings Portfolio": "תיק החיסכון וההון",
    "Allocation by Savings Account": "חלוקה לפי חשבון חיסכון",
    "Total Saved": "סך החיסכון",
    "No savings accounts recorded yet.": "עדיין לא נרשמו חשבונות חיסכון.",

    # ---- Trips
    "Trips & Travel": "טיולים ונסיעות",
    "← Trips": "→ טיולים",
    "Rename / edit dates": "שינוי שם / תאריכים",
    "Delete trip": "מחיקת טיול",
    "Delete Trip": "מחיקת טיול",
    "Edit Trip": "עריכת טיול",
    "Edit trip": "עריכת טיול",
    "Trip name": "שם הטיול",
    "Please enter a trip name.": "נא להזין שם לטיול.",
    "Daily Expenditure": "הוצאה יומית",
    "Daily Avg": "ממוצע יומי",
    "Trip Spend": "הוצאות הטיול",
    "No dates": "אין תאריכים",
    "Create Trip or Auto-Tag by Dates": "יצירת טיול או תיוג אוטומטי לפי תאריכים",
    "Trip Name (e.g., US Road Trip, Poland):": "שם הטיול (למשל: טיול בארה״ב, פולין):",
    "Auto-assign all expenses in this date window": "שיוך אוטומטי של כל ההוצאות בטווח התאריכים",
    "Save Trip": "שמירת הטיול",
    "assigned transactions will be untagged (they stay in your ledger).": "העסקאות המשויכות יוסרו מהטיול (הן יישארו ברשימה).",
    "All": "כל",
    "No trips defined yet. Use **Create Trip** above or assign transactions to a trip in **Activity**.":
        "עדיין אין טיולים. השתמשו ב**יצירת טיול** למעלה או שייכו עסקאות לטיול ב**תנועות**.",

    # ---- Analytics
    "Cash Flow & Category Analytics": "ניתוח תזרים וקטגוריות",
    "Analytics Month Range": "טווח החודשים לניתוח",
    "No data available for analytics.": "אין נתונים לניתוח.",
    "Ignore trips": "בלי טיולים",
    "Average per month": "ממוצע לחודש",
    "Months Ahead": "חודשים קדימה",
    "Error bars": "טווח שגיאה",
    "Error bars come from how much your monthly spending and income varied in the selected months.":
        "טווח השגיאה מחושב לפי מידת השינוי בהוצאות ובהכנסות החודשיות בחודשים שנבחרו.",
    "Optimism / Pessimism": "אופטימיות / פסימיות",
    "Monthly Savings (₪)": "חיסכון חודשי (₪)",
    "Save projection settings for Goals": "שמירת הגדרות התחזית ליעדים",
    "Saved projection settings for Goals!": "הגדרות התחזית ליעדים נשמרו!",
    "Off (excluded)": "כבוי (לא נכלל)",
    "None selected": "לא נבחר דבר",
    "Projection": "תחזית",

    # ---- Goals
    "Financial Goals": "יעדים פיננסיים",
    "How to read a goal card": "איך לקרוא כרטיס יעד",
    "Reading a goal card": "קריאת כרטיס יעד",
    "Add Goal": "הוספת יעד",
    "Add Financial Goal": "הוספת יעד פיננסי",
    "Edit Goal": "עריכת יעד",
    "Delete goal": "מחיקת יעד",
    "Goal Name": "שם היעד",
    "e.g., Emergency Fund, New Car, Japan Trip...": "למשל: קרן חירום, רכב חדש, טיול ליפן...",
    "Target Amount (₪)": "סכום היעד (₪)",
    "Due Date": "תאריך יעד",
    "Save Goal": "שמירת היעד",
    "Please enter a goal name.": "נא להזין שם ליעד.",
    "Cash is assigned to High-priority goals first, then Medium, then Low.":
        "המזומן מוקצה קודם ליעדים בעדיפות גבוהה, אחר כך בינונית ואחר כך נמוכה.",
    "Filled today": "מכוסה היום",
    "Free at due": "פנוי במועד",
    "Priority and due date": "עדיפות ותאריך יעד",
    "Cash is handed out High first, then Medium, then Low, even when a lower-priority goal is due sooner. The due date is when you need the money, followed by how long is left.":
        "המזומן מחולק קודם לעדיפות גבוהה, אחר כך בינונית ואחר כך נמוכה, גם כשיעד בעדיפות נמוכה יותר מגיע מוקדם יותר. תאריך היעד הוא מתי צריך את הכסף, ואחריו כמה זמן נשאר.",
    "The goal's name. Each goal keeps its own colour.": "שם היעד. לכל יעד צבע משלו.",
    "The amount you need by the due date.": "הסכום שצריך עד תאריך היעד.",
    "Status and confidence": "מצב וודאות",
    ": the projected cash covers the target in time.": ": המזומן הצפוי מכסה את היעד בזמן.",
    ": it only works out if your cash flow lands at the high end of the error bars.": ": זה מסתדר רק אם התזרים יהיה בקצה הגבוה של טווח השגיאה.",
    ": the projection falls short. The text next to it says how solid that is: OKwallet reruns the projection at the low and high ends of the error bars.":
        ": התחזית לא מגיעה ליעד. הטקסט שלידו אומר עד כמה זה בטוח: OKwallet מריץ את התחזית שוב בקצה הנמוך ובקצה הגבוה של טווח השגיאה.",
    "When the cash requirement is met, or the month the goal becomes affordable if it is late.":
        "מתי יהיה מספיק מזומן, או החודש שבו היעד יהיה בהישג יד אם הוא מאחר.",
    "Share of the target that the projected cash covers on the due date.": "החלק מהיעד שהמזומן הצפוי מכסה בתאריך היעד.",
    "The part of your free cash set aside for this goal now, after higher-priority goals take their share.":
        "החלק מהמזומן הפנוי שמוקצה ליעד הזה כבר עכשיו, אחרי שיעדים בעדיפות גבוהה יותר לקחו את חלקם.",
    "Projected cash available to this goal on its due date, after every higher-priority goal is paid.":
        "המזומן הצפוי שיהיה פנוי ליעד הזה בתאריך היעד, אחרי תשלום כל היעדים בעדיפות גבוהה יותר.",
    "Free at due minus the target: a buffer when you will have extra, a gap when you will be short.":
        "הפנוי במועד פחות היעד: עודף כשיהיה יותר מהנדרש, חוסר כשיחסר.",
    "Projections use the months, categories and error-bar setting chosen in Analytics → Projection.":
        "התחזית משתמשת בחודשים, בקטגוריות ובטווח השגיאה שנבחרו בניתוח ← תחזית.",
    "Tap the card": "הקישו על הכרטיס",
    "Opens it. A goal short of its target shows the quickest ways to close the gap; at the bottom you can change the priority, edit the goal or delete it. Tap again to close.":
        "הכרטיס נפתח. ליעד שלא מגיע לסכום מוצגות הדרכים המהירות לסגור את הפער; בתחתית אפשר לשנות עדיפות, לערוך או למחוק את היעד. הקשה נוספת סוגרת.",
    "Projected funding at the due date": "המימון הצפוי בתאריך היעד",
    "New laptop": "מחשב נייד חדש",
    "8 months left": "עוד 8 חודשים",
    "Prediction settings": "הגדרות התחזית",
    "These settings come from Analytics → Projection. Change them there and tap **Save projection settings for Goals**.":
        "ההגדרות האלה מגיעות מניתוח ← תחזית. אפשר לשנות אותן שם ולהקיש **שמירת הגדרות התחזית ליעדים**.",
    "Base Date Range": "טווח התאריכים הבסיסי",
    "Planned savings deposits": "הפקדות חיסכון מתוכננות",
    "Trips in Prediction": "טיולים בתחזית",
    "Opt / Pess": "אופט׳ / פסים׳",
    "Projected net cash per month": "מזומן נטו צפוי לחודש",
    "Ignored (excluded from expenses)": "לא נכללים (מחוץ להוצאות)",
    "Included in expenses": "נכללים בהוצאות",
    "No goals yet. Tap **Add Goal** to set a target amount, due date and priority.":
        "אין עדיין יעדים. הקישו **הוספת יעד** כדי לקבוע סכום, תאריך יעד ועדיפות.",
    "Ways to reach it": "דרכים להגיע ליעד",
    "This goal is funded on time. No changes needed.": "היעד הזה ממומן בזמן. אין צורך בשינויים.",
    "Tap for details ▾": "הקישו לפרטים ▾",
    "Tap to close ▴": "הקישו לסגירה ▴",
    "OKwallet has moved": "OKwallet עברה לכתובת חדשה",
    "OKwallet now lives in a new, faster web app. This app will no longer be updated or supported.": "OKwallet נמצאת עכשיו באפליקציית רשת חדשה ומהירה יותר. האפליקציה הזו לא תעודכן ולא תקבל תמיכה יותר.",
    "Open the new OKwallet": "פתיחת OKwallet החדשה",
    "To bring your data: download a backup here, then in the new app open that file.": "כדי להעביר את הנתונים: הורידו כאן גיבוי, ואז פתחו את הקובץ באפליקציה החדשה.",
    "Download my data": "הורדת הנתונים שלי",
    "This app is no longer supported.": "האפליקציה הזו כבר לא נתמכת.",
    "Open the new app": "פתיחת האפליקציה החדשה",
    "Close": "סגירה",
    "OKwallet has moved to a new, faster web app. This app will no longer be updated or supported.": "OKwallet עברה לאפליקציית רשת חדשה ומהירה יותר. האפליקציה הזו לא תעודכן ולא תקבל תמיכה יותר.",
    "Each time this app opens, a window links to the new app and lets you download your data to open there.": "בכל פתיחה של האפליקציה מופיע חלון עם קישור לאפליקציה החדשה ואפשרות להוריד את הנתונים כדי לפתוח אותם שם.",
    "bridge": "גשר",
    'Goal cards, data sources and the category lists on Home and in trips open and close instantly, without waiting for the app.': 'כרטיסי יעדים, מקורות נתונים ורשימות הקטגוריות בבית ובטיולים נפתחים ונסגרים מיד, בלי לחכות לאפליקציה.',
    'Category lists show the 25 biggest transactions, with a row that opens all of them in Activity.': 'רשימות הקטגוריות מציגות את 25 העסקאות הגדולות, עם שורה שפותחת את כולן בתנועות.',
    'Screens redraw faster: card bills, forecasts and trip summaries are worked out once and kept until your data changes.': 'המסכים מתעדכנים מהר יותר: חיובי כרטיסים, תחזיות וסיכומי טיולים מחושבים פעם אחת ונשמרים עד שהנתונים משתנים.',
    'Every tap answers at once: buttons press in, a thin bar runs along the top while the app works, and a new tab shows its title and an outline straight away.': 'כל הקשה מגיבה מיד: כפתורים נלחצים פנימה, פס דק רץ בראש המסך בזמן שהאפליקציה עובדת, וטאב חדש מציג מיד את הכותרת ואת מתאר המסך.',
    'Drop-down menus no longer open the keyboard.': 'רשימות נפתחות כבר לא פותחות את המקלדת.',
    '"Month by category" now opens inside the month card, and the text sits right under the boxes. Text that doesn\'t fit in a box moves to a new line.': '"החודש לפי קטגוריה" נפתח עכשיו בתוך כרטיס החודש, והטקסט יושב מיד מתחת לריבועים. טקסט שלא נכנס בריבוע עובר לשורה חדשה.',
    'Goal cards close straight to their final size.': 'כרטיסי יעדים נסגרים ישר לגודל הסופי שלהם.',
    'Hebrew: the menu and the title are where they are in English, swiping between months and trips is quick and goes the right way, and a swipe no longer opens the menu by mistake.': 'עברית: התפריט והכותרת נמצאים באותו מקום כמו באנגלית, ההחלקה בין חודשים וטיולים מהירה ובכיוון הנכון, והחלקה כבר לא פותחת את התפריט בטעות.',
    'Hebrew: tips, recurring amounts and lists line up properly, and screens redraw faster.': 'עברית: הטיפים, סכומי החיובים הקבועים והרשימות מיושרים כמו שצריך, והמסכים מתעדכנים מהר יותר.',
    "Cut": "לקצץ את",
    "Move the due date to": "להזיז את תאריך היעד אל",
    "Raise its priority to": "להעלות את העדיפות לרמה",
    "Lower the target to": "להוריד את היעד אל",
    ", the cash projected to be free by the due date": ", המזומן הצפוי להיות פנוי עד תאריך היעד",
    " (no other goal gets delayed)": " (אף יעד אחר לא יתעכב)",
    "(no other goal gets delayed)": "(אף יעד אחר לא יתעכב)",
    "goals funded on time. Cash goes to High, then Medium, then Low priority goals, using your projected net cash of":
        "יעדים ממומנים בזמן. המזומן הולך קודם ליעדים בעדיפות גבוהה, אחר כך בינונית ואחר כך נמוכה, לפי המזומן נטו הצפוי שלך:",

    # ---- Budgets
    "Monthly Budgets": "תקציבים חודשיים",
    "Budget History": "היסטוריית תקציבים",
    "No budgets yet. Set a monthly limit for a category below.": "אין עדיין תקציבים. קבעו למטה תקרה חודשית לקטגוריה.",
    "Set or change a budget": "קביעה או שינוי של תקציב",
    "Monthly limit (₪)": "תקרה חודשית (₪)",
    "Save budget": "שמירת התקציב",
    "Set a budget to start tracking its history.": "קבעו תקציב כדי להתחיל לעקוב אחרי ההיסטוריה שלו.",
    "No months to show yet.": "אין עדיין חודשים להצגה.",
    "Months before a budget was first set use that first limit, so you can see how you would have done.":
        "בחודשים שלפני קביעת התקציב נעשה שימוש בתקרה הראשונה, כדי שתראו איך הייתם עומדים בה.",
    "(over the limit)": "(מעל התקרה)",

    # ---- Recurring
    "Recurring Charges & Subscriptions": "חיובים קבועים ומנויים",
    "Bills and subscriptions: the same merchant, or a similar name, charged 3+ times in different months, however far apart. Dining, groceries, shopping and canteens are left out. Tap one to see all its charges.":
        "חשבונות ומנויים: אותו בית עסק, או שם דומה, שחייב 3 פעמים או יותר בחודשים שונים, גם אם רחוקים זה מזה. מסעדות, סופר, קניות וקנטינות לא נכללים. הקישו על חיוב כדי לראות את כל החיובים שלו.",
    "No recurring charges detected yet. OKwallet needs at least 3 charges from the same merchant in different months.":
        "עדיין לא זוהו חיובים קבועים. OKwallet צריך לפחות 3 חיובים מאותו בית עסק בחודשים שונים.",
    "ACTIVE RECURRING CHARGES": "חיובים קבועים פעילים",

    # ---- Bank balance window
    "Bank balance today (₪)": "היתרה בבנק היום (₪)",
    "Enter what your bank account shows. Card charges that are not billed yet are still in it.":
        "הזינו את מה שמופיע בחשבון הבנק. חיובי כרטיס שעוד לא ירדו עדיין כלולים בו.",

    # ---- Import window
    "Isracard (.xlsx), FIBI (.xls/.xlsx), Hever (.pdf), or any source you mapped (.xlsx/.xls/.csv)":
        "ישראכרט (.xlsx), הבינלאומי (.xls/.xlsx), חבר (.pdf), או כל מקור שהגדרתם (.xlsx/.xls/.csv)",
    "A bank or card the app doesn't recognise? Open **Data sources** in the menu and tap **Add a new data source** to map its columns once.":
        "בנק או כרטיס שהאפליקציה לא מכירה? פתחו **מקורות נתונים** בתפריט והקישו **הוספת מקור נתונים חדש** כדי להגדיר את העמודות שלו פעם אחת.",
    "Clear upload list": "ניקוי רשימת הקבצים",
    "Import failed": "הייבוא נכשל",
    "Upload complete": "ההעלאה הושלמה",
    "Duplicates Skipped": "כפילויות שדולגו",
    "Date Span": "טווח תאריכים",
    "Detected Source": "מקור שזוהה",
    "Couldn't read this file": "לא ניתן לקרוא את הקובץ",
    "renamed from Hever": "שמות מחבר",
    "already there, skipped": "כבר קיימות, דולגו",
    "new · everything was already imported": "חדשות · הכול כבר יובא",
    "no transactions found": "לא נמצאו עסקאות",
    "already there": "כבר קיימות",
    "Excel Statement": "דוח Excel",
    "Hever PDF Catalog": "קטלוג PDF של חבר",
    "Custom source": "מקור מותאם",
    "Unknown layout. Open the menu, tap Add a new data source, and map its columns once.":
        "מבנה לא מוכר. פתחו את התפריט, הקישו הוספת מקור נתונים חדש והגדירו את העמודות פעם אחת.",
    "The date or name column was not found in this file": "עמודת התאריך או השם לא נמצאה בקובץ",
    "The amount column was not found in this file": "עמודת הסכום לא נמצאה בקובץ",
    "Could not decode CSV file": "לא ניתן לפענח את קובץ ה-CSV",

    # ---- GitHub sync window
    "Sync now": "סנכרון עכשיו",
    "Syncing fintrack.db to GitHub...": "מסנכרן את fintrack.db ל-GitHub...",
    "fintrack.db synced to GitHub.": "fintrack.db סונכרן ל-GitHub.",
    "Syncing fintrack.db to GitHub in the background...": "מסנכרן את fintrack.db ל-GitHub ברקע...",
    "Synced to GitHub.": "סונכרן ל-GitHub.",
    "Syncing to GitHub...": "מסנכרן ל-GitHub...",
    "No GITHUB_TOKEN set": "לא הוגדר GITHUB_TOKEN",
    "Committed to GitHub": "נשמר ב-GitHub",
    "File not found": "הקובץ לא נמצא",
    "Unknown GitHub sync error": "שגיאת סנכרון לא ידועה",

    # ---- Data sources window
    "No statements imported yet.": "עדיין לא יובאו דוחות.",
    "Payment day & ceiling": "יום חיוב ותקרה",
    "Account type": "סוג חשבון",
    "This is a credit card": "זה כרטיס אשראי",
    "Payment day": "יום חיוב",
    "Ceiling (₪, 0 = none)": "תקרה (₪, 0 = ללא)",
    "no ceiling set": "לא הוגדרה תקרה",
    "Add a new data source": "הוספת מקור נתונים חדש",
    "Upload a statement from any bank or credit card (.xlsx, .xls or .csv) and point out which column holds what. OKwallet remembers the layout, so later files from this source import automatically through Import statements.":
        "העלו דוח מכל בנק או כרטיס אשראי (.xlsx, .xls או .csv) וסמנו איזו עמודה מכילה מה. OKwallet זוכר את המבנה, כך שקבצים הבאים מהמקור הזה ייובאו אוטומטית דרך ייבוא דוחות.",
    "Statement file": "קובץ דוח",
    "This file has no rows.": "אין שורות בקובץ.",
    "Header row (the row with the column titles)": "שורת הכותרות (השורה עם שמות העמודות)",
    "Source name (shown as the account)": "שם המקור (מוצג כחשבון)",
    "e.g. Leumi checking, Max card 1234": "למשל: עו״ש לאומי, כרטיס מקס 1234",
    "**Required fields**": "**שדות חובה**",
    "**Optional fields**": "**שדות רשות**",
    "**Account type**": "**סוג חשבון**",
    "Date order": "סדר התאריך",
    "Day first (31/12)": "יום קודם (31/12)",
    "Month first (12/31)": "חודש קודם (12/31)",
    "Name / description": "שם / תיאור",
    "One amount column": "עמודת סכום אחת",
    "Separate money-out and money-in columns": "עמודות נפרדות לחובה ולזכות",
    "Amount layout": "מבנה הסכום",
    "Money out (debit)": "חובה (יוצא)",
    "Money in (credit)": "זכות (נכנס)",
    "Positive amounts are": "סכומים חיוביים הם",
    "Expenses (money out)": "הוצאות (יוצא)",
    "Income (money in)": "הכנסות (נכנס)",
    "Credit cards usually list charges as positive numbers; bank exports often show money out as negative.":
        "כרטיסי אשראי בדרך כלל מציגים חיובים כמספרים חיוביים; בדוחות בנק חובה מופיעה לרוב כמספר שלילי.",
    "Currency column": "עמודת מטבע",
    "Currency when not listed": "מטבע כשלא מצוין",
    "Leave as (none) to let OKwallet categorise with its own rules.": "השאירו (ללא) כדי ש-OKwallet יסווג לפי הכללים שלו.",
    "(none)": "(ללא)",
    "Reference / transaction ID": "אסמכתה / מזהה עסקה",
    "Helps skip duplicates when the same statement is imported twice.": "עוזר לדלג על כפילויות כשאותו דוח מיובא פעמיים.",
    "This source is a credit card": "המקור הזה הוא כרטיס אשראי",
    "The card bill for a month's charges leaves your bank on this day of the next month.":
        "חיוב הכרטיס על הוצאות החודש יורד מהבנק ביום הזה בחודש הבא.",
    "Credit ceiling (₪, optional, 0 = none)": "תקרת אשראי (₪, לא חובה, 0 = ללא)",
    "Skip credit-card bill payments (so card spending is not counted twice)": "דילוג על תשלומי חיוב כרטיס (כדי שהוצאות הכרטיס לא ייספרו פעמיים)",
    "source name": "שם המקור",
    "money out / money in": "חובה / זכות",
    "Still needed:": "עדיין חסר:",
    "No transactions found. Check the header row, the date column and the amount columns.":
        "לא נמצאו עסקאות. בדקו את שורת הכותרות, עמודת התאריך ועמודות הסכום.",
    "Remember this layout for future files": "לזכור את המבנה לקבצים הבאים",
    "Import transactions": "ייבוא העסקאות",
    " (the rest were already imported)": " (השאר כבר יובאו)",
    "(the rest were already imported)": "(השאר כבר יובאו)",
    "Card": "כרטיס",
    "Bank Account (FIBI)": "חשבון בנק (הבינלאומי)",
    "e.g., Super-Pharm, Salary...": "למשל: סופר-פארם, משכורת...",

    # ---- Backup window
    "**Full backup**": "**גיבוי מלא**",
    "Download full backup (one file)": "הורדת גיבוי מלא (קובץ אחד)",
    "Restore a full backup (.db)": "שחזור מגיבוי מלא (.db)",
    "Restore full backup": "שחזור הגיבוי",
    "Backup restored.": "הגיבוי שוחזר.",
    "Keeps everything: transactions, edits, goals, budgets, rules and settings.": "שומר הכול: עסקאות, עריכות, יעדים, תקציבים, כללים והגדרות.",
    "On the phone this is the only copy of your data, so download one every week or two.":
        "בטלפון זה העותק היחיד של הנתונים שלך, אז כדאי להוריד גיבוי כל שבוע-שבועיים.",
    "**Excel files**": "**קובצי Excel**",
    "Main DB": "מסד ראשי",
    "Updates DB": "מסד עדכונים",
    "Restore Main DB (financial_database.xlsx)": "שחזור המסד הראשי (financial_database.xlsx)",
    "Load Main DB": "טעינת המסד הראשי",
    "Main database restored.": "המסד הראשי שוחזר.",
    "Restore Updates DB (user_updates.xlsx)": "שחזור מסד העדכונים (user_updates.xlsx)",
    "Load Updates DB": "טעינת מסד העדכונים",
    "Updates database restored.": "מסד העדכונים שוחזר.",
    "I understand this removes all imported transactions": "אני מבין/ה שזה מוחק את כל העסקאות שיובאו",
    "Reset Main DB": "איפוס המסד הראשי",
    "This is not an OKwallet backup file (.db).": "זה לא קובץ גיבוי של OKwallet (.db).",
    "This file has no OKwallet data in it.": "אין בקובץ נתונים של OKwallet.",

    # ---- Categories window
    "New category": "קטגוריה חדשה",
    "e.g., Pets": "למשל: חיות מחמד",
    "Type a name first.": "קודם הקלידו שם.",
    "Move to": "העברה אל",

    # ---- Suggestion window
    "What would make OKwallet better? Your idea goes straight to the developer's email.":
        "מה ישפר את OKwallet? הרעיון שלך נשלח ישירות למייל של המפתח.",
    "Your suggestion": "ההצעה שלך",
    "Your idea for a future update": "הרעיון שלך לעדכון הבא",
    "Write your suggestion first.": "קודם כתבו את ההצעה.",
    "Sending isn't connected yet. It will work after the next update.": "השליחה עוד לא מחוברת. היא תעבוד אחרי העדכון הבא.",

    # ---- first run, misc
    "Tap **☰** in the top right (or swipe left), open **Import statements**, and upload your Isracard, FIBI, or Hever statements. For any other bank or card, open **Data sources** → **Add a new data source**.":
        "הקישו **☰** בפינה העליונה (או החליקו), פתחו **ייבוא דוחות** והעלו את הדוחות מישראכרט, הבינלאומי או חבר. לכל בנק או כרטיס אחר, פתחו **מקורות נתונים** ← **הוספת מקור נתונים חדש**.",
    "In progress...": "בתהליך...",
    "Error bars on forecasts come from your own data.": "טווחי השגיאה בתחזיות מחושבים מהנתונים שלך.",

    # ---- currencies
    "Israeli shekel": "שקל חדש",
    "US dollar": "דולר אמריקאי",
    "Euro": "אירו",
    "Japanese yen": "ין יפני",
    "British pound": "לירה שטרלינג",
    "Chinese yuan": "יואן סיני",
    "Australian dollar": "דולר אוסטרלי",
    "Canadian dollar": "דולר קנדי",
    "Swiss franc": "פרנק שווייצרי",
    "Hong Kong dollar": "דולר הונג קונג",
    "Singapore dollar": "דולר סינגפורי",
    "Swedish krona": "כתר שוודי",
    "South Korean won": "וון דרום קוריאני",
    "Norwegian krone": "כתר נורווגי",
    "New Zealand dollar": "דולר ניו זילנדי",
    "Indian rupee": "רופי הודי",
    "Mexican peso": "פסו מקסיקני",
    "Taiwan dollar": "דולר טייוואני",
    "South African rand": "ראנד דרום אפריקאי",
    "Brazilian real": "ריאל ברזילאי",
    "Danish krone": "כתר דני",
    "Polish zloty": "זלוטי פולני",
    "Thai baht": "באט תאילנדי",
    "Turkish lira": "לירה טורקית",
    "Czech koruna": "כתר צ׳כי",
    "Hungarian forint": "פורינט הונגרי",
    "UAE dirham": "דירהם אמירותי",
    "Saudi riyal": "ריאל סעודי",
    "Malaysian ringgit": "רינגיט מלזי",
    "Indonesian rupiah": "רופיה אינדונזית",
    "Philippine peso": "פסו פיליפיני",

    # ---- What's new
    "New Categories window in the menu: see all your categories, add new ones, or erase one and choose where its transactions go.":
        "חלון קטגוריות חדש בתפריט: כל הקטגוריות במקום אחד, הוספת קטגוריות חדשות, או מחיקה של קטגוריה ובחירה לאן יעברו העסקאות שלה.",
    "Add Transaction has the same currencies and exchange rates as Edit. The edit window starts fresh every time it opens.":
        "בהוספת עסקה יש עכשיו אותם מטבעות ושערי חליפין כמו בעריכה. חלון העריכה נפתח נקי בכל פעם.",
    "Month cards keep one size, the \"Month by category\" bar swipes with the card, and nothing jumps after a swipe.":
        "כרטיסי החודשים שומרים על גודל קבוע, הפס \"החודש לפי קטגוריה\" זז יחד עם הכרטיס, ושום דבר לא קופץ אחרי החלקה.",
    "Categories by Month can be shown as columns or as a continuous chart.": "את הקטגוריות לפי חודש אפשר להציג כעמודות או כתרשים רציף.",
    "An arrow at the top takes you back up smoothly once you scroll down.": "חץ בראש המסך מחזיר למעלה בגלילה חלקה אחרי שגוללים למטה.",
    "Goals keep their tips every time you open them, and cards close and open without jumps.":
        "היעדים שומרים על הטיפים בכל פתיחה, והכרטיסים נפתחים ונסגרים בלי קפיצות.",
    "Recurring bills open as one card. Imports show a clear result with the number of new transactions.":
        "חיובים קבועים נפתחים ככרטיס אחד. הייבוא מציג תוצאה ברורה עם מספר העסקאות החדשות.",
    "Info bubbles and menus always stay on screen.": "בועות מידע ותפריטים תמיד נשארים בתוך המסך.",
    "Hever orders PDFs saved with \"Microsoft Print to PDF\" can now be read. Each Hever charge is renamed to the first 30 letters of its item.":
        "עכשיו אפשר לקרוא קובצי PDF של הזמנות חבר שנשמרו עם \"Microsoft Print to PDF\". כל חיוב של חבר מקבל את 30 האותיות הראשונות של שם הפריט.",
    "Edit a transaction's name, date, amount and currency. For a foreign currency, enter the exchange rate; USD and EUR rates are filled in for you.":
        "אפשר לערוך שם, תאריך, סכום ומטבע של עסקה. במטבע זר מזינים את שער החליפין; שערי הדולר והאירו ממולאים אוטומטית.",
    "Swiping between months or trips now drags the next card in with your finger.": "החלקה בין חודשים או טיולים מושכת עכשיו את הכרטיס הבא יחד עם האצבע.",
    "Drop-downs open with their animation every time, and fold back up when closed.": "רשימות נפתחות עם אנימציה בכל פעם, ומתקפלות בחזרה כשסוגרים.",
    "Pinch-zoom is off inside the app.": "הגדלה בצביטה כבויה בתוך האפליקציה.",
    "Goals info: the numbers in the list are black on amber in dark mode too.": "מידע על יעדים: המספרים ברשימה שחורים על כתום גם במצב כהה.",
    "New \"What's new\" window: opens once after each update, and any time from the version button at the bottom of the menu.":
        "חלון \"מה חדש\" חדש: נפתח פעם אחת אחרי כל עדכון, ובכל זמן מכפתור הגרסה בתחתית התפריט.",
    "New \"Add a suggestion\" button in the menu: write an idea for a future update and send it to the developer.":
        "כפתור \"הצעה לשיפור\" חדש בתפריט: כתבו רעיון לעדכון הבא ושלחו אותו למפתח.",
    "The bottom of the menu keeps clear of the phone's own buttons.": "תחתית התפריט לא מוסתרת על ידי הכפתורים של הטלפון.",
    "Faster taps: months on Home, trips and Goals redraw only the part you touch.": "הקשות מהירות יותר: חודשים במסך הבית, טיולים ויעדים מציירים מחדש רק את החלק שנגעתם בו.",
    "Recurring cards open instantly, without waiting for the server.": "כרטיסי חיובים קבועים נפתחים מיד, בלי לחכות לשרת.",
    "Estimates are remembered until your data or settings change.": "התחזיות נשמרות עד שהנתונים או ההגדרות משתנים.",
    "Much less data is sent per tap.": "נשלחים הרבה פחות נתונים בכל הקשה.",
    "Data source cards open on tap, with their settings inside.": "כרטיסי מקורות הנתונים נפתחים בהקשה, עם ההגדרות בתוכם.",
    "Swiping between months or trips slides the card with your finger.": "החלקה בין חודשים או טיולים מזיזה את הכרטיס יחד עם האצבע.",
    "Cards and lists open with a short drop-down animation.": "כרטיסים ורשימות נפתחים עם אנימציה קצרה.",
    "Bigger OKwallet title; number and date boxes fixed in dark mode.": "כותרת OKwallet גדולה יותר; תיבות מספרים ותאריכים תוקנו במצב כהה.",
    "Credit card bills are no longer counted twice when the card's own statement is imported.": "חיובי כרטיס אשראי כבר לא נספרים פעמיים כשמייבאים גם את דוח הכרטיס עצמו.",
    "Home: swipe the This month card to see past months, compared with their neighbours.": "בית: החליקו את כרטיס החודש כדי לראות חודשים קודמים, בהשוואה לחודשים הסמוכים.",
    "Trips: swipe between trips; it wraps around.": "טיולים: החליקו בין טיולים; בסוף חוזרים להתחלה.",
    "Readability fixes in dark mode, and the app keeps clear of the phone's bottom buttons.": "שיפורי קריאות במצב כהה, והאפליקציה לא מוסתרת על ידי הכפתורים התחתונים של הטלפון.",
    "Recurring finds bills by name instead of by schedule, so uneven bills like electricity show up.": "חיובים קבועים מזוהים לפי שם ולא לפי מועד, כך שגם חשבונות לא סדירים כמו חשמל מופיעים.",
    "Goal priority, edit and delete moved into the open goal card.": "העדיפות, העריכה והמחיקה של יעד עברו לתוך כרטיס היעד הפתוח.",
    "FinTrack is now OKwallet.": "FinTrack נקראת עכשיו OKwallet.",
    "New offline phone app: installs from the home screen and keeps all data on the phone.": "אפליקציה חדשה לטלפון שעובדת בלי אינטרנט: מותקנת ממסך הבית ושומרת את כל הנתונים בטלפון.",
    "One-file full backup and restore.": "גיבוי ושחזור מלאים בקובץ אחד.",
    "Tabs keep their filters and settings when you come back.": "הלשוניות שומרות את הסינון וההגדרות כשחוזרים אליהן.",
    "The app no longer falls asleep in the background.": "האפליקציה כבר לא נרדמת ברקע.",
    "No more jumbled screen while switching tabs.": "אין יותר מסך מבולגן במעבר בין לשוניות.",
    "Data sources: mark cards, set their payment day and credit ceiling.": "מקורות נתונים: סימון כרטיסים, יום החיוב ותקרת האשראי שלהם.",
    "Card charges count on the card's payment day; enter your bank balance to see free cash.": "חיובי כרטיס נספרים ביום החיוב של הכרטיס; הזינו את היתרה בבנק כדי לראות את המזומן הפנוי.",
    "Home: new This month card with expected totals and certainty.": "בית: כרטיס חדש של החודש עם הסכומים הצפויים ורמת הוודאות.",
    "Half-screen side menu with swipe gestures and small settings windows.": "תפריט צד בחצי מסך עם מחוות החלקה וחלונות הגדרות קטנים.",
    "Add any bank or card statement as a new data source.": "אפשר להוסיף דוח מכל בנק או כרטיס כמקור נתונים חדש.",
    "Categories by Month shows every category.": "הקטגוריות לפי חודש מציגות את כל הקטגוריות.",
    "Activity: tap column headers to sort.": "תנועות: הקישו על כותרות העמודות כדי למיין.",
    "Goals are funded strictly by priority; new budget history.": "היעדים ממומנים לפי סדר העדיפות בלבד; היסטוריית תקציבים חדשה.",
    "Fixed a crash after using the chart range sliders.": "תוקנה קריסה אחרי שימוש במחווני הטווח של התרשימים.",
    "Side menu replaces the tab grid; tappable transaction cards.": "תפריט צד במקום רשת הלשוניות; כרטיסי עסקאות שאפשר להקיש עליהם.",
    "Goal priorities with a cash-flow simulation and ways to reach each goal.": "עדיפויות ליעדים עם הדמיית תזרים ודרכים להגיע לכל יעד.",
    "New Budgets and Recurring tabs, and CSV export.": "לשוניות חדשות של תקציבים וחיובים קבועים, וייצוא ל-CSV.",
    "Hebrew: switch the whole app to Hebrew (right to left) from the menu.": "עברית: אפשר להעביר את כל האפליקציה לעברית (מימין לשמאל) מהתפריט.",
    "The language choice is remembered, and your data stays as it is.": "בחירת השפה נשמרת, והנתונים שלך נשארים כמו שהם.",
})

for _en, _he in [
    # ---- counts and lists
    ("1 transaction", "עסקה אחת"),
    ("{n#} transactions", "{n} עסקאות"),
    ("{n#} Transactions Selected", "{n} עסקאות נבחרו"),
    ("1 Transactions Selected", "עסקה אחת נבחרה"),
    ("{n#} selected", "{n} נבחרו"),
    ("{n#} tx", "{n} עסק׳"),
    ("{n#} tx · per page:", "{n} עסק׳ · בכל עמוד:"),
    ("{n#} active", "{n} פעילים"),
    ("{n#} months", "{n} חודשים"),
    ("{n#} categories · tap 🗑️ to erase one", "{n} קטגוריות · הקישו 🗑️ כדי למחוק"),
    ("Page {p#} / {n#}", "עמוד {p} מתוך {n}"),
    ("{a#} of {b#}", "{a} מתוך {b}"),
    ("Total ({n#} charges)", "סה״כ ({n} חיובים)"),
    ("{n#} charges", "{n} חיובים"),
    ("Ended or paused ({n#})", "הסתיימו או הופסקו ({n})"),
    ("Saved sources ({n#})", "מקורות שמורים ({n})"),
    ("Older months ({n#})", "חודשים קודמים ({n})"),
    ("All ({n#})", "הכול ({n})"),
    ("All {n#} met", "כל ה-{n} עמדו בתקציב"),
    ("{a#} of {b#} met", "{a} מתוך {b} עמדו בתקציב"),
    ("In progress · {a#} of {b#} within budget so far", "בתהליך · {a} מתוך {b} בתוך התקציב עד עכשיו"),
    ("{n#} over budget", "{n} בחריגה"),
    ("{n#} over budget • 1 budgets", "{n} בחריגה • תקציב אחד"),
    ("All {n#} in Activity", "כל ה־{n} בתנועות"),
    ("{n#} over budget • {b#} budgets", "{n} בחריגה • {b} תקציבים"),
    ("{p#}% used • {sub}", "{p}% נוצל • {sub}"),
    ("{v#} left", "נותרו {v}"),
    ("{v#} over", "חריגה של {v}"),
    ("Budgeted spend · {m}", "הוצאה מתוקצבת · {m}"),
    ("{cat~}: met {a#}/{b#} months", "{cat}: עמד בתקציב {a}/{b} חודשים"),
    ("{head} in {m}: {rest~}", "{head} ב-{m}: {rest}"),
    ("on pace for {v#}", "בקצב של {v}"),
    ("current budget {v#}", "תקציב נוכחי {v}"),
    ("Average over the last {n#} months: {v#}/mo", "ממוצע ב-{n} החודשים האחרונים: {v} לחודש"),
    ("+{n#} expenses", "+{n} הוצאות"),
    ("+{n#} incomes", "+{n} הכנסות"),
    ("{n#} already there", "{n} כבר קיימות"),
    ("1 expense", "הוצאה אחת"),
    ("{n#} expenses", "{n} הוצאות"),
    ("1 income", "הכנסה אחת"),
    ("{n#} incomes", "{n} הכנסות"),
    ("new transaction", "עסקה חדשה"),
    ("new transactions", "עסקאות חדשות"),
    ("Upload complete · {a#} of {b#} file read", "ההעלאה הושלמה · {a} מתוך {b} קבצים נקראו"),
    ("Upload complete · {a#} of {b#} files read", "ההעלאה הושלמה · {a} מתוך {b} קבצים נקראו"),
    ("Upload complete · 1 file imported", "ההעלאה הושלמה · קובץ אחד יובא"),
    ("Upload complete · {n#} files imported", "ההעלאה הושלמה · {n} קבצים יובאו"),
    ("Importing {n#} file(s)...", "מייבא {n} קבצים..."),
    ("Error: {e~}", "שגיאה: {e}"),
    ("Could not read this file: {e~}", "לא ניתן לקרוא את הקובץ: {e}"),
    ("Could not read transactions with this mapping: {e~}", "לא ניתן לקרוא עסקאות לפי ההגדרה הזו: {e}"),
    ("{src~}: imported {a#} expenses and {b#} income entries", "{src}: יובאו {a} הוצאות ו-{b} הכנסות"),
    ("Still needed: {x~}", "עדיין חסר: {x}"),
    ("GitHub sync skipped or failed: {m~}", "סנכרון GitHub דולג או נכשל: {m}"),
    ("Saved locally ({m~})", "נשמר במכשיר ({m})"),
    ("All income: {a} → {b} ({n#} entries)", "כל ההכנסות: {a} ← {b} ({n} רשומות)"),

    # ---- months and dates
    ("{m}: actual", "{m}: בפועל"),
    ("{m}: so far → expected", "{m}: עד עכשיו ← צפוי"),
    ("{m} in full: {n#} expenses, net {v#}.", "{m} במלואו: {n} הוצאות, נטו {v}."),
    ("Arrows compare it with the month before ({m} is still running).", "החיצים משווים לחודש הקודם ({m} עוד לא הסתיים)."),
    ("Arrows compare the expected month with {m}.", "החיצים משווים את החודש הצפוי ל{m}."),
    ("No {m} data yet (latest {d}), so this is a full-month estimate.", "אין עדיין נתונים ל{m} (האחרונים מ-{d}), אז זו הערכה לחודש שלם."),
    ("(day {d#}).", "(יום {d})."),
    ("(day {d#})", "(יום {d})"),
    ("By day {d#} you usually have spent {p#} of a month.", "עד היום ה-{d} בדרך כלל הוצא {p} מהחודש."),
    ("Paycheck {v#} received", "התקבלה משכורת {v}"),
    ("Paycheck {v#} expected on the 1st", "משכורת של {v} צפויה ב-1 לחודש"),
    ("Paycheck {v#} expected on the 1st (not in the data yet)", "משכורת של {v} צפויה ב-1 לחודש (עוד לא בנתונים)"),
    ("card bills due by month end {v#}.", "חיובי כרטיס עד סוף החודש {v}."),
    ("card bills due by month end {v#}", "חיובי כרטיס עד סוף החודש {v}"),
    ("History: {a} → {b} ({n#} months), {s}, from your prediction settings.", "היסטוריה: {a} ← {b} ({n} חודשים), {s}, לפי הגדרות התחזית שלך."),
    ("{v#} so far · ±{b#}", "{v} עד עכשיו · ±{b}"),
    ("now {v#} · ±{b#}", "עכשיו {v} · ±{b}"),
    ("{d#} vs {m}", "{d} מול {m}"),
    ("{d#} {p#} vs {m}", "{d} {p} מול {m}"),
    ("= {m}", "= {m}"),
    ("{p#}% Spent", "{p}% הוצאה"),
    ("+{n#} more: {v}", "+{n} נוספות: {v}"),
    ("(next {d})", "(הבא {d})"),
    ("{lvl} certainty", "ודאות {lvl}"),
    ("Custom range: {a} → {b}", "טווח מותאם: {a} ← {b}"),

    # ---- goals
    ("· Due {d} · {t}", "· עד {d} · {t}"),
    ("{m#}M {d#}D left", "עוד {m} ח׳ ו-{d} ימים"),
    ("past due ({m#}M {d#}D)", "באיחור ({m} ח׳ ו-{d} ימים)"),
    ("{m#}M {d#}D", "{m} ח׳ ו-{d} ימים"),
    ("Cash requirement met by {d}", "המזומן הנדרש יהיה זמין עד {d}"),
    ("Reachable around {d} (+{n#} mo)", "בהישג יד בסביבות {d} (+{n} ח׳)"),
    ("Not reachable within {n#} years at the current rate", "לא בהישג יד תוך {n} שנים בקצב הנוכחי"),
    ("short {v#}", "חסרים {v}"),
    ("(+1 month)", "(+חודש)"),
    ("(+{n#} months)", "(+{n} חודשים)"),
    ("Raise its priority to High", "להעלות את העדיפות לגבוהה"),
    ("by", "ב-"),
    ("each (≈{v#}/mo together)", "כל אחת (≈{v} לחודש ביחד)"),
    ("(≈{a#}/mo of your {b#}/mo average)", "(≈{a} לחודש מתוך ממוצע של {b} לחודש)"),
    ("Trim {names~} by", "לקצץ את {names} ב-"),
    ("(this would delay: {x~})", "(זה יעכב את: {x})"),
    ("Redirect {v#}/mo of your planned savings deposits (covers {p#}% of the gap)", "להפנות {v} לחודש מההפקדות המתוכננות לחיסכון (מכסה {p}% מהפער)"),
    ("Review recurring charges ({v#}/mo): cancelling covers {p#}% of the gap", "לבדוק את החיובים הקבועים ({v} לחודש): ביטול יכסה {p}% מהפער"),
    ("Review recurring charges ({v#}/mo, e.g. {x~}): cancelling covers {p#}% of the gap", "לבדוק את החיובים הקבועים ({v} לחודש, למשל {x}): ביטול יכסה {p}% מהפער"),
    ("Add {v#}/mo of extra income until {d}", "להוסיף הכנסה של {v} לחודש עד {d}"),
    ("goals funded on time. Cash goes to High, then Medium, then Low priority goals, using your projected net cash of {v#}/mo.",
     "יעדים ממומנים בזמן. המזומן הולך קודם ליעדים בעדיפות גבוהה, אחר כך בינונית ואחר כך נמוכה, לפי מזומן נטו צפוי של {v} לחודש."),
    ("Free cash now: **{a#}** = bank {b#} minus card bills not paid yet {c#} (set the bank balance in ☰ → Bank balance)",
     "מזומן פנוי עכשיו: **{a}** = בנק {b} פחות חיובי כרטיס שעוד לא שולמו {c} (את היתרה בבנק מגדירים ב-☰ ← יתרה בבנק)"),
    ("Free cash now: **{a#}** (set the bank balance in ☰ → Bank balance)",
     "מזומן פנוי עכשיו: **{a}** (את היתרה בבנק מגדירים ב-☰ ← יתרה בבנק)"),
    ("Mo 1:", "חודש 1:"),
    ("Mo 12:", "חודש 12:"),
    ("{v#} / mo", "{v} / חודש"),
    ("{v#}/mo avg", "{v} לחודש בממוצע"),
    ("{v#}/mo deducted from cash", "{v} לחודש יורדים מהמזומן"),
    ("{v#}/mo", "{v} לחודש"),
    ("+{v#} / mo", "+{v} / חודש"),
    ("Expenses ({x})", "הוצאות ({x})"),
    ("Income ({x})", "הכנסות ({x})"),
    ("±{z#}σ ({p#}): Exp ± {a#}, Inc ± {b#} per month", "±{z}σ ({p}): הוצאות ± {a}, הכנסות ± {b} לחודש"),
    ("Next {n#} months in total", "סה״כ ב-{n} החודשים הבאים"),
    ("Projection ({x})", "תחזית ({x})"),
    ("{n#}m", "{n} ח׳"),
    ("Sav {v#}/m", "חיסכון {v} לח׳"),

    # ---- activity, trips, edit windows
    ("Trip: {t~}", "טיול: {t}"),
    ("Trip {a#} of {b#} · swipe left or right", "טיול {a} מתוך {b} · החליקו ימינה או שמאלה"),
    ("Previous: {name~}", "הקודם: {name}"),
    ("{x~} (Credit/Refund)", "{x} (זיכוי/החזר)"),
    ("{x} ({n#})", "{x} ({n})"),
    ("Next: {name~}", "הבא: {name}"),
    ("Delete {n#} Transactions", "מחיקת {n} עסקאות"),
    ("Delete {x~}", "מחיקת {x}"),
    ("Edit {x~}", "עריכת {x}"),
    ("Erase {x~}", "מחיקת {x}"),
    ("Hide {x~}", "הסתרת {x}"),
    ("Show {x~}", "הצגת {x}"),
    ("Always apply to all {n#} selected merchants", "להחיל תמיד על כל {n} בתי העסק שנבחרו"),
    ("Always apply to '{x~}'", "להחיל תמיד על '{x}'"),
    ("Always apply to {x}", "להחיל תמיד על {x}"),
    ("Amount ({c~})", "סכום ({c})"),
    ("Exchange rate: 1 {c~} = ? ₪", "שער חליפין: 1 {c} = ? ₪"),
    ("Daily rate for {d} (downloaded). You can change it.", "השער היומי ל-{d} (הורד מהרשת). אפשר לשנות אותו."),
    ("Type the {c~} rate for that day.", "הקלידו את שער ה-{c} של אותו יום."),
    ("Please enter the {c~} exchange rate.", "נא להזין את שער החליפין של {c}."),
    ("Manual ({x~})", "ידני ({x})"),
    ("Paid on the {d} of the following month", "משולם ב-{d} בחודש שאחריו"),
    ("{d} of each month", "{d} בכל חודש"),
    ("Ceiling {a#} · used this month {b#} ({p#}%)", "תקרה {a} · נוצל החודש {b} ({p}%)"),
    ("Charged this month {v#}", "חויב החודש {v}"),
    ("next bill {v#} on {d}", "החיוב הבא {v} ב-{d}"),
    ("next ~{d}", "הבא ~{d}"),
    ("last {d}", "אחרון {d}"),
    ("'{x~}' already exists.", "'{x}' כבר קיימת."),
    ("Added '{x~}'.", "'{x}' נוספה."),
    ("**Erase '{x~}'?** 1 transaction use it. Move them to:", "**למחוק את '{x}'?** עסקה אחת משויכת אליה. להעביר אותה אל:"),
    ("**Erase '{x~}'?** {n#} transactions use it. Move them to:", "**למחוק את '{x}'?** {n} עסקאות משויכות אליה. להעביר אותן אל:"),
    ("**Erase '{x~}'?** No transactions use it.", "**למחוק את '{x}'?** אין עסקאות שמשויכות אליה."),
    ("Erased '{x~}'. 1 transaction moved to '{y~}'.", "'{x}' נמחקה. עסקה אחת הועברה אל '{y}'."),
    ("Erased '{x~}'. {n#} transactions moved to '{y~}'.", "'{x}' נמחקה. {n} עסקאות הועברו אל '{y}'."),
    ("Erased '{x~}'.", "'{x}' נמחקה."),
    ("Card charges not billed yet: {a#} → free cash after the card bills: **{b#}**. Card charges are paid on each card's payment day of the following month (set it in Data sources).",
     "חיובי כרטיס שעוד לא ירדו: {a} ← מזומן פנוי אחרי חיובי הכרטיסים: **{b}**. חיובי כרטיס יורדים ביום החיוב של כל כרטיס בחודש שאחרי (מגדירים אותו במקורות נתונים)."),
    ("expenses ({v#}) ·", "הוצאות ({v}) ·"),
    ("income ({v#}) · {a} → {b}", "הכנסות ({v}) · {a} ← {b}"),
    ("V{v~} · What's new", "V{v} · מה חדש"),
]:
    _he_rule(_en, _he)

# Ordinal day numbers: 1st, 2nd, 23rd -> 1, 2, 23
HE_RULES.append((re.compile(r"(\d+)(?:st|nd|rd|th)"), r"\1"))
# "December 2026"
HE_RULES.append((re.compile(r"(%s) (\d{4})" % "|".join(calendar.month_name[1:])),
                 lambda m: f"{HE[m.group(1)]} {m.group(2)}"))
# "2 Dec 2026" (What's new dates)
HE_RULES.append((re.compile(r"(\d{1,2}) (%s) (\d{4})" % "|".join(calendar.month_abbr[1:])),
                 lambda m: f"{m.group(1)} ב{_HE_MONTHS[list(calendar.month_abbr).index(m.group(2)) - 1]} {m.group(3)}"))
# "CAD · Canadian dollar" (currency list) is split on " · " and each part looked up.


st._ft_tr, st._ft_is_he, st._ft_tr_fig = tr, is_he, _tr_fig
_i18n_patch_streamlit()

_STATE_DEFAULTS = {
    "dark_mode": False,
    "active_tab": "Home",
    "menu_open": False,
    "open_home_category": None,
    "selected_trip_view": None,
    "open_trip_category": None,
    "pending_delete_tx_df": None,
    "pending_edit_tx_df": None,
    "jump_to_tx_key": None,
    "jump_to_activity": False,
    "activity_page": 1,
    "act_page_size": "30",
    "act_sort_col": "date",
    "act_sort_asc": False,
    "act_sel": set(),
    "uploader_nonce": 0,
    "upload_preview_sig": None,
    "upload_preview_sums": None,
    "home_mix_mode": "₪",
    "home_mix_kind": "Continuous",
    "an_show_expenses": True,
    "an_selected_cats": None,
    "an_ym_range": None,
    "an_show_income": True,
    "an_selected_inc_cats": None,
    "an_show_savings": False,
    "an_selected_sav_accts": None,
    "an_ignore_trips": False,
    "an_proj_enabled": False,
    "an_proj_opts_open": False,
    "an_proj_months": 6,
    "an_proj_conf": 1,
    "an_proj_opt_pess": 0,
    "an_proj_monthly_savings": 0.0,
    "budget_month": None,
}
for _k, _v in _STATE_DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

# Streamlit forgets a widget's value when its tab is not drawn. These widgets keep their value in session_state
# under their own key, so a shadow copy brings it back when you return to the tab.
_KEEP_WIDGET_KEYS = ("act_search", "act_type_filter", "act_cat_filter", "bud_cat_sel")
for _k in _KEEP_WIDGET_KEYS:
    if _k in st.session_state:
        st.session_state["_keep_" + _k] = st.session_state[_k]
    elif "_keep_" + _k in st.session_state:
        st.session_state[_k] = st.session_state["_keep_" + _k]

# Offline phone app: the same app.py runs inside the browser (stlite / Pyodide). Only files under /mnt
# survive a reload there (they are kept in the browser's IndexedDB), so the database lives in that folder.
IN_BROWSER = sys.platform == "emscripten"
if IN_BROWSER:
    os.makedirs("/mnt", exist_ok=True)
    os.chdir("/mnt")

DB_XLSX = "financial_database.xlsx"
UPDATES_XLSX = "user_updates.xlsx"
SQLITE_DB = "fintrack.db"


def _parse_version(v):
    parts = []
    for p in str(v).split(".")[:3]:
        m = re.match(r"\d+", p)
        parts.append(int(m.group(0)) if m else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts)


ST_VERSION = _parse_version(getattr(st, "__version__", "1.40.0"))
# Full-width keyword that works on both old (use_container_width) and new (width="stretch") Streamlit
FULL = {"width": "stretch"} if ST_VERSION >= (1, 48, 0) else {"use_container_width": True}

_st_fragment = getattr(st, "fragment", lambda fn: fn)


def _rerun_app():
    """Triggers a full-app rerun even when called from inside an @st.fragment."""
    try:
        st.rerun(scope="app")
    except TypeError:
        st.rerun()


def _fragment_guard():
    """Start of every fragment: if data was written since the last full run, redraw the whole app instead."""
    if st.session_state.get("_data_changed"):
        st.session_state["_data_changed"] = False
        _rerun_app()


def _memo(name, key, fn):
    """Remembers a result for this session until the data changes (or the inputs in `key` do)."""
    store = st.session_state.setdefault("_memo", {})
    try:
        stamp = os.path.getmtime(SQLITE_DB)
    except OSError:
        stamp = 0
    full = (name, stamp, key)
    if full not in store:
        if len(store) > 80:
            store.clear()
        store[full] = fn()
    return store[full]


def _sync_widget_to_state(state_key, widget_key):
    """Copies a widget's value into a non-widget session_state key so Streamlit never purges it across tabs."""
    if widget_key in st.session_state:
        st.session_state[state_key] = st.session_state[widget_key]


NAV_TABS = [
    ("Home", "Home"),
    ("Activity", "Activity"),
    ("Wealth", "Wealth"),
    ("Trips", "Trips"),
    ("Analytics", "Analytics"),
    ("Goals", "Goals"),
    ("Budgets", "Budgets"),
    ("Recurring", "Recurring"),
]
NAV_LABELS = dict(NAV_TABS)

GOAL_PRIORITIES = ["High", "Medium", "Low"]
PRIORITY_RANK = {"High": 0, "Medium": 1, "Low": 2}
PRIORITY_STYLE = {
    "High": ("🔴", "#ef4444"),
    "Medium": ("🟠", "#f59e0b"),
    "Low": ("🟢", "#10b981"),
}

# Categories that are hard to cut quickly (excluded from "cut spending" goal suggestions)
ESSENTIAL_CATEGORIES = {
    "Housing & Utilities",
    "Health, Hygiene & Beauty",
    "Education & Academics",
    "Financial Transfers & Banking",
    "Savings & Investments",
}

# Main namespace keeps imported data only; all user metadata lives in the updates namespace.
MAIN_DATA_SHEETS = ["Expenses", "Incomes", "Hever_Catalog"]
META_SHEETS = ["Custom_Rules", "Savings_Types", "Trips", "Goals", "App_Settings"]
META_KEYS = {
    "Custom_Rules": "merchant_pattern",
    "Savings_Types": "name",
    "Trips": "name",
    "Goals": "name",
    "App_Settings": "key",
}

SHEETS_SCHEMA = {
    "Expenses": [
        "id", "date", "category", "description", "original_merchant",
        "payment_method", "amount", "voucher_id", "hever_order_id", "notes",
        "file_source", "is_savings", "savings_account", "savings_type", "trip_name",
    ],
    "Incomes": [
        "id", "date", "description", "amount", "category", "file_source",
        "is_savings", "savings_account", "savings_type", "payment_method",
    ],
    "Custom_Rules": [
        "id", "merchant_pattern", "assigned_category", "is_savings", "savings_account", "savings_type",
    ],
    "Savings_Types": ["id", "name"],
    "Trips": ["id", "name", "start_date", "end_date", "notes"],
    "Hever_Catalog": ["id", "order_id", "date", "item", "category", "amount"],
    "Goals": ["id", "name", "target_amount", "due_date", "created_at", "priority"],
    "App_Settings": ["key", "value"],
}

UPDATES_SCHEMA = {
    "Transaction_Updates": [
        "tx_fingerprint", "tx_type", "tx_id", "date", "original_merchant",
        "amount", "payment_method", "category", "is_savings",
        "savings_account", "savings_type", "trip_name", "updated_at",
        # your own changes to the transaction itself (empty = unchanged): name, date, amount in ₪,
        # and for a foreign-currency amount the currency, the amount in that currency and the rate used
        "edit_name", "edit_date", "edit_amount", "edit_currency", "edit_orig_amount", "edit_fx_rate",
    ],
    "Custom_Rules": [
        "id", "merchant_pattern", "assigned_category", "is_savings", "savings_account", "savings_type",
    ],
    "Trips": ["id", "name", "start_date", "end_date", "notes"],
    "Savings_Types": ["id", "name"],
    "Deleted_Transactions": [
        "tx_fingerprint", "tx_type", "date", "description", "amount", "deleted_at",
    ],
    "Goals": ["id", "name", "target_amount", "due_date", "created_at", "priority"],
    "App_Settings": ["key", "value"],
    "Budgets": ["category", "monthly_limit"],
    "Budget_Log": ["category", "monthly_limit", "effective_ym", "changed_at"],
    "Source_Mappings": ["name", "signature", "mapping_json", "updated_at"],
    "Account_Settings": ["account", "is_card", "payment_day", "credit_limit", "updated_at"],
}

INT_COLS = {"id", "tx_id", "is_savings", "is_card", "payment_day"}
FLOAT_COLS = {"amount", "target_amount", "monthly_limit", "credit_limit"}

DEFAULT_SAVINGS_TYPES = [
    "Emergency Fund",
    "Long-Term Investment (Stocks / ETFs)",
    "Pension & Provident (קופת גמל / השתלמות)",
    "Short-Term Bank Deposit (פקדון)",
    "Real Estate / Down Payment",
    "General Savings",
]

CATEGORY_META = {
    "Dining & Entertainment": ("🍔", "#ef4444"),
    "Groceries & Household Food": ("🛒", "#f97316"),
    "Retail, Clothing & Home": ("🛍️", "#8b5cf6"),
    "Housing & Utilities": ("🏠", "#3b82f6"),
    "Health, Hygiene & Beauty": ("💊", "#ec4899"),
    "Travel, Transport & Aviation": ("✈️", "#06b6d4"),
    "Education & Academics": ("🎓", "#eab308"),
    "IDF Canteens (Kaveret)": ("🪖", "#84cc16"),
    "Hever Services & Vouchers": ("🎟️", "#14b8a6"),
    "Foreign & Online Shopping": ("🌐", "#6366f1"),
    "Financial Transfers & Banking": ("🏦", "#64748b"),
    "Peer-to-Peer Transfers": ("📲", "#0ea5e9"),
    "Savings & Investments": ("💎", "#2563eb"),
    "Paycheck": ("💼", "#10b981"),
    "Other Income": ("💵", "#22c55e"),
    "Refunds & Reimbursements": ("↩️", "#34d399"),
}
_EXTRA_CAT_PALETTE = [
    "#a855f7", "#f43f5e", "#0d9488", "#d946ef", "#65a30d",
    "#ea580c", "#0891b2", "#7c3aed", "#db2777", "#4d7c0f",
]

# Fallback FX table (used only when the live ECB rates from frankfurter cannot be fetched)
HISTORICAL_FX = {
    "USD": {
        "2025-01": 3.60, "2025-02": 3.56, "2025-03": 3.64, "2025-04": 3.67,
        "2025-05": 3.58, "2025-06": 3.49, "2025-07": 3.35, "2025-08": 3.38,
        "2025-09": 3.35, "2025-10": 3.28, "2025-11": 3.27, "2025-12": 3.22,
        "2026-01": 3.14, "2026-02": 3.11, "2026-03": 3.10, "2026-04": 3.04,
        "2026-05": 2.89, "2026-06": 2.96, "2026-07": 3.03, "2026-08": 2.99,
        "2026-09": 3.02, "2026-10": 3.10, "2026-11": 3.14,
    },
    "EUR": {
        "2025-01": 3.71, "2025-02": 3.71, "2025-03": 3.90, "2025-04": 4.15,
        "2025-05": 4.04, "2025-06": 3.99, "2025-07": 3.92, "2025-08": 3.86,
        "2025-09": 3.71, "2025-10": 3.80, "2025-11": 3.78, "2025-12": 3.77,
        "2026-01": 3.67, "2026-02": 3.67, "2026-03": 3.58, "2026-04": 3.55,
        "2026-05": 3.37, "2026-06": 3.40, "2026-07": 3.45, "2026-08": 3.47,
        "2026-09": 3.49, "2026-10": 3.48, "2026-11": 3.52,
    },
    "GBP": {"default": 4.10},
    "PLN": {"default": 0.86},
}

CURRENCY_SYMBOLS = {
    "$": "USD", "USD": "USD", "דולר": "USD",
    "€": "EUR", "EUR": "EUR", "אירו": "EUR", "יורו": "EUR",
    "£": "GBP", "GBP": "GBP",
    "zł": "PLN", "PLN": "PLN",
    "₪": "ILS", "ILS": "ILS", 'ש"ח': "ILS",
}

# ==============================================================================
# 2. THEME TOKENS, CSS & MOBILE UX SCRIPTS
# ==============================================================================
THEMES = {
    "light": {
        "bg_main": "#f8fafc", "bg_card": "#ffffff", "bg_elevated": "#f1f5f9", "bg_input": "#ffffff",
        "bg_menu": "#ffffff", "menu_text": "#0f172a", "menu_border": "#e2e8f0",
        "text_main": "#0f172a", "text_sub": "#64748b", "border_col": "#e2e8f0", "track_col": "#e2e8f0",
        "sel_bg": "rgba(37, 99, 235, 0.10)", "sel_border": "#2563eb",
        "primary_bg": "#2563eb", "primary_text": "#ffffff",
        "backdrop": "rgba(15, 23, 42, 0.38)", "shadow": "0 10px 30px rgba(15, 23, 42, 0.18)",
        "tick": "#64748b", "grid": "rgba(148, 163, 184, 0.15)",
        "gray_bar": "rgba(148, 163, 184, 0.32)", "gray_soft": "rgba(148, 163, 184, 0.22)",
        "gray_line": "rgba(148, 163, 184, 0.35)", "accent_line": "#1d4ed8",
        "pie_track": "rgba(148, 163, 184, 0.25)",
    },
    "dark": {
        "bg_main": "#0b0f19", "bg_card": "#111827", "bg_elevated": "#1e293b", "bg_input": "#162032",
        "bg_menu": "#0f172a", "menu_text": "#f8fafc", "menu_border": "rgba(255, 255, 255, 0.16)",
        "text_main": "#f8fafc", "text_sub": "#94a3b8", "border_col": "#263244", "track_col": "#1e293b",
        "sel_bg": "rgba(59, 130, 246, 0.22)", "sel_border": "#3b82f6",
        "primary_bg": "#2563eb", "primary_text": "#ffffff",
        "backdrop": "rgba(0, 0, 0, 0.55)", "shadow": "0 10px 30px rgba(0, 0, 0, 0.55)",
        "tick": "#94a3b8", "grid": "rgba(148, 163, 184, 0.14)",
        "gray_bar": "rgba(148, 163, 184, 0.24)", "gray_soft": "rgba(148, 163, 184, 0.16)",
        "gray_line": "rgba(148, 163, 184, 0.35)", "accent_line": "#60a5fa",
        "pie_track": "rgba(255, 255, 255, 0.14)",
    },
}


def get_theme():
    return THEMES["dark" if st.session_state.get("dark_mode") else "light"]


def _blk(marker):
    """CSS selector for the st.container() that directly holds a hidden markdown marker with class `marker`."""
    return (
        'div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] '
        f'> div[data-testid="stMarkdown"] .{marker})'
    )


_BASE_CSS = """
/* ---------- Base layout ---------- */
html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main {
    overflow-x: clip !important;
    max-width: 100vw !important;
    background-color: var(--bg-main) !important;
    color: var(--text-main) !important;
}
/* No zooming: scrolling only (no pinch or double-tap zoom). Inputs stay 16px+ so the iPhone doesn't zoom on focus. */
html, body, .stApp { touch-action: pan-x pan-y; }
@supports (-webkit-touch-callout: none) { input, textarea, select { font-size: max(16px, 1em) !important; } }
/* Bottom dead zone: phones draw their own buttons (back / home / gesture bar) over the bottom of an installed
   web app. Keep everything clear of it: the phone reports the height; installed, assume at least 48px. */
:root { --safe-b: env(safe-area-inset-bottom, 0px); --safe-t: env(safe-area-inset-top, 0px); }
@media (display-mode: standalone), (display-mode: fullscreen) {
    :root { --safe-b: max(env(safe-area-inset-bottom, 0px), 48px); }
}
.block-container {
    padding: calc(0.6rem + var(--safe-t)) 0.7rem calc(4.5rem + var(--safe-b)) 0.7rem !important;
    max-width: 520px !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
header[data-testid="stHeader"], footer { display: none !important; }

/* Lock background scrolling while a dialog or the side menu is open */
html:has(div[data-testid="stDialog"]), body:has(div[data-testid="stDialog"]),
[data-testid="stAppViewContainer"]:has(div[data-testid="stDialog"]),
[data-testid="stMain"]:has(div[data-testid="stDialog"]),
html:has(.side-drawer-marker), body:has(.side-drawer-marker),
[data-testid="stAppViewContainer"]:has(.side-drawer-marker),
[data-testid="stMain"]:has(.side-drawer-marker) {
    overflow: hidden !important;
}

.stApp p, .stApp span, .stApp label, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6 {
    color: var(--text-main);
}
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: var(--text-sub) !important; }

/* The helper-script iframe takes no space */
div[data-testid="stElementContainer"]:has(> iframe[title="st.iframe"]) {
    position: absolute !important;
    width: 0 !important;
    height: 0 !important;
    overflow: hidden !important;
    margin: 0 !important;
}

/* ...except the status line of "Add a suggestion", the only iframe inside a pop-up */
[role="dialog"] div[data-testid="stElementContainer"]:has(> iframe[title="st.iframe"]) {
    position: static !important; width: 100% !important; height: auto !important; overflow: visible !important;
}
.sg-err { color: #ef4444 !important; font-size: 0.85rem; font-weight: 600; }
[role="dialog"] iframe[title="st.iframe"] { height: 66px !important; }
[role="dialog"] textarea::placeholder { color: var(--text-sub) !important; opacity: 0.8 !important; }

/* Hidden marker elements create no extra gap */
div[data-testid="stElementContainer"]:has(> div[data-testid="stMarkdown"] .ft-marker) { display: none !important; }

/* Columns stay side by side and never overflow */
div[data-testid="stHorizontalBlock"] {
    gap: 0.35rem !important;
    flex-wrap: nowrap !important;
    align-items: center !important;
    max-width: 100% !important;
}
div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; }

/* ---------- Buttons ---------- */
.stApp .stButton button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]),
.stApp div[data-testid="stDownloadButton"] button {
    border-radius: 10px !important;
    min-height: 2.15rem !important;
    font-weight: 600 !important;
    font-size: 0.80rem !important;
    background: var(--bg-card) !important;
    color: var(--text-main) !important;
    border: 1px solid var(--border-col) !important;
    box-shadow: none !important;
}
.stApp .stButton button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]) p,
.stApp div[data-testid="stDownloadButton"] button p { color: var(--text-main) !important; }
.stApp .stButton button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]):hover,
.stApp div[data-testid="stDownloadButton"] button:hover {
    background: var(--bg-elevated) !important;
    border-color: var(--sel-border) !important;
}
.stApp button[kind="primary"], .stApp button[data-testid="stBaseButton-primary"],
div[data-testid="stDialog"] button[kind="primary"], div[data-testid="stDialog"] button[data-testid="stBaseButton-primary"] {
    background: var(--primary-bg) !important;
    color: var(--primary-text) !important;
    border: 1px solid var(--primary-bg) !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    font-size: 0.80rem !important;
}
.stApp button[kind="primary"] p, .stApp button[data-testid="stBaseButton-primary"] p,
div[data-testid="stDialog"] button[kind="primary"] p, div[data-testid="stDialog"] button[data-testid="stBaseButton-primary"] p { color: var(--primary-text) !important; }

/* ---------- Inputs ---------- */
div[data-baseweb="select"] input {
    pointer-events: none !important;
    caret-color: transparent !important;
    user-select: none !important;
    -webkit-user-select: none !important;
}
div[data-baseweb="select"] > div,
div[data-testid="stNumberInput"] div[data-baseweb="input"],
div[data-testid="stNumberInput"] input,
div[data-testid="stTextInput"] div[data-baseweb="input"],
div[data-testid="stTextInput"] div[data-baseweb="base-input"],
div[data-testid="stTextInput"] input,
div[data-testid="stTextInputRootElement"],
div[data-testid="stTextAreaRootElement"],
div[data-testid="stNumberInputContainer"],
div[data-testid="stDateInputField"],
div[data-testid="stDateTimeInputField"],
div[data-testid="stTextArea"] textarea,
div[data-testid="stDateInput"] div[data-baseweb="input"],
div[data-testid="stDateInput"] div[data-baseweb="base-input"],
div[data-testid="stDateInput"] input {
    background-color: var(--bg-input) !important;
    color: var(--text-main) !important;
    -webkit-text-fill-color: var(--text-main) !important;
    border-color: var(--border-col) !important;
    border-radius: 10px !important;
}
div[data-baseweb="select"] > div * { color: var(--text-main) !important; }
div[data-testid="stNumberInput"] button {
    background-color: var(--bg-elevated) !important;
    color: var(--text-main) !important;
    border-color: var(--border-col) !important;
}
div[data-testid="stTextInput"] input::placeholder {
    color: var(--text-sub) !important;
    -webkit-text-fill-color: var(--text-sub) !important;
    opacity: 1 !important;
}
/* Streamlit >= 1.5x selectbox (React Aria ComboBox) */
div[data-testid="stSelectbox"] div[role="group"] {
    background-color: var(--bg-input) !important;
    border-color: var(--border-col) !important;
    border-radius: 10px !important;
}
div[data-testid="stSelectbox"] div[role="group"] input,
div[data-testid="stSelectbox"] div[role="group"] button,
div[data-testid="stSelectbox"] div[role="group"] svg {
    color: var(--text-main) !important;
    -webkit-text-fill-color: var(--text-main) !important;
    fill: var(--text-main) !important;
    background-color: transparent !important;
}
div[role="listbox"], .react-aria-Popover, .react-aria-ListBox {
    background-color: var(--bg-card) !important;
    color: var(--text-main) !important;
    border-color: var(--border-col) !important;
}
div[role="listbox"] [role="option"], div[role="listbox"] [role="option"] * { color: var(--text-main) !important; }
div[role="listbox"] [role="option"][data-focused], div[role="listbox"] [role="option"][data-hovered],
div[role="listbox"] [role="option"][aria-selected="true"] { background-color: var(--bg-elevated) !important; }
/* Dropdown menus are rendered in portals: theme them too */
div[data-baseweb="popover"] ul, div[data-baseweb="popover"] li, div[data-baseweb="menu"] {
    background-color: var(--bg-card) !important;
    color: var(--text-main) !important;
}
div[data-baseweb="popover"] li:hover, div[data-baseweb="popover"] li[aria-selected="true"] {
    background-color: var(--bg-elevated) !important;
}
div[data-testid="stHorizontalBlock"]:has(.period-custom-small) > div[data-testid="stColumn"]:first-child div[data-baseweb="select"] > div {
    font-size: 0.76rem !important;
}

/* ---------- Dialogs ---------- */
div[data-testid="stDialog"] div:has(> [role="dialog"]) {
    background: var(--bg-menu) !important;
    border-radius: 14px !important;
}
div[data-testid="stDialog"] [role="dialog"] .gi-list, div[data-testid="stDialog"] [role="dialog"] .gi-list b { color: var(--menu-text) !important; }
div[data-testid="stDialog"] [role="dialog"] {
    background: var(--bg-menu) !important;
    color: var(--menu-text) !important;
    border: 1px solid var(--menu-border) !important;
    border-radius: 14px !important;
    padding: 0.75rem 0.9rem 0.85rem 0.9rem !important;
    max-height: 94vh !important;
    max-height: calc(94dvh - var(--safe-b) - var(--safe-t)) !important;
    overflow-y: auto !important;
    -webkit-overflow-scrolling: touch;
    touch-action: pan-y;
    overscroll-behavior: contain !important;
}
div[data-testid="stDialog"] [role="dialog"] p,
div[data-testid="stDialog"] [role="dialog"] span,
div[data-testid="stDialog"] [role="dialog"] label,
div[data-testid="stDialog"] [role="dialog"] h1,
div[data-testid="stDialog"] [role="dialog"] h2,
div[data-testid="stDialog"] [role="dialog"] h3,
div[data-testid="stDialog"] [role="dialog"] div[data-testid="stMarkdownContainer"] { color: var(--menu-text) !important; }
/* Pop-ups sit outside .stApp on newer Streamlit: give their plain buttons the app's colours too */
div[data-testid="stDialog"] .stButton button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]) {
    border-radius: 10px !important;
    min-height: 2.15rem !important;
    font-weight: 600 !important;
    font-size: 0.80rem !important;
    background: var(--bg-elevated) !important;
    color: var(--menu-text) !important;
    border: 1px solid var(--border-col) !important;
    box-shadow: none !important;
}
div[data-testid="stDialog"] .stButton button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]) p { color: var(--menu-text) !important; }
div[data-testid="stDialog"] [data-testid="stTooltipIcon"] svg, .stApp [data-testid="stTooltipIcon"] svg { color: var(--text-sub) !important; stroke: var(--text-sub) !important; opacity: 1 !important; }
div[data-testid="stDialog"] button[aria-label="Close"] {
    color: var(--menu-text) !important;
    background: transparent !important;
    border: none !important;
}
div[data-testid="stDialog"] div[data-testid="stVerticalBlock"] { gap: 0.32rem !important; }
div[data-testid="stDialog"] [data-testid="stWidgetLabel"] { margin-bottom: 0.08rem !important; min-height: 0 !important; }
div[data-testid="stDialog"] [data-testid="stWidgetLabel"] p { font-size: 0.75rem !important; }
div[data-testid="stDialog"] input,
div[data-testid="stDialog"] div[data-baseweb="select"] > div { min-height: 2.05rem !important; font-size: 0.80rem !important; }
div[data-testid="stDialog"] hr { margin: 0.35rem 0 !important; }

/* ---------- Expanders, uploader, toggles ---------- */
div[data-testid="stExpander"] {
    background-color: var(--bg-card) !important;
    border: 1px solid var(--border-col) !important;
    border-radius: 12px !important;
}
div[data-testid="stExpander"] details, div[data-testid="stExpander"] summary { background-color: transparent !important; }
div[data-testid="stExpander"] details { border-color: var(--border-col) !important; border-radius: 12px !important; }
div[data-testid="stExpander"] summary, div[data-testid="stExpander"] summary p { color: var(--text-main) !important; }
section[data-testid="stFileUploaderDropzone"] {
    background-color: var(--bg-elevated) !important;
    border-color: var(--border-col) !important;
    color: var(--text-main) !important;
}
section[data-testid="stFileUploaderDropzone"] button {
    background-color: var(--bg-card) !important;
    color: var(--text-main) !important;
    border: 1px solid var(--border-col) !important;
}
div[data-testid="stToggle"] label, div[data-testid="stToggle"] p { color: var(--text-main) !important; }
div[data-testid="stCheckbox"] { margin: 0 !important; }

/* ---------- Header with ☰ menu button ---------- */
.app-title-hdr { margin: 0; padding: 0; display: flex; align-items: baseline; gap: 8px; font-size: 1.95rem; font-weight: 800; line-height: 1.15; }
.app-title-hdr .name { letter-spacing: -0.02em; }
.app-title-hdr .tab { font-size: 0.80rem; font-weight: 600; color: var(--text-sub) !important; }
div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) { margin-bottom: 4px !important; }
div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) > div[data-testid="stColumn"]:last-child .stButton {
    display: flex !important;
    justify-content: flex-end !important;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) .stButton button {
    width: 2.35rem !important;
    min-width: 2.35rem !important;
    height: 2.35rem !important;
    min-height: 2.35rem !important;
    padding: 0 !important;
    border-radius: 10px !important;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) .stButton button p {
    font-size: 1.25rem !important;
    line-height: 1 !important;
    margin: 0 !important;
}

/* ---------- Side drawer menu ---------- */
BLK(side-drawer-marker) {
    position: fixed !important;
    top: 0 !important;
    right: 0 !important;
    bottom: 0 !important;
    left: auto !important;
    width: clamp(196px, 50vw, 330px) !important;
    max-width: clamp(196px, 50vw, 330px) !important;
    height: 100vh !important;
    height: 100dvh !important;
    overflow: hidden !important;
    overscroll-behavior: none !important;
    touch-action: pan-y !important;
    z-index: 100001 !important;
    background: var(--bg-menu) !important;
    border-left: 1px solid var(--menu-border) !important;
    box-shadow: var(--shadow) !important;
    padding: calc(10px + var(--safe-t)) 8px calc(12px + var(--safe-b)) 8px !important;
    gap: 0.2rem !important;
    box-sizing: border-box !important;
    animation: ftSlideIn 0.18s ease-out;
    transition: transform 0.16s ease-out;
}
@keyframes ftSlideIn { from { transform: translateX(100%); } to { transform: translateX(0); } }
.drawer-title { font-size: 1.02rem; font-weight: 800; letter-spacing: -0.01em; padding-left: 6px; line-height: 1.9rem; }
.drawer-section { font-size: 0.62rem; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase; color: var(--text-sub) !important; margin: 4px 0 0 4px; padding-top: 6px; border-top: 1px solid var(--border-col); line-height: 1.3; }
/* Menu footer: version / What's new pill + Add a suggestion. In the page flow, pushed to the bottom,
   above the phone's own buttons (the drawer's bottom padding includes --safe-b). */
BLK(side-drawer-marker) > div:has(.drawer-foot-box) { margin-top: auto !important; flex: 0 0 auto !important; }
BLK(drawer-foot-box) { flex-flow: row wrap !important; align-items: center !important; gap: 7px 8px !important;
    border-top: 1px solid var(--border-col); padding: 9px 4px 0 4px !important; }
BLK(drawer-foot-box) > div { width: auto !important; flex: 0 0 auto !important; margin: 0 !important; }
BLK(drawer-foot-box) > div.st-key-menu_suggest_btn, BLK(drawer-foot-box) > div:has(.st-key-menu_suggest_btn),
BLK(drawer-foot-box) > div.st-key-menu_whatsnew_btn, BLK(drawer-foot-box) > div:has(.st-key-menu_whatsnew_btn) { flex: 1 0 100% !important; width: 100% !important; }
BLK(drawer-foot-box) .st-key-menu_suggest_btn button, BLK(drawer-foot-box) .st-key-menu_whatsnew_btn button { width: 100% !important; }
.stApp BLK(drawer-foot-box) .st-key-menu_whatsnew_btn button {
    min-height: 0 !important; height: auto !important; padding: 7px 10px !important; border-radius: 999px !important;
    border: 1px solid var(--sel-border) !important; background: var(--sel-bg) !important;
    box-shadow: none !important;
}
.stApp BLK(drawer-foot-box) .st-key-menu_whatsnew_btn button p,
.stApp BLK(drawer-foot-box) .st-key-menu_whatsnew_btn button span { font-size: 0.8rem !important; font-weight: 600 !important; color: var(--accent-line) !important; line-height: 1.2 !important; }
.stApp BLK(drawer-foot-box) .st-key-menu_suggest_btn button {
    min-height: 0 !important; height: auto !important; padding: 7px 10px !important; border-radius: 8px !important;
    border: 1px solid var(--border-col) !important; background: transparent !important; box-shadow: none !important;
}
.stApp BLK(drawer-foot-box) .st-key-menu_suggest_btn button p,
.stApp BLK(drawer-foot-box) .st-key-menu_suggest_btn button span { font-size: 0.8rem !important; font-weight: 500 !important; color: var(--menu-text) !important; }
.stApp BLK(drawer-foot-box) button:hover { filter: brightness(1.08); }
/* What's new pop-up */
.moved-banner { margin: 2px 0 6px; padding: 8px 12px; border-radius: 12px; font-size: 0.86rem; font-weight: 600;
    background: rgba(245, 158, 11, 0.14); border: 1px solid rgba(245, 158, 11, 0.45); color: var(--text-primary, inherit);
    display: flex; flex-wrap: wrap; gap: 6px 10px; align-items: center; justify-content: space-between; }
.moved-banner a { color: var(--sel-border, #3b82f6) !important; text-decoration: none; font-weight: 700; white-space: nowrap; }
.moved-box { display: flex; flex-direction: column; gap: 10px; padding-bottom: 4px; }
.moved-text { font-size: 0.95rem; line-height: 1.45; }
.moved-text.small { font-size: 0.85rem; opacity: 0.8; }
.moved-link { display: block; text-align: center; padding: 12px; border-radius: 12px; font-weight: 800; font-size: 1rem;
    background: var(--sel-border, #3b82f6); color: #fff !important; text-decoration: none !important; }
.moved-url { text-align: center; font-size: 0.8rem; opacity: 0.7; direction: ltr; unicode-bidi: isolate; }
.wn-list { display: flex; flex-direction: column; gap: 14px; }
.wn-item { border: 1px solid var(--border-col); border-radius: 12px; padding: 10px 12px; background: var(--bg-elevated); }
.wn-head { display: flex; align-items: baseline; gap: 8px; margin-bottom: 4px; }
.wn-ver { font-weight: 700; font-size: 0.95rem; color: var(--text-main) !important; }
.wn-date { font-size: 0.75rem; color: var(--text-sub) !important; }
.wn-new { font-size: 0.66rem; font-weight: 700; color: var(--accent-line) !important; border: 1px solid var(--primary-bg); border-radius: 999px; padding: 1px 7px; margin-left: auto; }
.wn-item ul { margin: 0 0 0 1.1rem !important; padding: 0 !important; }
.wn-item li { font-size: 0.84rem; line-height: 1.4; color: var(--text-main) !important; margin: 2px 0 !important; }
BLK(side-drawer-marker) div[data-testid="stMarkdownContainer"]:has(.drawer-section),
BLK(side-drawer-marker) div[data-testid="stMarkdownContainer"]:has(.drawer-title) { margin-bottom: 0 !important; }
BLK(side-drawer-marker) > div[data-testid="stHorizontalBlock"]:first-of-type { margin-bottom: 4px !important; padding-bottom: 6px; border-bottom: 1px solid var(--border-col); gap: 0.15rem !important; }
BLK(side-drawer-marker) .st-key-_w_dark_mode { width: auto !important; margin-left: auto !important; }
BLK(side-drawer-marker) .st-key-_w_dark_mode label { gap: 4px !important; align-items: center !important; }
BLK(side-drawer-marker) .st-key-_w_dark_mode [data-testid="stWidgetLabel"] { visibility: visible !important; display: flex !important; min-width: 1.3rem; }
BLK(side-drawer-marker) .st-key-_w_dark_mode [data-testid="stWidgetLabel"] p { font-size: 1.05rem !important; line-height: 1 !important; overflow: visible !important; }
.stApp BLK(side-drawer-marker) .st-key-menu_close_btn button {
    min-height: 1.9rem !important; height: 1.9rem !important; width: 1.9rem !important; padding: 0 !important;
    border: none !important; background: transparent !important;
}
/* Drawer navigation: one column, left-aligned, quiet; the active tab gets an accent bar */
BLK(drawer-nav) { gap: 0 !important; margin-bottom: 0 !important; }
.stApp BLK(drawer-nav) .stButton button,
div BLK(drawer-nav) .stButton button {
    justify-content: flex-start !important;
    text-align: left !important;
    min-height: 2.0rem !important;
    height: 2.0rem !important;
    padding: 0 10px !important;
    border: none !important;
    border-left: 3px solid transparent !important;
    border-radius: 8px !important;
    background: transparent !important;
    box-shadow: none !important;
    font-size: 0.86rem !important;
    font-weight: 500 !important;
    letter-spacing: 0.01em;
}
.stApp BLK(drawer-nav) .stButton button p { font-size: 0.86rem !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.stApp BLK(drawer-nav) .stButton button > div, .stApp BLK(drawer-nav) .stButton button span { justify-content: flex-start !important; width: 100%; }
.stApp BLK(drawer-nav) .stButton button p { color: var(--text-main) !important; font-weight: 500 !important; }
.stApp BLK(drawer-nav) .stButton button:hover { background: var(--bg-elevated) !important; }
.stApp BLK(drawer-nav) .stButton button[kind="primary"],
.stApp BLK(drawer-nav) .stButton button[data-testid="stBaseButton-primary"] {
    background: var(--sel-bg) !important;
    border-left-color: var(--sel-border) !important;
}
.stApp BLK(drawer-nav) .stButton button[kind="primary"] p,
.stApp BLK(drawer-nav) .stButton button[data-testid="stBaseButton-primary"] p { color: var(--sel-border) !important; font-weight: 700 !important; }
BLK(side-backdrop-marker) > div[data-testid="stElementContainer"]:has(.stButton) {
    position: fixed !important;
    inset: 0 !important;
    z-index: 100000 !important;
    margin: 0 !important;
    padding: 0 !important;
    width: 100vw !important;
    height: 100vh !important;
}
.stApp BLK(side-backdrop-marker) .stButton,
.stApp BLK(side-backdrop-marker) .stButton > div,
.stApp BLK(side-backdrop-marker) .stButton button {
    width: 100vw !important;
    height: 100vh !important;
    min-height: 100vh !important;
    margin: 0 !important;
    padding: 0 !important;
    border: none !important;
    border-radius: 0 !important;
    background: var(--backdrop) !important;
    cursor: default !important;
}

/* ---------- Hero card (Home & trip detail) ---------- */
.stApp .fintech-hero {
    background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%) !important;
    color: #ffffff !important;
    border-radius: 20px;
    padding: 16px 16px 14px 16px;
    box-shadow: 0 8px 20px rgba(15, 23, 42, 0.22);
    margin-bottom: 10px;
    border: 1px solid rgba(255, 255, 255, 0.08);
}
.stApp .fintech-hero, .stApp .fintech-hero div, .stApp .fintech-hero span { color: #ffffff !important; }
.stApp .fintech-hero .hero-subtitle, .stApp .fintech-hero .hero-kpi-label { color: #94a3b8 !important; }
.stApp .fintech-hero .hero-badge { color: #e2e8f0 !important; }
.stApp .fintech-hero .hero-baseline-row, .stApp .fintech-hero .hero-baseline-row span { color: #cbd5e1 !important; }
.hero-subtitle { font-size: 0.74rem; text-transform: uppercase; letter-spacing: 0.06em; margin-bottom: 2px; }
.hero-balance { font-size: 1.85rem; font-weight: 800; letter-spacing: -0.02em; margin-bottom: 10px; display: flex; align-items: baseline; justify-content: space-between; }
.hero-badge { font-size: 0.75rem; font-weight: 600; padding: 3px 9px; border-radius: 999px; background: rgba(255, 255, 255, 0.12); }
.hero-baseline-row { font-size: 0.74rem; margin-top: -6px; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
.hero-bar-bg { width: 100%; height: 7px; background: rgba(255, 255, 255, 0.12); border-radius: 999px; overflow: hidden; display: flex; margin-bottom: 12px; }
.hero-kpi-strip { display: flex; justify-content: space-between; gap: 8px; border-top: 1px solid rgba(255, 255, 255, 0.1); padding-top: 10px; }
.hero-kpi-item { flex: 1; background: rgba(255, 255, 255, 0.06); border-radius: 11px; padding: 7px 9px; }
.hero-kpi-label { font-size: 0.68rem; margin-bottom: 1px; }
.hero-kpi-val { font-size: 0.92rem; font-weight: 700; }

/* ---------- Unified themed cards ---------- */
.ft-card {
    background: var(--bg-card);
    border: 1px solid var(--border-col);
    border-radius: 14px;
    padding: 10px 12px;
    color: var(--text-main);
    box-sizing: border-box;
    transition: border-color 0.15s ease, background-color 0.15s ease;
}
.ft-sub { font-size: 0.72rem; color: var(--text-sub) !important; font-weight: 400; }
.ft-bar-bg { width: 100%; height: 6px; background: var(--track-col); border-radius: 999px; overflow: hidden; }
.ft-bar { height: 100%; border-radius: 999px; }
.cat-bar-bg { width: 100%; height: 5px; background: var(--track-col); border-radius: 999px; overflow: hidden; }
.row-card { margin-bottom: 6px; }
.row-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; font-size: 0.85rem; font-weight: 650; margin-bottom: 5px; }
.row-head > span:first-child { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.row-head > span:last-child { flex-shrink: 0; }

/* Whole-card tap target (transparent st.button stretched over a card) */
BLK(tap-card) { position: relative !important; gap: 0 !important; margin-bottom: 6px !important; }
BLK(tap-card) > div[data-testid="stElementContainer"]:has(.stButton) {
    position: absolute !important;
    inset: 0 !important;
    width: 100% !important;
    height: 100% !important;
    z-index: 5 !important;
    margin: 0 !important;
    padding: 0 !important;
}
.stApp BLK(tap-card) .stButton,
.stApp BLK(tap-card) .stButton > div,
.stApp BLK(tap-card) .stButton button {
    width: 100% !important;
    height: 100% !important;
    min-height: 100% !important;
    opacity: 0 !important;
    cursor: pointer !important;
    margin: 0 !important;
    padding: 0 !important;
}
BLK(tap-card):hover .ft-card { border-color: var(--sel-border); background: var(--bg-elevated); }

/* Transaction cards (Activity) */
.tx-card { display: flex; align-items: center; gap: 9px; padding: 8px 10px; border-radius: 12px; }
.tx-card.sel { border-color: var(--sel-border) !important; background: var(--sel-bg) !important; }
.tx-check {
    width: 19px; height: 19px; border-radius: 6px; border: 1.5px solid var(--border-col);
    display: flex; align-items: center; justify-content: center;
    font-size: 0.72rem; font-weight: 800; flex-shrink: 0; color: #ffffff !important;
}
.tx-card.sel .tx-check { background: var(--sel-border); border-color: var(--sel-border); }
.tx-icon { font-size: 1.08rem; flex-shrink: 0; width: 24px; text-align: center; }
.tx-main { flex: 1; min-width: 0; }
.tx-desc { font-size: 0.82rem; font-weight: 650; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; unicode-bidi: plaintext; text-align: left; }
.tx-meta { font-size: 0.70rem; color: var(--text-sub) !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.tx-amt { font-size: 0.86rem; font-weight: 800; white-space: nowrap; flex-shrink: 0; }
.stApp .tx-amt.exp { color: #ef4444 !important; }
.stApp .tx-amt.inc { color: #10b981 !important; }
.stApp .tx-amt.sav { color: #3b82f6 !important; }
.tx-highlight { border-color: #f59e0b !important; animation: ftPulse 1.1s ease-in-out 3; }
@keyframes ftPulse { 0%, 100% { box-shadow: 0 0 0 0 rgba(245, 158, 11, 0); } 50% { box-shadow: 0 0 0 4px rgba(245, 158, 11, 0.38); } }
.act-selbar { display: flex; justify-content: space-between; align-items: center; font-size: 0.78rem; font-weight: 650; padding: 2px 2px 0 2px; }
.act-jump-banner {
    background: rgba(245, 158, 11, 0.15);
    border: 1px solid #f59e0b;
    border-radius: 11px;
    padding: 8px 11px;
    margin-bottom: 6px;
    font-size: 0.80rem;
}

/* Activity column header: small edit button above the checkboxes + sort buttons */
div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) { margin: 2px 0 0 0 !important; gap: 0.2rem !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button {
    min-height: 1.8rem !important;
    height: 1.8rem !important;
    padding: 0 2px !important;
    border: none !important;
    background: transparent !important;
    box-shadow: none !important;
    justify-content: flex-start !important;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button p {
    color: var(--text-sub) !important;
    font-size: 0.70rem !important;
    font-weight: 700 !important;
    letter-spacing: 0.05em;
    text-transform: uppercase;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button > div,
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button span { justify-content: inherit !important; width: 100%; text-align: inherit; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button p { text-align: inherit !important; width: 100%; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:not(:first-child):not(:last-child) .stButton button { text-align: left !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:last-child .stButton button { text-align: right !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) .stButton button:hover p { color: var(--text-main) !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:last-child .stButton button { justify-content: flex-end !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:first-child .stButton button {
    width: 1.9rem !important;
    min-width: 1.9rem !important;
    justify-content: center !important;
    border: 1px solid var(--border-col) !important;
    border-radius: 7px !important;
    background: var(--bg-card) !important;
    margin-left: 4px !important;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:first-child .stButton button p {
    font-size: 0.82rem !important;
    text-transform: none;
}
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:first-child .stButton button:disabled { opacity: 0.45 !important; }

/* Trip cards */
.trip-card { display: flex; justify-content: space-between; align-items: center; gap: 10px; border-left: 4px solid #06b6d4 !important; padding: 12px 13px 12px 10px; }
.trip-card-left { flex: 1; min-width: 0; font-size: 1.05rem; font-weight: 800; line-height: 1.25; word-break: break-word; }
.trip-card-right { flex-shrink: 0; display: flex; flex-direction: column; align-items: flex-end; gap: 3px; }
.trip-card-dates { font-size: 0.72rem; color: var(--text-sub) !important; white-space: nowrap; }
.trip-card-money { font-size: 0.90rem; font-weight: 800; white-space: nowrap; }
.trip-card-tx { font-size: 0.73rem; font-weight: 600; color: var(--text-sub) !important; }

/* Banners */
.ft-banner { border-radius: 12px; padding: 9px 11px; margin: 2px 0 8px 0; font-size: 0.80rem; line-height: 1.4; }
.ft-banner.red { background: rgba(239, 68, 68, 0.12); border: 1px solid rgba(239, 68, 68, 0.55); }
.ft-banner.amber { background: rgba(245, 158, 11, 0.12); border: 1px solid rgba(245, 158, 11, 0.55); }
.ft-banner.blue { background: rgba(59, 130, 246, 0.12); border: 1px solid rgba(59, 130, 246, 0.50); }
.ft-banner.green { background: rgba(16, 185, 129, 0.12); border: 1px solid rgba(16, 185, 129, 0.50); }
.danger-confirm-banner, .edit-menu-banner { border-radius: 12px; padding: 10px 12px; margin-bottom: 10px; font-size: 0.84rem; line-height: 1.4; color: var(--menu-text) !important; }
.danger-confirm-banner { background: rgba(239, 68, 68, 0.15); border: 1px solid #ef4444; }
.edit-menu-banner { background: rgba(59, 130, 246, 0.18); border: 1px solid var(--sel-border); }

/* ---------- Categories-by-month legend: wrapping row of tappable tags ---------- */
BLK(mix-legend) { flex-direction: row !important; flex-wrap: wrap !important; gap: 4px !important; margin-top: -6px !important; margin-bottom: 4px !important; }
BLK(mix-legend) > div[data-testid="stElementContainer"] { width: auto !important; flex: 0 0 auto !important; }
.stApp BLK(mix-legend) .stButton button {
    min-height: 1.55rem !important; height: 1.55rem !important; padding: 0 8px 0 7px !important;
    border-radius: 999px !important; gap: 5px !important; box-shadow: none !important;
}
.stApp BLK(mix-legend) .stButton button::before {
    content: ""; display: inline-block; width: 8px; height: 8px; border-radius: 50%; flex-shrink: 0; box-sizing: border-box;
}
.stApp BLK(mix-legend) .stButton button p { font-size: 0.68rem !important; font-weight: 650 !important; line-height: 1 !important; margin: 0 !important; white-space: nowrap; }
.stApp BLK(mix-legend) .st-key-mixleg_show_all button { background: transparent !important; border: none !important; }
.stApp BLK(mix-legend) .st-key-mixleg_show_all button p { color: var(--sel-border) !important; text-decoration: underline; }
.stApp BLK(mix-legend) .st-key-mixleg_show_all button::before { display: none; }

/* ---------- Range charts: zoomed view + full timeline revealed on slider long-press ---------- */
BLK(range-chart-marker) { position: relative !important; gap: 0 !important; }
BLK(range-chart-marker) > div[data-testid="stElementContainer"]:has([data-testid="stPlotlyChart"]) ~ div[data-testid="stElementContainer"]:has([data-testid="stPlotlyChart"]) {
    position: absolute !important;
    top: 0 !important;
    left: 0 !important;
    right: 0 !important;
    width: 100% !important;
    opacity: 0 !important;
    pointer-events: none !important;
    z-index: 4 !important;
    background: var(--bg-main) !important;
    transition: opacity 0.16s ease;
}
BLK(range-chart-marker).ft-reveal > div[data-testid="stElementContainer"]:has([data-testid="stPlotlyChart"]) ~ div[data-testid="stElementContainer"]:has([data-testid="stPlotlyChart"]) {
    opacity: 1 !important;
    pointer-events: auto !important;
}
.range-hint { font-size: 0.68rem; color: var(--text-sub) !important; text-align: center; margin-top: -6px; }

/* ---------- Sliders ---------- */
div[data-testid="stSlider"] { padding: 2px 6px 6px 6px !important; touch-action: pan-y !important; }
div[data-testid="stSlider"], div[data-testid="stSlider"] * {
    -webkit-user-select: none !important;
    user-select: none !important;
    -webkit-touch-callout: none !important;
}
div[data-testid="stSlider"] [role="slider"] { touch-action: pan-x !important; }
div[data-testid="stSlider"] [data-testid="stTickBarMin"],
div[data-testid="stSlider"] [data-testid="stTickBarMax"],
div[data-testid="stSlider"] [data-testid="stThumbValue"] {
    color: var(--text-sub) !important;
    font-size: 0.72rem !important;
    font-weight: 600 !important;
}

/* ---------- Analytics controls ---------- */
BLK(an-below-chart-wrap) { gap: 0.15rem !important; margin-top: -4px !important; }
BLK(an-below-chart-wrap) .range-hint { margin-bottom: 6px; }
BLK(an-below-chart-wrap) div[data-testid="stSlider"] { padding: 0 6px 2px 6px !important; }
BLK(an-cat-grid-wrap) { gap: 0.24rem !important; margin-top: -4px !important; }
BLK(an-cat-grid-wrap) div[data-testid="stHorizontalBlock"] { gap: 0.30rem !important; }
.stApp BLK(an-cat-grid-wrap) .stButton button {
    min-height: 2.65rem !important;
    height: 2.65rem !important;
    padding: 2px 4px !important;
    border-radius: 11px !important;
    border-width: 2px !important;
}
.stApp BLK(an-cat-grid-wrap) .stButton button[kind="primary"] { box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.35) !important; }
.stApp BLK(an-cat-grid-wrap) .stButton button p { font-size: 1.24rem !important; line-height: 1 !important; margin: 0 !important; }
BLK(an-pill-grid-wrap) { gap: 0.24rem !important; margin-top: -2px !important; margin-bottom: 4px !important; }
BLK(an-pill-grid-wrap) div[data-testid="stHorizontalBlock"] { gap: 0.28rem !important; }
.stApp BLK(an-pill-grid-wrap) .stButton button {
    min-height: 2.15rem !important;
    height: auto !important;
    padding: 4px 6px !important;
    border-radius: 10px !important;
    border-width: 1.5px !important;
}
.stApp BLK(an-pill-grid-wrap) .stButton button p { font-size: 0.74rem !important; line-height: 1.15 !important; margin: 0 !important; }

/* Projection summary (Analytics) */
.ps-box { background: var(--bg-card); border: 1px solid var(--border-col); border-radius: 12px; padding: 8px 10px 9px; margin: 2px 0 6px; }
.ps-title { font-size: 0.68rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-sub) !important; margin: 2px 0 4px; }
.ps-title:not(:first-child) { margin-top: 8px; }
.ps-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(80px, 1fr)); gap: 6px; }
.ps-cell { background: var(--bg-elevated); border-radius: 9px; padding: 6px 8px; min-width: 0; }
.ps-lbl { font-size: 0.68rem; font-weight: 600; color: var(--text-sub) !important; }
.ps-val { font-size: 0.98rem; font-weight: 800; color: var(--text-main) !important; white-space: nowrap; }
.ps-val.pos { color: #10b981 !important; }
.ps-val.neg { color: #ef4444 !important; }
.ps-sub { font-size: 0.68rem; color: var(--text-sub) !important; }

/* Prediction settings popup */
.pred-settings-card { display: flex; flex-direction: column; gap: 6px; font-size: 0.79rem; line-height: 1.3; margin-bottom: 14px; }
/* Streamlit pulls the next element up by 16px under markdown; HTML blocks in pop-ups have no trailing paragraph margin to absorb it */
div[data-testid="stDialog"] [role="dialog"] div[data-testid="stMarkdownContainer"]:has(> div:last-child) { margin-bottom: 0 !important; }
.pred-row { background: rgba(148, 163, 184, 0.10); border: 1px solid var(--menu-border); border-radius: 10px; padding: 7px 10px; }
.pred-row-lbl { font-size: 0.67rem; text-transform: uppercase; letter-spacing: 0.04em; color: var(--text-sub) !important; margin-bottom: 2px; font-weight: 700; }
.pred-row-val { font-size: 0.84rem; font-weight: 600; word-break: break-word; color: var(--menu-text) !important; }
.pred-grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }
.pred-net-highlight { background: rgba(16, 185, 129, 0.14); border: 1px solid rgba(16, 185, 129, 0.45); border-radius: 10px; padding: 8px 10px; }

/* Compact button bars (page size, sort) */
div[data-testid="stHorizontalBlock"]:has(.pg-size-marker) { gap: 0.25rem !important; margin-bottom: 2px !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.pg-size-marker) .stButton button {
    min-height: 1.85rem !important;
    height: 1.85rem !important;
    padding: 0 4px !important;
    font-size: 0.74rem !important;
    border-radius: 8px !important;
}

/* ---------- Goals ---------- */
.goal-card { border-left-width: 4px !important; padding: 11px 12px 10px 12px; margin-bottom: 4px; }
.goal-top { display: flex; justify-content: space-between; align-items: center; gap: 10px; }
.goal-info { flex: 1; min-width: 0; }
.goal-sub { font-size: 0.66rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--text-sub) !important; }
.goal-title { font-size: 1.0rem; font-weight: 800; line-height: 1.2; word-break: break-word; margin: 1px 0; }
.goal-target { font-size: 1.18rem; font-weight: 800; line-height: 1.15; margin-bottom: 2px; }
.ft-pill { display: inline-block; font-size: 0.68rem; font-weight: 700; padding: 2px 8px; border-radius: 999px; margin: 2px 4px 2px 0; white-space: nowrap; }
.goal-meta { font-size: 0.70rem; color: var(--text-sub) !important; }
.goal-pie { flex-shrink: 0; width: 66px; height: 66px; display: flex; align-items: center; justify-content: center; }
.goal-kpis { display: flex; gap: 6px; margin-top: 8px; border-top: 1px solid var(--border-col); padding-top: 8px; }
.goal-kpi { flex: 1; background: var(--bg-elevated); border-radius: 9px; padding: 5px 7px; min-width: 0; }
.goal-kpi-l { font-size: 0.62rem; color: var(--text-sub) !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.goal-kpi-v { font-size: 0.82rem; font-weight: 800; white-space: nowrap; }
.goal-hint { margin-top: 6px; font-weight: 600; color: var(--sel-border) !important; }
.goal-tips { margin-top: 8px; background: rgba(245, 158, 11, 0.10); border: 1px solid rgba(245, 158, 11, 0.40); border-radius: 10px; padding: 7px 9px; font-size: 0.76rem; line-height: 1.35; }
.goal-tips ol { margin: 4px 0 0 0; padding-inline-start: 18px; }
.goal-tips li { margin-bottom: 3px; }
/* Cards that open on the phone: closed by default; the helper script keeps a style in the page head that
   shows the parts of the open ones (it survives redraws, so nothing flashes) */
.ft-when-open { display: none !important; }
div[class*="st-key-goal_ctrl_"], div[class*="st-key-ds_ctrl_"] { display: none !important; }
/* Category drop-downs (Home and trips) */
.cl-det { margin-bottom: 8px; }
.cl-det > summary { list-style: none; cursor: pointer; -webkit-tap-highlight-color: transparent; }
.cl-det > summary::-webkit-details-marker { display: none; }
.cl-sum { display: flex; align-items: center; gap: 6px; padding: 9px 12px; background: var(--bg-card); border: 1px solid var(--border-col);
    border-radius: 10px; font-size: 0.86rem; margin-bottom: 4px; transition: border-color 0.15s, background 0.15s; }
.cl-det > summary:active .cl-sum { background: var(--bg-elevated); }
.cl-det[open] > summary .cl-sum { border-color: var(--sel-border); }
.cl-chev { color: var(--text-sub) !important; font-size: 0.8rem; transition: transform 0.2s ease; display: inline-block; }
.cl-det[open] .cl-chev { transform: rotate(90deg); }
.cl-name { font-weight: 650; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cl-n { color: var(--text-sub) !important; font-size: 0.76rem; }
.cl-tot { margin-inline-start: auto; font-weight: 750; white-space: nowrap; }
.cl-pct { color: var(--text-sub) !important; font-weight: 500; font-size: 0.74rem; }
.cl-list { padding: 4px 0 4px 0; }
.cl-row { display: flex; align-items: center; gap: 8px; padding: 8px 10px; margin: 0 0 4px 14px; border-radius: 9px; background: var(--bg-card);
    border: 1px solid var(--border-col); font-size: 0.8rem; cursor: pointer; -webkit-tap-highlight-color: transparent; transition: background 0.12s; }
.cl-row:active, .cl-row.ft-pressed { background: var(--sel-bg); border-color: var(--sel-border); }
.cl-desc { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; unicode-bidi: plaintext; text-align: start; }
.cl-date { color: var(--text-sub) !important; font-size: 0.72rem; white-space: nowrap; }
.cl-amt { font-weight: 750; white-space: nowrap; }
.cl-more .cl-desc { color: var(--sel-border) !important; font-weight: 650; }
/* The hidden text box the helper script uses to send a tap to the server (the bridge) */
.st-key-_ft_bridge { position: absolute !important; width: 1px !important; height: 1px !important; overflow: hidden !important;
    opacity: 0 !important; pointer-events: none !important; margin: 0 !important; padding: 0 !important; }
div[data-testid="stElementContainer"]:has(> .st-key-_ft_bridge), div[data-testid="stElementContainer"].st-key-_ft_bridge { position: absolute !important; height: 0 !important; margin: 0 !important; overflow: hidden !important; }
/* An open goal card continues below into a bottom bar with priority / edit / delete */
.goal-card.goal-open { border-bottom-left-radius: 0; border-bottom-right-radius: 0; margin-bottom: 0; }
BLK(goal-open-wrap) { margin-bottom: 0 !important; }
.stApp div[class*="st-key-goal_ctrl_"] {
    margin-top: 0 !important; margin-bottom: -6px !important;
    background: var(--bg-card); border: 1px solid var(--border-col); border-top: 1px dashed var(--border-col);
    border-left-width: 4px; border-radius: 0 0 14px 14px; padding: 8px 10px 9px 12px; box-sizing: border-box;
}
.stApp div[class*="st-key-goal_ctrl_"] button p { font-size: 0.8rem !important; white-space: nowrap; }

.prio-dot { display: inline-block; width: 7px; height: 7px; border-radius: 50%; margin-right: 4px; vertical-align: 1px; }
/* Goals "i" popup: a normal-size card with amber numbers outside it, joined by leader lines */
.gi-n {
    display: inline-flex; align-items: center; justify-content: center; width: 18px; height: 18px;
    border-radius: 50%; background: #fbbf24; color: #111111 !important; font-size: 0.66rem; font-weight: 800;
    line-height: 1; box-sizing: border-box; font-family: system-ui, -apple-system, "Segoe UI", sans-serif;
}
.gi-n.gi-plain { background: transparent; color: var(--menu-text) !important; font-size: 1rem; }
.gi-fig { container-type: inline-size; container-name: gifig; width: calc(100% + 40px); margin: 0 -20px; overflow: hidden; }
.gi-stage { width: 406px; padding: 4px 28px 30px 28px; box-sizing: border-box; margin: 0 auto; }
@container gifig (max-width: 404.0px) { .gi-stage { zoom: 0.95; } }
@container gifig (max-width: 383.7px) { .gi-stage { zoom: 0.90; } }
@container gifig (max-width: 363.4px) { .gi-stage { zoom: 0.85; } }
@container gifig (max-width: 343.1px) { .gi-stage { zoom: 0.80; } }
@container gifig (max-width: 322.8px) { .gi-stage { zoom: 0.75; } }
@container gifig (max-width: 302.5px) { .gi-stage { zoom: 0.70; } }
@container gifig (max-width: 282.2px) { .gi-stage { zoom: 0.65; } }
@container gifig (max-width: 261.9px) { .gi-stage { zoom: 0.60; } }
.gi-stage .goal-card { margin: 0 !important; }
.gi-stage [data-gi] { position: relative; }
.gi-stage [data-gi]::after {
    content: attr(data-gi); position: absolute; top: 50%; width: 18px; height: 18px; margin-top: -9px; border-radius: 50%;
    background: #fbbf24; color: #111111; font: 800 11px/18px system-ui, -apple-system, "Segoe UI", sans-serif; text-align: center;
    letter-spacing: 0; text-transform: none; z-index: 3; box-shadow: 0 0 0 2px var(--bg-menu);
}
.gi-stage [data-gi]::before { content: ""; position: absolute; top: 50%; height: 0; border-top: 1.5px solid #fbbf24; z-index: 2; }
.gi-stage [data-gs="l"]::before { right: 100%; margin-right: 2px; width: calc(16px + 14px - 11px); }
.gi-stage [data-gs="l"]::after { right: calc(100% + 16px + 14px - 9px); }
.gi-stage [data-gs="r"]::before { left: 100%; margin-left: 2px; width: calc(13px + 14px - 11px); }
.gi-stage [data-gs="r"]::after { left: calc(100% + 13px + 14px - 9px); }
.gi-stage [data-gs="b"]::before { top: 100%; left: 50%; height: calc(11px + 14px - 9px); width: 0; border-top: 0; border-left: 1.5px solid #fbbf24; }
.gi-stage [data-gs="b"]::after { top: calc(100% + 11px + 14px - 9px); left: 50%; margin: 0 0 0 -9px; }
.goal-pie { position: relative; }
.gi-list { display: flex; flex-direction: column; gap: 7px; margin: 2px 0 10px 0; font-size: 0.78rem; line-height: 1.35; }
.gi-row { display: flex; gap: 8px; align-items: flex-start; }
.gi-row .gi-n { flex-shrink: 0; margin-top: 1px; }
/* Info bubbles and pop-overs never wider than the screen (the script also nudges them back inside) */
div[data-baseweb="tooltip"], div[data-baseweb="popover"], .react-aria-Popover, [role="tooltip"] { max-width: calc(100vw - 16px) !important; }
[data-testid="stTooltipContent"], div[data-baseweb="tooltip"] > div, [role="tooltip"] > div {
    max-width: min(320px, calc(100vw - 24px)) !important; white-space: normal !important; overflow-wrap: anywhere; box-sizing: border-box;
}
[data-testid="stTooltipContent"] { border: 1px solid var(--border-col) !important; border-radius: 10px !important; box-shadow: 0 6px 18px rgba(0,0,0,0.18) !important; }
/* Back-to-top arrow: shows once the OKwallet title has scrolled away */
#ft-top-btn {
    position: fixed; top: calc(var(--safe-t, 0px) + 10px); left: 50%; z-index: 990;
    width: 42px; height: 42px; border-radius: 50%; border: 1px solid var(--border-col);
    background: var(--bg-card); color: var(--text-main); box-shadow: 0 4px 14px rgba(0,0,0,0.18);
    display: flex; align-items: center; justify-content: center; cursor: pointer; padding: 0;
    opacity: 0; pointer-events: none; transform: translate(-50%, -8px) scale(0.9);
    transition: opacity 0.2s ease, transform 0.2s ease; -webkit-tap-highlight-color: transparent;
}
#ft-top-btn.show { opacity: 0.94; pointer-events: auto; transform: translate(-50%, 0) scale(1); }
#ft-top-btn svg { width: 20px; height: 20px; }
/* Import result */
.imp-banner { border-radius: 14px; padding: 12px 14px; margin: 6px 0 10px 0; border: 1px solid; }
.imp-banner.ok { background: rgba(16,185,129,0.12); border-color: rgba(16,185,129,0.45); }
.imp-banner.warn { background: rgba(245,158,11,0.12); border-color: rgba(245,158,11,0.45); }
.imp-banner.bad { background: rgba(239,68,68,0.12); border-color: rgba(239,68,68,0.45); }
.imp-head { display: flex; align-items: center; gap: 8px; font-weight: 700; font-size: 0.9rem; }
.imp-ico { display: inline-flex; align-items: center; justify-content: center; width: 22px; height: 22px; border-radius: 50%;
    font-size: 0.75rem; font-weight: 800; color: #fff !important; background: #10b981; flex-shrink: 0; }
.imp-banner.warn .imp-ico { background: #f59e0b; }
.imp-banner.bad .imp-ico, .imp-file.bad .imp-ico { background: #ef4444; }
.imp-nums { display: flex; flex-wrap: wrap; gap: 8px 18px; margin-top: 8px; }
.imp-num { display: flex; align-items: baseline; gap: 6px; }
.imp-num b { font-size: 1.55rem; font-weight: 800; line-height: 1.1; }
.imp-num span { font-size: 0.78rem; color: var(--text-sub) !important; }
.imp-num.dim b { font-size: 1.1rem; color: var(--text-sub) !important; }
.imp-split { font-size: 0.75rem; color: var(--text-sub) !important; margin-top: 2px; }
.imp-file { display: flex; gap: 10px; align-items: flex-start; padding: 9px 11px; margin-bottom: 6px; border-radius: 12px;
    background: var(--bg-card); border: 1px solid var(--border-col); }
.imp-file .imp-ico { margin-top: 1px; }
.imp-body { min-width: 0; flex: 1; }
.imp-name { font-size: 0.82rem; font-weight: 700; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.imp-meta { font-size: 0.72rem; color: var(--text-sub) !important; margin-top: 1px; }
.imp-chips { display: flex; flex-wrap: wrap; gap: 5px; margin-top: 5px; }
.imp-chip { font-size: 0.7rem; padding: 2px 8px; border-radius: 999px; background: var(--bg-elevated); color: var(--text-sub) !important; }
.imp-chip.add { background: rgba(16,185,129,0.15); color: #059669 !important; font-weight: 700; }
.imp-chip.bad { background: rgba(239,68,68,0.14); color: #dc2626 !important; white-space: normal; }
/* Pop-ups paint every span in the menu text colour: these keep their own colours */
div[data-testid="stDialog"] [role="dialog"] span.imp-ico { color: #fff !important; }
div[data-testid="stDialog"] [role="dialog"] .imp-num span, div[data-testid="stDialog"] [role="dialog"] span.imp-chip,
div[data-testid="stDialog"] [role="dialog"] span.cat-n { color: var(--text-sub) !important; }
div[data-testid="stDialog"] [role="dialog"] span.imp-chip.add { color: #10b981 !important; }
div[data-testid="stDialog"] [role="dialog"] span.imp-chip.bad { color: #ef4444 !important; }
/* Categories window */
.cat-row { display: flex; align-items: center; gap: 6px; font-size: 0.85rem; min-width: 0; }
.cat-row b { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-weight: 600; }
.cat-dot { width: 8px; height: 8px; border-radius: 50%; flex-shrink: 0; }
.cat-n { margin-left: auto; font-size: 0.72rem; color: var(--text-sub) !important; white-space: nowrap; padding-left: 6px; }
.cat-sub { font-size: 0.74rem; color: var(--text-sub) !important; margin: 4px 0 2px 0; }
.cat-flash { font-size: 0.8rem; padding: 7px 10px; border-radius: 10px; background: rgba(16,185,129,0.14); border: 1px solid rgba(16,185,129,0.4); }
/* Numbers stay black on amber in dark mode too (beats the dialog-wide light text colour) */
div[data-testid="stDialog"] [role="dialog"] span.gi-n:not(.gi-plain), .stApp span.gi-n:not(.gi-plain) { color: #111111 !important; }
/* Section title with a small round "i" button right after it */
BLK(title-row) { flex-direction: row !important; align-items: center !important; gap: 8px !important; }
BLK(title-row) > div[data-testid="stElementContainer"] { width: auto !important; flex: 0 0 auto !important; }
BLK(title-row) h5 { padding: 0.35rem 0 !important; margin: 0 !important; }
BLK(title-row) div[data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }
.stApp .st-key-goals_info_btn.st-key-goals_info_btn .stButton button:not([kind="primary"]) {
    width: 1.35rem !important; min-width: 1.35rem !important; height: 1.35rem !important; min-height: 1.35rem !important;
    padding: 0 !important; border-radius: 50% !important; border: 1.5px solid var(--text-sub) !important; background: transparent !important;
}
.stApp .st-key-goals_info_btn.st-key-goals_info_btn .stButton button:not([kind="primary"]) p { font-family: Georgia, "Times New Roman", serif !important; font-style: italic; font-weight: 700 !important; font-size: 0.78rem !important; color: var(--text-sub) !important; line-height: 1 !important; }

/* ---------- Instant feedback ---------- */
.stApp .stButton button, div[data-testid="stDialog"] .stButton button { transition: transform 0.08s ease, filter 0.08s ease, background 0.15s, border-color 0.15s; }
.stApp .stButton button:active, div[data-testid="stDialog"] .stButton button:active,
.stApp .stButton button.ft-pressed, div[data-testid="stDialog"] .stButton button.ft-pressed { transform: scale(0.96); filter: brightness(0.93); }
.ft-card { transition: transform 0.1s ease, filter 0.1s ease; }
.ft-card.ft-pressed { transform: scale(0.985); filter: brightness(0.97); }
#ft-busy { position: fixed; top: 0; left: 0; right: 0; height: 3px; z-index: 1000000; pointer-events: none; opacity: 0; transition: opacity 0.2s; overflow: hidden; }
#ft-busy.on { opacity: 1; }
#ft-busy::before { content: ""; position: absolute; top: 0; bottom: 0; width: 35%; border-radius: 3px; background: var(--sel-border, #3b82f6); animation: ftBusy 0.9s cubic-bezier(0.4, 0, 0.2, 1) infinite; }
@keyframes ftBusy { from { left: -35%; } to { left: 100%; } }
.ft-busy-area { opacity: 0.6; transition: opacity 0.2s 0.1s; }
#ft-skel { position: fixed; z-index: 50; display: none; pointer-events: none; }
#ft-skel.on { display: block; animation: ft-page-in 0.15s ease-out; }
#ft-skel .sk { border-radius: 14px; margin-bottom: 12px; background: linear-gradient(90deg, var(--bg-elevated) 25%, var(--bg-card) 50%, var(--bg-elevated) 75%);
    background-size: 200% 100%; animation: ftShimmer 1.1s linear infinite; }
#ft-skel .sk-hero { height: 150px; }
#ft-skel .sk-row { height: 58px; }
#ft-skel .sk-row.short { width: 60%; }
@keyframes ftShimmer { from { background-position: 200% 0; } to { background-position: -200% 0; } }
@media (prefers-reduced-motion: reduce) { #ft-busy::before, #ft-skel .sk { animation: none !important; } }

/* ---------- Tab switch: hide the previous tab while the new one draws ---------- */
.stApp[data-ft-nav] [data-stale="true"] { display: none !important; }
.stApp[data-ft-nav] div[class*="st-key-page_"] { animation: ft-page-in 0.18s ease-out; }
@keyframes ft-page-in { from { opacity: 0.35; } to { opacity: 1; } }

/* ---------- This month prediction ---------- */
.pm-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }
.pm-cell { background: var(--bg-elevated); border-radius: 10px; padding: 7px 8px; min-width: 0; }
.pm-lbl { font-size: 0.64rem; color: var(--text-sub) !important; text-transform: uppercase; letter-spacing: 0.03em; }
.pm-val { font-size: 1.02rem; font-weight: 750; margin-top: 1px; overflow-wrap: break-word; line-height: 1.2; }
.pm-cell, .pm-lbl, .pm-sub { overflow-wrap: break-word; }
.pm-sub { font-size: 0.64rem; color: var(--text-sub) !important; line-height: 1.3; }
.pm-note { font-size: 0.68rem; color: var(--text-sub) !important; line-height: 1.45; margin-top: 7px; }
.pm-dim { color: var(--text-sub) !important; font-weight: 500; }
.pm-cat { margin-bottom: 8px; }
.pm-cat-d { display: flex; flex-wrap: wrap; gap: 2px 10px; margin-top: 2px; }
.pm-d { font-size: 0.64rem; font-weight: 700; white-space: nowrap; }
.pm-d.good { color: #10b981 !important; }
.pm-d.bad { color: #ef4444 !important; }
.pm-d.same { color: var(--text-sub) !important; }
.cert.done { background: var(--bg-elevated); color: var(--text-sub) !important; }
.pm-nav { text-align: center; line-height: 1.2; }
.pm-nav b { display: block; font-size: 0.92rem; }
.pm-nav span { font-size: 0.66rem; color: var(--text-sub) !important; }
.stApp .st-key-pm_prev_btn button, .stApp .st-key-pm_next_btn button,
.stApp .st-key-trip_prev_btn button, .stApp .st-key-trip_next_btn button { min-height: 2rem !important; padding: 0 !important; }
.stApp .st-key-pm_prev_btn button p, .stApp .st-key-pm_next_btn button p,
.stApp .st-key-trip_prev_btn button p, .stApp .st-key-trip_next_btn button p { font-size: 1.15rem !important; line-height: 1 !important; }
.stApp .st-key-pm_prev_btn button:disabled, .stApp .st-key-pm_next_btn button:disabled { opacity: 0.35 !important; }
.pm-cat .row-head { font-size: 0.78rem; margin-bottom: 3px; }
.cert, .pm-cert { font-size: 0.62rem !important; font-weight: 700; padding: 2px 7px; border-radius: 999px; display: inline-block; }
.pm-cert { margin-top: 3px; }
.cert.high, .pm-cert.high { background: rgba(16, 185, 129, 0.16); color: #059669 !important; }
.cert.med, .pm-cert.med { background: rgba(245, 158, 11, 0.18); color: #b45309 !important; }
.cert.low, .pm-cert.low { background: rgba(239, 68, 68, 0.15); color: #dc2626 !important; }

/* ---------- Data sources ---------- */
.ds-card { margin-bottom: 2px; }
.ds-hint { margin-top: 6px; font-size: 0.74rem; font-weight: 600; color: var(--sel-border) !important; }
.ds-card.ds-open { border-bottom-left-radius: 0; border-bottom-right-radius: 0; border-bottom-color: transparent; margin-bottom: 0; }
div[data-testid="stNumberInput"] button[data-testid^="stNumberInputStep"] { background-color: var(--bg-elevated) !important; color: var(--text-main) !important; }
BLK(ds-open-wrap) { margin-bottom: 0 !important; }
div[class*="st-key-ds_ctrl_"] {
    margin-top: -0.32rem !important; margin-bottom: 6px !important;
    background: var(--bg-card); border: 1px solid var(--border-col); border-top: 1px dashed var(--border-col);
    border-radius: 0 0 14px 14px; padding: 8px 10px 10px 10px; box-sizing: border-box;
}
/* Pop-ups sit outside .stApp on newer Streamlit: tap cards there need their invisible overlay button too */
div[data-testid="stDialog"] BLK(tap-card) .stButton,
div[data-testid="stDialog"] BLK(tap-card) .stButton > div,
div[data-testid="stDialog"] BLK(tap-card) .stButton button {
    width: 100% !important; height: 100% !important; min-height: 100% !important;
    opacity: 0 !important; cursor: pointer !important; margin: 0 !important; padding: 0 !important;
}
div[data-testid="stDialog"] BLK(tap-card) { margin-bottom: 6px !important; }

/* ---------- Opening animations: what opens drops down, rows cascade in ---------- */
@keyframes ftDrop {
    from { opacity: 0; transform: translateY(-6px); clip-path: inset(0 0 100% 0 round 12px); }
    to { opacity: 1; transform: none; clip-path: inset(0 0 0 0 round 0); }
}
@keyframes ftRow { from { opacity: 0; transform: translateY(-7px); } to { opacity: 1; transform: none; } }
[data-testid="stExpanderDetails"],
div[class*="st-key-goal_ctrl_"], div[class*="st-key-ds_ctrl_"],
.goal-tips, .rec-tx-list, .cl-list {
    animation: ftDrop 0.26s cubic-bezier(0.2, 0.8, 0.2, 1) both;
    transform-origin: top center;
}
[data-testid="stExpanderDetails"] > div > div[data-testid="stVerticalBlock"] > div,
.pm-cats > .pm-cat, .rec-tx-list > .rec-tx, .goal-tips li, .cl-list > .cl-row,
div[class*="st-key-trip_jump_"] {
    animation: ftRow 0.28s cubic-bezier(0.2, 0.8, 0.2, 1) both;
}
.pm-cats > .pm-cat:nth-child(2), .rec-tx-list > .rec-tx:nth-child(2), .goal-tips li:nth-child(2) { animation-delay: 0.03s; }
.pm-cats > .pm-cat:nth-child(3), .rec-tx-list > .rec-tx:nth-child(3), .goal-tips li:nth-child(3) { animation-delay: 0.06s; }
.pm-cats > .pm-cat:nth-child(4), .rec-tx-list > .rec-tx:nth-child(4), .goal-tips li:nth-child(4) { animation-delay: 0.09s; }
.pm-cats > .pm-cat:nth-child(5), .rec-tx-list > .rec-tx:nth-child(5), .goal-tips li:nth-child(5) { animation-delay: 0.12s; }
.pm-cats > .pm-cat:nth-child(6), .rec-tx-list > .rec-tx:nth-child(6) { animation-delay: 0.15s; }
.pm-cats > .pm-cat:nth-child(7), .rec-tx-list > .rec-tx:nth-child(7) { animation-delay: 0.18s; }
.pm-cats > .pm-cat:nth-child(8), .rec-tx-list > .rec-tx:nth-child(8) { animation-delay: 0.21s; }
.pm-cats > .pm-cat:nth-child(n+9), .rec-tx-list > .rec-tx:nth-child(n+9) { animation-delay: 0.24s; }
/* Swipe carousel: the neighbouring cards sit just outside the zone on both sides and move in with it */
div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .ft-swipe-zone) { position: relative; will-change: transform; }
*:has(> div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .ft-swipe-zone)) { overflow-x: clip; }
div[data-testid="stElementContainer"]:has(> div[data-testid="stMarkdown"] .ft-peeks) {
    position: absolute !important; top: 0; left: 0; right: 0; height: 0 !important; min-height: 0 !important;
    margin: 0 !important; padding: 0 !important; overflow: visible !important; pointer-events: none;
}
div[data-testid="stElementContainer"]:has(> div[data-testid="stMarkdown"] .ft-peeks) * { pointer-events: none; }
.ft-peek { position: absolute; top: 0; width: 100%; }
.ft-peek-prev { right: calc(100% + 16px); }
.ft-peek-next { left: calc(100% + 16px); }
.ft-peek-nav { min-height: var(--ft-nav-h, 2.3rem); display: flex; flex-direction: column; justify-content: center; margin-bottom: var(--ft-gap, 0.6rem); }
.ft-peek-exp {
    margin-top: var(--ft-gap, 0.6rem); height: var(--ft-exp-h, 2.6rem); display: flex; align-items: center; gap: 10px;
    padding: 0 14px; box-sizing: border-box; background: var(--bg-card); border: 1px solid var(--border-col); border-radius: 12px;
    font-size: 0.875rem; color: var(--text-main) !important;
}
.ft-peek-chev { font-size: 1.1rem; line-height: 1; color: var(--text-sub) !important; }
/* Month cards share one height (the tallest seen), so what is below them doesn't jump */
.pm-card { min-height: var(--ft-pm-h, 0px); box-sizing: border-box; display: flex; flex-direction: column; }
.pm-det { margin-top: auto; padding-top: 8px; }
.pm-det > summary { list-style: none; cursor: pointer; -webkit-tap-highlight-color: transparent; display: flex; align-items: center; gap: 8px;
    font-size: 0.8rem; font-weight: 650; padding: 8px 2px 2px 2px; border-top: 1px solid var(--border-col); }
.pm-det > summary::-webkit-details-marker { display: none; }
.pm-det-chev { font-size: 1.05rem; line-height: 1; color: var(--text-sub) !important; transition: transform 0.2s ease; display: inline-block; }
.pm-det[open] .pm-det-chev { transform: rotate(90deg); }
.pm-det > .pm-cats { padding-top: 8px; }
@media (prefers-reduced-motion: reduce) {
    [data-testid="stExpanderDetails"], div[class*="st-key-goal_ctrl_"], div[class*="st-key-ds_ctrl_"], .goal-tips, .rec-tx-list,
    .pm-cats > .pm-cat, .rec-tx-list > .rec-tx, .goal-tips li, div[class*="st-key-trip_jump_"] { animation: none !important; }
}
.ds-line { font-size: 0.74rem; color: var(--text-sub) !important; line-height: 1.45; }
.ds-kind { font-size: 0.66rem !important; font-weight: 700; padding: 2px 8px; border-radius: 999px; background: var(--bg-elevated); color: var(--text-sub) !important; }
.ds-kind.card { background: rgba(37, 99, 235, 0.14); color: var(--sel-border) !important; }

/* ---------- Budget history ---------- */
.bh-line { display: flex; justify-content: space-between; align-items: center; gap: 8px; font-size: 0.78rem; padding: 3px 0; border-top: 1px dashed var(--border-col); }
.bh-line > span:first-child { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.stApp .bh-over { color: #ef4444 !important; font-weight: 700; }
.stApp .bh-mark { display: inline-block; width: 14px; font-weight: 800; margin-right: 4px; }
.stApp .bh-mark.ok { color: #10b981 !important; }
.stApp .bh-mark.bad { color: #ef4444 !important; }

/* ---------- Recurring ---------- */
.rec-card { display: flex; align-items: center; gap: 10px; }
.rec-main { flex: 1; min-width: 0; }
.rec-name { font-size: 0.86rem; font-weight: 700; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; unicode-bidi: plaintext; text-align: left; }
.rec-right { flex-shrink: 0; text-align: right; }
.rec-amt { font-size: 0.90rem; font-weight: 800; }
.rec-chev { flex-shrink: 0; color: var(--text-sub) !important; font-size: 0.8rem; }
/* An open bill and its charges form one card: the list drops out of the bill's own box */
.rec-tx-list { margin: 0; padding: 4px 12px 6px 12px; border-top: 1px dashed var(--border-col) !important;
    border-top-left-radius: 0 !important; border-top-right-radius: 0 !important; }
.rec-det { margin-bottom: 6px; }
.rec-det > summary { list-style: none; cursor: pointer; -webkit-tap-highlight-color: transparent; }
.rec-det > summary::-webkit-details-marker { display: none; }
.rec-det > summary .rec-card { margin-bottom: 0; transition: border-color 0.15s, background 0.15s, border-radius 0.2s ease; }
.rec-det > summary:hover .rec-card, .rec-det[open] > summary .rec-card { border-color: var(--sel-border); }
.rec-det[open]:not(.ft-closing) > summary .rec-card { border-bottom-left-radius: 0; border-bottom-right-radius: 0; border-bottom-color: transparent; }
.rec-det[open] > .rec-tx-list { border-right-color: var(--sel-border); border-bottom-color: var(--sel-border); }
.rec-chev { transition: transform 0.2s ease; }
.rec-det[open] .rec-chev { transform: rotate(90deg); }
.rec-tx { display: flex; align-items: center; gap: 8px; font-size: 0.76rem; padding: 4px 0; border-top: 1px dashed var(--border-col); }
.rec-tx:first-child { border-top: none; }
.rec-tx-date { flex-shrink: 0; width: 58px; color: var(--text-sub) !important; }
.rec-tx-desc { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; unicode-bidi: plaintext; text-align: left; }
.rec-tx-amt { flex-shrink: 0; font-weight: 700; }
.rec-tx-total { font-weight: 800; border-top: 1px solid var(--border-col) !important; }
"""


_BASE_CSS_FULL = re.sub(r"BLK\(([\w-]+)\)", lambda m: _blk(m.group(1)), _BASE_CSS)
_BASE_CSS_ID = hashlib.md5(_BASE_CSS_FULL.encode("utf-8")).hexdigest()[:10]


_RTL_CSS = r"""
/* ---------- Hebrew: right-to-left ---------- */
.stApp, div[data-testid="stDialog"] [role="dialog"], div[data-baseweb="popover"], div[data-baseweb="tooltip"], [role="tooltip"] { direction: rtl; }
.stApp div[data-testid="stMarkdownContainer"], div[data-testid="stDialog"] div[data-testid="stMarkdownContainer"] { text-align: right; }
.js-plotly-plot, .stPlotlyChart, [data-testid="stNumberInputContainer"] input, [data-testid="stDateInput"] input,
input[type="number"], input[inputmode="decimal"], input[inputmode="numeric"] { direction: ltr; }
[data-testid="stNumberInputContainer"] input { text-align: right; }
input, textarea { unicode-bidi: plaintext; }
.app-title-hdr .name { direction: ltr; }
.rec-name, .rec-tx-desc { text-align: right; }
.drawer-title { padding-left: 0; padding-right: 6px; }
.drawer-section { margin: 4px 4px 0 0; }
/* The title row and the side menu stay where they are in English: OKwallet on the left, the menu on the right */
.stApp div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) { direction: ltr; }
.stApp div[data-testid="stHorizontalBlock"]:has(.app-title-hdr) div[data-testid="stMarkdownContainer"] { text-align: left; }
.app-title-hdr .tab { unicode-bidi: isolate; direction: ltr; }
.ft-peek-prev { right: auto; left: calc(100% + 16px); }
.ft-peek-next { left: auto; right: calc(100% + 16px); }
.goal-card { border-left-width: 1px !important; border-right-width: 4px !important; }
.stApp div[class*="st-key-goal_ctrl_"] { border-left-width: 1px; border-right-width: 4px; }
.stApp BLK(drawer-nav) .stButton button { border-left: none !important; border-right: 3px solid transparent !important; }
.stApp BLK(drawer-nav) .stButton button[kind="primary"],
.stApp BLK(drawer-nav) .stButton button[data-testid="stBaseButton-primary"] { border-right-color: var(--sel-border) !important; }
.trip-card { border-left: 1px solid var(--border-col) !important; border-right: 4px solid #06b6d4 !important; }
.prio-dot { margin-right: 0; margin-left: 4px; }
[data-testid="stSlider"] [data-baseweb="slider"] { direction: ltr; }
[data-testid="stDateInputField"] { direction: ltr; }
/* Mirrors of the left/right-specific rules in the main style sheet */
.stApp BLK(drawer-nav) .stButton button, div BLK(drawer-nav) .stButton button { text-align: right !important; }
.drawer-title { text-align: right; }
.wn-new { margin-left: 0; margin-right: auto; }
.tx-desc { text-align: right; }
.rec-right { text-align: left; }
.rec-det[open] > .rec-tx-list { border-right-color: var(--border-col); border-left-color: var(--sel-border); }
.cat-n { margin-left: 0; margin-right: auto; padding-left: 0; padding-right: 6px; }
.stApp .bh-mark { margin-right: 0; margin-left: 4px; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:not(:first-child):not(:last-child) .stButton button { text-align: right !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:last-child .stButton button { text-align: left !important; }
.stApp div[data-testid="stHorizontalBlock"]:has(.act-sort-hdr) > div[data-testid="stColumn"]:first-child .stButton button { margin-left: 0 !important; margin-right: 4px !important; }
.trip-card { padding: 12px 10px 12px 13px; }
.pm-det-chev { transform: scaleX(-1); }
.pm-det[open] .pm-det-chev { transform: rotate(90deg); }
.rec-det[open] .rec-chev { transform: rotate(-90deg); }
.cl-chev { transform: scaleX(-1); }
.cl-det[open] .cl-chev { transform: rotate(90deg); }
.cl-row { margin: 0 14px 4px 0; }
.gi-stage { padding-left: 20px; padding-right: 36px; }
.gi-stage [data-gs="l"]::before { right: auto; margin-right: 0; left: 100%; margin-left: 2px; }
.gi-stage [data-gs="l"]::after { right: auto; left: calc(100% + 16px + 14px - 9px); }
.gi-stage [data-gs="r"]::before { left: auto; margin-left: 0; right: 100%; margin-right: 2px; }
.gi-stage [data-gs="r"]::after { left: auto; right: calc(100% + 13px + 14px - 9px); }
"""
_RTL_CSS_FULL = re.sub(r"BLK\(([\w-]+)\)", lambda m: _blk(m.group(1)), _RTL_CSS)


def inject_theme_css(dark_mode: bool):
    """The big style sheet goes to the phone once per visit (the helper script keeps a copy in the page);
    later taps only send the light / dark colours (and the right-to-left rules in Hebrew)."""
    t = THEMES["dark" if dark_mode else "light"]
    root_vars = "".join(f"--{k.replace('_', '-')}: {v};" for k, v in t.items())
    rtl = _RTL_CSS_FULL if is_he() else ""
    if st.session_state.get("_css_sent") == _BASE_CSS_ID:
        st.markdown(f"<style>:root, .stApp {{{root_vars}}}{rtl}</style>", unsafe_allow_html=True)
    else:
        st.markdown(f"<style>:root, .stApp {{{root_vars}}}{_BASE_CSS_FULL}{rtl}</style>", unsafe_allow_html=True)


# Helper code is installed ONCE into the main page (not the iframe), so its listeners survive the
# iframe being replaced on every Streamlit rerun. Each rerun only updates the theme and re-runs the hooks.
_UX_CORE_VERSION = "49.0-3"
_UX_CORE_JS = r"""
(function() {
    const win = window;
    const doc = document;
    win.__ftCoreVersion = '__CORE_VER__';
    win.__ftStickyRaf = null;

    // 1. Never open the mobile keyboard on dropdowns
    function lockSelectInput(inp) {
        if (!inp) return;
        if (!inp.readOnly) inp.readOnly = true;
        if (inp.getAttribute('inputmode') !== 'none') inp.setAttribute('inputmode', 'none');
        if (inp.getAttribute('autocomplete') !== 'off') inp.setAttribute('autocomplete', 'off');
        inp.style.caretColor = 'transparent';
        inp.style.pointerEvents = 'none';
    }
    function lockSelects() {
        doc.querySelectorAll('div[data-baseweb="select"] input').forEach(lockSelectInput);
    }
    if (!win.__ftCoreKbBound) {
        win.__ftCoreKbBound = true;
        ['touchstart', 'pointerdown', 'mousedown'].forEach(function(evtName) {
            doc.addEventListener(evtName, function(e) {
                const sel = e.target && e.target.closest ? e.target.closest('div[data-baseweb="select"]') : null;
                if (sel) lockSelectInput(sel.querySelector('input'));
            }, true);
        });
        doc.addEventListener('focusin', function(e) {
            const t = e.target;
            if (t && t.tagName === 'INPUT' && t.closest && t.closest('div[data-baseweb="select"]')) {
                lockSelectInput(t);
                if (navigator.virtualKeyboard && navigator.virtualKeyboard.hide) {
                    try { navigator.virtualKeyboard.hide(); } catch (err) {}
                }
            }
        }, true);
    }

    // 2. Pin the Analytics chart to the top of the viewport once it scrolls out of view
    const PIN_PROPS = ['position', 'top', 'left', 'width', 'z-index', 'background', 'border-bottom',
                       'box-shadow', 'padding-top', 'padding-bottom', 'box-sizing'];
    function unpin(el) {
        el.dataset.anPinned = '0';
        PIN_PROPS.forEach(function(p) { el.style.removeProperty(p); });
        if (el.__ftHolder) el.__ftHolder.style.removeProperty('min-height');
    }
    function syncSticky() {
        const T = win.__ftTheme || {};
        const marker = doc.querySelector('.an-sticky-chart-marker');
        if (!marker) {
            doc.querySelectorAll('[data-an-pinned="1"]').forEach(unpin);
            return;
        }
        const wrap = marker.closest('div[data-testid="stVerticalBlock"]');
        if (!wrap || !wrap.parentElement) return;
        const holder = wrap.parentElement;
        wrap.__ftHolder = holder;
        const hr = holder.getBoundingClientRect();
        const pinned = wrap.dataset.anPinned === '1';
        if (hr.top <= 0) {
            const h = pinned
                ? (parseFloat(holder.style.minHeight) || wrap.getBoundingClientRect().height)
                : wrap.getBoundingClientRect().height;
            if (h > 40) {
                if (!pinned) {
                    holder.style.setProperty('min-height', h + 'px', 'important');
                    wrap.dataset.anPinned = '1';
                }
                wrap.style.setProperty('position', 'fixed', 'important');
                wrap.style.setProperty('top', '0px', 'important');
                wrap.style.setProperty('left', hr.left + 'px', 'important');
                wrap.style.setProperty('width', hr.width + 'px', 'important');
                wrap.style.setProperty('z-index', '999', 'important');
                wrap.style.setProperty('background', T.bg_main, 'important');
                wrap.style.setProperty('border-bottom', '1px solid ' + T.border_col, 'important');
                wrap.style.setProperty('box-shadow', '0 4px 14px rgba(0, 0, 0, 0.18)', 'important');
                wrap.style.setProperty('padding-top', '4px', 'important');
                wrap.style.setProperty('padding-bottom', '2px', 'important');
                wrap.style.setProperty('box-sizing', 'border-box', 'important');
            }
        } else if (pinned) {
            unpin(wrap);
        }
    }
    function bindScrollTargets() {
        const onScroll = function() {
            if (win.__ftStickyRaf) return;
            win.__ftStickyRaf = win.requestAnimationFrame(function() {
                win.__ftStickyRaf = null;
                if (win.__ftSyncSticky) win.__ftSyncSticky();
            });
        };
        if (!win.__ftCoreScrollBound) {
            win.__ftCoreScrollBound = true;
            win.addEventListener('scroll', onScroll, { passive: true });
            win.addEventListener('resize', onScroll, { passive: true });
            doc.addEventListener('scroll', onScroll, true);
            doc.addEventListener('touchmove', onScroll, { passive: true });
        }
        ['[data-testid="stMain"]', '[data-testid="stAppViewContainer"]', 'section.main'].forEach(function(sel) {
            const node = doc.querySelector(sel);
            if (node && node.dataset.ftCoreScrollBound !== '1') {
                node.dataset.ftCoreScrollBound = '1';
                node.addEventListener('scroll', onScroll, { passive: true });
            }
        });
    }

    // 3. Long-press a range slider -> reveal the full timeline on its linked chart(s)
    function revealGroup(grp, on) {
        doc.querySelectorAll('.range-chart-marker.grp-' + grp).forEach(function(mk) {
            const w = mk.closest('div[data-testid="stVerticalBlock"]');
            if (!w) return;
            if (on) w.classList.add('ft-reveal'); else w.classList.remove('ft-reveal');
        });
    }
    function bindRangeReveal() {
        doc.querySelectorAll('.range-slider-marker').forEach(function(mk) {
            const m = (mk.className.match(/grp-([\w-]+)/) || [])[1];
            if (!m) return;
            const blk = mk.closest('div[data-testid="stVerticalBlock"]');
            if (!blk || blk.dataset.ftCoreRevealBound === '1') return;
            blk.dataset.ftCoreRevealBound = '1';
            const start = function() {
                if (win.__ftRevealTimer) win.clearTimeout(win.__ftRevealTimer);
                win.__ftRevealTimer = win.setTimeout(function() { revealGroup(m, true); }, 380);
            };
            blk.addEventListener('pointerdown', start, true);
            blk.addEventListener('touchstart', start, { capture: true, passive: true });
            blk.addEventListener('contextmenu', function(e) { e.preventDefault(); }, true);
        });
        if (!win.__ftCoreRevealEndBound) {
            win.__ftCoreRevealEndBound = true;
            const end = function() {
                if (win.__ftRevealTimer) { win.clearTimeout(win.__ftRevealTimer); win.__ftRevealTimer = null; }
                doc.querySelectorAll('.ft-reveal').forEach(function(el) { el.classList.remove('ft-reveal'); });
            };
            ['pointerup', 'pointercancel', 'touchend', 'touchcancel', 'mouseup', 'blur'].forEach(function(ev) {
                win.addEventListener(ev, end, true);
            });
        }
    }

    // 0. Keep React Aria widgets (sliders, toggles) left-to-right even on phones set to Hebrew / Arabic
    function pinWidgetLocale() {
        try {
            const LK = Symbol.for('react-aria.i18n.locale');
            if (win[LK] !== 'en-US') {
                win[LK] = 'en-US';
                win.dispatchEvent(new win.Event('languagechange'));
            }
        } catch (err) {}
    }

    // Hebrew: the words Streamlit draws itself (file picker, dropdowns, date picker)
    const HE_UI = {
        'Drag and drop files here': 'גררו קבצים לכאן', 'Drag and drop file here': 'גררו קובץ לכאן',
        'Browse files': 'בחירת קבצים', 'Upload': 'העלאה', 'Choose an option': 'בחרו אפשרות',
        'Choose options': 'בחרו אפשרויות', 'No results': 'אין תוצאות', 'Clear all': 'ניקוי הכול',
        'Press Enter to apply': 'Enter להחלה', 'Press Enter to submit form': 'Enter לשליחה',
        'Su': 'א׳', 'Mo': 'ב׳', 'Tu': 'ג׳', 'We': 'ד׳', 'Th': 'ה׳', 'Fr': 'ו׳', 'Sa': 'ש׳'
    };
    const HE_DAYS = ['א׳', 'ב׳', 'ג׳', 'ד׳', 'ה׳', 'ו׳', 'ש׳'];
    const HE_MON = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];
    const EN_MON = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    function heWord(t) {
        if (HE_UI[t]) return HE_UI[t];
        let m = t.match(/^(?:Limit )?(\S+) per file(.*)$/);
        if (m) return 'עד ' + m[1] + ' לקובץ' + m[2];
        m = t.match(/^([A-Z][a-z]+)( \d{4})?$/);
        if (m && EN_MON.indexOf(m[1]) >= 0) return HE_MON[EN_MON.indexOf(m[1])] + (m[2] || '');
        return null;
    }
    function heBuiltins() {
        const a = doc.querySelector('.stApp');
        if (!a || win.getComputedStyle(a).direction !== 'rtl') return;
        doc.querySelectorAll('[data-testid="stFileUploader"], [data-baseweb="popover"], [data-baseweb="select"], [data-testid="InputInstructions"], [data-testid="stDateInputCalendar"]').forEach(function(root) {
            const w = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT);
            let n;
            while ((n = w.nextNode())) {
                const t = n.nodeValue.trim();
                if (!t || !/[A-Za-z]/.test(t)) continue;
                const h = heWord(t);
                if (h) n.nodeValue = n.nodeValue.replace(t, h);
            }
        });
        // Calendar weekday letters (S M T W T F S): by column, since S and T repeat
        doc.querySelectorAll('[data-testid="stDateInputCalendar"] thead tr').forEach(function(tr) {
            const ths = tr.querySelectorAll('th');
            if (ths.length !== 7) return;
            ths.forEach(function(th, i) {
                const w = doc.createTreeWalker(th, NodeFilter.SHOW_TEXT);
                let n;
                while ((n = w.nextNode())) {
                    if (/^[A-Za-z]{1,3}$/.test(n.nodeValue.trim())) n.nodeValue = HE_DAYS[i];
                }
            });
        });
    }

    // Streamlit may reuse the closed drawer's DOM node for another element: drop the swipe styles once it is gone
    function clearSwipeStyles() {
        const mk = doc.querySelector('.side-drawer-marker');
        const openDrawer = mk ? mk.closest('div[data-testid="stVerticalBlock"]') : null;
        doc.querySelectorAll('[data-ft-swipe="1"]').forEach(function(el) {
            if (el === openDrawer) return;
            el.style.removeProperty('transform');
            el.style.removeProperty('transition');
            delete el.dataset.ftSwipe;
        });
    }

    // 5. Tab switch: hide the previous tab's leftovers until the new tab has finished drawing
    function appRoot() { return doc.querySelector('.stApp'); }
    function currentTabLabel() {
        const t = doc.querySelector('.app-title-hdr .tab');
        return t ? t.textContent : '';
    }
    function watchTabSwitch() {
        const app = appRoot();
        if (!app) return;
        const lbl = currentTabLabel();
        if (win.__ftLastTab !== undefined && lbl && lbl !== win.__ftLastTab && app.getAttribute('data-test-script-state') !== 'notRunning') {
            app.setAttribute('data-ft-nav', '1');
        }
        if (lbl) win.__ftLastTab = lbl;
        if (!app.__ftNavObs) {
            app.__ftNavObs = new MutationObserver(function() {
                if (app.getAttribute('data-test-script-state') === 'notRunning') app.removeAttribute('data-ft-nav');
            });
            app.__ftNavObs.observe(app, { attributes: true, attributeFilter: ['data-test-script-state'] });
        }
    }
    if (!win.__ftNavClickBound) {
        win.__ftNavClickBound = true;
        doc.addEventListener('click', function(e) {
            const b = e.target && e.target.closest ? e.target.closest('[class*="st-key-nav_"] button') : null;
            const app = appRoot();
            if (b && app && b.getAttribute('kind') !== 'primary') app.setAttribute('data-ft-nav', '1');
        }, true);
    }

    // 5b. Instant feedback: every tap shows at once, before the server answers.
    //  - buttons and tap cards press in under the finger
    //  - a thin bar runs along the top while the server works, and the part being redrawn dims a little
    //  - a tab switch shows the new title, slides the menu away and draws an outline of a page straight away
    if (!win.__ftFeedbackBound) {
        win.__ftFeedbackBound = true;
        doc.addEventListener('touchstart', function() {}, { passive: true });   // lets :active work on iPhones
        const busy = function() {
            let el = doc.getElementById('ft-busy');
            if (!el) { el = doc.createElement('div'); el.id = 'ft-busy'; doc.body.appendChild(el); }
            return el;
        };
        let busyTimer = null, dimmed = null;
        const setBusy = function(on, now) {
            win.clearTimeout(busyTimer);
            if (on) {
                busyTimer = win.setTimeout(function() { busy().classList.add('on'); }, now ? 0 : 150);
            } else {
                busy().classList.remove('on');
                if (dimmed) { dimmed.classList.remove('ft-busy-area'); dimmed = null; }
            }
        };
        const watchRun = function() {
            const app = appRoot();
            if (!app || app.__ftBusyObs) return;
            app.__ftBusyObs = new MutationObserver(function() {
                setBusy(app.getAttribute('data-test-script-state') === 'running', false);
            });
            app.__ftBusyObs.observe(app, { attributes: true, attributeFilter: ['data-test-script-state'] });
        };
        win.__ftWatchRun = watchRun;
        win.__ftSetBusy = setBusy;
        let pressed = null;
        const unpress = function() {
            const el = pressed;
            pressed = null;
            if (el) win.setTimeout(function() { el.classList.remove('ft-pressed'); }, 90);
        };
        doc.addEventListener('pointerdown', function(e) {
            const t = e.target;
            if (!t || !t.closest) return;
            const b = t.closest('button');
            if (!b) return;
            // An invisible tap button over a card presses the card itself
            const blk = b.closest('div[data-testid="stVerticalBlock"]');
            const mk = blk ? blk.querySelector(':scope > div[data-testid="stElementContainer"] .tap-card') : null;
            let el = b;
            if (mk) {
                const id = mk.getAttribute('data-ftmk');
                el = (id && doc.querySelector('[data-ftcard="' + id + '"]')) || blk.querySelector('.ft-card') || b;
            }
            unpress();
            pressed = el;
            el.classList.add('ft-pressed');
        }, true);
        ['pointerup', 'pointercancel', 'pointerleave'].forEach(function(n) { doc.addEventListener(n, unpress, true); });
        doc.addEventListener('scroll', unpress, true);
        // Taps that go to the server: the bar starts at once and the block that holds the control dims
        doc.addEventListener('click', function(e) {
            if (e.defaultPrevented) return;
            const t = e.target;
            const b = t && t.closest ? t.closest('.stButton button, [data-ftsend], [role="option"], [data-testid="stCheckbox"] label') : null;
            if (!b || (b.disabled)) return;
            win.setTimeout(function() {
                if (e.defaultPrevented) return;
                setBusy(true, true);
                const nav = b.closest('[class*="st-key-nav_"], [class*="st-key-menu_"], [class*="st-key-pm_"], [class*="st-key-trip_prev"], [class*="st-key-trip_next"], [class*="st-key-goal_tap_"], [class*="st-key-ds_tap_"]');
                if (nav || b.closest('[role="dialog"]')) return;
                const blk = b.closest('div[data-testid="stVerticalBlock"]');
                if (blk && blk !== dimmed && !blk.querySelector('.ft-swipe-zone')) {
                    if (dimmed) dimmed.classList.remove('ft-busy-area');
                    dimmed = blk;
                    blk.classList.add('ft-busy-area');
                }
            }, 0);
        }, false);
        // Tab switch: new title, menu slides away, a page outline until the new page has drawn
        doc.addEventListener('click', function(e) {
            const b = e.target && e.target.closest ? e.target.closest('[class*="st-key-nav_"] button') : null;
            if (!b || b.getAttribute('kind') === 'primary') return;
            const holder = b.closest('[class*="st-key-nav_"]');
            const kc = Array.prototype.find.call(holder.classList, function(c) { return c.indexOf('st-key-nav_') === 0; });
            const tabKey = kc ? kc.slice(11).toLowerCase() : '';
            const lbl = doc.querySelector('.app-title-hdr .tab');
            if (lbl) lbl.textContent = '· ' + (b.innerText || '').trim();
            const mk = doc.querySelector('.side-drawer-marker');
            const drawer = mk ? mk.closest('div[data-testid="stVerticalBlock"]') : null;
            if (drawer) {
                drawer.dataset.ftSwipe = '1';
                drawer.style.setProperty('transition', 'transform 0.2s ease-in', 'important');
                drawer.style.setProperty('transform', 'translateX(110%)', 'important');
            }
            const bd = doc.querySelector('.st-key-menu_backdrop_btn');
            if (bd) bd.style.setProperty('opacity', '0', 'important');
            showSkeleton(tabKey);
        }, true);
        const showSkeleton = function(tabKey) {
            let sk = doc.getElementById('ft-skel');
            if (!sk) {
                sk = doc.createElement('div');
                sk.id = 'ft-skel';
                sk.innerHTML = '<div class="sk sk-hero"></div><div class="sk sk-row"></div><div class="sk sk-row"></div><div class="sk sk-row"></div><div class="sk sk-row short"></div>';
                doc.body.appendChild(sk);
            }
            const hdr = doc.querySelector('.app-title-hdr');
            const hb = hdr ? hdr.closest('div[data-testid="stHorizontalBlock"]') : null;
            const r = hb ? hb.getBoundingClientRect() : null;
            const main = doc.querySelector('.stMain .block-container, [data-testid="stMainBlockContainer"]');
            const mr = main ? main.getBoundingClientRect() : null;
            sk.style.top = ((r ? r.bottom : 70) + 10) + 'px';
            if (mr) { sk.style.left = (mr.left + 16) + 'px'; sk.style.width = Math.max(0, mr.width - 32) + 'px'; }
            sk.classList.add('on');
            const t0 = Date.now();
            const check = function() {
                const app = appRoot();
                const pg = tabKey && doc.querySelector('.st-key-page_' + tabKey + ':not([data-stale="true"])');
                const ready = pg && pg.offsetHeight > 200;
                const idle = app && app.getAttribute('data-test-script-state') === 'notRunning' && Date.now() - t0 > 400;
                if (ready || idle || Date.now() - t0 > 8000) { sk.classList.remove('on'); return; }
                win.setTimeout(check, 50);
            };
            win.setTimeout(check, 50);
        };
    }
    if (win.__ftWatchRun) win.__ftWatchRun();

    // 6. Phones pause the page in the background. If the connection does not come back on its own, reload:
    // the URL keeps the tab and settings, so you land where you were.
    if (!win.__ftConnWatch && !win.__ftOfflineApp) {
        win.__ftConnWatch = true;
        let badSince = 0, checking = false;
        // Reload only when the server answers again; while it is down, Streamlit's own reconnect screen is better than a browser error
        function reloadWhenServerUp() {
            if (checking) return;
            checking = true;
            const base = win.location.pathname.replace(/\/+$/, '');
            win.fetch(base + '/_stcore/health', { cache: 'no-store' })
                .then(function(r) { if (r.ok) win.location.reload(); })
                .catch(function() {})
                .finally(function() { checking = false; });
        }
        win.setInterval(function() {
            const app = appRoot();
            if (!app || doc.visibilityState !== 'visible') { badSince = 0; return; }
            const cs = app.getAttribute('data-test-connection-state') || '';
            if (cs === 'DISCONNECTED_FOREVER') { reloadWhenServerUp(); return; }
            if (cs && cs !== 'CONNECTED' && cs !== 'INITIAL') {
                if (!badSince) badSince = Date.now();
                else if (Date.now() - badSince > 12000) reloadWhenServerUp();
            } else {
                badSince = 0;
            }
        }, 2000);
    }

    // Month swipe zone: peeks copy the real spacing, and every month card gets the height of the tallest one
    function syncPmZone() {
        const mk = doc.querySelector('.ft-swipe-zone[data-prev="pm_prev_btn"]');
        const blk = mk ? mk.closest('div[data-testid="stVerticalBlock"]') : null;
        if (!blk || win.__ftSlide) return;
        const cs = win.getComputedStyle(blk);
        blk.style.setProperty('--ft-gap', cs.rowGap && cs.rowGap !== 'normal' ? cs.rowGap : '1rem');
        const nav = blk.querySelector('.st-key-pm_prev_btn');
        const navRow = nav ? nav.closest('div[data-testid="stHorizontalBlock"]') : null;
        if (navRow && navRow.offsetHeight) blk.style.setProperty('--ft-nav-h', navRow.offsetHeight + 'px');
        const sumEl = blk.querySelector('[data-testid="stExpander"] summary');
        if (sumEl && sumEl.offsetHeight) blk.style.setProperty('--ft-exp-h', sumEl.closest('[data-testid="stExpander"]').querySelector('summary').offsetHeight + 2 + 'px');
        const w = Math.round(blk.offsetWidth);
        const keyW = 'ftPmH2_' + w;
        let maxH = parseFloat((win.sessionStorage && win.sessionStorage.getItem(keyW)) || '0');
        blk.querySelectorAll('.pm-card').forEach(function(c) {
            const prev = c.style.minHeight;
            c.style.minHeight = '0px';
            let h = c.offsetHeight;
            const det = c.querySelector('.pm-det[open]');
            if (det) { const sm = det.querySelector('summary'); h -= det.offsetHeight - (sm ? sm.offsetHeight : 0) - 8; }
            maxH = Math.max(maxH, h);
            c.style.minHeight = prev;
        });
        if (maxH > 0) {
            blk.style.setProperty('--ft-pm-h', maxH + 'px');
            try { win.sessionStorage.setItem(keyW, String(maxH)); } catch (e) {}
        }
    }

    function runAll() {
        syncPmZone();
        closeMarkedCards();
        if (win.__ftSlideCheck) win.__ftSlideCheck();
        watchTabSwitch();
        clearSwipeStyles();
        pinWidgetLocale();
        heBuiltins();
        lockSelects();
        bindScrollTargets();
        syncSticky();
        bindRangeReveal();
    }
    win.__ftSyncSticky = syncSticky;
    win.__ftRunAll = runAll;
    runAll();
    if (!win.__ftCoreObserver) {
        win.__ftCoreObserver = new MutationObserver(function() {
            if (win.__ftCoreObsTimer) return;
            win.__ftCoreObsTimer = win.setTimeout(function() {
                win.__ftCoreObsTimer = null;
                if (win.__ftRunAll) win.__ftRunAll();
            }, 120);
        });
        win.__ftCoreObserver.observe(doc.body, { childList: true, subtree: true });
    }

    const isRtl = function() { const a = doc.querySelector('.stApp'); return !!a && win.getComputedStyle(a).direction === 'rtl'; };
    win.__ftIsRtl = isRtl;
    // 4. Swipe left anywhere to open the side menu; swipe right to close it (the drawer follows the finger).
    // In Hebrew (right-to-left) the month / trip cards are mirrored (next is to the left); the menu stays on the right.
    if (!win.__ftSwipeBound2) {
        win.__ftSwipeBound2 = true;
        win.__ftSwipeBound = true;
        const SKIP = '[data-testid="stSlider"], [role="slider"], [data-testid="stPlotlyChart"], .js-plotly-plot, ' +
                     'input, textarea, [data-testid="stDialog"], [data-testid="stDataFrame"], [data-baseweb="select"], ' +
                     '[role="listbox"], [data-testid="stSelectbox"]';
        const sw = { ok: false, x: 0, y: 0, t: 0, drawer: null, zone: null, zoneEl: null };
        const ZONE_BLK = 'div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .ft-swipe-zone)';
        const zoneFor = function(t) {
            const blk = t && t.closest ? t.closest(ZONE_BLK) : null;
            if (blk) {
                const mk = blk.querySelector(':scope > div[data-testid="stElementContainer"] .ft-swipe-zone');
                if (mk) return { mk: mk, el: blk };
            }
            const pg = doc.querySelector('.ft-swipe-page');
            return pg ? { mk: pg, el: null } : null;
        };
        const drawerEl = function() {
            const mk = doc.querySelector('.side-drawer-marker');
            return mk ? mk.closest('div[data-testid="stVerticalBlock"]') : null;
        };
        const clickKey = function(k) {
            const b = doc.querySelector('.st-key-' + k + ' button');
            if (b) b.click();
            return !!b;
        };
        doc.addEventListener('touchstart', function(e) {
            if (e.touches.length !== 1) { sw.ok = false; return; }
            const t = e.target;
            sw.drawer = drawerEl();
            // Inside the open drawer every swipe counts; elsewhere skip sliders, charts and inputs
            sw.ok = !!sw.drawer || !(t && t.closest && t.closest(SKIP));
            const z = (!sw.drawer && sw.ok) ? zoneFor(t) : null;
            sw.zone = z ? z.mk : null;
            sw.zoneEl = z ? z.el : null;
            sw.dragging = false;
            sw.x = e.touches[0].clientX; sw.y = e.touches[0].clientY; sw.t = Date.now();
        }, { passive: true, capture: true });
        doc.addEventListener('touchmove', function(e) {
            if (sw.ok && sw.zoneEl && e.touches.length === 1) {
                const zdx = e.touches[0].clientX - sw.x, zdy = e.touches[0].clientY - sw.y;
                if (win.__ftSlide) return;
                if (sw.dragging || (Math.abs(zdx) > 10 && Math.abs(zdx) > Math.abs(zdy))) {
                    sw.dragging = true;
                    const has = sw.zoneEl.querySelector((zdx < 0) !== isRtl() ? '.ft-peek-next' : '.ft-peek-prev');
                    sw.zoneEl.dataset.ftSlide = '1';
                    sw.zoneEl.style.setProperty('transition', 'none', 'important');
                    sw.zoneEl.style.setProperty('transform', 'translateX(' + (has ? zdx : zdx * 0.25) + 'px)', 'important');
                }
                return;
            }
            if (!sw.ok || !sw.drawer || e.touches.length !== 1) return;
            const dx = e.touches[0].clientX - sw.x, dy = e.touches[0].clientY - sw.y;
            const closing = dx > 8;      // the menu is on the right in both languages
            if (closing && Math.abs(dx) > Math.abs(dy)) {
                sw.drawer.dataset.ftSwipe = '1';
                sw.drawer.style.setProperty('transition', 'none', 'important');
                sw.drawer.style.setProperty('transform', 'translateX(' + dx + 'px)', 'important');
            }
        }, { passive: true, capture: true });
        const endSwipe = function(e) {
            if (!sw.ok) return;
            sw.ok = false;
            const c = e.changedTouches && e.changedTouches[0];
            const drawer = sw.drawer;
            const zone = sw.zone, zoneEl = sw.zoneEl;
            sw.zone = null; sw.zoneEl = null;
            // A swipe that is too short springs back; a real one is finished by the slide in the click handler
            const cc = e.changedTouches && e.changedTouches[0];
            const zdx = cc ? cc.clientX - sw.x : 0, zdy = cc ? cc.clientY - sw.y : 0;
            const zHoriz = Math.abs(zdx) >= 50 && Math.abs(zdx) > Math.abs(zdy) * 1.4 && (Date.now() - sw.t) < 900;
            // Past the middle counts too, even when the finger moved slowly
            const farEnough = zoneEl && Math.abs(zdx) > zoneEl.offsetWidth * 0.4 && Math.abs(zdx) > Math.abs(zdy);
            const zGo = zHoriz || farEnough;
            if (zoneEl && !zGo && !win.__ftSlide) {
                zoneEl.style.setProperty('transition', 'transform 0.22s cubic-bezier(0.2, 0.8, 0.2, 1)', 'important');
                zoneEl.style.removeProperty('transform');
                win.setTimeout(function() { if (!win.__ftSlide) { zoneEl.style.removeProperty('transition'); delete zoneEl.dataset.ftSlide; } }, 260);
            }
            if (!c) { if (drawer) drawer.style.removeProperty('transform'); return; }
            const dx = c.clientX - sw.x, dy = c.clientY - sw.y;
            const horiz = Math.abs(dx) >= 50 && Math.abs(dx) > Math.abs(dy) * 1.4 && (Date.now() - sw.t) < 900;
            if (drawer) {
                drawer.style.removeProperty('transition');
                if (horiz && dx > 0) {
                    drawer.dataset.ftSwipe = '1';
                    drawer.style.setProperty('transform', 'translateX(110%)', 'important');
                    if (!clickKey('menu_close_btn')) clickKey('menu_backdrop_btn');
                } else {
                    drawer.style.removeProperty('transform');
                }
            } else if ((horiz || (zoneEl && zGo)) && zone) {
                const k = (dx < 0) !== isRtl() ? zone.getAttribute('data-next') : zone.getAttribute('data-prev');
                const b = k ? doc.querySelector('.st-key-' + k + ' button') : null;
                if (b && !b.disabled && !win.__ftSlide) {
                    b.click();
                } else if (zoneEl && !win.__ftSlide) {
                    zoneEl.style.setProperty('transition', 'transform 0.22s cubic-bezier(0.2, 0.8, 0.2, 1)', 'important');
                    zoneEl.style.removeProperty('transform');
                }
            } else if (horiz && dx < 0 && !zone) {
                clickKey('menu_btn');
            }
        };
        doc.addEventListener('touchend', endSwipe, { passive: true, capture: true });
        doc.addEventListener('touchcancel', endSwipe, { passive: true, capture: true });
    }

    // 4b. Slides between months / trips
    const zoneBlock = function(mk) { return mk ? mk.closest('div[data-testid="stVerticalBlock"]') : null; };
    const zoneMarkerFor = function(key) {
        return doc.querySelector('.ft-swipe-zone[data-next="' + key + '"], .ft-swipe-zone[data-prev="' + key + '"]');
    };
    const clearSlide = function(el) {
        if (!el) return;
        ['transition', 'transform', 'opacity'].forEach(function(p) { el.style.removeProperty(p); });
        delete el.dataset.ftSlide;
    };
    // The strip finishes moving so the neighbour card sits where the old one was; when the server has drawn
    // that card for real, the strip snaps back to 0 in the same frame, so nothing visibly changes.
    const realCard = function(blk, id) {
        if (!blk || !id) return null;
        const els = blk.querySelectorAll('[data-ftid]');
        for (let i = 0; i < els.length; i++) {
            if (els[i].getAttribute('data-ftid') === id && !els[i].closest('.ft-peeks')) return els[i];
        }
        return null;
    };
    const finishSlide = function(sl, blk, fade) {
        if (win.__ftSlide !== sl) return;
        win.__ftSlide = null;
        if (sl.obs) sl.obs.disconnect();
        const el = blk || sl.blk;
        if (!el) return;
        el.style.setProperty('transition', 'none', 'important');
        el.style.removeProperty('transform');
        if (fade) {
            el.style.setProperty('opacity', '0', 'important');
            void el.offsetWidth;
            el.style.setProperty('transition', 'opacity 0.2s ease-out', 'important');
            el.style.removeProperty('opacity');
            win.setTimeout(function() { clearSlide(el); }, 240);
        } else {
            void el.offsetWidth;
            clearSlide(el);
        }
    };
    win.__ftSlideCheck = function() {
        const sl = win.__ftSlide;
        if (!sl) return;
        const blk = zoneBlock(zoneMarkerFor(sl.key));
        const ready = realCard(blk, sl.target);
        if (ready) {
            const left = sl.moveMs - (Date.now() - sl.t);
            if (left > 30 && blk === sl.blk) {
                // The new card came while the strip was still moving: carry on from where it is, now drawn at 0
                win.__ftSlide = null;
                if (sl.obs) sl.obs.disconnect();
                const cur = new DOMMatrix(win.getComputedStyle(blk).transform).m41;
                blk.style.setProperty('transition', 'none', 'important');
                blk.style.setProperty('transform', 'translateX(' + (cur - sl.dist) + 'px)', 'important');
                void blk.offsetWidth;
                blk.style.setProperty('transition', 'transform ' + left + 'ms cubic-bezier(0.2, 0.7, 0.3, 1)', 'important');
                blk.style.setProperty('transform', 'translateX(0px)', 'important');
                win.setTimeout(function() { if (!win.__ftSlide) clearSlide(blk); }, left + 40);
                return;
            }
            finishSlide(sl, blk, false);
        } else if (Date.now() - sl.t > 4000 || (!blk && Date.now() - sl.t > 600)) {
            finishSlide(sl, blk, true);
        }
    };
    if (!win.__ftSlideBound3) {
        win.__ftSlideBound3 = true;
        doc.addEventListener('click', function(e) {
            const btn = e.target && e.target.closest ? e.target.closest('button') : null;
            if (!btn || btn.disabled) return;
            const holder = btn.closest('[class*="st-key-"]');
            if (!holder) return;
            const kc = Array.prototype.find.call(holder.classList, function(c) { return c.indexOf('st-key-') === 0; });
            if (!kc) return;
            const key = kc.slice(7);
            const mk = zoneMarkerFor(key);
            const blk = zoneBlock(mk);
            if (!blk) return;
            const isNext = mk.getAttribute('data-next') === key;
            let dir = isNext ? -1 : 1;                                  // next: the strip moves left
            if (win.__ftIsRtl && win.__ftIsRtl()) dir = -dir;          // Hebrew: next comes in from the left
            const peek = blk.querySelector(isNext ? '.ft-peek-next' : '.ft-peek-prev');
            if (!peek) return;
            const sl = { key: key, target: peek.getAttribute('data-target'), t: Date.now(), blk: blk, moveMs: 250, dist: dir * (blk.offsetWidth + 16) };
            win.__ftSlide = sl;
            blk.dataset.ftSlide = '1';
            blk.style.setProperty('transition', 'transform 0.25s cubic-bezier(0.2, 0.7, 0.3, 1)', 'important');
            blk.style.setProperty('transform', 'translateX(' + sl.dist + 'px)', 'important');
            // Watch every change while the server draws, so the snap back happens the moment the card is there
            sl.obs = new MutationObserver(function() { win.__ftSlideCheck(); });
            sl.obs.observe(doc.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ['data-ftid'] });
            win.setTimeout(function() { win.__ftSlideCheck(); }, 4100);
        }, true);
    }

    // 4c. Drop-downs: the drop plays every time something opens, and closing folds it back up first
    if (!win.__ftDropBound) {
        win.__ftDropBound = true;
        const reduced = function() { return win.matchMedia && win.matchMedia('(prefers-reduced-motion: reduce)').matches; };
        const ROWS = '[data-testid="stExpanderDetails"] > div > div[data-testid="stVerticalBlock"] > div, .pm-cats > .pm-cat, .rec-tx-list > .rec-tx';
        const bodyOf = function(det) {
            return det.querySelector('[data-testid="stExpanderDetails"]') || det.querySelector(':scope > .rec-tx-list') ||
                   det.querySelector(':scope > :not(summary)');
        };
        const replay = function(root) {
            [root].concat(Array.prototype.slice.call(root.querySelectorAll(ROWS))).forEach(function(el) {
                el.style.animation = 'none';
                void el.offsetWidth;
                el.style.removeProperty('animation');
            });
        };
        const fold = function(els, done0) {
            let n = els.length, fired = false;
            const done = function() { if (!fired) { fired = true; done0(); } };
            if (!n) { done(); return []; }
            win.setTimeout(done, 260);   // never wait longer than the fold, even if the page skips frames
            return els.map(function(el) {
                el.style.overflow = 'hidden';
                const an = el.animate([
                    { height: el.offsetHeight + 'px', opacity: 1, transform: 'none' },
                    { height: '0px', opacity: 0, transform: 'translateY(-6px)', paddingTop: '0px', paddingBottom: '0px', marginTop: '0px', marginBottom: '0px' },
                ], { duration: 200, easing: 'cubic-bezier(0.4, 0, 1, 1)', fill: 'forwards' });
                an.onfinish = function() { if (--n === 0) done(); };
                return an;
            });
        };
        doc.addEventListener('click', function(e) {
            const t = e.target;
            if (!t || !t.closest) return;
            // Expanders and the Recurring cards (<details>)
            const sum = t.closest('summary');
            const det = sum ? sum.parentElement : null;
            if (det && det.tagName === 'DETAILS') {
                if (det.__ftFolding) { e.preventDefault(); e.stopImmediatePropagation(); return; }
                if (det.__ftPass) { det.__ftPass = false; return; }
                if (!det.open) {
                    win.requestAnimationFrame(function() { win.requestAnimationFrame(function() {
                        const bd = bodyOf(det);
                        if (bd && det.open) replay(bd);
                    }); });
                    return;
                }
                const bd = bodyOf(det);
                if (!bd || reduced()) return;
                if (det.closest('[data-testid="stExpander"]')) {
                    // Streamlit shrinks the box itself: fade and lift the content while it does, the opening drop in reverse
                    bd.style.setProperty('transition', 'opacity 0.2s ease-in, transform 0.2s ease-in', 'important');
                    bd.style.setProperty('opacity', '0', 'important');
                    bd.style.setProperty('transform', 'translateY(-6px)', 'important');
                    const t1 = Date.now();
                    const back = function() {
                        if (det.open && Date.now() - t1 < 2500) { win.setTimeout(back, 50); return; }
                        ['transition', 'opacity', 'transform'].forEach(function(p) { bd.style.removeProperty(p); });
                    };
                    win.setTimeout(back, 50);
                    return;
                }
                e.preventDefault();
                e.stopImmediatePropagation();
                det.__ftFolding = true;
                det.classList.add('ft-closing');     // corners round off while the list folds up
                const anims = fold([bd], function() {
                    det.__ftFolding = false;
                    det.__ftPass = true;
                    sum.click();
                    // Keep it folded until the drop-down has really closed, then tidy up
                    const t0 = Date.now();
                    const tidy = function() {
                        if (det.open && Date.now() - t0 < 1500) { win.setTimeout(tidy, 40); return; }
                        anims.forEach(function(an) { an.cancel(); });
                        bd.style.removeProperty('overflow');
                        det.classList.remove('ft-closing');
                    };
                    win.setTimeout(tidy, 40);
                });
                return;
            }
            // Cards that open on the phone (goals, data sources): no trip to the server at all
            const btn = t.closest('button');
            const holder = btn ? btn.closest('[class*="st-key-goal_tap_"], [class*="st-key-ds_tap_"]') : null;
            if (!holder) return;
            const kc = Array.prototype.find.call(holder.classList, function(c) { return /^st-key-(goal|ds)_tap_/.test(c); });
            if (!kc) return;
            e.preventDefault();
            e.stopImmediatePropagation();
            const m = kc.match(/^st-key-(goal|ds)_tap_(.+)$/);
            const id = m[1] + '_' + m[2];
            if (!win.__ftOpenCards.has(id)) { win.__ftSetCard(id, true); return; }
            const cardEl = doc.querySelector('[data-ftcard="' + id + '"]');
            const parts = (cardEl ? Array.prototype.slice.call(cardEl.querySelectorAll('.goal-tips')) : []).concat(
                Array.prototype.slice.call(doc.querySelectorAll('.st-key-' + m[1] + '_ctrl_' + m[2])));
            if (reduced() || !parts.length) { win.__ftSetCard(id, false); return; }
            const extra = [];
            if (cardEl) {
                // The card's bottom corners round off while the bar folds, so they match the closed card
                extra.push(cardEl.animate([
                    { borderBottomLeftRadius: '0px', borderBottomRightRadius: '0px' },
                    { borderBottomLeftRadius: '14px', borderBottomRightRadius: '14px' },
                ], { duration: 200, easing: 'cubic-bezier(0.4, 0, 1, 1)', fill: 'forwards' }));
            }
            const anims = fold(parts, function() {
                win.__ftSetCard(id, false);
                // Streamlit reuses page elements, so the folded state must not stay on them
                anims.forEach(function(an) { try { an.cancel(); } catch (err) {} });
                parts.forEach(function(el) { el.style.removeProperty('overflow'); });
            }).concat(extra);
        }, true);
    }

    // 4c1. Which tap cards are open: kept in this tab's session storage and drawn by a style in the page head
    if (!win.__ftOpenCards) {
        let saved = [];
        try { saved = JSON.parse(win.sessionStorage.getItem('ftOpenCards') || '[]'); } catch (err) {}
        win.__ftOpenCards = new Set(saved);
        const RAD = { goal: '', ds: 'border-bottom-color: transparent;' };
        win.__ftOpenCss = function() {
            let el = doc.getElementById('ft-open-css');
            if (!el) { el = doc.createElement('style'); el.id = 'ft-open-css'; doc.head.appendChild(el); }
            const out = [];
            win.__ftOpenCards.forEach(function(id) {
                const m = id.match(/^(goal|ds)_(.+)$/);
                if (!m) return;
                const card = '[data-ftcard="' + id + '"]';
                out.push(card + ' .ft-when-open { display: revert !important; }');
                out.push(card + ' .ft-when-closed { display: none !important; }');
                out.push('.ft-card' + card + ' { border-bottom-left-radius: 0; border-bottom-right-radius: 0; margin-bottom: 0; ' + (RAD[m[1]] || '') + ' }');
                out.push('div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] [data-ftmk="' + id + '"]) { margin-bottom: 0 !important; }');
                out.push('div.st-key-' + m[1] + '_ctrl_' + m[2] + '.st-key-' + m[1] + '_ctrl_' + m[2] + ' { display: flex !important; }');
            });
            el.textContent = out.join('\n');
        };
        win.__ftSetCard = function(id, open) {
            if (open) win.__ftOpenCards.add(id); else win.__ftOpenCards.delete(id);
            try { win.sessionStorage.setItem('ftOpenCards', JSON.stringify(Array.from(win.__ftOpenCards))); } catch (err) {}
            win.__ftOpenCss();
        };
        win.__ftOpenCss();
    }
    // After a save the server asks for a card to be folded (read each marker once)
    function closeMarkedCards() {
        doc.querySelectorAll('[data-ftclose]').forEach(function(el) {
            const tag = el.getAttribute('data-ftn');
            if (el.__ftDone === tag) return;
            el.__ftDone = tag;
            if (win.sessionStorage.getItem('ftClosed') === tag) return;
            try { win.sessionStorage.setItem('ftClosed', tag); } catch (err) {}
            el.getAttribute('data-ftclose').split(' ').forEach(function(id) { win.__ftSetCard(id, false); });
        });
    }

    // 4c1b. The bridge: a tap on plain HTML (a transaction in a category list) is sent to the server through a hidden
    // text box, so only that tap needs the server and nothing else has to be a Streamlit button
    if (!win.__ftBridgeBound) {
        win.__ftBridgeBound = true;
        win.__ftSend = function(msg) {
            const inp = doc.querySelector('.st-key-_ft_bridge input');
            if (!inp) return false;
            const setter = Object.getOwnPropertyDescriptor(win.HTMLInputElement.prototype, 'value').set;
            setter.call(inp, msg + '|' + Date.now());
            if (win.__ftSetBusy) win.__ftSetBusy(true, true);
            inp.dispatchEvent(new Event('input', { bubbles: true }));
            inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
            inp.dispatchEvent(new KeyboardEvent('keypress', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, charCode: 13, bubbles: true }));
            inp.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
            return true;
        };
        doc.addEventListener('click', function(e) {
            const row = e.target && e.target.closest ? e.target.closest('[data-ftsend]') : null;
            if (!row) return;
            e.preventDefault();
            row.classList.add('ft-pressed');
            win.__ftSend(row.getAttribute('data-ftsend'));
        }, true);
    }

    // 4c2. Keep the card you tapped where it is on screen while the page redraws (phones without scroll anchoring
    // would otherwise jump when a card above closes or the list redraws)
    if (!win.__ftAnchorBound) {
        win.__ftAnchorBound = true;
        const ANCHOR_KEYS = /^st-key-(pm_prev_btn|pm_next_btn)/;
        const scrollerOf = function(el) {
            let p = el.parentElement;
            while (p && p !== doc.body) {
                const oy = win.getComputedStyle(p).overflowY;
                if ((oy === 'auto' || oy === 'scroll') && p.scrollHeight > p.clientHeight) return p;
                p = p.parentElement;
            }
            return doc.scrollingElement || doc.documentElement;
        };
        let anchor = null;
        const stop = function() { anchor = null; };
        doc.addEventListener('touchstart', stop, { passive: true, capture: true });
        doc.addEventListener('wheel', stop, { passive: true, capture: true });
        doc.addEventListener('click', function(e) {
            const holder = e.target && e.target.closest ? e.target.closest('[class*="st-key-"]') : null;
            const kc = holder ? Array.prototype.find.call(holder.classList, function(c) { return ANCHOR_KEYS.test(c); }) : null;
            if (!kc) return;
            const key = kc;
            const a = { key: key, top: holder.getBoundingClientRect().top, sc: scrollerOf(holder), t: Date.now() };
            win.setTimeout(function() {
                anchor = a;
                const keep = function() {
                    if (anchor !== a || Date.now() - a.t > 2500) return;
                    const el = doc.querySelector('.' + a.key);
                    if (el && el.offsetHeight) {
                        const d = el.getBoundingClientRect().top - a.top;
                        if (Math.abs(d) > 1) a.sc.scrollTop += d;
                    }
                    win.requestAnimationFrame(keep);
                };
                win.requestAnimationFrame(keep);
            }, 0);
        }, true);
    }

    // 4d. Info bubbles, menus and pickers: if one would stick out past the screen edge, slide it back inside
    if (!win.__ftFitBound) {
        win.__ftFitBound = true;
        const OVL = '[data-baseweb="tooltip"], [data-baseweb="popover"], [role="tooltip"], .react-aria-Popover, [data-testid="stTooltipContent"]';
        let looping = false;
        const fit = function() {
            const els = doc.querySelectorAll(OVL);
            const vw = doc.documentElement.clientWidth || win.innerWidth, vh = win.innerHeight, M = 8;
            let shown = 0;
            els.forEach(function(el) {
                if (el.parentElement && el.parentElement.closest(OVL)) return;   // only the outer box moves
                const dx0 = parseFloat(el.dataset.ftDx || '0'), dy0 = parseFloat(el.dataset.ftDy || '0');
                const r = el.getBoundingClientRect();
                if (!r.width || !r.height) return;
                shown++;
                const l = r.left - dx0, rt = r.right - dx0, t = r.top - dy0, b = r.bottom - dy0;
                let dx = 0, dy = 0;
                if (rt > vw - M) dx = vw - M - rt;
                if (l + dx < M) dx = M - l;
                if (b > vh - M && r.height < vh - 2 * M) dy = vh - M - b;
                if (t + dy < M) dy = M - t;
                if (Math.abs(dx - dx0) > 0.5 || Math.abs(dy - dy0) > 0.5) {
                    el.dataset.ftDx = String(dx); el.dataset.ftDy = String(dy);
                    el.style.translate = (dx || dy) ? (dx + 'px ' + dy + 'px') : '';
                }
            });
            return shown;
        };
        const loop = function() {
            if (fit()) { win.requestAnimationFrame(loop); } else { looping = false; }
        };
        new MutationObserver(function() {
            if (looping) return;
            if (doc.querySelector(OVL)) { looping = true; win.requestAnimationFrame(loop); }   // stops once none is visible
        }).observe(doc.body, { childList: true, subtree: true });
    }

    // 4e. Back-to-top arrow
    if (!win.__ftTopBound) {
        win.__ftTopBound = true;
        let scroller = null;
        const btn = doc.createElement('button');
        btn.id = 'ft-top-btn';
        btn.type = 'button';
        btn.setAttribute('aria-label', 'Back to top');
        btn.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5"/><path d="M5 12l7-7 7 7"/></svg>';
        doc.body.appendChild(btn);
        const update = function() {
            const t = doc.querySelector('.app-title-hdr');
            const busy = doc.querySelector('[data-testid="stDialog"]') || doc.querySelector('.side-drawer-marker');
            const show = !!t && !busy && t.getBoundingClientRect().bottom < 0;
            btn.classList.toggle('show', show);
        };
        doc.addEventListener('scroll', function(e) {
            const tg = e.target;
            if (tg && tg !== doc && tg.scrollHeight > tg.clientHeight + 50) scroller = tg;
            else if (tg === doc) scroller = null;
            update();
        }, { capture: true, passive: true });
        win.setInterval(update, 700);
        btn.addEventListener('click', function() {
            // Glide up (eased, about half a second for any distance), the same on every phone
            const el = scroller || doc.scrollingElement || doc.documentElement;
            const from = el.scrollTop, t0 = performance.now();
            const dur = Math.min(700, 320 + from / 12);
            const step = function(now) {
                const k = Math.min(1, (now - t0) / dur);
                el.scrollTop = from * Math.pow(1 - k, 3);
                if (k < 1) win.requestAnimationFrame(step);
            };
            if (from > 0) win.requestAnimationFrame(step);
        });
    }

    // 5. Scroll to the transaction you jumped to from Home / Trips / Recurring
    win.__ftSeekJump = function(key) {
        let tries = 0;
        const seek = function() {
            const el = doc.getElementById('tx-row-' + key);
            if (el) { el.scrollIntoView({ behavior: 'smooth', block: 'center' }); return; }
            if (++tries < 12) win.setTimeout(seek, 200);
        };
        win.setTimeout(seek, 200);
    };
})();
"""

_UX_BOOT_JS = r"""
<script>
(function() {
    const win = window.parent;
    const doc = win.document;
    win.__ftTheme = __THEME_JSON__;
    win.__ftOfflineApp = __OFFLINE_APP__;
    // Phones set to a right-to-left language (Hebrew, Arabic...) make Streamlit's React Aria sliders move
    // opposite to the finger, because the slider is drawn left-to-right. Pin the widget locale to en-US.
    try {
        const LK = Symbol.for('react-aria.i18n.locale');
        if (win[LK] !== 'en-US') {
            win[LK] = 'en-US';
            win.dispatchEvent(new win.Event('languagechange'));
        }
    } catch (err) {}
    // The style sheet and the helper code come only with the first draw of a visit; keep them in the page
    const baseCss = __BASE_CSS_JSON__;
    if (baseCss) {
        let el = doc.getElementById('ft-base-css');
        if (!el) { el = doc.createElement('style'); el.id = 'ft-base-css'; doc.head.appendChild(el); }
        if (el.getAttribute('data-ver') !== __BASE_CSS_VER_JSON__) {
            el.textContent = baseCss;
            el.setAttribute('data-ver', __BASE_CSS_VER_JSON__);
        }
    }
    const coreSrc = __CORE_JSON__;
    if (coreSrc && win.__ftCoreVersion !== __CORE_VER_JSON__) {
        const s = doc.createElement('script');
        s.textContent = coreSrc;
        doc.head.appendChild(s);
    }
    // No zooming in the app: pinch, double-tap and the iPhone's zoom-on-focus are all switched off
    try {
        if (!win.__ftNoZoom) {
            win.__ftNoZoom = true;
            const lock = (d) => {
                let m = d.querySelector('meta[name="viewport"]');
                if (!m) { m = d.createElement('meta'); m.name = 'viewport'; d.head.appendChild(m); }
                m.setAttribute('content', 'width=device-width, initial-scale=1, minimum-scale=1, maximum-scale=1, user-scalable=no, viewport-fit=cover');
                ['gesturestart', 'gesturechange', 'gestureend'].forEach((ev) => d.addEventListener(ev, (e) => e.preventDefault(), { passive: false }));
                d.addEventListener('touchmove', (e) => { if (e.touches && e.touches.length > 1) e.preventDefault(); }, { passive: false });
                // pan-x pan-y = scrolling only: no pinch zoom and no double-tap zoom, taps stay instant
                if (d.documentElement) d.documentElement.style.touchAction = 'pan-x pan-y';
            };
            lock(doc);
            try { if (win.top && win.top !== win && win.top.document) lock(win.top.document); } catch (err) {}
        }
    } catch (err) {}
    if (win.__ftRunAll) win.__ftRunAll();
    // Keep the screen settings in the address bar without adding back-button steps
    try {
        const tok = __URL_STATE__;
        const u = new win.URL(win.location.href);
        if (tok && u.searchParams.get('s') !== tok) {
            u.searchParams.set('s', tok);
            win.history.replaceState(win.history.state, '', u.toString());
        }
    } catch (err) {}
    const jumpKey = __JUMP_KEY__;
    if (jumpKey && win.__ftSeekJump) win.__ftSeekJump(jumpKey);
})();
</script>
"""


def _safe_dom_key(val):
    return re.sub(r"[^A-Za-z0-9_\-]", "", str(val))


def inject_mobile_ux_scripts(dark_mode=False, jump_to_activity=False, jump_to_tx_key=None, url_state=""):
    """Keyboard-free dropdowns, sticky Analytics chart, slider long-press reveal, and Activity jump scrolling."""
    t = THEMES["dark" if dark_mode else "light"]
    jump_val = json.dumps(_safe_dom_key(jump_to_tx_key)) if (jump_to_activity and jump_to_tx_key) else "null"
    first = st.session_state.get("_css_sent") != _BASE_CSS_ID or st.session_state.get("_core_sent") != _UX_CORE_VERSION
    core = _UX_CORE_JS.replace("__CORE_VER__", _UX_CORE_VERSION) if first else ""
    base_css = _BASE_CSS_FULL if first else ""
    js = (
        _UX_BOOT_JS.replace("__THEME_JSON__", json.dumps(t))
        .replace("__CORE_VER_JSON__", json.dumps(_UX_CORE_VERSION))
        .replace("__JUMP_KEY__", jump_val)
        .replace("__URL_STATE__", json.dumps(str(url_state or "")))
        .replace("__OFFLINE_APP__", "true" if IN_BROWSER else "false")
        .replace("__BASE_CSS_VER_JSON__", json.dumps(_BASE_CSS_ID))
        .replace("__BASE_CSS_JSON__", json.dumps(base_css).replace("</", "<\\/"))
        .replace("__CORE_JSON__", json.dumps(core).replace("</", "<\\/"))
    )
    st.session_state["_css_sent"] = _BASE_CSS_ID
    st.session_state["_core_sent"] = _UX_CORE_VERSION
    # st.iframe replaces components.html on newer Streamlit; fall back on older versions
    if hasattr(st, "iframe"):
        for h in (0, 1):
            try:
                st.iframe(js, height=h)
                return
            except Exception:
                continue
    components.html(js, height=0)


def marker(*classes):
    """Renders an invisible marker used by CSS/JS to target the surrounding st.container()."""
    cls = " ".join(["ft-marker"] + [c for c in classes if c])
    st.markdown(f'<div class="{cls}"></div>', unsafe_allow_html=True)


def _supports_selectbox_filter_mode():
    try:
        from streamlit.delta_generator import DeltaGenerator as _DG
        f = getattr(_DG.selectbox, "__wrapped__", _DG.selectbox)      # the real one, not the translating wrapper
        return "filter_mode" in inspect.signature(f).parameters
    except Exception:
        return False


_SELECTBOX_SUPPORTS_FILTER_MODE = _supports_selectbox_filter_mode()


def mobile_selectbox(*args, **kwargs):
    """Passes filter_mode=None on Streamlit versions that support it so mobile keyboards don't open on dropdowns."""
    if _SELECTBOX_SUPPORTS_FILTER_MODE and "filter_mode" not in kwargs:
        kwargs["filter_mode"] = None
    return st.selectbox(*args, **kwargs)


def esc(val):
    return html_lib.escape(str(val if val is not None else ""), quote=True)


def squash_html(h):
    """Collapses multi-line HTML so Markdown never mistakes an indented line after a blank one for a code block."""
    return re.sub(r"\s*\n\s*", "", str(h)).strip()


def fmt_compact(val):
    v = abs(float(val))
    sign = "-" if val < 0 else ""
    if v >= 1000:
        return f"{sign}₪{v / 1000:.1f}k"
    return f"{sign}₪{v:,.0f}"


def fmt_ils(val, signed=False):
    v = float(val)
    if signed:
        return f"{'+' if v >= 0 else '-'}₪{abs(v):,.0f}"
    return f"{'-' if v < 0 else ''}₪{abs(v):,.0f}"


def fmt_short_date(val):
    """Formats YYYY-MM-DD (or date/Timestamp) to DD/MM/YY."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if len(s) >= 10 and s[4] == "-" and s[7] == "-":
        return f"{s[8:10]}/{s[5:7]}/{s[2:4]}"
    dt = pd.to_datetime(s, errors="coerce")
    if pd.notna(dt):
        return dt.strftime("%d/%m/%y")
    return s


def fmt_short_ym(ym_str):
    """Formats YYYY-MM to MM/YY."""
    s = str(ym_str).strip()
    if len(s) >= 7 and s[4] == "-":
        return f"{s[5:7]}/{s[2:4]}"
    return s


def fmt_months_days(total_days):
    """Formats a day count as 'XM XXD' (e.g., 45 days -> '1M 15D')."""
    d_int = max(0, int(round(float(total_days))))
    return f"{d_int // 30}M {d_int % 30:02d}D"


def render_mobile_chart(fig, height=240, show_legend=False, key=None):
    t = get_theme()
    fig.update_xaxes(fixedrange=True, showgrid=False, tickfont=dict(size=10, color=t["tick"]), title=None)
    fig.update_yaxes(fixedrange=True, showgrid=True, gridcolor=t["grid"], tickfont=dict(size=10, color=t["tick"]), title=None)
    fig.update_layout(
        height=height,
        margin=dict(l=4, r=4, t=26 if show_legend else 10, b=4),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=t["text_main"]),
        hovermode="x unified",
        dragmode=False,
        showlegend=show_legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5, font=dict(size=11, color=t["text_main"])),
    )
    kwargs = dict(FULL)
    kwargs["config"] = {"displayModeBar": False, "scrollZoom": False, "doubleClick": False, "showTips": False}
    if key:
        kwargs["key"] = key
    st.plotly_chart(fig, **kwargs)


def get_cat_icon_color(cat_name):
    if cat_name in CATEGORY_META:
        return CATEGORY_META[cat_name]
    h = int(hashlib.md5(str(cat_name).encode("utf-8")).hexdigest(), 16)
    return ("🏷️", _EXTRA_CAT_PALETTE[h % len(_EXTRA_CAT_PALETTE)])


def short_cat(cat):
    return str(cat).split(",")[0].split(" & ")[0]


# ==============================================================================
# 3. SHARED PROCESS RESOURCES (survive Streamlit reruns)
# ==============================================================================
@st.cache_resource(show_spinner=False)
def _shared_resources():
    return {
        "sqlite_lock": threading.Lock(),
        "sqlite_init_done": set(),
        "gh_queue": queue.Queue(),
        "gh_lock": threading.Lock(),
        "gh_status": {"state": "idle", "ok": None, "msg": ""},
        "gh_worker_started": False,
        "fx_cache": {},
        "fx_lock": threading.Lock(),
    }


_RES = _shared_resources()
_SQLITE_LOCK = _RES["sqlite_lock"]


def get_secret(key, default=""):
    val = os.environ.get(key, "")
    if val:
        return str(val)
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return default


def clean_numeric(val):
    if pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("₪", "").replace("$", "").replace("€", "").replace("£", "").replace(",", "").strip()
    if not s or s in ["-", "nan", "None", "NaN"]:
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def clean_voucher(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s in ["", "nan", "None", "NaN"]:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    if s.isdigit():
        s = s.lstrip("0") or "0"
    return s


def make_tx_fingerprint(row, tx_type="Expense"):
    """Deterministic key for a transaction so user updates persist across re-imports."""
    # Rows shown in the app carry the key of the imported row, which stays the same after you change
    # the transaction's name, date or amount
    fp0 = row.get("_fp", "") if hasattr(row, "get") else ""
    if isinstance(fp0, str) and fp0.strip():
        return fp0.strip()
    dt = str(row.get("date", "")).strip()
    amt = round(float(pd.to_numeric(row.get("amount"), errors="coerce") or 0.0), 2)
    if tx_type in ["Expense", "Savings"]:
        pm = str(row.get("payment_method", "")).strip()
        v_id = clean_voucher(row.get("voucher_id", ""))
        if v_id:
            return f"EXP|V|{pm}|{v_id}"
        orig = str(row.get("original_merchant", row.get("description", ""))).strip()
        return f"EXP|F|{dt}|{orig}|{amt:.2f}|{pm}"
    desc = str(row.get("description", "")).strip()
    return f"INC|{dt}|{desc}|{amt:.2f}"


def _read_csv_bytes(raw_bytes, header=0):
    """Reads a CSV with any delimiter / Hebrew encoding; ragged preamble rows are padded instead of failing."""
    text = None
    for enc in ("utf-8-sig", "cp1255", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except Exception:
            continue
    if text is None:
        raise ValueError("Could not decode CSV file")
    try:
        delim = csv.Sniffer().sniff(text[:8000], delimiters=",;\t|").delimiter
    except Exception:
        delim = ","
    rows = [r for r in csv.reader(io.StringIO(text), delimiter=delim)]
    if not rows:
        return pd.DataFrame()
    width = max(len(r) for r in rows)
    df = pd.DataFrame([r + [""] * (width - len(r)) for r in rows]).replace({"": None})
    if header == 0:
        df.columns = [str(c) if c is not None else f"Unnamed: {i}" for i, c in enumerate(df.iloc[0].tolist())]
        df = df.iloc[1:].reset_index(drop=True)
    return df


def read_any_excel_file(file_obj_or_path, header=0):
    """Reads .xlsx, binary .xls, HTML-disguised .xls bank exports, or .csv. header=None returns raw rows."""
    name = getattr(file_obj_or_path, "name", str(file_obj_or_path))
    lower_name = name.lower()
    if isinstance(file_obj_or_path, (str, os.PathLike)):
        with open(file_obj_or_path, "rb") as fp:
            raw_bytes = fp.read()
    else:
        if hasattr(file_obj_or_path, "seek"):
            file_obj_or_path.seek(0)
        raw_bytes = file_obj_or_path.read()
        if hasattr(file_obj_or_path, "seek"):
            file_obj_or_path.seek(0)

    if lower_name.endswith(".csv"):
        return _read_csv_bytes(raw_bytes, header)
    if lower_name.endswith(".xlsx"):
        try:
            return pd.read_excel(io.BytesIO(raw_bytes), engine="openpyxl", header=header)
        except Exception:
            pass
    if lower_name.endswith(".xls"):
        try:
            return pd.read_excel(io.BytesIO(raw_bytes), engine="xlrd", header=header)
        except Exception:
            pass
    try:
        return pd.read_excel(io.BytesIO(raw_bytes), header=header)
    except Exception:
        pass
    try:
        tables = pd.read_html(io.BytesIO(raw_bytes))
        if tables:
            t = max(tables, key=lambda t: len(t))
            if header is None and not all(isinstance(c, int) for c in t.columns):
                hdr = [" ".join(str(x) for x in c) if isinstance(c, tuple) else str(c) for c in t.columns]
                t = pd.concat([pd.DataFrame([hdr]), pd.DataFrame(t.values)], ignore_index=True)
            return t
    except Exception:
        pass
    raise ValueError(f"Could not read spreadsheet format for {name}")


def read_raw_table(file_obj):
    """Raw grid of a statement file (no header row assumed), with empty rows and columns removed."""
    raw = read_any_excel_file(file_obj, header=None)
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    raw.columns = range(raw.shape[1])
    return raw


# ==============================================================================
# 3A. LIVE FX RATES (ECB via frankfurter) WITH HARDCODED FALLBACK
# ==============================================================================
# Daily rates for at least the last two years (and back to 2024 for older statements)
FX_SERIES_START = min("2024-01-01", (datetime.date.today() - datetime.timedelta(days=731)).isoformat())
FX_CACHE_FILE = "fx_rates_cache.json"   # a saved copy, so the phone app has rates offline too

# The 30 most traded currencies, for entering a foreign-currency amount (code, name)
TOP_CURRENCIES = [
    ("ILS", "Israeli shekel"), ("USD", "US dollar"), ("EUR", "Euro"), ("JPY", "Japanese yen"), ("GBP", "British pound"),
    ("CNY", "Chinese yuan"), ("AUD", "Australian dollar"), ("CAD", "Canadian dollar"), ("CHF", "Swiss franc"),
    ("HKD", "Hong Kong dollar"), ("SGD", "Singapore dollar"), ("SEK", "Swedish krona"), ("KRW", "South Korean won"),
    ("NOK", "Norwegian krone"), ("NZD", "New Zealand dollar"), ("INR", "Indian rupee"), ("MXN", "Mexican peso"),
    ("TWD", "Taiwan dollar"), ("ZAR", "South African rand"), ("BRL", "Brazilian real"), ("DKK", "Danish krone"),
    ("PLN", "Polish zloty"), ("THB", "Thai baht"), ("TRY", "Turkish lira"), ("CZK", "Czech koruna"),
    ("HUF", "Hungarian forint"), ("AED", "UAE dirham"), ("SAR", "Saudi riyal"), ("MYR", "Malaysian ringgit"),
    ("IDR", "Indonesian rupiah"), ("PHP", "Philippine peso"),
]
FX_AUTO_CODES = ("USD", "EUR")          # rates downloaded automatically; other currencies are typed in
_FX_APIS = ("https://api.frankfurter.dev/v1", "https://api.frankfurter.app")
_FX_TTL_OK = 12 * 3600
_FX_TTL_FAIL = 10 * 60


def _fetch_fx_series(code):
    """Returns (dates_tuple, rates_tuple) of daily CODE->ILS rates, cached per process. Empty tuples on failure."""
    now = datetime.datetime.now().timestamp()
    cache = _RES["fx_cache"]
    with _RES["fx_lock"]:
        hit = cache.get(code)
        if hit:
            ts, dates, rates = hit
            ttl = _FX_TTL_OK if dates else _FX_TTL_FAIL
            if now - ts < ttl:
                return dates, rates
    dates, rates = (), ()
    for base in (() if os.environ.get("FINTRACK_OFFLINE_FX") else _FX_APIS):
        url = f"{base}/{FX_SERIES_START}..?from={code}&to=ILS"
        try:
            if IN_BROWSER:
                # the phone app runs in the browser: no sockets, so ask the browser to fetch it
                from pyodide.http import open_url
                data = json.loads(open_url(url).read())
            else:
                req = urllib.request.Request(url, headers={"User-Agent": "OKwallet-Streamlit-App", "Accept": "application/json"})
                with urllib.request.urlopen(req, timeout=6) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
            pairs = sorted(
                (d, float(v["ILS"]))
                for d, v in (data.get("rates") or {}).items()
                if isinstance(v, dict) and "ILS" in v
            )
            if pairs:
                dates = tuple(p[0] for p in pairs)
                rates = tuple(p[1] for p in pairs)
                break
        except Exception:
            continue
    disk = _read_fx_disk()
    if dates:
        disk[code] = {"dates": list(dates), "rates": list(rates), "saved": now}
        try:
            with open(FX_CACHE_FILE, "w", encoding="utf-8") as fp:
                json.dump(disk, fp)
        except Exception:
            pass
    elif code in disk and disk[code].get("dates"):
        # offline: use the last downloaded rates
        dates, rates = tuple(disk[code]["dates"]), tuple(float(v) for v in disk[code]["rates"])
    with _RES["fx_lock"]:
        cache[code] = (now, dates, rates)
    return dates, rates


def _read_fx_disk():
    try:
        with open(FX_CACHE_FILE, encoding="utf-8") as fp:
            d = json.load(fp)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def fx_rate_info(code, date_str):
    """(rate, how) for 1 unit of `code` in ₪ on that day: how = 'daily' (downloaded rate), 'monthly' (built-in
    monthly average when offline) or None when the rate must be typed in."""
    if code == "ILS":
        return 1.0, "daily"
    if code not in FX_AUTO_CODES:
        return None, None
    ds = str(date_str)[:10]
    dates, rates = _fetch_fx_series(code)
    if dates:
        idx = bisect_right(dates, ds) - 1
        return float(rates[max(0, idx)]), "daily"
    table = HISTORICAL_FX.get(code, {})
    if ds[:7] in table:
        return table[ds[:7]], "monthly"
    return (list(table.values())[-1], "monthly") if table else (None, None)


def get_fx_rate_to_ils(currency_code, date_str):
    if currency_code == "ILS":
        return 1.0
    ds = str(date_str)[:10]
    dates, rates = _fetch_fx_series(currency_code)
    if dates:
        idx = bisect_right(dates, ds) - 1
        return float(rates[max(0, idx)])
    ym = ds[:7] if len(ds) >= 7 else "2026-01"
    if currency_code in HISTORICAL_FX:
        table = HISTORICAL_FX[currency_code]
        if ym in table:
            return table[ym]
        if "default" in table:
            return table["default"]
        return list(table.values())[-1]
    return 1.0


def normalize_currency_symbol(raw_sym):
    if not raw_sym or pd.isna(raw_sym):
        return "₪", "ILS"
    s = str(raw_sym).strip()
    code = CURRENCY_SYMBOLS.get(s, "ILS" if "₪" in s else s)
    return s, code


# ==============================================================================
# 3B. BACKGROUND GITHUB SYNC (one worker thread per process, serialized queue)
# ==============================================================================
def push_file_to_github(filepath, commit_msg="Update database via OKwallet", raw_bytes=None):
    token = get_secret("GITHUB_TOKEN", "")
    repo = get_secret("GITHUB_REPO", "oricabel/financial-dashboard")
    branch = get_secret("GITHUB_BRANCH", "main")
    if not token:
        return False, "No GITHUB_TOKEN set"
    if raw_bytes is None:
        if not os.path.exists(filepath):
            return False, "File not found"
        with open(filepath, "rb") as fp:
            raw_bytes = fp.read()

    api_url = f"https://api.github.com/repos/{repo}/contents/{filepath}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "OKwallet-Streamlit-App",
    }
    sha = None
    try:
        req_get = urllib.request.Request(f"{api_url}?ref={branch}", headers=headers, method="GET")
        with urllib.request.urlopen(req_get, timeout=10) as resp:
            sha = json.loads(resp.read().decode("utf-8")).get("sha")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            return False, f"GitHub GET error: {e.code}"
    except Exception as e:
        return False, f"GitHub connection error: {e}"

    payload = {"message": commit_msg, "content": base64.b64encode(raw_bytes).decode("utf-8"), "branch": branch}
    if sha:
        payload["sha"] = sha
    try:
        req_put = urllib.request.Request(
            api_url,
            data=json.dumps(payload).encode("utf-8"),
            headers={**headers, "Content-Type": "application/json"},
            method="PUT",
        )
        with urllib.request.urlopen(req_put, timeout=15) as resp:
            if resp.status in (200, 201):
                return True, "Committed to GitHub"
    except Exception as e:
        return False, f"GitHub PUT error: {e}"
    return False, "Unknown GitHub sync error"


def _set_gh_status(**kw):
    with _RES["gh_lock"]:
        _RES["gh_status"].update(kw)


def _gh_sync_worker_loop():
    q = _RES["gh_queue"]
    while True:
        item = q.get()
        try:
            filepath, raw_bytes, commit_msg = item
            # Coalesce rapid back-to-back writes of the same file so only the newest snapshot is pushed
            while True:
                try:
                    nxt = q.get_nowait()
                except queue.Empty:
                    break
                q.task_done()
                if nxt[0] != filepath:
                    push_file_to_github(filepath, commit_msg=commit_msg, raw_bytes=raw_bytes)
                filepath, raw_bytes, commit_msg = nxt
            ok, msg = push_file_to_github(filepath, commit_msg=commit_msg, raw_bytes=raw_bytes)
            _set_gh_status(state="done", ok=ok, msg=msg)
        except Exception as exc:
            _set_gh_status(state="done", ok=False, msg=f"Sync error: {exc}")
        finally:
            q.task_done()


def enqueue_github_sync(filepath, commit_msg="Update database via OKwallet"):
    if IN_BROWSER:
        return  # offline app: the data stays on the phone
    if not get_secret("GITHUB_TOKEN", ""):
        _set_gh_status(state="done", ok=False, msg="No GITHUB_TOKEN set")
        return
    if not os.path.exists(filepath):
        return
    with open(filepath, "rb") as fp:
        raw_bytes = fp.read()
    with _RES["gh_lock"]:
        if not _RES["gh_worker_started"]:
            threading.Thread(target=_gh_sync_worker_loop, daemon=True, name="fintrack-gh-sync").start()
            _RES["gh_worker_started"] = True
        _RES["gh_status"].update({"state": "syncing", "ok": None, "msg": "Syncing to GitHub..."})
    _RES["gh_queue"].put((filepath, raw_bytes, commit_msg))


def get_github_sync_status():
    with _RES["gh_lock"]:
        return dict(_RES["gh_status"])


def sync_sqlite_to_github_now(db_path=SQLITE_DB, commit_msg="Manual sync fintrack.db via OKwallet"):
    init_sqlite_db(db_path)
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        finally:
            conn.close()
        with open(db_path, "rb") as fp:
            raw_bytes = fp.read()
    _set_gh_status(state="syncing", ok=None, msg="Syncing to GitHub...")
    ok, msg = push_file_to_github(db_path, commit_msg=commit_msg, raw_bytes=raw_bytes)
    _set_gh_status(state="done", ok=ok, msg=msg)
    return ok, msg


# ==============================================================================
# 3C. EXCEL EXPORT / IMPORT HELPERS
# ==============================================================================
def _export_workbook_bytes(sheet_dict, schema):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    for sheet_name, cols in schema.items():
        ws = wb.create_sheet(title=sheet_name)
        ws.append(cols)
        ws.freeze_panes = "A2"
        for col_idx in range(1, len(cols) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
        df = sheet_dict.get(sheet_name, pd.DataFrame(columns=cols)).copy()
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        for row_vals in df[cols].itertuples(index=False, name=None):
            ws.append(["" if pd.isna(v) else v for v in row_vals])
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=0)
            ws.column_dimensions[col[0].column_letter].width = min(42, max(14, max_len + 4))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def normalize_sheet_dtypes(df, cols):
    """Ensures empty columns aren't inferred as float64 (fixes pandas 2.2+/3.0 LossySetitemError)."""
    df = df.copy()
    for c in cols:
        if c not in df.columns:
            df[c] = 0 if c in INT_COLS else (0.0 if c in FLOAT_COLS else "")
        if c in INT_COLS:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
        elif c in FLOAT_COLS:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0).astype(float)
        else:
            df[c] = df[c].fillna("").astype(str)
    return df[cols].copy()


def _read_excel_workbook_raw(filepath, schema):
    out = {}
    xls = pd.ExcelFile(filepath)
    for sheet_name, cols in schema.items():
        df = pd.read_excel(xls, sheet_name=sheet_name) if sheet_name in xls.sheet_names else pd.DataFrame(columns=cols)
        df = normalize_sheet_dtypes(df, cols)
        if not df.empty and "id" in df.columns and (df["id"] == 0).any():
            df["id"] = range(1, len(df) + 1)
        out[sheet_name] = df
    return out


# ==============================================================================
# 3D. SQLITE STORAGE (fintrack.db)
#     main_* = imported data only (Expenses, Incomes, Hever_Catalog)
#     upd_*  = everything you change (edits, deletions, trips, rules, goals, budgets, settings)
# ==============================================================================
def _sqlite_col_type(col_name):
    if col_name in INT_COLS:
        return "INTEGER"
    if col_name in FLOAT_COLS:
        return "REAL"
    return "TEXT"


def _get_sqlite_conn(db_path=SQLITE_DB):
    conn = sqlite3.connect(db_path, timeout=15.0, check_same_thread=False)
    # WAL needs shared memory, which the browser does not have; the classic journal works everywhere
    conn.execute("PRAGMA journal_mode=DELETE;" if IN_BROWSER else "PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


def _ensure_sqlite_tables(conn):
    for prefix, schema in (("main", SHEETS_SCHEMA), ("upd", UPDATES_SCHEMA)):
        for sheet_name, cols in schema.items():
            tbl = f"{prefix}_{sheet_name}"
            col_defs = ", ".join(f'"{c}" {_sqlite_col_type(c)}' for c in cols)
            conn.execute(f'CREATE TABLE IF NOT EXISTS "{tbl}" ({col_defs})')
            existing_cols = {row[1] for row in conn.execute(f'PRAGMA table_info("{tbl}")').fetchall()}
            for c in cols:
                if c not in existing_cols:
                    conn.execute(f'ALTER TABLE "{tbl}" ADD COLUMN "{c}" {_sqlite_col_type(c)}')


def _read_namespace_conn(conn, prefix, schema):
    out = {}
    for sheet_name, cols in schema.items():
        cols_list = list(cols)
        col_list = ", ".join(f'"{c}"' for c in cols_list)
        rows = conn.execute(f'SELECT {col_list} FROM "{prefix}_{sheet_name}"').fetchall()
        df = pd.DataFrame(rows, columns=cols_list) if rows else pd.DataFrame(columns=cols_list)
        df = normalize_sheet_dtypes(df, cols_list)
        if not df.empty and "id" in df.columns and (df["id"] == 0).any():
            df["id"] = range(1, len(df) + 1)
        out[sheet_name] = df
    return out


def _write_sqlite_namespace(sheet_dict, schema, prefix, db_path=SQLITE_DB):
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            _ensure_sqlite_tables(conn)
            with conn:
                for sheet_name, cols in schema.items():
                    tbl = f"{prefix}_{sheet_name}"
                    conn.execute(f'DELETE FROM "{tbl}"')
                    df = sheet_dict.get(sheet_name)
                    if df is not None and not df.empty:
                        df_norm = normalize_sheet_dtypes(df, cols)
                        placeholders = ", ".join("?" for _ in cols)
                        col_list = ", ".join(f'"{c}"' for c in cols)
                        rows = [tuple("" if pd.isna(v) else v for v in r) for r in df_norm.itertuples(index=False, name=None)]
                        conn.executemany(f'INSERT INTO "{tbl}" ({col_list}) VALUES ({placeholders})', rows)
            # Checkpoint WAL into the single fintrack.db file so GitHub sync always captures every write
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        finally:
            conn.close()


@st.cache_data(show_spinner=False)
def _cached_read_sqlite_namespace(db_path, mtime, prefix, schema_items):
    conn = _get_sqlite_conn(db_path)
    try:
        _ensure_sqlite_tables(conn)
        return _read_namespace_conn(conn, prefix, {k: list(v) for k, v in schema_items})
    finally:
        conn.close()


def _merge_meta(base_df, prio_df, sheet):
    """Merges two metadata tables; rows in prio_df win on the sheet's natural key."""
    cols = UPDATES_SCHEMA[sheet]
    parts = [normalize_sheet_dtypes(d, cols) for d in (base_df, prio_df) if d is not None and not d.empty]
    if not parts:
        return pd.DataFrame(columns=cols)
    combined = pd.concat(parts, ignore_index=True)
    key = META_KEYS[sheet]
    combined["_k"] = combined[key].astype(str).str.strip()
    if sheet == "Custom_Rules":
        combined["_k"] = combined["_k"].str.lower()
    combined = combined[combined["_k"] != ""]
    combined = combined.drop_duplicates(subset=["_k"], keep="last").drop(columns=["_k"]).reset_index(drop=True)
    if "id" in combined.columns:
        combined["id"] = range(1, len(combined) + 1)
    return combined


def _migrate_main_meta_to_updates(db_path):
    """One-time move of legacy metadata (trips, rules, goals, settings, savings types) from main_* into upd_*."""
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            n_meta = sum(conn.execute(f'SELECT COUNT(*) FROM "main_{s}"').fetchone()[0] for s in META_SHEETS)
            if n_meta == 0:
                return
            main_meta = _read_namespace_conn(conn, "main", {s: SHEETS_SCHEMA[s] for s in META_SHEETS})
            upd_all = _read_namespace_conn(conn, "upd", UPDATES_SCHEMA)
        finally:
            conn.close()
    for s in META_SHEETS:
        upd_all[s] = _merge_meta(main_meta[s], upd_all[s], s)
    _write_sqlite_namespace(upd_all, UPDATES_SCHEMA, "upd", db_path=db_path)
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            with conn:
                for s in META_SHEETS:
                    conn.execute(f'DELETE FROM "main_{s}"')
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        finally:
            conn.close()


def _seed_savings_types(db_path):
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            if conn.execute('SELECT COUNT(*) FROM "upd_Savings_Types"').fetchone()[0] == 0:
                with conn:
                    conn.executemany(
                        'INSERT INTO "upd_Savings_Types" ("id", "name") VALUES (?, ?)',
                        [(i + 1, n) for i, n in enumerate(DEFAULT_SAVINGS_TYPES)],
                    )
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        finally:
            conn.close()


def init_sqlite_db(db_path=SQLITE_DB):
    """Creates fintrack.db, migrates legacy Excel files on first run, and moves legacy metadata into upd_*."""
    done = _RES["sqlite_init_done"]
    if db_path in done and os.path.exists(db_path):
        return
    with _SQLITE_LOCK:
        conn = _get_sqlite_conn(db_path)
        try:
            _ensure_sqlite_tables(conn)
            conn.commit()
            cnt = lambda t: conn.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
            main_empty = cnt("main_Expenses") == 0 and cnt("main_Incomes") == 0
            upd_empty = all(cnt(t) == 0 for t in ("upd_Transaction_Updates", "upd_Deleted_Transactions", "upd_Goals", "upd_App_Settings"))
        finally:
            conn.close()

    if main_empty and os.path.exists(DB_XLSX):
        try:
            _write_sqlite_namespace(_read_excel_workbook_raw(DB_XLSX, SHEETS_SCHEMA), SHEETS_SCHEMA, "main", db_path=db_path)
        except Exception:
            pass
    if upd_empty and os.path.exists(UPDATES_XLSX):
        try:
            _write_sqlite_namespace(_read_excel_workbook_raw(UPDATES_XLSX, UPDATES_SCHEMA), UPDATES_SCHEMA, "upd", db_path=db_path)
        except Exception:
            pass
    _migrate_main_meta_to_updates(db_path)
    _seed_savings_types(db_path)
    done.add(db_path)


def _db_mtime(db_path=SQLITE_DB):
    return os.path.getmtime(db_path) if os.path.exists(db_path) else 0.0


def _schema_tuple(schema):
    return tuple((k, tuple(v)) for k, v in schema.items())


def _clear_all_db_caches():
    # A section that redraws on its own (fragment) must reload the whole app after data changed
    try:
        st.session_state["_data_changed"] = True
        st.session_state["_memo"] = {}
    except Exception:
        pass
    _cached_read_sqlite_namespace.clear()
    _cached_load_merged_db.clear()
    _cached_load_preprocessed_data.clear()
    _cached_export_excel_bytes.clear()


def load_updates_db():
    init_sqlite_db(SQLITE_DB)
    cached = _cached_read_sqlite_namespace(SQLITE_DB, _db_mtime(), "upd", _schema_tuple(UPDATES_SCHEMA))
    return {k: v.copy() for k, v in cached.items()}


def load_db(apply_updates=True):
    """apply_updates=False -> raw imported data (main_*). True -> data with all your edits applied (read-only view)."""
    init_sqlite_db(SQLITE_DB)
    cached = _cached_load_merged_db(SQLITE_DB, _db_mtime(), apply_updates)
    return {k: v.copy() for k, v in cached.items()}


def write_updates_db(u_db, sync_github=True, commit_msg="Update fintrack.db (user updates)"):
    _write_sqlite_namespace(u_db, UPDATES_SCHEMA, "upd", db_path=SQLITE_DB)
    if sync_github:
        enqueue_github_sync(SQLITE_DB, commit_msg=commit_msg)
    _clear_all_db_caches()


def write_main_db(db_dict, sync_github=True, commit_msg="Update fintrack.db (imported data)"):
    """Writes ONLY imported data tables; metadata tables in main_* are always left empty."""
    data_only = {s: db_dict.get(s) for s in MAIN_DATA_SHEETS}
    _write_sqlite_namespace(data_only, SHEETS_SCHEMA, "main", db_path=SQLITE_DB)
    if sync_github:
        enqueue_github_sync(SQLITE_DB, commit_msg=commit_msg)
    _clear_all_db_caches()


def _compute_expense_fingerprints(df):
    if df.empty:
        return pd.Series([], dtype=str, index=df.index)
    pm = df["payment_method"].fillna("").astype(str).str.strip()
    v_id = df["voucher_id"].apply(clean_voucher)
    dt = df["date"].fillna("").astype(str).str.strip()
    orig = df["original_merchant"].fillna(df["description"]).fillna("").astype(str).str.strip()
    amt = pd.to_numeric(df["amount"], errors="coerce").fillna(0.0).round(2).map(lambda x: f"{x:.2f}")
    fp_v = "EXP|V|" + pm + "|" + v_id
    fp_f = "EXP|F|" + dt + "|" + orig + "|" + amt + "|" + pm
    return fp_v.where(v_id != "", fp_f)


def _compute_income_fingerprints(df):
    if df.empty:
        return pd.Series([], dtype=str, index=df.index)
    dt = df["date"].fillna("").astype(str).str.strip()
    desc = df["description"].fillna("").astype(str).str.strip()
    amt = pd.to_numeric(df["amount"], errors="coerce").fillna(0.0).round(2).map(lambda x: f"{x:.2f}")
    return "INC|" + dt + "|" + desc + "|" + amt


def _drop_deleted(df, fps, d_clean):
    in_del = fps.isin(d_clean.index)
    if not in_del.any():
        return df
    d_date = d_clean["date"].fillna("").astype(str).str.strip()
    d_desc = d_clean["description"].fillna("").astype(str).str.strip()
    d_amt = pd.to_numeric(d_clean["amount"], errors="coerce").fillna(0.0).round(2)
    same_date = df["date"].fillna("").astype(str).str.strip() == fps.map(d_date).fillna("")
    same_desc = df["description"].fillna("").astype(str).str.strip() == fps.map(d_desc).fillna("")
    same_amt = (pd.to_numeric(df["amount"], errors="coerce").fillna(0.0).round(2) - fps.map(d_amt).fillna(-999999.0)).abs() < 0.01
    drop_mask = in_del & same_date & same_desc & same_amt
    return df[~drop_mask].reset_index(drop=True) if drop_mask.any() else df


_TX_EDIT_COLS = ("edit_name", "edit_date", "edit_amount", "edit_currency", "edit_orig_amount", "edit_fx_rate")


def _row_fps(df, compute):
    """Key of each row's imported transaction (kept in _fp once edits are applied)."""
    if "_fp" in df.columns:
        fp = df["_fp"].fillna("").astype(str)
        if (fp != "").all():
            return fp
        return fp.where(fp != "", compute(df))
    return compute(df)


def _apply_tx_edits(df, matched, m_fps, updates):
    """Your name / date / amount changes, on top of the imported values (the imported row itself is kept)."""
    for c in _TX_EDIT_COLS:
        if c not in df.columns:
            df[c] = ""
        if c in updates.columns:
            df.loc[matched, c] = m_fps.map(updates[c].fillna("").astype(str).str.strip()).fillna("")
    nm = df["edit_name"].astype(str).str.strip()
    has = matched & (nm != "")
    if has.any():
        df.loc[has, "description"] = nm[has]
    dt = df["edit_date"].astype(str).str.strip()
    has = matched & dt.str.match(r"^\d{4}-\d{2}-\d{2}$")
    if has.any():
        df.loc[has, "date"] = dt[has]
    am = pd.to_numeric(df["edit_amount"].astype(str).str.strip(), errors="coerce")
    has = matched & am.notna()
    if has.any():
        df.loc[has, "amount"] = am[has].round(2)


def apply_user_updates_to_db(db, u_db):
    """Overlays your edits, deletions and metadata (from upd_*) on top of the imported data (main_*)."""
    for s in META_SHEETS:
        db[s] = _merge_meta(db.get(s), u_db.get(s), s)
    if db["Savings_Types"].empty:
        db["Savings_Types"] = pd.DataFrame([{"id": i + 1, "name": n} for i, n in enumerate(DEFAULT_SAVINGS_TYPES)])
    db["Budgets"] = u_db.get("Budgets", pd.DataFrame(columns=UPDATES_SCHEMA["Budgets"])).copy()
    db["Budget_Log"] = u_db.get("Budget_Log", pd.DataFrame(columns=UPDATES_SCHEMA["Budget_Log"])).copy()
    db["Account_Settings"] = u_db.get("Account_Settings", pd.DataFrame(columns=UPDATES_SCHEMA["Account_Settings"])).copy()

    tx_up = u_db["Transaction_Updates"]
    if not tx_up.empty:
        tx_up_clean = tx_up[tx_up["tx_fingerprint"].astype(str).str.strip() != ""].copy()
        tx_up_clean["_fp"] = tx_up_clean["tx_fingerprint"].astype(str).str.strip()
        tx_up_clean = tx_up_clean.drop_duplicates(subset=["_fp"], keep="last")
        exp_updates = tx_up_clean[tx_up_clean["tx_type"].isin(["Expense", "Savings"])].set_index("_fp")
        inc_updates = tx_up_clean[tx_up_clean["tx_type"] == "Income"].set_index("_fp")

        if not exp_updates.empty and not db["Expenses"].empty:
            e_df = db["Expenses"].copy()
            fps = _compute_expense_fingerprints(e_df)
            e_df["_fp"] = fps
            matched = fps.isin(exp_updates.index)
            if matched.any():
                m_fps = fps[matched]
                _apply_tx_edits(e_df, matched, m_fps, exp_updates)
                e_df.loc[matched, "category"] = m_fps.map(exp_updates["category"].astype(str))
                e_df.loc[matched, "is_savings"] = m_fps.map(pd.to_numeric(exp_updates["is_savings"], errors="coerce").fillna(0).astype(int))
                e_df.loc[matched, "savings_account"] = m_fps.map(exp_updates["savings_account"].fillna("").astype(str))
                st_mapped = m_fps.map(exp_updates["savings_type"].fillna("").astype(str).str.strip())
                e_df.loc[matched, "savings_type"] = st_mapped.where(st_mapped != "", "General Savings")
                e_df.loc[matched, "trip_name"] = m_fps.map(exp_updates["trip_name"].fillna("").astype(str))
            db["Expenses"] = e_df

        if not inc_updates.empty and not db["Incomes"].empty:
            i_df = db["Incomes"].copy()
            fps = _compute_income_fingerprints(i_df)
            i_df["_fp"] = fps
            matched = fps.isin(inc_updates.index)
            if matched.any():
                m_fps = fps[matched]
                _apply_tx_edits(i_df, matched, m_fps, inc_updates)
                i_df.loc[matched, "category"] = m_fps.map(inc_updates["category"].astype(str))
                i_df.loc[matched, "is_savings"] = m_fps.map(pd.to_numeric(inc_updates["is_savings"], errors="coerce").fillna(0).astype(int))
                i_df.loc[matched, "savings_account"] = m_fps.map(inc_updates["savings_account"].fillna("").astype(str))
                st_mapped = m_fps.map(inc_updates["savings_type"].fillna("").astype(str).str.strip())
                i_df.loc[matched, "savings_type"] = st_mapped.where(st_mapped != "", "General Savings")
            db["Incomes"] = i_df

    # Deleted transactions are hidden only while date, description and amount still match the deleted snapshot
    del_df = u_db.get("Deleted_Transactions", pd.DataFrame())
    if not del_df.empty and "tx_fingerprint" in del_df.columns:
        d_clean = del_df[del_df["tx_fingerprint"].astype(str).str.strip() != ""].copy()
        d_clean["_fp"] = d_clean["tx_fingerprint"].astype(str).str.strip()
        d_clean = d_clean.drop_duplicates(subset=["_fp"], keep="last").set_index("_fp")
        if not d_clean.empty:
            if not db["Expenses"].empty:
                db["Expenses"] = _drop_deleted(db["Expenses"], _row_fps(db["Expenses"], _compute_expense_fingerprints), d_clean)
            if not db["Incomes"].empty:
                db["Incomes"] = _drop_deleted(db["Incomes"], _row_fps(db["Incomes"], _compute_income_fingerprints), d_clean)
    for s_ in ("Expenses", "Incomes"):
        df_ = db[s_]
        if not df_.empty and "_fp" not in df_.columns:
            df_ = df_.copy()
            df_["_fp"] = (_compute_expense_fingerprints if s_ == "Expenses" else _compute_income_fingerprints)(df_)
            db[s_] = df_
        for c in _TX_EDIT_COLS:
            if not db[s_].empty and c not in db[s_].columns:
                db[s_][c] = ""
    return db


def _is_same_as_deleted_record(row, del_rec):
    r_amt = round(float(pd.to_numeric(row.get("amount"), errors="coerce") or 0.0), 2)
    d_amt = round(float(pd.to_numeric(del_rec.get("amount"), errors="coerce") or 0.0), 2)
    return (
        str(row.get("date", "")).strip() == str(del_rec.get("date", "")).strip()
        and str(row.get("description", "")).strip() == str(del_rec.get("description", "")).strip()
        and abs(r_amt - d_amt) < 0.01
    )


@st.cache_data(show_spinner=False)
def _cached_load_merged_db(db_path, db_mtime, apply_updates):
    raw = _cached_read_sqlite_namespace(db_path, db_mtime, "main", _schema_tuple(SHEETS_SCHEMA))
    db = {k: v.copy() for k, v in raw.items()}
    if apply_updates:
        u_raw = _cached_read_sqlite_namespace(db_path, db_mtime, "upd", _schema_tuple(UPDATES_SCHEMA))
        db = apply_user_updates_to_db(db, {k: v.copy() for k, v in u_raw.items()})
    return db


@st.cache_data(show_spinner=False)
def _cached_export_excel_bytes(db_path, mtime, which):
    if which == "main":
        return _export_workbook_bytes(load_db(apply_updates=True), SHEETS_SCHEMA)
    return _export_workbook_bytes(load_updates_db(), UPDATES_SCHEMA)


def get_app_setting(db_dict, key, default=""):
    s_df = db_dict.get("App_Settings", pd.DataFrame())
    if s_df is None or s_df.empty or "key" not in s_df.columns:
        return default
    m = s_df[s_df["key"].astype(str) == str(key)]
    if m.empty:
        return default
    val = m.iloc[-1]["value"]
    return default if pd.isna(val) or str(val).strip() == "" else str(val).strip()


def get_app_setting_float(db_dict, key, default=0.0):
    raw = get_app_setting(db_dict, key, "")
    try:
        return float(raw) if raw != "" else float(default)
    except Exception:
        return float(default)


def get_json_setting(db_dict, key, default):
    try:
        v = json.loads(get_app_setting(db_dict, key, ""))
        return v if isinstance(v, type(default)) else default
    except Exception:
        return default


def category_moves(db_dict):
    """Erased category -> the category its transactions moved to (followed to the end of a chain)."""
    moves = {str(k): str(v) for k, v in get_json_setting(db_dict, "category_moves", {}).items() if str(k) != str(v)}
    out = {}
    for k in moves:
        seen, v = {k}, moves[k]
        while v in moves and v not in seen:
            seen.add(v)
            v = moves[v]
        out[k] = v
    return out


def save_app_settings(settings, commit_msg="Update App_Settings"):
    u_curr = load_updates_db()
    s_df = u_curr["App_Settings"]
    s_df = s_df[~s_df["key"].astype(str).isin([str(k) for k in settings])]
    add = pd.DataFrame([{"key": str(k), "value": str(v)} for k, v in settings.items()])
    u_curr["App_Settings"] = pd.concat([s_df, add], ignore_index=True)
    write_updates_db(u_curr, commit_msg=commit_msg)


def upsert_transaction_updates(u_db, new_update_rows):
    if not new_update_rows:
        return u_db
    cols = UPDATES_SCHEMA["Transaction_Updates"]
    add_df = pd.DataFrame(new_update_rows)
    for c in cols:
        if c not in add_df.columns:
            add_df[c] = ""
    merged = pd.concat([u_db["Transaction_Updates"], add_df[cols]], ignore_index=True)
    u_db["Transaction_Updates"] = merged.drop_duplicates(subset=["tx_fingerprint"], keep="last").reset_index(drop=True)
    return u_db


def _edit_val(r, c):
    v = r.get(c, "") if hasattr(r, "get") else ""
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()


def exp_update_row(r, now_iso, **overrides):
    """Builds a Transaction_Updates row from a (merged) expense row, with optional field overrides."""
    d = {
        "tx_fingerprint": make_tx_fingerprint(r, "Expense"),
        "tx_id": int(pd.to_numeric(r.get("id"), errors="coerce") or 0),
        "date": str(r.get("date", "")),
        "original_merchant": str(r.get("original_merchant", "") or r.get("description", "")),
        "amount": float(pd.to_numeric(r.get("amount"), errors="coerce") or 0.0),
        "payment_method": str(r.get("payment_method", "")),
        "category": str(r.get("category", "")),
        "is_savings": int(pd.to_numeric(r.get("is_savings"), errors="coerce") or 0),
        "savings_account": str(r.get("savings_account", "") or ""),
        "savings_type": str(r.get("savings_type", "") or "General Savings"),
        "trip_name": str(r.get("trip_name", "") or ""),
        "updated_at": now_iso,
        **{c: _edit_val(r, c) for c in _TX_EDIT_COLS},
    }
    d.update(overrides)
    d["tx_type"] = "Savings" if int(d["is_savings"]) == 1 else "Expense"
    return d


def inc_update_row(r, now_iso, **overrides):
    d = {
        "tx_fingerprint": make_tx_fingerprint(r, "Income"),
        "tx_type": "Income",
        "tx_id": int(pd.to_numeric(r.get("id"), errors="coerce") or 0),
        "date": str(r.get("date", "")),
        "original_merchant": str(r.get("description", "")),
        "amount": float(pd.to_numeric(r.get("amount"), errors="coerce") or 0.0),
        "payment_method": str(r.get("payment_method", "") or ""),
        "category": str(r.get("category", "")),
        "is_savings": int(pd.to_numeric(r.get("is_savings"), errors="coerce") or 0),
        "savings_account": str(r.get("savings_account", "") or ""),
        "savings_type": str(r.get("savings_type", "") or "General Savings"),
        "trip_name": "",
        "updated_at": now_iso,
        **{c: _edit_val(r, c) for c in _TX_EDIT_COLS},
    }
    d.update(overrides)
    return d


def next_id(df):
    if df is None or df.empty or "id" not in df.columns:
        return 1
    max_val = pd.to_numeric(df["id"], errors="coerce").max()
    return int(max_val) + 1 if pd.notna(max_val) else 1


def _ensure_named_row(u_db, sheet, name, extra=None):
    df = u_db[sheet]
    if name and name not in df["name"].astype(str).tolist():
        row = {"id": next_id(df), "name": name}
        row.update(extra or {})
        u_db[sheet] = pd.concat([df, pd.DataFrame([row])], ignore_index=True)


def _upsert_rule(u_db, pattern, category, is_sav, sav_acc, sav_type):
    r_df = u_db["Custom_Rules"]
    r_df = r_df[r_df["merchant_pattern"].astype(str).str.strip().str.lower() != pattern.strip().lower()]
    new_rule = pd.DataFrame([{
        "id": next_id(r_df),
        "merchant_pattern": pattern,
        "assigned_category": category,
        "is_savings": int(is_sav),
        "savings_account": sav_acc,
        "savings_type": sav_type,
    }])
    u_db["Custom_Rules"] = pd.concat([r_df, new_rule], ignore_index=True)


# ==============================================================================
# 3E. FORECASTING, GOAL SIMULATION & RECURRING DETECTION
# ==============================================================================
def fit_ols_line(y_vals):
    n = len(y_vals)
    if n == 0:
        return 0.0, 0.0
    if n == 1:
        return 0.0, float(y_vals[0])
    x_mean = (n - 1) / 2.0
    y_mean = sum(y_vals) / n
    num = sum((i - x_mean) * (y_vals[i] - y_mean) for i in range(n))
    den = sum((i - x_mean) ** 2 for i in range(n))
    slope = (num / den) if den > 0 else 0.0
    return float(slope), float(y_mean - slope * x_mean)


def resolve_savings_account_label(row):
    acc = str(row.get("savings_account", "") or "").strip()
    stype = str(row.get("savings_type", "") or "").strip()
    acc_generic = (not acc) or (acc.lower() in ("nan", "none", "general savings"))
    stype_generic = (not stype) or (stype.lower() in ("nan", "none", "general savings"))
    if not acc_generic and not stype_generic and acc.lower() != stype.lower():
        return f"{acc} ({stype})"
    if not acc_generic:
        return acc
    if not stype_generic:
        return stype
    return "General Savings"


def _sample_std(vals):
    n = len(vals)
    if n < 2:
        return 0.0
    m = sum(vals) / n
    return math.sqrt(sum((v - m) ** 2 for v in vals) / (n - 1))


def compute_cashflow_projection(exp_y_hist, inc_y_hist, last_ym_str, n_months, conf_z=1.0, opt_pess=0.0, monthly_savings=0.0):
    """
    Projects future months from the chosen history (the selected months).
    Error bars come from the month-to-month variance of that history:
      - a single future month varies by sd = s * sqrt(1 + 1/n)   (s = sample std, n = months of history;
        the 1/n term is the uncertainty of the average itself)
      - error bar = conf_z * sd, for expenses and income separately.
    For the cumulative cash path (Goals) the spread grows like sd_cum(k) = s_net * sqrt(k + k^2 / n):
    monthly noise averages out (sqrt k), but an error in the average repeats every month (k / sqrt n).
    net_low / net_high are per-month amounts whose running total follows that band.
    - opt_pess: -100 (pessimistic) .. +100 (optimistic) moves the projection inside the error bars.
    """
    exp_clean = [max(0.0, float(v)) for v in (exp_y_hist or [])]
    inc_clean = [max(0.0, float(v)) for v in (inc_y_hist or [])]
    exp_avg = (sum(exp_clean) / len(exp_clean)) if exp_clean else 0.0
    inc_avg = (sum(inc_clean) / len(inc_clean)) if inc_clean else 0.0
    exp_std, inc_std = _sample_std(exp_clean), _sample_std(inc_clean)
    n_e, n_i = max(1, len(exp_clean)), max(1, len(inc_clean))
    e_slope, e_int = fit_ols_line(exp_clean)
    i_slope, i_int = fit_ols_line(inc_clean)

    z = max(0.0, float(conf_z))
    p_f = max(-1.0, min(1.0, float(opt_pess) / 100.0))
    exp_err = z * exp_std * math.sqrt(1.0 + 1.0 / n_e)
    inc_err = z * inc_std * math.sqrt(1.0 + 1.0 / n_i)
    net_var = exp_std ** 2 + inc_std ** 2
    n_net = max(1, min(n_e, n_i))

    def sd_cum(k):
        return z * math.sqrt(net_var * (k + k * k / n_net)) if k > 0 else 0.0

    full_steps = int(math.floor(max(0.0, float(n_months))))
    frac_rem = max(0.0, float(n_months) - full_steps)
    total_steps = full_steps + (1 if frac_rem > 1e-6 else 0)
    try:
        base_period = pd.Period(last_ym_str, freq="M")
    except Exception:
        base_period = pd.Period(datetime.date.today().strftime("%Y-%m"), freq="M")

    keys = ("future_yms", "exp_proj", "exp_err", "exp_low", "exp_high", "inc_proj", "inc_err",
            "sav_proj", "net_proj", "net_low", "net_high")
    out = {k: [] for k in keys}
    exp_sum = inc_sum = sav_sum = 0.0
    eb, ib, sb = max(0.0, exp_avg), max(0.0, inc_avg), max(0.0, float(monthly_savings))
    ep = max(0.0, eb - p_f * exp_err)
    ip = max(0.0, ib + p_f * inc_err)
    for step in range(1, total_steps + 1):
        weight = frac_rem if (step == total_steps and frac_rem > 1e-6) else 1.0
        out["future_yms"].append(str(base_period + step))
        out["exp_proj"].append(ep)
        out["exp_err"].append(exp_err)
        out["exp_low"].append(max(0.0, ep - exp_err))
        out["exp_high"].append(ep + exp_err)
        out["inc_proj"].append(ip)
        out["inc_err"].append(inc_err)
        out["sav_proj"].append(sb)
        net = ip - ep - sb
        d_band = sd_cum(step) - sd_cum(step - 1)
        out["net_proj"].append(net)
        out["net_low"].append(net - d_band)   # pessimistic path (bottom of the error band)
        out["net_high"].append(net + d_band)  # optimistic path (top of the error band)
        exp_sum += ep * weight
        inc_sum += ip * weight
        sav_sum += sb * weight

    out.update({
        "hist_exp_trend": [max(0.0, e_int + e_slope * i) for i in range(len(exp_clean))],
        "hist_inc_trend": [max(0.0, i_int + i_slope * i) for i in range(len(inc_clean))],
        "exp_avg": exp_avg,
        "inc_avg": inc_avg,
        "exp_std": exp_std,
        "inc_std": inc_std,
        "exp_err_m": exp_err,
        "inc_err_m": inc_err,
        "exp_sum": exp_sum,
        "inc_sum": inc_sum,
        "sav_sum": sav_sum,
        "net_sum": inc_sum - exp_sum - sav_sum,
    })
    return out


CONF_OPTIONS = {1: "±1σ (68%)", 2: "±2σ (95%)"}


def months_until(due_date, today):
    days_left = (due_date - today).days
    return days_left, max(0, int(math.floor(max(0, days_left) / 30.4375)))


def simulate_goal_allocation(goals, start_cash, net_monthly):
    """
    Priority waterfall over the projected cash path.
    Cash path: traj[0] = cash now, traj[k] = cash after k projected months.
    Goals are processed High -> Medium -> Low (then by due date), so cash is claimed by higher-priority goals
    first even when they are due later. Each goal is a withdrawal of its target at its due month; it is "met" if
    that withdrawal never pushes the remaining cash path below zero before every higher-priority goal has been
    paid (including delayed ones). Unmet goals are scheduled at the earliest month they become affordable (their
    ETA) and keep that claim, so lower-priority goals cannot spend money a higher-priority goal is waiting for.
    """
    adj = [float(start_cash)]
    for n in net_monthly:
        adj.append(adj[-1] + float(n))
    horizon = len(adj) - 1
    last_due = max([0] + [max(0, min(horizon, int(g["due_m"]))) for g in goals])
    protect_until = last_due  # extended to the ETA of any delayed higher-priority goal

    def free_cash_at(x):
        # Cash that can leave at month x without breaking any higher-priority obligation already scheduled
        return min(adj[x: max(protect_until, x) + 1])

    order = sorted(goals, key=lambda g: (PRIORITY_RANK.get(g["priority"], 1), g["due_m"], g["name"]))
    results = {}
    for rank, g in enumerate(order, start=1):
        m = max(0, min(horizon, int(g["due_m"])))
        target = float(g["target"])
        avail = free_cash_at(m)
        met = avail >= target - 0.5
        eta_m = m if met else None
        if not met:
            for m2 in range(m + 1, horizon + 1):
                if free_cash_at(m2) >= target - 0.5:
                    eta_m = m2
                    break
        if eta_m is not None:
            for k in range(eta_m, horizon + 1):
                adj[k] -= target
            protect_until = max(protect_until, eta_m)
        results[g["name"]] = {
            "met": met,
            "available": max(0.0, avail),
            "shortfall": max(0.0, target - avail),
            "due_m": m,
            "eta_m": eta_m,
            "rank": rank,
        }
    return results, adj


def allocate_current_cash(goals, cash):
    """Fills goals with today's liquid cash in priority order (High first)."""
    remaining = max(0.0, float(cash))
    out = {}
    for g in sorted(goals, key=lambda g: (PRIORITY_RANK.get(g["priority"], 1), g["due_m"], g["name"])):
        a = min(float(g["target"]), remaining)
        out[g["name"]] = a
        remaining -= a
    return out


def make_goal_pie_svg(pct_val, color_hex="#10b981", text_col="#0f172a", track_col="rgba(148,163,184,0.25)", size=66):
    pct = max(0.0, min(100.0, float(pct_val)))
    s = int(size)
    c = s / 2.0
    sw = max(6.0, round(s * 0.11, 1))
    r = c - sw - 2.0
    circ = 2.0 * math.pi * r
    dash = circ * (pct / 100.0)
    gap = max(0.0, circ - dash)
    font_sz = max(11, int(round(s * 0.19)))
    return (
        f'<svg width="{s}" height="{s}" viewBox="0 0 {s} {s}" xmlns="http://www.w3.org/2000/svg">'
        f'<circle cx="{c:.1f}" cy="{c:.1f}" r="{r:.1f}" fill="none" stroke="{track_col}" stroke-width="{sw}"/>'
        f'<circle cx="{c:.1f}" cy="{c:.1f}" r="{r:.1f}" fill="none" stroke="{color_hex}" stroke-width="{sw}" '
        f'stroke-linecap="round" stroke-dasharray="{dash:.2f} {gap:.2f}" transform="rotate(-90 {c:.1f} {c:.1f})"/>'
        f'<text x="{c:.1f}" y="{c + font_sz * 0.34:.1f}" text-anchor="middle" fill="{text_col}" font-size="{font_sz}" '
        f'font-weight="800" font-family="system-ui, -apple-system, sans-serif">{pct:.0f}%</text></svg>'
    )


GOAL_BRIGHT_PALETTE = [
    "#06b6d4", "#ec4899", "#65a30d", "#f97316", "#a855f7", "#eab308", "#10b981", "#0ea5e9",
    "#f43f5e", "#14b8a6", "#d946ef", "#22c55e", "#6366f1", "#ca8a04", "#ea580c", "#3b82f6",
]


def goal_card_html(d, badges=False):
    """HTML of one goal card. With badges=True, parts get numbers drawn outside the card with leader lines (Goals info popup)."""
    def b(n, side="l"):
        return f' data-gi="{n}" data-gs="{side}"' if badges else ""

    gap_l, gap_v = d["gap"]
    return squash_html(f"""
    <div class="ft-card goal-card{' goal-open' if d.get('open') else ''}"{f' data-ftcard="{d["ftid"]}"' if d.get('ftid') else ''} style="{_bl()}-color:{d['col']};">
        <div class="goal-top">
            <div class="goal-info">
                <div class="goal-sub"{b(1)}><span class="prio-dot" style="background:{d['p_col']};"></span><span style="color:{d['p_col']} !important;">{d['priority']}</span> · Due {d['due_lbl']} · {d['time_lbl']}</div>
                <div class="goal-title" style="color:{d['col']} !important;"{b(2)}>{esc(d['name'])}</div>
                <div class="goal-target"{b(3)}>₪{d['target']:,.0f}</div>
                <div{b(4)}><span class="ft-pill" style="background:{d['s_bg']};color:{d['s_fg']} !important;">{d['status']}</span><span class="goal-meta">{d['conf']}</span></div>
                <div class="goal-meta"{b(5)}>{d['eta_lbl']}</div>
            </div>
            <div class="goal-pie" title="{tr('Projected funding at the due date')}"{b(6, "r")}>
                {make_goal_pie_svg(d['fill_pct'], color_hex=d['col'], text_col=THEME['text_main'], track_col=THEME['pie_track'])}
            </div>
        </div>
        <div class="goal-kpis">
            <div class="goal-kpi"{b(7, "b")}><div class="goal-kpi-l">Filled today</div><div class="goal-kpi-v">₪{d['filled_now']:,.0f}</div></div>
            <div class="goal-kpi"{b(8, "b")}><div class="goal-kpi-l">Free at due</div><div class="goal-kpi-v">₪{d['free_at_due']:,.0f}</div></div>
            <div class="goal-kpi"{b(9, "b")}><div class="goal-kpi-l">{gap_l}</div><div class="goal-kpi-v">{gap_v}</div></div>
        </div>
        {d.get('tap_hint', '')}
        {d.get('tips_html', '')}
    </div>
    """)


def get_unique_goal_color(goal_name, used_colors):
    seed = 2166136261
    for ch in str(goal_name or ""):
        seed = ((seed ^ ord(ch)) * 16777619) & 0xFFFFFFFF
    n_pal = len(GOAL_BRIGHT_PALETTE)
    for offset in range(n_pal):
        cand = GOAL_BRIGHT_PALETTE[(seed % n_pal + offset) % n_pal]
        if cand not in used_colors:
            used_colors.add(cand)
            return cand
    return GOAL_BRIGHT_PALETTE[seed % n_pal]


def _normalize_merchant(s):
    s = str(s or "").lower()
    s = re.sub(r"\(#.*?#\)", " ", s)
    s = re.sub(r"\(.*?(refund|credit).*?\)", " ", s)
    s = re.sub(r"\d+", " ", s)
    s = re.sub(r"[^\w֐-׿ ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


# Everyday spending repeats at the same shops but isn't a bill, so it never counts as recurring.
REC_EXCLUDED_CATEGORIES = {
    "Dining & Entertainment",
    "Groceries & Household Food",
    "Retail, Clothing & Home",
    "IDF Canteens (Kaveret)",
}
# Bills: the same merchant charging again is enough, even when the amount moves a lot (electricity, water, tuition).
REC_BILL_CATEGORIES = {
    "Housing & Utilities",
    "Education & Academics",
}
# Every other category counts only when the amounts are steady (subscriptions, insurance, phone plans, loans).

# Cafés and canteens filed under another category (e.g. a college cafeteria under Education) are everyday spending too
_REC_CAFE_WORDS = {"קפה", "קפיטריה", "קפטריה", "מזנון", "cafe", "coffee", "cafeteria", "canteen"}

# Words that say nothing about who the merchant is, so they don't decide whether two names match
_REC_NAME_STOPWORDS = {
    "חב", "חברת", "חברה", "בע", "בעמ", "מ", "ישראל", "לישראל", "בישראל", "סניף", "תשלום", "תשלומים", "הוראת", "קבע",
    "ltd", "inc", "llc", "co", "com", "www", "il", "the", "of", "and", "israel", "payment", "paypal", "pp", "sq",
    "google", "apple", "amazon", "online", "store", "shop", "market", "services", "service",
}


def _rec_name_tokens(key):
    """The meaningful words of a normalized merchant name; a leading Hebrew 'ה' (the) is dropped from long words."""
    out = set()
    for t in str(key).split():
        if len(t) >= 5 and t[0] == "ה" and "֐" <= t[1] <= "׿":
            t = t[1:]
        if len(t) >= 2 and t not in _REC_NAME_STOPWORDS:
            out.add(t)
    return frozenset(out)


def _group_similar_merchants(keys_by_cat):
    """Maps each merchant key to a group key. Within one category, names group together when they are the same,
    or when every meaningful word of one name also appears in the other
    (e.g. "חברת החשמל לישראל בע" and "חב' חשמל דן חשבונות")."""
    group = {}
    for cat, keys in keys_by_cat.items():
        toks = {k: _rec_name_tokens(k) for k in keys}
        parent = {k: k for k in keys}

        def find(k):
            while parent[k] != k:
                parent[k] = parent[parent[k]]
                k = parent[k]
            return k

        ks = sorted(keys)
        for i, a in enumerate(ks):
            for b in ks[i + 1:]:
                ta, tb = toks[a], toks[b]
                if ta and tb and (ta <= tb or tb <= ta):
                    parent[find(a)] = find(b)
        for k in keys:
            group[(cat, k)] = find(k)
    return group


def detect_recurring_charges(exp_df, ref_date=None):
    """Finds bills and subscriptions: the same merchant (or a similar name) charged again and again, however far apart.
    Everyday spending (dining, groceries, shopping, canteens) is left out. Outside the bill categories the amounts must be steady."""
    cols = ["key", "name", "category", "gap_days", "typical", "monthly_equiv", "count", "first", "last", "next", "active", "txs"]
    if exp_df is None or exp_df.empty:
        return pd.DataFrame(columns=cols)
    df = exp_df[(exp_df["is_savings"] == 0) & exp_df["date_dt"].notna() & (exp_df["amount"].astype(float) > 0)].copy()
    df = df[~df["category"].isin(REC_EXCLUDED_CATEGORIES)]
    if df.empty:
        return pd.DataFrame(columns=cols)
    df["mkey"] = df["original_merchant"].where(df["original_merchant"].astype(str).str.strip() != "", df["description"]).map(_normalize_merchant)
    df = df[(df["mkey"] != "") & ~df["mkey"].map(lambda k: bool(set(k.split()) & _REC_CAFE_WORDS))]
    if df.empty:
        return pd.DataFrame(columns=cols)
    # Each merchant belongs to the category most of its charges have
    mcat = df.groupby("mkey")["category"].agg(lambda s: s.mode().iat[0] if not s.mode().empty else "")
    keys_by_cat = {}
    for k, c in mcat.items():
        keys_by_cat.setdefault(c, []).append(k)
    gmap = _group_similar_merchants(keys_by_cat)
    df["gkey"] = [gmap[(mcat[k], k)] for k in df["mkey"]]
    df["gcat"] = df["mkey"].map(mcat)
    ref = pd.Timestamp(ref_date) if ref_date is not None else df["date_dt"].max()
    out = []
    for (gkey, cat), g in df.groupby(["gkey", "gcat"]):
        if len(g) < 3 or g["ym"].nunique() < 3:
            continue
        g = g.sort_values("date_dt")
        amounts = g["amount"].astype(float)
        med_amt = float(amounts.median())
        if cat not in REC_BILL_CATEGORIES:
            mad = float((amounts - med_amt).abs().median())
            if mad > max(0.2 * med_amt, 5.0):
                continue
        dates = g["date_dt"].drop_duplicates()
        gaps = dates.diff().dt.days.dropna()
        if gaps.empty:
            continue
        med_gap = max(1.0, float(gaps.median()))
        last = dates.max()
        out.append({
            "key": f"{cat}|{gkey}",
            "name": str(g.iloc[-1]["description"]),
            "category": cat,
            "gap_days": med_gap,
            "typical": med_amt,
            "monthly_equiv": med_amt * 30.4375 / med_gap,
            "count": int(len(g)),
            "first": dates.min(),
            "last": last,
            "next": last + pd.Timedelta(days=int(round(med_gap))),
            "active": bool((ref - last).days <= med_gap * 1.6 + 5),
            # Every charge grouped under this merchant (same matching the detector used), newest first
            "txs": [
                {"date": str(t["date"]), "description": str(t["description"]), "amount": float(t["amount"]),
                 "payment_method": str(t.get("payment_method", "") or "")}
                for _, t in g.sort_values("date_dt", ascending=False).iterrows()
            ],
        })
    if not out:
        return pd.DataFrame(columns=cols)
    return pd.DataFrame(out).sort_values(["active", "monthly_equiv"], ascending=[False, False]).reset_index(drop=True)


# ==============================================================================
# 4. CATEGORIZATION & STATEMENT PARSING (ISRACARD, FIBI BANK, HEVER PDF, GENERIC)
# ==============================================================================
STANDARD_CATEGORIES = list(CATEGORY_META.keys())


def insert_ignore_expenses(df_to_insert, db):
    if df_to_insert.empty:
        return 0
    df_to_insert = df_to_insert.copy()
    exp_df = db["Expenses"].copy()
    cols = SHEETS_SCHEMA["Expenses"]
    for c in cols:
        if c not in df_to_insert.columns:
            df_to_insert[c] = 0 if c == "is_savings" else ("General Savings" if c == "savings_type" else "")

    existing_vouchers = set()
    existing_fallback_counts = {}
    for _, r in exp_df.iterrows():
        pm = str(r.get("payment_method", "")).strip()
        v_id = clean_voucher(r.get("voucher_id", ""))
        if v_id:
            existing_vouchers.add((pm, v_id))
        fb_key = (
            str(r.get("date", "")).strip(),
            str(r.get("original_merchant", "")).strip(),
            round(float(pd.to_numeric(r.get("amount"), errors="coerce") or 0.0), 2),
            pm,
        )
        existing_fallback_counts[fb_key] = existing_fallback_counts.get(fb_key, 0) + 1

    batch_fallback_seen = {}
    new_rows = []
    cur_id = next_id(exp_df)
    for _, r in df_to_insert.iterrows():
        pm = str(r.get("payment_method", "")).strip()
        v_id = clean_voucher(r.get("voucher_id", ""))
        fb_key = (
            str(r.get("date", "")).strip(),
            str(r.get("original_merchant", "")).strip(),
            round(float(pd.to_numeric(r.get("amount"), errors="coerce") or 0.0), 2),
            pm,
        )
        is_fibi_bank = (pm == "Bank Account (FIBI)") or v_id.startswith("FIBI-")
        if v_id and not is_fibi_bank:
            if (pm, v_id) in existing_vouchers:
                continue
            existing_vouchers.add((pm, v_id))
        else:
            # Banks reuse short reference numbers, so FIBI rows are de-duplicated by (date, merchant, amount, account) counts
            seen_in_batch = batch_fallback_seen.get(fb_key, 0) + 1
            batch_fallback_seen[fb_key] = seen_in_batch
            if seen_in_batch <= existing_fallback_counts.get(fb_key, 0):
                continue
            existing_fallback_counts[fb_key] = seen_in_batch

        row_dict = {c: r[c] for c in cols if c != "id"}
        row_dict["voucher_id"] = v_id
        row_dict["id"] = cur_id
        cur_id += 1
        new_rows.append(row_dict)

    if new_rows:
        db["Expenses"] = pd.concat([exp_df, pd.DataFrame(new_rows)[cols]], ignore_index=True)
    return len(new_rows)


def insert_ignore_incomes(df_to_insert, db):
    if df_to_insert.empty:
        return 0
    df_to_insert = df_to_insert.copy()
    inc_df = db["Incomes"].copy()
    cols = SHEETS_SCHEMA["Incomes"]
    for c in cols:
        if c not in df_to_insert.columns:
            df_to_insert[c] = 0 if c == "is_savings" else ("General Savings" if c == "savings_type" else "")

    def _key(r):
        return (
            str(r.get("date", "")).strip(),
            str(r.get("description", "")).strip(),
            round(float(pd.to_numeric(r.get("amount"), errors="coerce") or 0.0), 2),
        )

    existing_counts = {}
    for _, r in inc_df.iterrows():
        k = _key(r)
        existing_counts[k] = existing_counts.get(k, 0) + 1

    batch_seen = {}
    new_rows = []
    cur_id = next_id(inc_df)
    for _, r in df_to_insert.iterrows():
        k = _key(r)
        seen = batch_seen.get(k, 0) + 1
        batch_seen[k] = seen
        if seen <= existing_counts.get(k, 0):
            continue
        existing_counts[k] = seen
        row_dict = {c: r[c] for c in cols if c != "id"}
        row_dict["id"] = cur_id
        cur_id += 1
        new_rows.append(row_dict)

    if new_rows:
        db["Incomes"] = pd.concat([inc_df, pd.DataFrame(new_rows)[cols]], ignore_index=True)
    return len(new_rows)


def get_custom_rules_from_db(db):
    rules_df = db.get("Custom_Rules", pd.DataFrame())
    rule_dict = {}
    if rules_df is not None and not rules_df.empty:
        for _, r in rules_df.iterrows():
            pat = str(r.get("merchant_pattern", "")).strip().lower()
            if pat:
                rule_dict[pat] = {
                    "category": str(r.get("assigned_category", "")),
                    "is_savings": int(pd.to_numeric(r.get("is_savings"), errors="coerce") or 0),
                    "savings_account": str(r.get("savings_account", "") or ""),
                    "savings_type": str(r.get("savings_type", "") or "General Savings"),
                }
    return rule_dict


def apply_rule_engine(row, custom_rules=None):
    orig_m = str(row.get("original_merchant", "")).strip()
    m = str(row.get("description", "")).strip()
    pm = str(row.get("payment_method", "")).strip()

    if custom_rules:
        for pat, info in custom_rules.items():
            if pat and (pat in orig_m.lower() or pat in m.lower()):
                return info["category"], info["is_savings"], info["savings_account"], info["savings_type"]

    is_sav, sav_acc, sav_type = 0, "", "General Savings"
    has = lambda keys: any(k in orig_m or k in m for k in keys)

    if has(["חיסכון", "פקדון", "הפקדה לחיסכון", "קופת גמל", "קרן השתלמות", "השקעות"]):
        if has(["קופת גמל", "קרן השתלמות"]):
            sav_type = "Pension & Provident (קופת גמל / השתלמות)"
        elif has(["פקדון"]):
            sav_type = "Short-Term Bank Deposit (פקדון)"
        elif has(["השקעות"]):
            sav_type = "Long-Term Investment (Stocks / ETFs)"
        return "Savings & Investments", 1, "General Savings", sav_type

    if has(["מש - קר", "מש-קר", "נאייקס", "הגלגל של שרדר", "קטרינה", "אילנס", "סונול", "דלק"]):
        return "Dining & Entertainment", is_sav, sav_acc, sav_type
    if has(["הבינלאומי"]):
        return "Financial Transfers & Banking", is_sav, sav_acc, sav_type
    if has(["שלומי שם טוב", "אורן ציוני", "מדיקר", "מייבן", "MAYVEN", "ליפט", "הראל", "נאטורפיל", "BEFF", "BE"]):
        return "Health, Hygiene & Beauty", is_sav, sav_acc, sav_type
    if has(["פספורטכארד", "TAP", "EL AL", "FLYNORSE", "WIZZ", "RENTALCARS", "רכבת ישראל", "PANGO", "CELLOPARK"]):
        return "Travel, Transport & Aviation", is_sav, sav_acc, sav_type
    if has(["קסטרו", "אורבניקה", "רוברטו", "FOX", "אופטיקה הלפרין", "דקאתלון", "ריקושט"]):
        return "Retail, Clothing & Home", is_sav, sav_acc, sav_type
    if pm == "Bank Account (FIBI)" and ("משיכת שיק" in orig_m or "1251" in orig_m):
        return "Housing & Utilities", is_sav, sav_acc, sav_type
    if any(k in orig_m for k in ["עירית גבעתיים", "עיריית רמת גן", "מי גבעתיים", "חברת החשמל", "פרטנר"]):
        return "Housing & Utilities", is_sav, sav_acc, sav_type
    if pm == "Bank Account (FIBI)" and has(["העברה מהחשבון", "רכישת מטח", "מס ר.זכות", "עמלת"]):
        return "Financial Transfers & Banking", is_sav, sav_acc, sav_type
    if has(["BIT", "ביט", "PAYBOX", "פייבוקס"]):
        return "Peer-to-Peer Transfers", is_sav, sav_acc, sav_type
    if has(["אפקה", "טכניון", "4Chef"]):
        return "Education & Academics", is_sav, sav_acc, sav_type
    if has(["כוורת"]):
        return "IDF Canteens (Kaveret)", is_sav, sav_acc, sav_type
    if has(["חבר", "טעמים"]):
        return "Hever Services & Vouchers", is_sav, sav_acc, sav_type
    if has(["CARREFOUR", "שופרסל", "רמי לוי", "יוחננוף", "טיב טעם", "AM:PM", "סופר פארם", "מהשדה"]):
        return "Groceries & Household Food", is_sav, sav_acc, sav_type
    if has(["מקדונלד", "ג'ירף", "גולדה", "משלוחה", "Wolt", "לאגר הרצל", "ארומה", "קפה", "בר", "פיצה"]):
        return "Dining & Entertainment", is_sav, sav_acc, sav_type
    if has(["JUSTDIGGIT", "PADDLE", "SONGSTERR", "SPOTIFY", "AMAZON", "GOOGLE"]):
        return "Foreign & Online Shopping", is_sav, sav_acc, sav_type

    assigned_cat = str(row.get("category", "")).strip() or "Retail, Clothing & Home"
    return assigned_cat, is_sav, sav_acc, sav_type


def categorize_income(description):
    desc_str = str(description).strip()
    if 'מופ"ת' in desc_str or "מופת" in desc_str:
        return "Paycheck"
    if any(k in desc_str for k in ["זיכוי", "החזר", "ביטול", "refund", "credit"]):
        return "Refunds & Reimbursements"
    return "Other Income"


def detect_isracard_pm(df, filename):
    top_text = " ".join(df.iloc[:10].fillna("").astype(str).values.flatten())
    combined = f"{top_text} {filename}"
    if "2315" in combined or "אמריקן אקספרס" in combined:
        return "Amex Gold 2315"
    if "2695" in combined:
        return "Mastercard 2695"
    if "4772" in combined:
        return "Platinum 4772"
    m_card = re.search(r"-\s*(\d{4})\b", top_text)
    if m_card:
        return f"Card {m_card.group(1)}"
    return "Platinum 4772"


def _finalize_expense_record(record, custom_rules):
    c_cat, is_s, s_acc, s_type = apply_rule_engine(record, custom_rules=custom_rules)
    record["category"] = c_cat
    record["is_savings"] = is_s
    record["savings_account"] = s_acc
    record["savings_type"] = s_type
    return record


def _find_fibi_header(df):
    for idx, row in df.iterrows():
        row_vals = [str(v).strip() for v in row.values if pd.notna(v)]
        if (
            any("תיאור" in v or "תאור" in v for v in row_vals)
            and any("תאריך" in v for v in row_vals)
            and any("חובה" in v or "זכות" in v for v in row_vals)
        ):
            return idx
    return None


def _map_generic_columns(columns):
    """Maps a generic spreadsheet's headers to OKwallet fields. The first matching amount column wins."""
    col_map = {}
    used = set()
    for c in columns:
        cl = str(c).strip().lower()
        target = None
        if "date" in cl or "תאריך" in cl:
            target = "date"
        elif any(k in cl for k in ["desc", "merchant", "תיאור", "תאור", "שם בית עסק"]):
            target = "description"
        elif "cat" in cl or "קטגוריה" in cl:
            target = "category"
        elif any(k in cl for k in ["payment", "pm", "אמצעי תשלום", "כרטיס"]):
            target = "payment_method"
        elif any(k in cl for k in ["income", "הכנסה", "זכות"]):
            target = "income_amount"
        elif any(k in cl for k in ["expense", "הוצאה", "amount", "סכום", "חובה", "₪"]):
            target = "amount"
        elif "curr" in cl or "מטבע" in cl:
            target = "currency"
        elif "voucher" in cl or "שובר" in cl:
            target = "voucher_id"
        elif "trip" in cl or "טיול" in cl:
            target = "trip_name"
        elif "note" in cl or "הערות" in cl:
            target = "notes"
        elif "hever" in cl or "order" in cl:
            target = "hever_order_id"
        if target and target not in used:
            col_map[c] = target
            used.add(target)
    return col_map


# ---- User-defined sources: the user points out which column holds what, once per bank / card layout ----
SOURCE_FIELDS_GUESS = {
    "date": ["transaction date", "date", "תאריך עסקה", "תאריך העסקה", "תאריך"],
    "description": ["description", "merchant", "payee", "details", "narrative", "name", "שם בית העסק", "שם בית עסק",
                    "בית עסק", "תיאור", "תאור", "פרטים"],
    "amount": ["amount", "sum", "סכום חיוב", "סכום", "total", "value"],
    "debit": ["debit", "withdrawal", "money out", "paid out", "outflow", "חובה", "הוצאה"],
    "credit": ["credit", "deposit", "money in", "paid in", "inflow", "זכות", "הכנסה"],
    "currency": ["currency", "curr", "מטבע"],
    "category": ["category", "קטגוריה", "ענף"],
    "reference": ["reference", "ref", "transaction id", "voucher", "אסמכתא", "שובר", "id"],
    "notes": ["notes", "memo", "comment", "הערות"],
}
SOURCE_CURRENCIES = ["ILS", "USD", "EUR", "GBP", "PLN"]


def _cell_str(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    s_ = str(v).strip()
    return "" if s_.lower() in ("nan", "none", "nat") else s_


def guess_header_row(raw, max_scan=40):
    """First row (of the first 40) that looks like column titles: mostly text and nearly as wide as the table."""
    scan = raw.head(max_scan)
    widths = [sum(1 for v in r if _cell_str(v)) for r in scan.itertuples(index=False)]
    max_w = max(widths) if widths else 0
    for i, r in enumerate(scan.itertuples(index=False)):
        vals = [_cell_str(v) for v in r if _cell_str(v)]
        if len(vals) < max(2, 0.7 * max_w):
            continue
        texty = sum(1 for v in vals if not re.fullmatch(r"[\d\s.,/\-:₪$€£()%+]+", v))
        if texty / len(vals) >= 0.6:
            return i
    return 0


def header_signature(raw, h):
    return "|".join(_cell_str(v).lower() for v in raw.iloc[h].tolist() if _cell_str(v))


def find_header_by_signature(raw, signature, max_scan=80):
    if not signature:
        return None
    for i in range(min(max_scan, len(raw))):
        if header_signature(raw, i) == signature:
            return i
    return None


def table_from_header(raw, h):
    cols = []
    for j, v in enumerate(raw.iloc[h].tolist()):
        base = _cell_str(v) or f"Column {j + 1}"
        name, k = base, 2
        while name in cols:
            name, k = f"{base} ({k})", k + 1
        cols.append(name)
    data = raw.iloc[h + 1:].copy()
    data.columns = cols
    return data.dropna(how="all").reset_index(drop=True)


def guess_source_column(cols, field, used=()):
    for kw in SOURCE_FIELDS_GUESS.get(field, []):
        pat = re.compile(rf"(^|\W){re.escape(kw)}($|\W)", re.IGNORECASE)
        for c in cols:
            if c not in used and pat.search(str(c)):
                return c
    return None


def parse_amount_cell(v):
    """Parses 1,234.50 / 1.234,50 / (12.30) / 12.30- / −12.30 / ₪ 12 into a signed float."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s_ = str(v).strip().replace("\u2212", "-").replace("\u200f", "").replace("\u200e", "")
    neg = False
    if s_.startswith("(") and s_.endswith(")"):
        neg, s_ = True, s_[1:-1]
    s_ = re.sub(r"[^\d.,\-]", "", s_)
    if "-" in s_:
        neg, s_ = True, s_.replace("-", "")
    if "," in s_ and "." in s_:
        s_ = s_.replace(".", "").replace(",", ".") if s_.rfind(",") > s_.rfind(".") else s_.replace(",", "")
    elif "," in s_:
        s_ = s_.replace(",", "") if re.fullmatch(r"\d{1,3}(,\d{3})+", s_) else s_.replace(",", ".")
    try:
        f = float(s_)
    except Exception:
        return 0.0
    return -f if neg else f


def parse_date_cell(v, dayfirst=True):
    if isinstance(v, (pd.Timestamp, datetime.datetime, datetime.date)):
        dt = pd.Timestamp(v)
    elif isinstance(v, (int, float)) and not pd.isna(v):
        if not 20000 < float(v) < 80000:  # Excel serial day numbers only
            return None
        dt = pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))
    else:
        s_ = _cell_str(v)
        if not s_ or not (re.search(r"[/\-.\s]", s_) or re.fullmatch(r"\d{8}", s_)):
            return None
        if re.match(r"\d{4}-\d{1,2}-\d{1,2}", s_):
            dt = pd.to_datetime(s_[:10], errors="coerce", format="%Y-%m-%d")
        else:
            dt = pd.to_datetime(s_, errors="coerce", dayfirst=dayfirst)
    if pd.isna(dt) or not (1990 <= dt.year <= 2100):
        return None
    return dt


def parse_with_mapping(raw, mp, file_name, custom_rules):
    """Turns a raw statement grid into (expenses, incomes) using a user-defined column mapping."""
    h = find_header_by_signature(raw, mp.get("signature", ""))
    if h is None:
        h = int(mp.get("header_row", 0))
    data = table_from_header(raw, h)

    def col(field):
        c = mp.get(field) or ""
        return c if c in data.columns else None

    date_c, desc_c = col("date"), col("description")
    if not date_c or not desc_c:
        raise ValueError("The date or name column was not found in this file")
    split = mp.get("amount_mode") == "split"
    amt_c, deb_c, cred_c = col("amount"), col("debit"), col("credit")
    if (not split and not amt_c) or (split and not (deb_c or cred_c)):
        raise ValueError("The amount column was not found in this file")
    cur_c, cat_c, ref_c, note_c = col("currency"), col("category"), col("reference"), col("notes")
    src_name = str(mp.get("name") or "Custom source").strip()
    default_cur = mp.get("default_currency", "ILS")
    dayfirst = bool(mp.get("dayfirst", True))
    positive_income = mp.get("positive_is", "expense") == "income"

    exp_records, inc_records = [], []
    for _, row in data.iterrows():
        dt = parse_date_cell(row[date_c], dayfirst)
        if dt is None:
            continue
        fd = dt.strftime("%Y-%m-%d")
        desc = _cell_str(row[desc_c])
        if split:
            out_v = abs(parse_amount_cell(row[deb_c])) if deb_c else 0.0
            in_v = abs(parse_amount_cell(row[cred_c])) if cred_c else 0.0
        else:
            v = parse_amount_cell(row[amt_c])
            if positive_income:
                v = -v
            out_v, in_v = (v, 0.0) if v > 0 else (0.0, -v)
        if out_v <= 0 and in_v <= 0:
            continue
        raw_cur = _cell_str(row[cur_c]) if cur_c else ""
        sym, code = normalize_currency_symbol(raw_cur) if raw_cur else (default_cur, default_cur)
        rate = 1.0 if code == "ILS" else get_fx_rate_to_ils(code, fd)
        if code != "ILS" and f"(#{sym}#)" not in desc:
            desc = f"{desc} (#{sym}#)"
        ref = clean_voucher(row[ref_c]) if ref_c else ""
        notes = _cell_str(row[note_c]) if note_c else ""
        if out_v > 0 and not (mp.get("skip_card_bills") and is_credit_card_settlement(desc)):
            amt = round(out_v * rate, 2)
            rec = {
                "date": fd, "original_merchant": desc, "description": desc, "payment_method": src_name,
                "amount": amt, "voucher_id": f"SRC-{fd}-{ref}-{amt:.2f}" if ref else "",
                "category": _cell_str(row[cat_c]) if cat_c else "", "hever_order_id": "", "notes": notes,
                "file_source": file_name, "trip_name": "",
            }
            exp_records.append(_finalize_expense_record(rec, custom_rules))
        if in_v > 0:
            # On a card statement (positive = charge) a negative line is a refund
            is_refund = (not split) and (not positive_income)
            inc_records.append({
                "date": fd, "description": desc, "amount": round(in_v * rate, 2),
                "category": "Refunds & Reimbursements" if is_refund else categorize_income(desc),
                "file_source": file_name, "payment_method": src_name,
            })
    return pd.DataFrame(exp_records), pd.DataFrame(inc_records)


def load_source_mappings(u_db=None):
    u_db = u_db if u_db is not None else load_updates_db()
    df = u_db.get("Source_Mappings", pd.DataFrame(columns=UPDATES_SCHEMA["Source_Mappings"]))
    out = []
    for _, r in df.iterrows():
        try:
            mp = json.loads(str(r["mapping_json"]))
            if isinstance(mp, dict) and mp.get("signature"):
                out.append(mp)
        except Exception:
            continue
    return out


def save_source_mapping(mp):
    u_curr = load_updates_db()
    df = u_curr["Source_Mappings"]
    df = df[(df["name"].astype(str) != mp["name"]) & (df["signature"].astype(str) != mp["signature"])]
    u_curr["Source_Mappings"] = pd.concat([df, pd.DataFrame([{
        "name": mp["name"], "signature": mp["signature"], "mapping_json": json.dumps(mp, ensure_ascii=False),
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }])], ignore_index=True)
    write_updates_db(u_curr, commit_msg=f"Save data source layout {mp['name']}")


def remove_source_mapping(name):
    u_curr = load_updates_db()
    u_curr["Source_Mappings"] = u_curr["Source_Mappings"][u_curr["Source_Mappings"]["name"].astype(str) != name].reset_index(drop=True)
    write_updates_db(u_curr, commit_msg=f"Remove data source layout {name}")


# ---- Accounts: credit card or not, card payment day and credit ceiling ----
DEFAULT_CARD_PAY_DAY = 2
_CARD_NAME_RE = re.compile(r"card|amex|american express|master|visa|platinum|isracard|diners|\bmax\b|\bcal\b|כרטיס|ויזה|ישראכרט|אמריקן|\b\d{4}\b", re.I)
_BANK_NAME_RE = re.compile(r"bank|fibi|checking|current account|בנק|עו\"ש|עובר ושב", re.I)


def ordinal(n):
    n = int(n)
    return f"{n}{'th' if 11 <= n % 100 <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def guess_is_card(name):
    n = str(name or "")
    if _BANK_NAME_RE.search(n):
        return False
    return bool(_CARD_NAME_RE.search(n))


def get_account_settings(db_dict, accounts):
    """{account: {is_card, payment_day, credit_limit, saved}}; unsaved accounts get a guess (cards pay on the 2nd)."""
    df = db_dict.get("Account_Settings") if db_dict is not None else None
    saved = {}
    if df is not None and not df.empty:
        for _, r in df.iterrows():
            saved[str(r["account"])] = r
    out = {}
    for a in accounts:
        r = saved.get(str(a))
        if r is not None:
            pday = int(pd.to_numeric(r["payment_day"], errors="coerce") or DEFAULT_CARD_PAY_DAY)
            out[a] = {
                "is_card": bool(int(pd.to_numeric(r["is_card"], errors="coerce") or 0)),
                "payment_day": max(1, min(28, pday)),
                "credit_limit": max(0.0, float(pd.to_numeric(r["credit_limit"], errors="coerce") or 0.0)),
                "saved": True,
            }
        else:
            out[a] = {"is_card": guess_is_card(a), "payment_day": DEFAULT_CARD_PAY_DAY, "credit_limit": 0.0, "saved": False}
    return out


def save_account_setting(account, is_card, payment_day, credit_limit):
    u_curr = load_updates_db()
    df = u_curr["Account_Settings"]
    df = df[df["account"].astype(str) != str(account)]
    u_curr["Account_Settings"] = pd.concat([df, pd.DataFrame([{
        "account": str(account), "is_card": int(bool(is_card)), "payment_day": int(max(1, min(28, int(payment_day)))),
        "credit_limit": float(max(0.0, credit_limit or 0.0)), "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }])], ignore_index=True)
    write_updates_db(u_curr, commit_msg=f"Account settings: {account}")


def card_due_date(d, pay_day):
    """A card charge made in month m is paid on the card's payment day of month m+1."""
    y, m = (d.year + 1, 1) if d.month == 12 else (d.year, d.month + 1)
    return datetime.date(y, m, min(int(pay_day), calendar.monthrange(y, m)[1]))


def compute_card_pending(exp_df, inc_df, acct_settings, today):
    """Card charges (minus card refunds) that are not paid yet: their bill date is after today."""
    out = {"total": 0.0, "by_account": {}, "bills": []}
    for acct, cfg in (acct_settings or {}).items():
        if not cfg["is_card"]:
            continue
        amt_by_due = {}
        for df, sign in ((exp_df, 1.0), (inc_df, -1.0)):
            if df is None or df.empty:
                continue
            rows = df[(df["payment_method"] == acct) & df["date_dt"].notna()]
            if rows.empty:
                continue
            for ym, grp in rows.groupby("ym"):
                first = pd.Timestamp(f"{ym}-01").date()
                due = card_due_date(first, cfg["payment_day"])
                if due > today:
                    amt_by_due[due] = amt_by_due.get(due, 0.0) + sign * float(grp["amount"].sum())
        tot = sum(amt_by_due.values())
        if abs(tot) > 0.005:
            out["by_account"][acct] = {"amount": tot, "bills": sorted(amt_by_due.items())}
            out["total"] += tot
            out["bills"] += [(d, a, acct) for d, a in amt_by_due.items()]
    out["bills"].sort()
    return out


def parse_statement_file(uf, custom_rules, src_maps=None, override=None):
    """Saved / given column mappings first, then the built-in Isracard / FIBI / generic parsers."""
    if override:
        e, i = parse_with_mapping(read_raw_table(uf), override, uf.name, custom_rules)
        return e, i, override.get("name")
    if src_maps:
        raw = read_raw_table(uf)
        for mp in src_maps:
            if find_header_by_signature(raw, mp.get("signature", "")) is not None:
                e, i = parse_with_mapping(raw, mp, uf.name, custom_rules)
                return e, i, mp.get("name")
    e, i = parse_smart_excel(uf, custom_rules)
    return e, i, None


def parse_smart_excel(uploaded_file, custom_rules):
    df = read_any_excel_file(uploaded_file)
    header_idx = _find_fibi_header(df)
    if header_idx is not None:
        return parse_fibi_bank(uploaded_file, custom_rules, df_raw=df, header_idx=header_idx)

    cols_str = [str(c).strip().lower() for c in df.columns]
    is_master = any(k in c for c in cols_str for k in ["date", "תאריך"]) and any(
        k in c for c in cols_str for k in ["amount", "סכום", "חובה", "₪", "expense", "הוצאה"]
    )

    if not is_master and uploaded_file.name.lower().endswith(".csv"):
        raise ValueError("Unknown layout. Open the menu, tap Add a new data source, and map its columns once.")

    if is_master:
        df_m = df.rename(columns=_map_generic_columns(df.columns))
        exp_records, inc_records = [], []
        for _, row in df_m.iterrows():
            dt_val = pd.to_datetime(row.get("date"), errors="coerce", dayfirst=True)
            if pd.isna(dt_val):
                continue
            formatted_date = dt_val.strftime("%Y-%m-%d")
            desc = str(row.get("description", "")).strip() if pd.notna(row.get("description")) else ""
            row_pm = str(row.get("payment_method", "")).strip() if pd.notna(row.get("payment_method")) else ""

            inc_val = clean_numeric(row.get("income_amount", 0)) if "income_amount" in df_m.columns else 0.0
            if inc_val > 0:
                inc_cat = str(row.get("category", "")).strip()
                if not inc_cat or inc_cat in ["Income / Deposit", "nan", ""]:
                    inc_cat = categorize_income(desc)
                inc_records.append({
                    "date": formatted_date, "description": desc, "amount": inc_val, "category": inc_cat,
                    "file_source": uploaded_file.name, "payment_method": row_pm,
                })
                continue

            raw_amt_str = str(row.get("amount", 0)).strip()
            is_negative = "-" in raw_amt_str
            amt = abs(clean_numeric(raw_amt_str))
            if amt == 0 and not desc:
                continue

            sym, curr_code = normalize_currency_symbol(str(row.get("currency", "₪")).strip())
            if curr_code != "ILS":
                amt_ils = round(amt * get_fx_rate_to_ils(curr_code, formatted_date), 2)
                if f"(#{sym}#)" not in desc and f"(#{curr_code}#)" not in desc:
                    desc = f"{desc} (#{sym}#)"
            else:
                amt_ils = amt

            pm = row_pm or "Mastercard 2695"
            if is_negative:
                inc_records.append({
                    "date": formatted_date, "description": f"{desc} (Refund/Credit)", "amount": amt_ils,
                    "category": "Refunds & Reimbursements", "file_source": uploaded_file.name, "payment_method": pm,
                })
                continue

            record = {
                "date": formatted_date,
                "original_merchant": desc,
                "description": desc,
                "payment_method": pm,
                "amount": amt_ils,
                "voucher_id": clean_voucher(row.get("voucher_id", "")),
                "category": str(row.get("category", "")).strip() if pd.notna(row.get("category")) else "",
                "hever_order_id": str(row.get("hever_order_id", "")).strip() if pd.notna(row.get("hever_order_id")) else "",
                "notes": str(row.get("notes", "")).strip() if pd.notna(row.get("notes")) else "",
                "file_source": uploaded_file.name,
                "trip_name": str(row.get("trip_name", "")).strip() if pd.notna(row.get("trip_name")) else "",
            }
            exp_records.append(_finalize_expense_record(record, custom_rules))
        return pd.DataFrame(exp_records), pd.DataFrame(inc_records)

    # Isracard credit-card export
    pm = detect_isracard_pm(df, uploaded_file.name)
    exp_records, inc_records = [], []
    for _, row in df.iterrows():
        first_val = str(row.iloc[0]).strip() if len(row) > 0 else ""
        dt_obj = pd.to_datetime(first_val, errors="coerce", dayfirst=True)
        if not (pd.notna(dt_obj) and len(first_val) >= 6):
            continue
        merchant = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ""
        if not merchant or merchant in ['סה"כ', "עסקאות למועד חיוב", "עסקאות בחיוב מחוץ למועד"]:
            continue
        formatted_date = dt_obj.strftime("%Y-%m-%d")
        raw_tx_amt = row.iloc[2] if len(row) > 2 else 0.0
        raw_tx_curr = str(row.iloc[3]).strip() if len(row) > 3 and pd.notna(row.iloc[3]) else "₪"
        raw_bill_amt = row.iloc[4] if len(row) > 4 else None
        raw_bill_curr = str(row.iloc[5]).strip() if len(row) > 5 and pd.notna(row.iloc[5]) else "₪"
        voucher_id = clean_voucher(row.iloc[6]) if len(row) > 6 else ""

        tx_sym, tx_code = normalize_currency_symbol(raw_tx_curr)
        bill_sym, bill_code = normalize_currency_symbol(raw_bill_curr)
        tx_amt_num = clean_numeric(raw_tx_amt)
        bill_amt_num = clean_numeric(raw_bill_amt)
        is_negative = tx_amt_num < 0 or bill_amt_num < 0 or ("-" in str(raw_tx_amt)) or ("-" in str(raw_bill_amt))

        amt_in_nis = 0.0
        if bill_code == "ILS" and abs(bill_amt_num) > 0:
            amt_in_nis = abs(float(bill_amt_num))
        elif abs(tx_amt_num) > 0:
            amt_in_nis = round(abs(float(tx_amt_num)) * get_fx_rate_to_ils(tx_code, formatted_date), 2)

        desc_labeled = merchant
        if tx_code != "ILS":
            desc_labeled = f"{merchant} (#{tx_sym}#)"
        elif bill_code != "ILS":
            desc_labeled = f"{merchant} (#{bill_sym}#)"
        notes = str(row.iloc[7]).strip() if len(row) > 7 and pd.notna(row.iloc[7]) else ""

        if is_negative:
            inc_records.append({
                "date": formatted_date, "description": f"{desc_labeled} (Credit/Refund)", "amount": amt_in_nis,
                "category": "Refunds & Reimbursements", "file_source": uploaded_file.name, "payment_method": pm,
            })
            continue

        record = {
            "date": formatted_date,
            "original_merchant": merchant,
            "description": desc_labeled,
            "payment_method": pm,
            "amount": float(amt_in_nis),
            "voucher_id": voucher_id,
            "notes": notes,
            "file_source": uploaded_file.name,
            "trip_name": "",
        }
        exp_records.append(_finalize_expense_record(record, custom_rules))
    return pd.DataFrame(exp_records), pd.DataFrame(inc_records)


def is_credit_card_settlement(desc):
    """True only for monthly credit card billing settlements in FIBI bank statements."""
    s = str(desc or "").strip()
    if re.search(r"ישראכרט|אמריקן אקספרס|אמקס|מאסטרקארד|ויזה\s*כאל|דיינרס|מקס\s*איט|לאומי\s*קארד|חיוב\s*כרטיס", s):
        return True
    if (
        re.search(r"(?:^|[\s\-–])(?:2695|4772|2315)(?:$|[\s\-–])", s)
        and not re.search(r"העברה|שיק|צ'ק|קופ\"ג|חיסכון|פקדון|שכר", s)
    ):
        return True
    return False


# A bank row that pays a credit card bill. Brands let it be matched to the card's own statement.
_CARD_BILL_EXTRA_RE = re.compile(r"פרימיום\s*אקספרס|אמריקן|אמקס|ישראכרט|כ\.?א\.?ל\b|מקס\s*(?:איט|it)\b|דיינרס|לאומי\s*קארד", re.I)
_CARD_BRAND_RES = {
    "amex": re.compile(r"אמריקן|אמקס|אקספרס|amex|american\s*express", re.I),
    "isracard": re.compile(r"ישראכרט|isracard", re.I),
    "cal": re.compile(r"כ\.?א\.?ל\b|ויזה|visa|\bcal\b", re.I),
    "max": re.compile(r"מקס|\bmax\b|לאומי\s*קארד|leumi\s*card", re.I),
    "diners": re.compile(r"דיינרס|diners", re.I),
}


def _card_brand(text):
    t = str(text or "")
    return next((b for b, rx in _CARD_BRAND_RES.items() if rx.search(t)), "")


def card_bill_duplicate_mask(exp_df, card_accounts, window_days=75):
    """True for bank rows that pay a credit card bill when that card's own charges are in the data too:
    the charges are already counted one by one, so the bank's lump sum would count them twice.
    A bill with no matching card statement stays (then it is the only record of that spending)."""
    if exp_df is None or exp_df.empty or not card_accounts:
        return pd.Series(False, index=exp_df.index if exp_df is not None else None, dtype=bool)
    pm = exp_df["payment_method"].astype(str)
    desc = exp_df["description"].astype(str) + " " + exp_df.get("original_merchant", pd.Series("", index=exp_df.index)).astype(str)
    is_bank = ~pm.isin(card_accounts)
    is_bill = desc.apply(lambda d: bool(is_credit_card_settlement(d) or _CARD_BILL_EXTRA_RE.search(d)))
    cand = is_bank & is_bill & exp_df["date_dt"].notna()
    out = pd.Series(False, index=exp_df.index, dtype=bool)
    if not cand.any():
        return out
    card_rows = exp_df[pm.isin(card_accounts) & exp_df["date_dt"].notna()]
    if card_rows.empty:
        return out
    acct_info = {a: (_card_brand(a), set(re.findall(r"\d{4}", str(a)))) for a in card_accounts}
    for idx in exp_df.index[cand]:
        bill_dt = exp_df.at[idx, "date_dt"]
        d = desc.at[idx]
        brand, digits = _card_brand(d), set(re.findall(r"(?<!\d)\d{4}(?!\d)", d))
        recent = card_rows[(card_rows["date_dt"] <= bill_dt) & (card_rows["date_dt"] >= bill_dt - pd.Timedelta(days=window_days))]
        for acct in recent["payment_method"].astype(str).unique():
            a_brand, a_digits = acct_info.get(acct, ("", set()))
            if (digits & a_digits) or (brand and a_brand == brand) or not brand or not a_brand:
                out.at[idx] = True
                break
    return out


def parse_fibi_bank(uploaded_file, custom_rules, df_raw=None, header_idx=None):
    fibi_df = read_any_excel_file(uploaded_file) if df_raw is None else df_raw
    if header_idx is None:
        header_idx = _find_fibi_header(fibi_df)
    if header_idx is None:
        header_idx = 3

    bank_df = fibi_df.iloc[header_idx + 1:].copy()
    bank_df.columns = [str(c).strip() for c in fibi_df.iloc[header_idx].values]
    date_cols = [c for c in bank_df.columns if "תאריך" in c and "ערך" not in c]
    desc_cols = [c for c in bank_df.columns if "תיאור" in c or "תאור" in c]
    debit_cols = [c for c in bank_df.columns if "חובה" in c]
    credit_cols = [c for c in bank_df.columns if "זכות" in c]
    ref_cols = [c for c in bank_df.columns if "אסמכתא" in c]
    if not date_cols or not desc_cols or not debit_cols or not credit_cols:
        return pd.DataFrame(), pd.DataFrame()

    date_col, desc_col = date_cols[0], desc_cols[0]
    debit_col, credit_col = debit_cols[0], credit_cols[0]
    ref_col = ref_cols[0] if ref_cols else None
    bank_df = bank_df[bank_df[date_col].notna()].copy()

    expense_records, income_records = [], []
    for _, row in bank_df.iterrows():
        dt_val = pd.to_datetime(row[date_col], errors="coerce", dayfirst=True)
        if pd.isna(dt_val):
            continue
        formatted_date = dt_val.strftime("%Y-%m-%d")
        desc = str(row[desc_col]).strip()
        ref_id = clean_voucher(row[ref_col]) if ref_col else ""
        debit = clean_numeric(row[debit_col])
        credit = clean_numeric(row[credit_col])
        if debit < 0:
            credit = abs(debit)
            debit = 0.0

        if debit > 0 and not is_credit_card_settlement(desc):
            rec = {
                "date": formatted_date,
                "original_merchant": desc,
                "description": desc,
                "payment_method": "Bank Account (FIBI)",
                "amount": debit,
                "voucher_id": f"FIBI-{formatted_date}-{ref_id}-{debit:.2f}" if ref_id else "",
                "notes": "Bank Check / Wire / Tax",
                "file_source": uploaded_file.name,
                "trip_name": "",
            }
            expense_records.append(_finalize_expense_record(rec, custom_rules))
        if credit > 0:
            income_records.append({
                "date": formatted_date,
                "description": desc,
                "amount": credit,
                "category": categorize_income(desc),
                "file_source": uploaded_file.name,
                "payment_method": "Bank Account (FIBI)",
            })
    return pd.DataFrame(expense_records), pd.DataFrame(income_records)


# ---------- Hever orders PDF saved with "Microsoft Print to PDF" (letters drawn as shapes, no text) ----------
# Each letter is a filled outline. It is turned into a 10x14 pixel picture and matched against the
# shapes of the Hever site's font (built from a real Hever orders printout), then the lines are put
# back into Hebrew reading order and the order table is rebuilt.
_HV_TPL_SRC = (
    "1493|0.96|6.88|-0.06|1|3fcff3fcff3fcff3fcff3fcff3fcff3fcff;1497|0.96|3.84|-3.08|1|ff3fcff3fcff3fcff3fcff3fcff3"
    "fcff;1512|5.12|6.89|-0.00|1|fe3feffc0700c0300c0300c0300c0300c03;1514|7.05|6.89|-0.00|1|7f1fe7f8c730cc330cc330c"
    "c330cc3e0f83;49|2.73|8.01|0.00|1|1c7f7fdef03c0f03c0f03c0f03c0f03c0f;1489|5.45|6.89|0.00|1|fe3fcff8060180601806"
    "01806039fffffff;1488|5.61|6.89|-0.07|1|40f8761cc739de77dbbecf31cc330ec1f07;48|5.13|8.33|0.16|2|1e0fe61b83c0f03"
    "c0f03c0f03e0d867f078;1492|5.77|6.88|-0.16|2|7e3fcff80701c03c0f03c0f03c0f03c0f03;48|5.29|8.17|0.00|2|1e0ce61986"
    "c0f03c0f03c0f03c0986730fc;1500|5.12|9.29|-0.02|1|c0300c0380ff9ff00c0300c0701c0e1f878;1501|5.92|6.89|-0.07|2|7f"
    "3fcc1b03c0f03c0f03c0f03c0f03fffff;1506|5.45|7.37|0.57|1|e0f8360dc370cc338ce318c771f8fcfe1e0;1502|6.09|7.04|0.1"
    "6|1|4e3fefbb87e0f03c0f03c0f03c0f07c7b1c;1500|4.96|9.45|0.00|1|e0380e0380ffbff01c0701c0701c071f8fc;1505|6.25|6."
    "89|0.00|2|fe3fcc1b07c0f03c0f03c0f03c0d867f0fc;1495|5.60|6.89|-0.00|1|ff3fefff07c0f03c0f03c0f03c0f03c0f03;50|4."
    "97|8.17|-0.00|1|1e1fe63d0701c060381c1e0e070380fffff;58|1.28|5.93|0.16|2|3f3ff7fc00000000000000000001feffcff;15"
    "11|6.41|9.77|2.72|2|ffbff00c0360d8360d876799c6018060180;1504|3.04|6.89|-0.00|1|7e1fe3f80f03c0f03c0f03c0f03dff7"
    "fdff;1492|5.77|6.89|-0.00|2|ff3feff80700d03e0f83e0f83e0f83e0f83;57|4.96|8.33|0.00|2|1e0fee1b03c0f03e0dff3fc070"
    "1c0e7f1f8;1513|7.69|6.89|0.00|1|84713c4f33ccf33ccff378dc6619fe7f9fc;1499|5.13|7.04|0.16|1|fc3fc0780601c0300c03"
    "00c070181eff3f0;47|4.65|9.29|1.12|1|c070180e070180e0301c0e0381c060380;51|4.65|8.33|0.00|1|3e1fe43c070180e3f0fe"
    "01c0701e07ff9fc;54|5.13|8.33|0.00|2|f87e381c0603b8ffb87c0f03c0d877b878;1513|7.69|6.72|-0.00|1|c471bc4f13c4d334"
    "cdf378dc36198e7f9fc;1508|5.61|6.89|0.00|1|fe3fcffb07c1f03f8fe300c0701d0effbf8;58|1.12|5.93|0.07|2|3fdff7fc7e00"
    "0000000000000000ffffdff;1489|5.44|6.89|0.00|1|7e3fcff80601c0701c0701c060181efffff;45|3.04|0.80|-2.76|1|7fdff7f"
    "dff7fdff7fdff7fdff7fdff;123|2.56|9.77|1.77|1|7c3f1f07c1f0787c1f01e07c1f07c0fc1f;1496|6.25|6.89|0.00|1|c733ec7b"
    "07c0f03c0f03c0f83e1dce7f0fc;1490|4.01|6.89|-0.00|1|7e1fc7f80e0380e0181f1fcff79dc7e1f87;1503|0.96|9.76|2.83|1|3"
    "fcff3fcff3fcff3fcff3fcff3fcff3fcff;52|5.61|8.01|0.00|2|300c0703c0906431184e1bffffc0c0300c;8362|4.80|5.60|0.00|"
    "2|fcffbeef7bdef7bdef7bdef7bdef67dff7e;55|5.12|8.01|-0.16|1|fffff01c0e0301c060380c0701c06018060;56|5.13|8.17|0."
    "16|3|1e0fe6198361d863f1cee0f03c0f83738fc;1508|5.77|7.05|0.16|1|7e3fce7b06c1f03f8fe300c0701bbeff1f0;53|4.49|8.0"
    "0|0.16|1|7fdff701c0e03fcff80f01c0300f0fffbfc;1504|2.89|6.88|-0.00|1|7f1fe7fc0f03c0701c0701c0701ffffffff;53|4.4"
    "8|8.17|-0.00|1|7fdff60180e03f8ff9ff01c0301c0fffbfc;125|2.57|9.77|1.77|1|781f01e0781e0780fc3f1e0781e0787c1e0;14"
    "91|5.12|6.89|-0.00|1|fffffff80c0300c0300c0300c0300c0300c;105|1.13|8.33|0.00|2|3ffff3f0003f1fe7f9fe7f9fe7f9fe7f"
    "9fe;1502|5.93|6.89|0.00|1|1f3feffb87e0f83e0f83e0f83e0f87e7f9e;1508|5.77|7.05|0.16|1|3c3fcefb06c1f07f8fe3f0c070"
    "1b1eff3f8;91|1.93|9.77|0.00|1|7fdff7c1f07c1f07c1f07c1f07c1f07fdff;1509|5.45|9.77|2.88|1|e0fc370ce31dc3e0e0380e"
    "0380e0380e038;104|4.65|8.49|-0.00|1|c0380e0380e43fef1f87e1f87e1f87e1f87;93|2.08|9.77|0.88|1|7fdff03c0f03c0f03c"
    "0f03c0f03c0f7fdff;125|2.56|9.77|1.77|1|f83f81e07c1f03c0fc3f1f07c1f078fe3e0;46|1.12|1.28|0.00|1|60383fdff7fdfff"
    "ffff7fdff7f8fc0e018;1510|5.44|6.89|0.01|1|60d8370cc338c731fc3e0701c0380effffe;1510|5.45|6.89|0.00|1|60f8370dc3"
    "38c670d83e0700c039ffffffe;1502|6.09|7.04|0.16|1|e3feff98760d0340d0340d0340d074791c;46|1.28|1.28|0.16|1|c0307f9"
    "fe7f9fefffff7f9fe7f9fe0c030;41|2.56|9.61|1.77|1|f80780f01e0380f03c0f03c0e0783c1e1e0;56|5.12|8.17|-0.00|3|3f1ce"
    "61d8360dc63f187c0f03c0f83738fc;44|1.60|2.56|1.44|1|3f0fc7f3f8fe3f0fc7f1f87c3f0f83e0;1504|2.88|7.04|-0.00|1|3e1"
    "fe07c0f03c0f03c0f03c0f03c0ffffff;8362|4.96|5.61|0.00|2|feffbe7feffbfeffbfeffbfeffbfe7ffffe;116|3.37|7.36|0.00|"
    "1|40703c1ff7fcf01c0701c0701c0781fc1f;101|4.96|5.92|0.16|2|e0fe71983e0f03fffffe0380609e63f87c;40|2.56|9.77|1.92"
    "|1|7c3c1e1f0781c0f03c0701e03c0780f01f;99|4.32|5.92|0.16|1|fc7f3cde0f0380e0380e0380700f33fc7e;46|1.13|1.12|-0.0"
    "0|1|3fdff7fdff7fdff7fdff7fdff7f9fe;110|4.80|5.76|-0.00|1|ef3fefbf87e1f87e1f87e1f87e1f87e1f87;114|2.88|5.76|0.0"
    "0|1|f3fffffff0f83c0f03c0f03c0f03c0f03c0;111|5.61|5.92|0.16|2|1e0fe71986c0f03c0f03c0f03619c63f078;34|2.72|2.40|"
    "-5.45|2|3c7f3fcff3fcff3fcff3fcff3fcff3fcf;50|4.80|8.01|-0.16|1|3f3fce38060180e0783c1c1e0f0380fffff;103|5.13|8."
    "33|2.57|2|1edcf60f03c0f03c0d8773cfb00c077f9fc;64|8.97|9.13|0.96|2|1e0fc6193bde649b2689a2fdedf9807f07c;118|5.29"
    "|5.76|-0.00|1|c0f03e1d86639ce330dc3f0fc1e0781e030;117|4.65|5.92|0.16|1|e0f83e0f83e0f83e0f83e0f83e1fcf7fcfb;46|"
    "1.28|1.28|-0.88|1|c0307e1fc7f9fefffff7f9fe7f9fe3f078;1499|4.97|6.89|-0.00|1|fe3fe7f80700c0300c0300c0301c0effbf"
    "c;8362|4.81|5.76|-0.16|2|fdffffff7fdff7fdff7fdff7fdff7fdff7e;46|1.13|1.28|0.16|1|180703fdff7fdff7fdff7fdff7fcf"
    "f1e078;1494|3.05|6.89|0.00|1|7fdff7fc781e0781e0781e0781e0780f03c;123|2.56|9.60|1.60|1|7c7f1e0781e078fc3e01e078"
    "1e0781fc1f;58|1.29|5.93|-0.00|2|3e1fe7f8fc000000000000000001fcffdfc;115|3.68|5.92|0.16|1|1f9fff9fc0f03f07f07e0"
    "7c0701f8fff9fc;1509|5.61|9.77|2.73|1|40d8730ce71dc3e0e0300c0300c0300c030;44|1.44|2.72|1.44|1|3f0fc3f0f87e1f878"
    "1e0783e1f87c1f0;46|1.29|1.12|-0.00|1|3f1fe7f9fe7fbfffffff7f9fc7f1f8;115|3.68|5.93|0.01|1|1f8fe7ffc0e03c07e0fe0"
    "fc0f01f0fff9fe;84|5.45|7.85|-0.00|1|fffff0c0300c0300c0300c0300c0300c030;69|4.16|7.85|0.00|1|fffffe0380e0380fff"
    "ffe0380e0380fffff;34|2.72|2.40|-5.45|2|1c773dcf73dcf73dcf73dcf73dcf73dcf;1497|1.76|4.00|-2.94|1|1ff7fdff7fdff7"
    "fdff7fdff7fdff7fdff;1491|5.77|6.89|0.00|1|fffffffffe0701c0701c0701c0701c0701c;8362|4.97|5.61|-0.00|2|fcffbe6ff"
    "fffffffffffffffffffffffffe;93|1.93|9.61|1.60|1|fffff07c1f07c1f07c1f07c1f07c1ffffff;40|2.57|9.77|1.76|1|3c7c3c1"
    "e0701c0f03c0701c0780f01f01e;43|5.12|5.13|-0.64|1|c0300c0300c030fffff0c0300c0300c030;1493|1.76|6.88|-0.06|1|7fd"
    "ff7fdff7fdff7fdff7fdff7fdff7fdff;79|7.53|8.17|0.16|2|1e0fc61983c0f0380601c070340d8633078;65|7.05|7.84|0.00|2|c"
    "0301e0781204833084211fe7f986c0f03;43|5.29|5.29|-0.64|1|c0300c0300c1fffffff7fc300c0300c030;83|4.81|8.33|0.16|1|"
    "1f9fef1b80e03c03e07c03c0701f0fff9fc;1503|1.92|9.76|2.89|1|7fdff7fdff7fdff7fdff7fdff7fdff7fdff;53|4.32|8.00|0.1"
    "6|1|7f9fee0380e03f8ff80f01c0701e0effbf8;56|5.13|8.33|-0.00|3|1e1fc61986619c63f186c0f03c0f877f8fc;1505|6.24|7.0"
    "5|0.16|2|7e3fec1b03c0f03c0701c070360d863f878;116|3.21|7.37|0.00|1|781e3ffffc781e0781e0781e0780fc1f;1500|5.61|9"
    ".45|0.00|1|f03c0f03c0ffbff7fc0f01c0f03c1f1f8fc;1512|5.92|6.89|0.00|1|fe3fcffbff03c0701c0701c0701c0701c07;97|4."
    "48|5.93|-0.00|2|1f1fe73d0701c1f3fdc3e0f03c0f877fcfb;52|5.61|7.85|0.00|2|300c070140d0643108461387ffc0e01004;75|"
    "5.45|8.00|0.00|1|c1f0ec3318ce3e0f83e0fc338ce31cc3b07;1507|5.45|9.77|2.88|1|ff3fec1f07f8fe300c0300c0300c0300c03"
    ";45|5.76|0.80|-2.86|1|7fffffffffffffffffffffffffffff;80|4.97|7.85|-0.00|2|fe3fec0f03c0f03c1ffefe380e0380e0380;"
    "86|6.89|7.85|-0.00|1|c0f03c0d8661986330cc330781e0780c030;76|4.17|8.01|-0.00|1|e0380e0380e0380e0380e0380e0380ff"
    "fff;46|1.12|1.28|0.08|1|60383f1fe7fdfffffff7fdff7fcff1f87e;1488|6.73|7.05|-0.00|1|21dc7f1de73ddf77fffeffbbce7b"
    "8ee3f87;1489|6.25|6.89|-0.00|1|7c3fcffbfe0380e0380e0380e7fbffffffe;1492|6.25|6.89|0.00|2|7e3fcffbff03d87e1f87e"
    "1f87e1f87e1f87;1514|7.53|6.89|0.00|1|3f1fe7fbff39ce739ce739ce779fc7f1f87;1502|6.73|6.89|0.00|1|6f3feffbfff1fc7"
    "f1fc7f1fc7f1fffffbfe;1505|6.73|7.05|0.16|2|3e3fcffb8fe1f87e1f87e1f87f3dfe3f87c;43|5.13|5.29|-0.64|1|e0380e0380"
    "e3fffffffffc380e0380e038;71|6.41|8.17|0.09|1|f87f3858060300c3f0fc3f0360dc33fc7e;78|6.25|8.01|-0.00|1|e0f83f0fc"
    "3f8f63ccf3bc6f1fc3f0fc1f07;1501|6.57|6.89|-0.00|2|7e3feffb8fe1f87e1f87e1f87e1ffffffff;1490|4.81|6.89|0.00|1|3e"
    "1fc7f8fe0781e0787f3fdff7fdeffbfcf;1504|3.68|6.89|0.00|1|7f1fe7fcff07c1f07c1f07c1f7fffffffff;1513|8.49|6.72|-0."
    "00|1|ccfbbeefbbedfb77ddf77dde773dfe7f9fc;1506|6.25|7.36|0.64|1|f1dc771de779ce739cff1fc7e7fbfcfc1c0;77|8.01|7.8"
    "5|-0.00|1|c0f03e1f87e1fcff3f4bdef7bdef33ccf33;66|4.97|7.85|-0.00|3|fe3fec1b06c1b0eff30ec0f03c0f03c7bfc;98|5.29"
    "|8.65|0.00|2|c0300c0300ce3fee1f03c0f03c0f86f337c;91|1.92|9.77|0.89|1|ffffffc3f0fc3f0fc3f0fc3f0fc3f0fffff;88|6."
    "41|7.85|0.00|1|e0d86718cc1b0780e0381e0fc331c6e1f83;46|1.29|1.29|0.16|1|c0301f8fe7fdfffffff7fdff7f9fe3f078;82|5"
    ".60|8.01|-0.00|2|fc3fcc3304c130cff3f8ee31cc330ec1b07;67|5.92|8.17|0.16|1|7c7f3858060300c0300c0380601c13fc7f;14"
    "90|4.17|6.73|-0.07|1|7e1fc7f80e01c0701c1f1fcff39dc370f83;107|4.80|8.49|-0.00|1|c0380e0380e1b9eee3f0f83e0fc3b8e"
    "7b8f;1495|6.09|6.89|0.00|1|7e3feffbfff3fc7f1fc7f1fc7f1fc7f1fc7;49|3.53|8.17|0.00|1|7c7f7ffff7fc1f07c1f07c1f07c"
    "1f07c1f;56|5.61|8.33|0.16|3|1e1fe7fb8fe1dce3f1fee1f87e1fcf7f878;1511|6.88|9.77|2.89|2|7f3ffffc0771fc7f3fdeffbf"
    "cf03c0f03c0;1510|6.25|7.05|-0.00|1|1dc779de73fc7f1fc3e0f01e079ffffffe;50|5.29|8.17|-0.00|1|3f1fe7fd9f03c0f0787"
    "e3f1f0f83fffffff;52|6.09|8.01|0.00|2|701e0f83e1f86e339cee3fffffc1e0380e;85|5.77|8.01|0.16|1|c0f03c0f03c0f03c0f"
    "03c0f03c0dce3f078;74|3.05|8.01|0.16|1|3c0f03c0f03c0f03c0f03c0f03a3eff3f0;39|1.12|2.56|-5.39|1|ff7fdff7fdff7fdf"
    "f7fdff7fdff7fdff;109|8.01|5.77|-0.16|1|f1beefef33ccf33ccf33ccf33ccf33ccf33;111|5.44|5.93|0.00|2|1e0fe71d83c0f0"
    "1c0701c070360dc67f8fc;91|2.08|9.77|1.76|1|ffffff83e0f83e0f83e0f83e0f83e0fffff;1499|5.76|7.05|0.16|1|7e3fcffbbf"
    "03c0f03c0f03c0f0fffeff1f8;1498|5.13|9.77|2.89|1|7f3fe01c0300c0300c0300c0300c0300c03;97|4.48|5.93|0.00|2|1e0fe7"
    "fd8300c071fde3e0f83c0f8773dff;101|4.97|5.93|0.00|2|e0fc73987e0f03c0fffe0380e01c67f8fc;39|1.44|2.40|-5.61|1|3f0"
    "fc3f0f87e1f87c1e0787e1f87c1f0;46|1.28|1.12|-0.88|1|3f1fe7fdff7fffffffff7fcff3f87e;101|4.96|5.92|-0.00|2|e07c3b"
    "983e0f03fffffe0380e01c37fcfe;44|2.24|2.72|1.28|1|7f1fc7f3f8fe3f8fc3f0fc7f1fc7e1f8;1508|6.25|6.89|-0.00|1|7e3fc"
    "ffbffe3fc7f9fc7f1c0f03ffeffbf8;33|1.12|8.01|0.16|2|3f1fe7f9fe7f9fe7f9fe7f8fc000ffffcff;64|8.97|8.97|0.80|2|e0e"
    "c6093bda749d2749d275f5f9803307c;114|3.04|5.77|-0.16|1|77dff7fde0701c0701c0701c0701c0701c0;1500|5.61|9.29|0.00|"
    "1|f03c0f03c0ffbff03c0f03c0f03c7e3f0f8;1502|6.57|7.05|0.16|1|2f3feffbfff1f87e1f87e1f87e3fbfffbbc;41|3.20|9.77|1"
    ".92|1|7c0f81f03e0781f07c1f07c1e0f87c3e1f0;40|3.21|9.77|1.76|1|7c7e3f1f87e1f0fc3f07c1f87e0fc1f81f;1498|5.77|9.7"
    "7|2.72|1|7e3feffc0f03c0701c0701c0701c0701c07;46|2.08|1.76|0.00|1|80fe3f9fe7fdfffffff7fdff7f8fe3f878;120|4.96|5"
    ".77|0.00|1|e0f87738ce3f07c1e0781f0fc331cee1f87;44|1.60|2.73|1.45|1|1f07c3f0f83e0f83c3f0fc3f0f87c1f0;43|5.13|5."
    "13|-0.64|1|e0380e0380e038fffff0e0380e0380e038;89|6.09|8.01|-0.00|1|c0d076188e3305c1e0380c0300c0300c030;110|4.6"
    "5|5.76|-0.16|1|cf3fefffc7e0f83e0f83e0f83e0f83e0f83;70|4.00|7.85|0.00|1|7ffffe0380e0380ffbffe0380e0380e0380;68|"
    "6.41|7.85|0.00|2|fc3fcc1b07c0f03c0f03c0f03c1b0ecf3f0;102|3.53|8.49|-0.00|1|7c7f1c0f03c3feff0f03c0f03c0f03c0f0;"
    "105|1.12|8.33|0.00|2|3ffff3fc003fdff7fdff7fdff7fdff7fdff;87|10.42|7.85|-0.00|1|84731ccf334cd3a4e9fa7b9ce338cc3"
    "30c4;39|0.96|2.56|-5.51|1|ff3fcff3fcff3fcff3fcff3fcff3fcff"
)
_HV_TEXT_RGB = (0.13, 0.15, 0.16)   # the site's body-text colour; grey headers, buttons and red notes are skipped
_HV_MIRROR = {"(": ")", ")": "(", "[": "]", "]": "[", "{": "}", "}": "{"}
_HV_TPL = None


def _hv_templates():
    global _HV_TPL
    if _HV_TPL is None:
        out = []
        for part in _HV_TPL_SRC.split(";"):
            code, w, h, dy, ns, hx = part.split("|")
            out.append((chr(int(code)) if code != "0" else "_", float(w), float(h), float(dy), int(ns), int(hx, 16)))
        _HV_TPL = out
    return _HV_TPL


def _hv_subpaths(body, steps=6):
    subs, cur, stack = [], [], []
    for t in body.split():
        if t == "m":
            if cur:
                subs.append(cur)
            cur = [(stack[0], stack[1])]
            stack = []
        elif t == "l":
            cur.append((stack[0], stack[1]))
            stack = []
        elif t == "c":
            x0, y0 = cur[-1]
            x1, y1, x2, y2, x3, y3 = stack
            for i in range(1, steps + 1):
                s = i / steps
                a, b, c, d = (1 - s) ** 3, 3 * (1 - s) ** 2 * s, 3 * (1 - s) * s * s, s ** 3
                cur.append((a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3))
            stack = []
        elif t != "h":
            stack.append(float(t))
    if cur:
        subs.append(cur)
    return subs


def _hv_rel(pts, x0, y0):
    rel = []
    for p in pts:
        nums = [float(v) for v in p[:-1]]
        rel.append(" ".join(f"{v - (x0 if i % 2 == 0 else y0):.4f}" for i, v in enumerate(nums)) + " " + p[-1])
    return "\n".join(rel)


def _hv_page_glyphs(page):
    """(x, y, body) of every body-text letter on a page, body relative to (x, y). One pass over the drawing commands."""
    raw = page.get_contents().get_data().decode("latin-1")
    out = []
    origin, col, path = None, None, []
    stack = []
    for line in raw.split("\n"):
        t = line.split()
        if not t:
            continue
        op = t[-1]
        if op in ("m", "l", "c", "h"):
            path.append(t)
        elif op == "rg" and len(t) == 4:
            col = (round(float(t[0]), 2), round(float(t[1]), 2), round(float(t[2]), 2))
        elif op == "cm" and len(t) == 7:
            if t[0] == "1.000000" and t[1] == "0.000000" and t[2] == "0.000000" and t[3] == "1.000000":
                origin = (float(t[4]), float(t[5]))
        elif op == "q":
            stack.append((origin, col))
        elif op == "Q":
            origin, col = stack.pop() if stack else (None, None)
            path = []
        elif op == "n":            # clipping path (W n / W* n): not a letter
            path = []
        elif op in ("f", "f*"):
            if path and col == _HV_TEXT_RGB:
                if origin is not None:
                    out.append((origin[0], origin[1], "\n".join(" ".join(p) for p in path)))
                else:
                    # straight-line letters (ו, י, ן, -, /, ') are drawn at absolute positions, one outline each
                    sub = []
                    for p in path + [["0", "0", "m"]]:
                        if p[-1] == "m" and sub:
                            pts = [q for q in sub if q[-1] != "h"]
                            xs = [float(q[0]) for q in pts]
                            ys = [float(q[1]) for q in pts]
                            if max(xs) - min(xs) < 20 and max(ys) - min(ys) < 20:
                                out.append((xs[0], ys[0], _hv_rel(pts, xs[0], ys[0])))
                            sub = []
                        sub.append(p)
            path = []
    return out


def _hv_box(x, y, subs):
    xs = [x + p[0] for q in subs for p in q]
    ys = [y + p[1] for q in subs for p in q]
    return min(xs), min(ys), max(xs), max(ys)


def _hv_bits(x, y, subs, box):
    from PIL import Image, ImageDraw, ImageChops
    x0, y0, x1, y1 = box
    S = 4
    size = (int(max(x1 - x0, 0.3) * S) + 2, int(max(y1 - y0, 0.3) * S) + 2)
    img = Image.new("1", size, 0)
    for sub in subs:
        pts = [((x + px - x0) * S + 1, (y + py - y0) * S + 1) for px, py in sub]
        if len(pts) > 2:
            layer = Image.new("1", size, 0)
            ImageDraw.Draw(layer).polygon(pts, fill=1)
            img = ImageChops.logical_xor(img, layer)
    small = img.convert("L").resize((10, 14), Image.BILINEAR)
    v = 0
    for px in small.tobytes():
        v = (v << 1) | (1 if px > 90 else 0)
    return v


def _hv_classify(w, h, dy, ns, bits):
    best, bd = "", 1e9
    for lab, tw, th, tdy, tns, tb in _hv_templates():
        d = 3 * (abs(w - tw) + abs(h - th) + abs(dy - tdy)) + 6 * abs(ns - tns)
        if d >= bd:
            continue
        d += bin(bits ^ tb).count("1")
        if d < bd:
            best, bd = lab, d
    return best


def _hv_is_rtl(ch):
    import unicodedata
    return unicodedata.bidirectional(ch) in ("R", "AL")


def _hv_logical(vis):
    """Left-to-right visual text of a Hebrew line -> reading order (numbers and Latin words keep their order)."""
    out, run = [], []

    def flush():
        if run:
            out.extend(reversed(run))
            run.clear()

    for ch in vis[::-1]:
        if _hv_is_rtl(ch):
            flush()
            out.append(ch)
        elif ch.isascii() and (ch.isalnum() or ch == "@"):
            run.append(ch)
        elif run and ch in ".:/-,_":
            run.append(ch)
        else:
            flush()
            out.append(_HV_MIRROR.get(ch, ch))
    flush()
    s = "".join(out)
    # punctuation that belonged to the end of a number run sits in front of it after the flip
    return re.sub(r"\s+", " ", s).strip()


def _hv_page_lines(page):
    """Text lines of a page: list of (cy, [segments]) with segment = (x0, x1, text)."""
    import statistics
    items = []
    for x, y, body in _hv_page_glyphs(page):
        subs = _hv_subpaths(body)
        if not subs:
            continue
        box = _hv_box(x, y, subs)
        items.append((box, x, y, subs, body.count(" m")))
    items.sort(key=lambda t: (t[0][1] + t[0][3]) / 2)
    lines = []
    for it in items:
        cy = (it[0][1] + it[0][3]) / 2
        if lines and abs(lines[-1]["cy"] - cy) < 4.5:
            ln = lines[-1]
            ln["items"].append(it)
            ln["cy"] = (ln["cy"] * (len(ln["items"]) - 1) + cy) / len(ln["items"])
        else:
            lines.append({"cy": cy, "items": [it]})
    out = []
    cache = {}
    for ln in lines:
        base = statistics.median(b[3] for b, *_ in ln["items"])
        chars = []
        for box, x, y, subs, ns in ln["items"]:
            w, h, dy = box[2] - box[0], box[3] - box[1], box[3] - base
            key = (round(w, 1), round(h, 1), round(dy, 1), ns, round(x - box[0], 1), round(y - box[1], 1), len(subs), sum(len(s) for s in subs))
            lab = cache.get(key)
            if lab is None:
                lab = _hv_classify(w, h, dy, ns, _hv_bits(x, y, subs, box))
                cache[key] = lab
            if lab and lab != "_":
                chars.append((box, lab))
        chars.sort(key=lambda t: t[0][0])
        # a Latin l / I has the same shape as ו: inside a Latin word it is a Latin letter
        for i, (box, lab) in enumerate(chars):
            if lab != "ו":
                continue
            nb = []
            if i > 0 and box[0] - chars[i - 1][0][2] < 2.8:
                nb.append(chars[i - 1][1])
            if i + 1 < len(chars) and chars[i + 1][0][0] - box[2] < 2.8:
                nb.append(chars[i + 1][1])
            latin = [c for c in nb if c.isascii() and c.isalpha()]
            if latin:
                chars[i] = (box, "I" if all(c.isupper() for c in latin) else "l")
        segs, cur, prev, prev_lab = [], [], None, ""
        for box, lab in chars:
            gap = box[0] - prev if prev is not None else 0
            if prev is not None and gap > 12:
                segs.append(cur)
                cur = []
            elif prev is not None:
                lim = 3.0 + (0.9 if "1" in (lab, prev_lab) else 0) if (lab.isdigit() and prev_lab.isdigit()) else 2.8
                if gap > lim:
                    cur.append((None, " "))
            cur.append((box, lab))
            prev, prev_lab = box[2], lab
        if cur:
            segs.append(cur)
        seg_out = []
        for sg in segs:
            boxes = [b for b, _ in sg if b is not None]
            seg_out.append((boxes[0][0], boxes[-1][2], _hv_logical("".join(l for _, l in sg))))
        if seg_out:
            out.append((ln["cy"], seg_out))
    return out


_HV_DATE_RE = re.compile(r"(\d{2})/(\d{2})/(\d{2})")
_HV_MONEY_RE = re.compile(r"(\d[\d,]*\.\d{2})")


def parse_hever_vector_pdf(reader):
    """Orders from a Hever orders page saved as drawn letters. Same columns as parse_hever_pdf."""
    orders = []
    cur = None
    for pi, page in enumerate(reader.pages):
        for cy, segs in _hv_page_lines(page):
            oid = next((s for s in segs if re.fullmatch(r"\d{8,10}", s[2].replace(" ", ""))), None)
            dseg = next((s for s in segs if _HV_DATE_RE.search(s[2])), None)
            if oid is not None and dseg is not None:
                dm = _HV_DATE_RE.search(dseg[2])
                money = [s for s in segs if "₪" in s[2] and _HV_MONEY_RE.search(s[2])]
                total = 0.0
                if money:
                    leftmost = min(money, key=lambda s: s[0])
                    total = float(_HV_MONEY_RE.search(leftmost[2]).group(1).replace(",", ""))
                left = [s for s in segs if s[1] < min([m[0] for m in money] or [1e9]) and re.search(r"[֐-׿]", s[2])]
                status = min(left, key=lambda s: s[0])[2] if left else ""
                cur = {
                    "order_id": oid[2].replace(" ", ""),
                    "date": f"20{dm.group(3)}-{dm.group(2)}-{dm.group(1)}",
                    "amount": total, "status": status, "desc_x1": dseg[1], "lines": [],
                }
                orders.append(cur)
                continue
            if cur is not None:
                for x0, x1, txt in segs:
                    if abs(x1 - cur["desc_x1"]) < 4.5:
                        cur["lines"].append(txt)
    rows = []
    for i, o in enumerate(orders):
        desc = " ".join(o["lines"])
        desc = re.split(r"הערות\s*:", desc)[0].strip(" -")
        rows.append({
            "id": i + 1, "order_id": o["order_id"], "date": o["date"], "item": desc,
            "category": "Hever Item", "amount": o["amount"], "status": o["status"],
        })
    return pd.DataFrame(rows, columns=["id", "order_id", "date", "item", "category", "amount", "status"])


def parse_hever_pdf(uploaded_file):
    if hasattr(uploaded_file, "seek"):
        try:
            uploaded_file.seek(0)
        except Exception:
            pass
    if hasattr(uploaded_file, "read"):
        reader = pypdf.PdfReader(io.BytesIO(uploaded_file.read()))
    else:
        reader = pypdf.PdfReader(uploaded_file)
    first_text = (reader.pages[0].extract_text() or "") if len(reader.pages) else ""
    pdf_text = "\n".join([(page.extract_text() or "") for page in reader.pages]) if len(first_text.strip()) >= 40 else first_text
    if len(pdf_text.strip()) < 40:
        # "Microsoft Print to PDF" saves the letters as drawn shapes: read them by shape
        return parse_hever_vector_pdf(reader)[["id", "order_id", "date", "item", "category", "amount"]]
    positions = [m.start() for m in re.finditer(r"(\n|^)(\d{8,10})", pdf_text) if int(m.group(2)) > 10000000]

    orders = []
    for i in range(len(positions)):
        block = pdf_text[positions[i]: positions[i + 1] if i + 1 < len(positions) else len(pdf_text)]
        m_id = re.search(r"\b1\d{8}\b|\b1\d{7}\b", block)
        m_date = re.search(r"(\d{2}/\d{2}/\d{2})", block)
        if not m_date:
            continue
        dt_obj = pd.to_datetime(m_date.group(1), format="%d/%m/%y", errors="coerce")
        final_price = 0.0
        for p in re.findall(r"₪\s*([\d\.,]+)", block):
            try:
                v = float(p.replace(",", ""))
                if v > 0:
                    final_price = v
            except Exception:
                pass
        desc_lines = []
        for line in [l.strip() for l in block.splitlines() if l.strip()]:
            l_sub = re.sub(r"^\d{8,10}|\d{2}/\d{2}/\d{2}|\d{2}:\d{2}", "", line).strip()
            if l_sub and not any(ik in l_sub for ik in ["שלח העתק", "בטל הזמנה", "הצג כרטיסים", "negishut@hvr.co.il", "הערות"]):
                if not l_sub.startswith("1₪") and not l_sub.startswith("₪"):
                    desc_lines.append(l_sub)
        orders.append({
            "id": i + 1,
            "order_id": m_id.group(0) if m_id else "",
            "date": dt_obj.strftime("%Y-%m-%d") if pd.notna(dt_obj) else "",
            "item": re.split(r"הערות\s*:", " ".join(desc_lines))[0].strip(" -"),
            "category": "Hever Item",
            "amount": final_price,
        })
    return pd.DataFrame(orders)


def sync_hever_matches(db):
    expenses_df = db["Expenses"]
    hever_df = db["Hever_Catalog"]
    if expenses_df.empty or hever_df.empty:
        return 0
    h_amt = pd.to_numeric(hever_df["amount"], errors="coerce")
    h_dates = pd.to_datetime(hever_df["date"], errors="coerce")
    used_rows = set()
    updated_count = 0
    for idx, row in expenses_df.iterrows():
        m = str(row["original_merchant"]).strip()
        # Hever charges ("חבר כללי", "חבר אתרים", ...). Not "חברת ..." companies (electricity, phone),
        # and not Hever card top-ups (טעינות), which have no order behind them.
        if not ("חבר" in m and "חברת" not in m and "טעינות" not in m and "אפקה" not in m):
            continue
        c_date = str(row["date"]).strip()
        c_amt = float(pd.to_numeric(row["amount"], errors="coerce") or 0.0)
        unused = ~hever_df.index.isin(list(used_rows))
        matches = hever_df[(hever_df["date"].astype(str) == c_date) & ((h_amt - c_amt).abs() < 0.01) & unused]
        if matches.empty:
            dt_cc = pd.to_datetime(c_date, errors="coerce")
            if pd.notna(dt_cc):
                matches = hever_df[((h_dates - dt_cc).dt.days.abs() <= 2) & ((h_amt - c_amt).abs() < 0.01) & unused]
        if not matches.empty:
            m_item = matches.iloc[0]
            used_rows.add(matches.index[0])
            oid = str(m_item["order_id"])
            # the transaction's name: the first 30 characters of the order's description in the Hever PDF
            new_desc = str(m_item["item"]).strip()[:30].strip() or f"Hever #{oid}"
            if str(expenses_df.at[idx, "hever_order_id"]) != oid or str(expenses_df.at[idx, "description"]) != new_desc:
                expenses_df.at[idx, "description"] = new_desc
                expenses_df.at[idx, "hever_order_id"] = oid
                updated_count += 1
    db["Expenses"] = expenses_df
    return updated_count


class _LocalStatementFile:
    """File wrapper so local/GitHub statement files use the exact same parser as st.file_uploader."""

    def __init__(self, filepath):
        self.filepath = filepath
        self.name = os.path.basename(filepath)
        self._buf = None

    def _ensure_buf(self):
        if self._buf is None:
            with open(self.filepath, "rb") as fp:
                self._buf = io.BytesIO(fp.read())

    def read(self, *args):
        self._ensure_buf()
        return self._buf.read(*args)

    def seek(self, pos):
        self._ensure_buf()
        return self._buf.seek(pos)


def discover_repo_statement_files(base_dir="."):
    ignored = {DB_XLSX.lower(), UPDATES_XLSX.lower()}
    found = []
    scan_dirs = [base_dir] + [os.path.join(base_dir, s) for s in ("statements", "data", "uploads") if os.path.isdir(os.path.join(base_dir, s))]
    for d in scan_dirs:
        try:
            entries = sorted(os.listdir(d))
        except Exception:
            continue
        for fname in entries:
            fl = fname.lower()
            if fname.startswith("~$") or fl in ignored:
                continue
            full_p = os.path.join(d, fname)
            if fl.endswith((".xlsx", ".xls", ".pdf")) and os.path.isfile(full_p):
                found.append(full_p)
    return found


def process_uploaded_files_into_db(file_list, db_raw, mapping_override=None):
    """Parses statement files into the RAW imported data dict (main_*). Returns per-file summaries."""
    custom_rules = get_custom_rules_from_db(load_db(apply_updates=True))
    u_db = load_updates_db()
    src_maps = load_source_mappings(u_db)
    del_df = u_db.get("Deleted_Transactions", pd.DataFrame())
    del_map = {
        str(r["tx_fingerprint"]).strip(): r
        for _, r in del_df.iterrows()
        if str(r.get("tx_fingerprint", "")).strip()
    } if not del_df.empty else {}
    revived_fps = set()
    summaries = []

    def _filter_deleted(df, tx_type):
        if not del_map or df.empty:
            return df
        keep = []
        for _, r in df.iterrows():
            fp = make_tx_fingerprint(r, tx_type)
            if fp in del_map:
                if _is_same_as_deleted_record(r, del_map[fp]):
                    keep.append(False)
                    continue
                revived_fps.add(fp)
            keep.append(True)
        return df[keep].reset_index(drop=True)

    for uf in file_list:
        try:
            if uf.name.lower().endswith((".xlsx", ".xls", ".csv")):
                df_exp, df_inc, src_name = parse_statement_file(uf, custom_rules, src_maps, mapping_override)
                orig_len = len(df_exp) + len(df_inc)
                df_exp = _filter_deleted(df_exp, "Expense")
                df_inc = _filter_deleted(df_inc, "Income")
                added_exp = insert_ignore_expenses(df_exp, db_raw)
                added_inc = insert_ignore_incomes(df_inc, db_raw)
                src_label = src_name or (
                    df_exp["payment_method"].iloc[0] if not df_exp.empty
                    else ("Bank Account (FIBI)" if not df_inc.empty else "Excel Statement")
                )
                dates = (df_exp["date"].dropna().tolist() if not df_exp.empty else []) + (df_inc["date"].dropna().tolist() if not df_inc.empty else [])
                summaries.append({
                    "File": uf.name,
                    "Detected Source": src_label,
                    "Date Span": f"{fmt_short_date(min(dates))} → {fmt_short_date(max(dates))}" if dates else "N/A",
                    "New Expenses": added_exp,
                    "New Incomes": added_inc,
                    "Duplicates Skipped": orig_len - added_exp - added_inc,
                    "Status": "Ready",
                })
            elif uf.name.lower().endswith(".pdf"):
                df_hever = parse_hever_pdf(uf)
                if not df_hever.empty:
                    existing_h = db_raw["Hever_Catalog"]
                    if not existing_h.empty:
                        # an order can hold several items (same order number), so an old row is replaced only by
                        # the same order number with the same amount; rows of the new file are all kept
                        def _hamt(df_):
                            return pd.to_numeric(df_["amount"], errors="coerce").round(2).astype(str)

                        def _hkey(df_):
                            oid = df_["order_id"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
                            return oid + "|" + _hamt(df_)

                        def _dkey(df_):
                            return df_["date"].astype(str).str.strip() + "|" + _hamt(df_)
                        # an old row covered by the new file (same order and amount, or same day and amount) is replaced
                        old_cov = _hkey(existing_h).isin(set(_hkey(df_hever))) | _dkey(existing_h).isin(set(_dkey(df_hever)))
                        keep_old = existing_h[~old_cov]
                        merged_h = pd.concat([df_hever, keep_old], ignore_index=True).reset_index(drop=True)
                        merged_h["id"] = range(1, len(merged_h) + 1)
                    else:
                        merged_h = df_hever
                    db_raw["Hever_Catalog"] = merged_h
                    summaries.append({
                        "File": uf.name,
                        "Detected Source": "Hever PDF Catalog",
                        "Date Span": f"{fmt_short_date(df_hever['date'].min())} → {fmt_short_date(df_hever['date'].max())}",
                        "New Expenses": 0,
                        "New Incomes": 0,
                        "Duplicates Skipped": 0,
                        "Status": f"{len(df_hever)} orders",
                    })
        except Exception as e:
            summaries.append({
                "File": uf.name, "Detected Source": "Error", "Date Span": "N/A",
                "New Expenses": 0, "New Incomes": 0, "Duplicates Skipped": 0, "Status": f"Error: {e}",
            })
    st.session_state["_last_hever_matches_updated"] = sync_hever_matches(db_raw)
    if revived_fps and not u_db["Deleted_Transactions"].empty:
        u_db["Deleted_Transactions"] = u_db["Deleted_Transactions"][
            ~u_db["Deleted_Transactions"]["tx_fingerprint"].astype(str).str.strip().isin(revived_fps)
        ].reset_index(drop=True)
        write_updates_db(u_db, commit_msg=f"Clear {len(revived_fps)} superseded deleted tx")
    return summaries


def auto_sync_repo_statement_files(base_dir="."):
    """Automatically imports any new/updated .xlsx/.xls/.pdf statement files found in the app folder."""
    stmt_paths = discover_repo_statement_files(base_dir)
    if not stmt_paths:
        return None
    sig = tuple((os.path.relpath(p, base_dir), os.path.getsize(p), int(os.path.getmtime(p))) for p in stmt_paths)
    if st.session_state.get("repo_files_sync_sig") == sig:
        return None
    db_work = load_db(apply_updates=False)
    prev_hever_n = len(db_work["Hever_Catalog"])
    sums = process_uploaded_files_into_db([_LocalStatementFile(p) for p in stmt_paths], db_work)
    tot_exp = sum(int(s.get("New Expenses", 0)) for s in sums)
    tot_inc = sum(int(s.get("New Incomes", 0)) for s in sums)
    hever_delta = max(0, len(db_work["Hever_Catalog"]) - prev_hever_n)
    hever_matches = int(st.session_state.get("_last_hever_matches_updated", 0))
    st.session_state["repo_files_sync_sig"] = sig
    if tot_exp > 0 or tot_inc > 0 or hever_delta > 0 or hever_matches > 0:
        write_main_db(db_work, commit_msg=f"Auto-import {tot_exp + tot_inc} tx from repo statement files")
        return (tot_exp, tot_inc, hever_delta)
    return None


@st.cache_data(show_spinner=False)
def _cached_load_preprocessed_data(db_path, db_mtime):
    """Loads, merges, parses dates/numerics, sorts, and precomputes all-time metadata once per DB write."""
    db = _cached_load_merged_db(db_path, db_mtime, True)
    expenses_df = db["Expenses"].copy()
    incomes_df = db["Incomes"].copy()

    defined_savings_types = sorted(db["Savings_Types"]["name"].dropna().unique().tolist()) or DEFAULT_SAVINGS_TYPES
    trip_names = db["Trips"]["name"].dropna().astype(str).tolist()
    if not expenses_df.empty:
        trip_names += [t for t in expenses_df["trip_name"].dropna().astype(str).tolist() if t.strip()]
    defined_trips = sorted(set(t for t in trip_names if t.strip()))

    # Categories you erased: their transactions (also ones imported later) show under the category you chose
    _moves = category_moves(db)
    if _moves:
        for _df in (expenses_df, incomes_df):
            if not _df.empty:
                _df["category"] = _df["category"].replace(_moves)

    if not expenses_df.empty:
        expenses_df["date_dt"] = pd.to_datetime(expenses_df["date"], errors="coerce")
        expenses_df["ym"] = expenses_df["date_dt"].dt.strftime("%Y-%m")
        expenses_df["amount"] = pd.to_numeric(expenses_df["amount"], errors="coerce").fillna(0.0)
        expenses_df["is_savings"] = pd.to_numeric(expenses_df["is_savings"], errors="coerce").fillna(0).astype(int)
        for c, dflt in (("savings_account", ""), ("savings_type", "General Savings"), ("trip_name", ""), ("payment_method", "")):
            expenses_df[c] = expenses_df[c].fillna(dflt).astype(str)
        expenses_df = expenses_df.sort_values(by="date_dt", ascending=True).reset_index(drop=True)
        # Drop the bank's lump-sum payment of a card bill when the card's own statement is imported (no double counting)
        _accts = sorted(set(expenses_df["payment_method"].astype(str)) - {""})
        _cards = {a for a, c in get_account_settings(db, _accts).items() if c["is_card"]}
        _dup = card_bill_duplicate_mask(expenses_df, _cards)
        if _dup.any():
            expenses_df = expenses_df[~_dup].reset_index(drop=True)

    if not incomes_df.empty:
        incomes_df["date_dt"] = pd.to_datetime(incomes_df["date"], errors="coerce")
        incomes_df["ym"] = incomes_df["date_dt"].dt.strftime("%Y-%m")
        incomes_df["amount"] = pd.to_numeric(incomes_df["amount"], errors="coerce").fillna(0.0)
        incomes_df["is_savings"] = pd.to_numeric(incomes_df["is_savings"], errors="coerce").fillna(0).astype(int)
        incomes_df["savings_account"] = incomes_df["savings_account"].fillna("").astype(str)
        incomes_df["savings_type"] = incomes_df["savings_type"].fillna("General Savings").astype(str)
        blank_cat = incomes_df["category"].astype(str).str.strip() == ""
        if blank_cat.any():
            incomes_df.loc[blank_cat, "category"] = incomes_df.loc[blank_cat, "description"].apply(categorize_income)
        # Backfill the account of older income rows (imported before incomes stored a payment method)
        incomes_df["payment_method"] = incomes_df["payment_method"].fillna("").astype(str).str.strip()
        blank_pm = incomes_df["payment_method"] == ""
        if blank_pm.any():
            fs_map = {}
            if not expenses_df.empty:
                fs_map = (
                    expenses_df[expenses_df["file_source"].astype(str) != ""]
                    .groupby("file_source")["payment_method"]
                    .agg(lambda s: s.mode().iat[0] if not s.mode().empty else "")
                    .to_dict()
                )
            filled = incomes_df.loc[blank_pm, "file_source"].map(fs_map).fillna("")
            manual = incomes_df.loc[blank_pm, "file_source"].astype(str) == "Manual Entry"
            filled = filled.where(~manual, "Manual Entry")
            incomes_df.loc[blank_pm, "payment_method"] = filled.where(filled != "", "Bank Account (FIBI)")
        incomes_df = incomes_df.sort_values(by="date_dt", ascending=True).reset_index(drop=True)

    all_pure_exp = float(expenses_df[expenses_df["is_savings"] == 0]["amount"].sum()) if not expenses_df.empty else 0.0
    all_sav_exp = float(expenses_df[expenses_df["is_savings"] == 1]["amount"].sum()) if not expenses_df.empty else 0.0
    all_inc_tot = float(incomes_df["amount"].sum()) if not incomes_df.empty else 0.0
    all_inc_sav = float(incomes_df[incomes_df["is_savings"] == 1]["amount"].sum()) if not incomes_df.empty else 0.0
    all_time_net_liquid_flow = all_inc_tot - all_pure_exp - all_sav_exp - all_inc_sav
    initial_cash_offset = get_app_setting_float(db, "initial_cash_offset", 0.0)

    all_yms = sorted(
        set(
            (expenses_df["ym"].dropna().tolist() if not expenses_df.empty else [])
            + (incomes_df["ym"].dropna().tolist() if not incomes_df.empty else [])
        ),
        reverse=True,
    )
    full_ym_list = (
        [str(p) for p in pd.period_range(pd.Period(all_yms[-1], freq="M"), pd.Period(all_yms[0], freq="M"), freq="M")]
        if all_yms else []
    )
    _hidden = set(get_json_setting(db, "hidden_categories", [])) | set(_moves)
    existing_cats = (set(STANDARD_CATEGORIES) | set(get_json_setting(db, "custom_categories", []))) - _hidden
    if not expenses_df.empty:
        existing_cats.update(expenses_df["category"].dropna().unique().tolist())
    if not incomes_df.empty:
        existing_cats.update(incomes_df["category"].dropna().unique().tolist())
    pms = set()
    if not expenses_df.empty:
        pms.update(expenses_df["payment_method"].dropna().astype(str).tolist())
    if not incomes_df.empty:
        pms.update(incomes_df["payment_method"].dropna().astype(str).tolist())
    pms.discard("")

    return {
        "db": db,
        "expenses_df": expenses_df,
        "incomes_df": incomes_df,
        "defined_savings_types": defined_savings_types,
        "defined_trips": defined_trips,
        "all_time_net_liquid_flow": all_time_net_liquid_flow,
        "initial_cash_offset": initial_cash_offset,
        "current_liquid_cash": initial_cash_offset + all_time_net_liquid_flow,
        "all_yms": all_yms,
        "full_ym_list": full_ym_list,
        "all_categories": sorted(c for c in existing_cats if str(c).strip()),
        "pm_options": ["All Accounts"] + sorted(pms),
    }


# ==============================================================================
# 5. DIALOGS (all user changes are written ONCE, to the updates namespace)
# ==============================================================================
def _clear_tx_selection():
    st.session_state["act_sel"] = set()


@st.dialog("Edit Selected Transactions")
def open_transaction_edit_popup(selected_rows_df, all_categories, defined_trips, defined_savings_types):
    n_sel = len(selected_rows_df)
    first_row = selected_rows_df.iloc[0]
    if n_sel == 1:
        banner_title = f"<b>{esc(first_row['description'])}</b> • ₪{first_row['amount']:,.2f} ({fmt_short_date(first_row['date'])})"
    else:
        banner_title = f"<b>{n_sel} Transactions Selected</b> • Total: ₪{selected_rows_df['amount'].sum():,.2f}"
    st.markdown(f'<div class="edit-menu-banner">{banner_title}</div>', unsafe_allow_html=True)

    tx_edit = _tx_basic_edit_fields(first_row) if n_sel == 1 else None

    cat_options = ["Keep Current"] + all_categories
    cur_cat = str(first_row["category"])
    def_cat_idx = cat_options.index(cur_cat) if (n_sel == 1 and cur_cat in cat_options) else 0
    ec_c1, ec_c2 = st.columns(2)
    with ec_c1:
        chosen_cat = mobile_selectbox("Category", options=cat_options, index=def_cat_idx, key="popup_edit_cat")
    with ec_c2:
        custom_cat_txt = st.text_input("Or new category:", key="popup_edit_custom_cat")
    if custom_cat_txt.strip():
        target_category = custom_cat_txt.strip()
    elif chosen_cat == "Keep Current":
        target_category = None
    else:
        target_category = chosen_cat

    has_exp_or_sav = any(selected_rows_df["type"].isin(["Expense", "Savings"]))
    target_trip = None
    if has_exp_or_sav:
        t_col1, t_col2 = st.columns(2)
        with t_col1:
            trip_options = ["Keep Current", "None (Remove Trip)"] + defined_trips
            cur_trip = str(first_row.get("trip_name", "")).strip()
            def_trip_idx = trip_options.index(cur_trip) if (n_sel == 1 and cur_trip in trip_options) else 0
            chosen_trip_opt = mobile_selectbox("Trip", options=trip_options, index=def_trip_idx, key="popup_edit_trip")
        with t_col2:
            new_trip_inline = st.text_input("Or new Trip:", key="popup_edit_new_trip")
        if new_trip_inline.strip():
            target_trip = new_trip_inline.strip()
        elif chosen_trip_opt == "None (Remove Trip)":
            target_trip = ""
        elif chosen_trip_opt != "Keep Current":
            target_trip = chosen_trip_opt

    is_currently_savings = bool(int(first_row.get("is_savings", 0) or 0) == 1) if n_sel == 1 else False
    sav_chk_lbl = "Route to Savings Account (Exclude from expenses)" if has_exp_or_sav else "Route Reimbursement / Income to Savings Account"
    assign_to_savings = st.checkbox(sav_chk_lbl, value=is_currently_savings, key="popup_edit_sav_chk")
    target_savings_type, target_savings_acc = "General Savings", ""
    if assign_to_savings:
        cur_sav_type = str(first_row.get("savings_type") or "General Savings")
        def_type_idx = defined_savings_types.index(cur_sav_type) if cur_sav_type in defined_savings_types else 0
        chosen_sav_type = mobile_selectbox("Savings Type:", options=defined_savings_types, index=def_type_idx, key="popup_edit_sav_type")
        custom_type_input = st.text_input("Or new Savings Type:", key="popup_edit_new_sav_type")
        target_savings_type = custom_type_input.strip() or chosen_sav_type
        target_savings_acc = st.text_input(
            "Target Institution:", value=str(first_row.get("savings_account", "") or "General Savings"), key="popup_edit_sav_acc"
        )

    unique_merchants = [str(m).strip() for m in selected_rows_df["original_merchant"].dropna().unique() if str(m).strip()]
    merch_label = f"'{unique_merchants[0]}'" if len(unique_merchants) == 1 else f"all {len(unique_merchants)} selected merchants"
    auto_assign_rule = st.checkbox(f"Always apply to {merch_label}", value=False, key="popup_edit_rule_chk")

    act_c1, act_c2 = st.columns(2)
    with act_c1:
        if st.button("Apply & Save", key="popup_save_btn", type="primary", **FULL):
            u_curr = load_updates_db()
            merged = load_db(apply_updates=True)
            now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            final_flag = 1 if assign_to_savings else 0
            final_acc = target_savings_acc.strip() if assign_to_savings else ""
            final_type = target_savings_type.strip() if assign_to_savings else "General Savings"

            if assign_to_savings and final_type:
                _ensure_named_row(u_curr, "Savings_Types", final_type)
            if target_trip:
                _ensure_named_row(u_curr, "Trips", target_trip, {"start_date": str(first_row["date"]), "end_date": str(first_row["date"]), "notes": ""})

            rows = []
            # 1) "Always apply" rule: re-tag every matching transaction (selected rows are applied after, so they win)
            if auto_assign_rule and unique_merchants and (target_category is not None or assign_to_savings):
                if target_category is not None:
                    for m_pat in unique_merchants:
                        _upsert_rule(u_curr, m_pat, target_category, final_flag, final_acc, final_type)
                e_all, i_all = merged["Expenses"], merged["Incomes"]
                for m_pat in unique_merchants:
                    ov = {}
                    if target_category is not None:
                        ov["category"] = str(target_category)
                    if assign_to_savings or n_sel == 1:
                        ov.update(is_savings=final_flag, savings_account=final_acc, savings_type=final_type)
                    if not e_all.empty:
                        mask = (e_all["original_merchant"].astype(str) == m_pat) | (e_all["description"].astype(str) == m_pat)
                        rows += [exp_update_row(mr, now_iso, **ov) for _, mr in e_all[mask].iterrows()]
                    if not i_all.empty:
                        imask = i_all["description"].astype(str) == m_pat
                        rows += [inc_update_row(mi, now_iso, **ov) for _, mi in i_all[imask].iterrows()]

            # 2) The selected rows themselves
            for _, srow in selected_rows_df.iterrows():
                row_cat = str(srow["category"]) if target_category is None else str(target_category)
                if n_sel > 1 and not assign_to_savings:
                    sav_vals = dict(
                        is_savings=int(pd.to_numeric(srow.get("is_savings", 0), errors="coerce") or 0),
                        savings_account=str(srow.get("savings_account", "") or ""),
                        savings_type=str(srow.get("savings_type", "") or "General Savings"),
                    )
                else:
                    sav_vals = dict(is_savings=final_flag, savings_account=final_acc, savings_type=final_type)
                if tx_edit:
                    sav_vals.update(tx_edit)
                if srow["type"] in ["Expense", "Savings"]:
                    row_trip = str(srow.get("trip_name", "") or "") if target_trip is None else target_trip
                    rows.append(exp_update_row(srow, now_iso, category=row_cat, trip_name=row_trip, **sav_vals))
                else:
                    rows.append(inc_update_row(srow, now_iso, category=row_cat, **sav_vals))

            u_curr = upsert_transaction_updates(u_curr, rows)
            summary_change = target_category if target_category is not None else "keep categories"
            if target_trip is not None:
                summary_change += f", trip={target_trip or 'None'}"
            write_updates_db(u_curr, commit_msg=f"Edit {n_sel} tx -> {summary_change}")
            _clear_tx_selection()
            _rerun_app()
    with act_c2:
        if st.button("Clear Selection", key="popup_clear_btn", **FULL):
            _clear_tx_selection()
            _rerun_app()

    st.markdown("---")
    del_lbl = "Delete Transaction" if n_sel == 1 else f"Delete {n_sel} Transactions"
    if st.button(del_lbl, key="popup_req_delete_btn", **FULL):
        st.session_state["pending_delete_tx_df"] = selected_rows_df.copy()
        _rerun_app()


def _reset_widget_keys(*prefixes):
    """Forget what was typed the last time a window was open, so it opens with the transaction's own values."""
    for k in [k for k in st.session_state.keys() if isinstance(k, str) and k.startswith(prefixes)]:
        del st.session_state[k]


def _currency_select(key, index=0):
    codes = [c for c, _ in TOP_CURRENCIES]
    labels = {c: f"{c} · {n}" for c, n in TOP_CURRENCIES}
    return mobile_selectbox("Currency", options=codes, index=index, format_func=lambda c: labels[c], key=key)


def _fx_rate_box(ccy, date_obj, amount, key, rate_default=None):
    """The small box for a foreign currency: exchange rate (USD/EUR filled in from the downloaded daily rates,
    others typed in) and the amount in shekels. Returns the rate (0 = not entered yet)."""
    auto_rate, how = fx_rate_info(ccy, date_obj.isoformat())
    if rate_default is None:
        rate_default = float(auto_rate) if auto_rate else 0.0
    with st.container(border=True, key=f"{key}_box"):
        rate = st.number_input(f"Exchange rate: 1 {ccy} = ? ₪", value=round(float(rate_default), 4), min_value=0.0,
                               step=0.01, format="%.4f", key=f"{key}_{ccy}_{date_obj.isoformat()}")
        if how == "daily":
            note = f"Daily rate for {fmt_short_date(date_obj.isoformat())} (downloaded). You can change it."
        elif how == "monthly":
            note = "Offline: using that month's average rate. You can change it."
        else:
            note = f"Type the {ccy} rate for that day."
        st.caption(f"**= ₪{amount * rate:,.2f}** · {note}")
    return float(rate)


def _tx_basic_edit_fields(row):
    """Name, date, amount and currency inputs for one transaction. Returns the edit_* values to save
    (only the ones that differ from the imported row are filled; empty = keep the imported value)."""
    cur_name = str(row.get("description", "") or "")
    try:
        cur_date = pd.to_datetime(str(row.get("date", ""))[:10]).date()
    except Exception:
        cur_date = datetime.date.today()
    cur_ils = float(pd.to_numeric(row.get("amount", 0), errors="coerce") or 0.0)
    codes = [c for c, _ in TOP_CURRENCIES]
    cur_ccy = str(row.get("edit_currency", "") or "").strip().upper() or "ILS"
    if cur_ccy not in codes:
        cur_ccy = "ILS"
    cur_orig = pd.to_numeric(row.get("edit_orig_amount", ""), errors="coerce")
    cur_rate = pd.to_numeric(row.get("edit_fx_rate", ""), errors="coerce")
    k = re.sub(r"\W", "", str(row.get("_fp", "") or row.get("id", "")))[:40]

    new_name = st.text_input("Name", value=cur_name, max_chars=80, key=f"popup_edit_name_{k}")
    d_c1, d_c2 = st.columns(2)
    with d_c1:
        new_date = st.date_input("Date", value=cur_date, format="DD/MM/YYYY", key=f"popup_edit_date_{k}")
    with d_c2:
        new_ccy = _currency_select(f"popup_edit_ccy_{k}", codes.index(cur_ccy))
    auto_rate, how = fx_rate_info(new_ccy, new_date.isoformat()) if new_ccy != "ILS" else (1.0, "daily")
    if new_ccy == "ILS":
        amt_default = cur_ils
    elif new_ccy == cur_ccy and pd.notna(cur_orig):
        amt_default = float(cur_orig)
    else:
        amt_default = abs(cur_ils) / auto_rate if auto_rate else 0.0   # today's shekel amount, in the new currency
    sym = "₪" if new_ccy == "ILS" else CURRENCY_SYMBOLS.get(new_ccy, new_ccy)
    new_amt = st.number_input(f"Amount ({sym})", value=round(abs(amt_default), 2), min_value=0.0, step=1.0,
                              format="%.2f", key=f"popup_edit_amt_{k}_{new_ccy}")
    sign = -1.0 if cur_ils < 0 else 1.0
    rate = 1.0
    if new_ccy != "ILS":
        keep = new_ccy == cur_ccy and pd.notna(cur_rate) and new_date == cur_date
        rate = _fx_rate_box(new_ccy, new_date, new_amt, f"popup_edit_rate_{k}", float(cur_rate) if keep else None)
    new_ils = round(sign * new_amt * rate, 2)

    out = {c: _edit_val(row, c) for c in _TX_EDIT_COLS}
    if new_name.strip() and new_name.strip() != cur_name:
        out["edit_name"] = new_name.strip()
    if new_date != cur_date:
        out["edit_date"] = new_date.isoformat()
    if new_ccy != "ILS" and rate <= 0:
        return out          # no rate yet: keep the amount as it is
    if new_ccy != cur_ccy or abs(new_ils - cur_ils) >= 0.005 or (new_ccy != "ILS" and (
            pd.isna(cur_orig) or abs(float(cur_orig) - new_amt) >= 0.005 or pd.isna(cur_rate) or abs(float(cur_rate) - rate) > 1e-6)):
        out["edit_amount"] = f"{new_ils:.2f}"
        out["edit_currency"] = "" if new_ccy == "ILS" else new_ccy
        out["edit_orig_amount"] = "" if new_ccy == "ILS" else f"{new_amt:.2f}"
        out["edit_fx_rate"] = "" if new_ccy == "ILS" else f"{rate:.6f}"
    return out


@st.dialog("Delete Transaction")
def open_delete_tx_confirm_popup(rows_to_delete_df):
    n_del = len(rows_to_delete_df)
    if n_del == 1:
        r0 = rows_to_delete_df.iloc[0]
        msg_html = (
            f"Delete this transaction?<br><b>{esc(r0['description'])}</b> • ₪{r0['amount']:,.2f} ({fmt_short_date(r0['date'])})"
            "<br><span style='font-size:0.75rem;opacity:0.85;'>It stays hidden even if you re-import the same statement.</span>"
        )
    else:
        msg_html = L("Delete <b>{n} transactions</b> (Total: <b>{total}</b>)?", n=n_del,
                     total=f"₪{float(rows_to_delete_df['amount'].sum()):,.2f}")
    st.markdown(f'<div class="danger-confirm-banner">{msg_html}</div>', unsafe_allow_html=True)

    dc1, dc2 = st.columns(2)
    with dc1:
        if st.button("Yes, Delete", key="confirm_del_tx_yes", type="primary", **FULL):
            u_curr = load_updates_db()
            now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            del_records, del_fps = [], set()
            for _, srow in rows_to_delete_df.iterrows():
                fp = make_tx_fingerprint(srow, srow["type"])
                del_fps.add(fp)
                del_records.append({
                    "tx_fingerprint": fp,
                    "tx_type": str(srow["type"]),
                    "date": str(srow["date"]),
                    "description": str(srow["description"]),
                    "amount": float(srow["amount"]),
                    "deleted_at": now_iso,
                })
            if not u_curr["Transaction_Updates"].empty:
                u_curr["Transaction_Updates"] = u_curr["Transaction_Updates"][
                    ~u_curr["Transaction_Updates"]["tx_fingerprint"].astype(str).isin(del_fps)
                ].reset_index(drop=True)
            del_cols = UPDATES_SCHEMA["Deleted_Transactions"]
            u_curr["Deleted_Transactions"] = (
                pd.concat([u_curr["Deleted_Transactions"], pd.DataFrame(del_records)[del_cols]], ignore_index=True)
                .drop_duplicates(subset=["tx_fingerprint"], keep="last")
                .reset_index(drop=True)
            )
            write_updates_db(u_curr, commit_msg=f"Delete {n_del} tx")
            _clear_tx_selection()
            st.session_state["pending_delete_tx_df"] = None
            _rerun_app()
    with dc2:
        if st.button("Cancel", key="confirm_del_tx_no", **FULL):
            st.session_state["pending_delete_tx_df"] = None
            _rerun_app()


def _retag_trip_rows(u_curr, old_name, new_name, now_iso):
    merged = load_db(apply_updates=True)
    e_df = merged["Expenses"]
    if e_df.empty:
        return u_curr
    mask = e_df["trip_name"].astype(str) == old_name
    rows = [exp_update_row(r, now_iso, trip_name=new_name) for _, r in e_df[mask].iterrows()]
    return upsert_transaction_updates(u_curr, rows)


@st.dialog("Delete Trip")
def open_delete_trip_confirm_popup(trip_name, tx_count):
    st.markdown(
        f'<div class="danger-confirm-banner">Delete trip <b>{esc(trip_name)}</b>?<br>'
        f'All <b>{tx_count}</b> assigned transactions will be untagged (they stay in your ledger).</div>',
        unsafe_allow_html=True,
    )
    tc1, tc2 = st.columns(2)
    with tc1:
        if st.button("Yes, Delete Trip", key="confirm_del_trip_yes", type="primary", **FULL):
            u_curr = load_updates_db()
            now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            u_curr["Trips"] = u_curr["Trips"][u_curr["Trips"]["name"].astype(str) != trip_name].reset_index(drop=True)
            u_curr = _retag_trip_rows(u_curr, trip_name, "", now_iso)
            write_updates_db(u_curr, commit_msg=f"Delete trip {trip_name}")
            st.session_state["selected_trip_view"] = None
            st.session_state["open_trip_category"] = None
            _rerun_app()
    with tc2:
        if st.button("Cancel", key="confirm_del_trip_no", **FULL):
            _rerun_app()


@st.dialog("Edit Trip")
def open_edit_trip_popup(trip_name, trip_meta, tx_dates):
    def _to_date(s, fallback):
        d = pd.to_datetime(s, errors="coerce")
        return d.date() if pd.notna(d) else fallback

    today = datetime.date.today()
    d_min = tx_dates[0] if tx_dates else today
    d_max = tx_dates[1] if tx_dates else today
    new_name = st.text_input("Trip name", value=trip_name, key="edit_trip_name")
    ec1, ec2 = st.columns(2)
    with ec1:
        s_date = st.date_input("Start", value=_to_date(trip_meta.get("start_date", ""), d_min), format="DD/MM/YYYY", key="edit_trip_s")
    with ec2:
        e_date = st.date_input("End", value=_to_date(trip_meta.get("end_date", ""), d_max), format="DD/MM/YYYY", key="edit_trip_e")
    notes = st.text_input("Notes", value=str(trip_meta.get("notes", "") or ""), key="edit_trip_notes")
    bc1, bc2 = st.columns(2)
    with bc1:
        if st.button("Save", key="edit_trip_save", type="primary", **FULL):
            nn = new_name.strip()
            if not nn:
                st.error("Please enter a trip name.")
            else:
                u_curr = load_updates_db()
                now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                tr = u_curr["Trips"]
                tr = tr[~tr["name"].astype(str).isin([trip_name, nn])]
                u_curr["Trips"] = pd.concat([tr, pd.DataFrame([{
                    "id": next_id(tr), "name": nn,
                    "start_date": s_date.strftime("%Y-%m-%d"), "end_date": e_date.strftime("%Y-%m-%d"), "notes": notes,
                }])], ignore_index=True)
                if nn != trip_name:
                    u_curr = _retag_trip_rows(u_curr, trip_name, nn, now_iso)
                write_updates_db(u_curr, commit_msg=f"Edit trip {trip_name} -> {nn}")
                st.session_state["selected_trip_view"] = nn
                _rerun_app()
    with bc2:
        if st.button("Cancel", key="edit_trip_cancel", **FULL):
            _rerun_app()


@st.dialog("Add Transaction")
def open_add_transaction_popup(all_categories, defined_trips, defined_savings_types):
    r1_c1, r1_c2 = st.columns([1.45, 1.0])
    with r1_c1:
        tx_desc = st.text_input("Description", placeholder="e.g., Super-Pharm, Salary...", key="add_tx_desc")
    with r1_c2:
        tx_date = st.date_input("Date", value=datetime.date.today(), format="DD/MM/YYYY", key="add_tx_date")
    r2_c1, r2_c2 = st.columns([1.45, 1.0])
    with r2_c2:
        curr_code = _currency_select("add_tx_curr", 0)
    with r2_c1:
        tx_amt = st.number_input(f"Amount ({'₪' if curr_code == 'ILS' else curr_code})", min_value=0.0, value=0.0,
                                 step=10.0, format="%.2f", key="add_tx_amt")
    add_rate = 1.0 if curr_code == "ILS" else _fx_rate_box(curr_code, tx_date, float(tx_amt), "add_tx_rate")

    ac_k1, ac_k2 = st.columns([0.9, 1.35])
    with ac_k1:
        tx_kind = mobile_selectbox("Type", options=["Expense", "Income"], index=0, key="add_tx_kind")
    is_income_entry = tx_kind == "Income"
    def_cat = "Other Income" if is_income_entry else "Dining & Entertainment"
    def_cat_idx = all_categories.index(def_cat) if def_cat in all_categories else 0
    with ac_k2:
        chosen_cat = mobile_selectbox("Category", options=all_categories, index=def_cat_idx, key="add_tx_cat")
    custom_cat_txt = st.text_input("New custom category (optional):", key="add_tx_custom_cat")
    target_category = custom_cat_txt.strip() or chosen_cat

    target_trip = ""
    if not is_income_entry:
        t_col1, t_col2 = st.columns(2)
        with t_col1:
            chosen_trip_opt = mobile_selectbox("Trip", options=["None"] + defined_trips, index=0, key="add_tx_trip")
        with t_col2:
            new_trip_inline = st.text_input("Or new Trip:", key="add_tx_new_trip")
        if new_trip_inline.strip():
            target_trip = new_trip_inline.strip()
        elif chosen_trip_opt != "None":
            target_trip = chosen_trip_opt

    sav_chk_lbl = "Route to Savings Account (Exclude from expenses)" if not is_income_entry else "Route Reimbursement / Income to Savings Account"
    assign_to_savings = st.checkbox(sav_chk_lbl, value=False, key="add_tx_sav_chk")
    target_savings_type, target_savings_acc = "General Savings", ""
    if assign_to_savings:
        chosen_sav_type = mobile_selectbox("Savings Type:", options=defined_savings_types, index=0, key="add_tx_sav_type")
        custom_type_input = st.text_input("Or new Savings Type:", key="add_tx_new_sav_type")
        target_savings_type = custom_type_input.strip() or chosen_sav_type
        target_savings_acc = st.text_input("Target Institution:", value="General Savings", key="add_tx_sav_acc")

    auto_assign_rule = st.checkbox(f"Always apply to '{tx_desc.strip() or 'this merchant'}'", value=False, key="add_tx_rule_chk")

    act_c1, act_c2 = st.columns(2)
    with act_c1:
        if st.button("Apply & Save", key="add_tx_save_btn", type="primary", **FULL):
            desc_clean = tx_desc.strip()
            if not desc_clean:
                st.error("Please enter a description.")
            elif float(tx_amt) <= 0:
                st.error("Please enter an amount greater than 0.")
            elif add_rate <= 0:
                st.error(f"Please enter the {curr_code} exchange rate.")
            else:
                formatted_date = tx_date.strftime("%Y-%m-%d")
                curr_sym = {"USD": "$", "EUR": "€", "GBP": "£", "PLN": "zł"}.get(curr_code, curr_code)
                amt_ils = round(float(tx_amt) * add_rate, 2)
                final_desc = desc_clean if curr_code == "ILS" else f"{desc_clean} (#{curr_sym}#)"
                final_flag = 1 if assign_to_savings else 0
                final_acc = target_savings_acc.strip() if assign_to_savings else ""
                final_type = target_savings_type.strip() if assign_to_savings else "General Savings"

                db_raw = load_db(apply_updates=False)
                if is_income_entry:
                    i_df = db_raw["Incomes"]
                    db_raw["Incomes"] = pd.concat([i_df, pd.DataFrame([{
                        "id": next_id(i_df), "date": formatted_date, "description": final_desc, "amount": amt_ils,
                        "category": target_category, "file_source": "Manual Entry", "is_savings": final_flag,
                        "savings_account": final_acc, "savings_type": final_type, "payment_method": "Manual Entry",
                    }])], ignore_index=True)
                else:
                    e_df = db_raw["Expenses"]
                    db_raw["Expenses"] = pd.concat([e_df, pd.DataFrame([{
                        "id": next_id(e_df), "date": formatted_date, "category": target_category,
                        "description": final_desc, "original_merchant": desc_clean, "payment_method": "Manual Entry",
                        "amount": amt_ils, "voucher_id": f"MAN-{int(datetime.datetime.now().timestamp())}",
                        "hever_order_id": "",
                        "notes": f"Manual ({tx_amt:,.2f} {curr_code} @ {add_rate:.4f})" if curr_code != "ILS" else "Manual Entry",
                        "file_source": "Manual Entry", "is_savings": final_flag, "savings_account": final_acc,
                        "savings_type": final_type, "trip_name": target_trip,
                    }])], ignore_index=True)
                write_main_db(db_raw, commit_msg=f"Add manual tx: {desc_clean} (₪{amt_ils:,.2f})")

                if (assign_to_savings and final_type) or target_trip or auto_assign_rule:
                    u_curr = load_updates_db()
                    if assign_to_savings and final_type:
                        _ensure_named_row(u_curr, "Savings_Types", final_type)
                    if target_trip:
                        _ensure_named_row(u_curr, "Trips", target_trip, {"start_date": formatted_date, "end_date": formatted_date, "notes": ""})
                    if auto_assign_rule:
                        _upsert_rule(u_curr, desc_clean, target_category, final_flag, final_acc, final_type)
                    write_updates_db(u_curr, commit_msg=f"Add manual tx metadata ({desc_clean})")
                _rerun_app()
    with act_c2:
        if st.button("Cancel", key="add_tx_cancel_btn", **FULL):
            _rerun_app()


def _save_goal_row(name, target, due_str, priority, old_name=None, created_at=None):
    u_curr = load_updates_db()
    gl = u_curr["Goals"]
    names_to_drop = {name} | ({old_name} if old_name else set())
    if created_at is None:
        prev = gl[gl["name"].astype(str).isin(names_to_drop)]
        created_at = str(prev.iloc[0]["created_at"]) if not prev.empty else datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    gl = gl[~gl["name"].astype(str).isin(names_to_drop)]
    u_curr["Goals"] = pd.concat([gl, pd.DataFrame([{
        "id": next_id(gl), "name": name, "target_amount": float(target), "due_date": due_str,
        "created_at": created_at, "priority": priority if priority in GOAL_PRIORITIES else "Medium",
    }])], ignore_index=True)
    write_updates_db(u_curr, commit_msg=f"Save goal {name}")


def _set_goal_priority(goal_name, widget_key, target, due_str):
    new_p = st.session_state.get(widget_key, "Medium")
    _save_goal_row(goal_name, target, due_str, new_p)


@st.dialog("Add Financial Goal")
def open_add_goal_popup():
    g_name = st.text_input("Goal Name", placeholder="e.g., Emergency Fund, New Car, Japan Trip...", key="add_goal_name")
    gc1, gc2 = st.columns(2)
    with gc1:
        g_amt = st.number_input("Target Amount (₪)", min_value=1.0, value=10000.0, step=500.0, format="%.2f", key="add_goal_amt")
    with gc2:
        g_due = st.date_input("Due Date", value=datetime.date.today() + datetime.timedelta(days=180), format="DD/MM/YYYY", key="add_goal_due")
    g_prio = mobile_selectbox("Priority", options=GOAL_PRIORITIES, index=1, key="add_goal_prio",
                              help="Cash is assigned to High-priority goals first, then Medium, then Low.")
    bc1, bc2 = st.columns(2)
    with bc1:
        if st.button("Save Goal", key="save_goal_btn", type="primary", **FULL):
            if not g_name.strip():
                st.error("Please enter a goal name.")
            else:
                _save_goal_row(g_name.strip(), g_amt, g_due.strftime("%Y-%m-%d"), g_prio)
                _rerun_app()
    with bc2:
        if st.button("Cancel", key="cancel_goal_btn", **FULL):
            _rerun_app()


@st.dialog("Edit Goal")
def open_edit_goal_popup(goal):
    g_name = st.text_input("Goal Name", value=goal["name"], key="edit_goal_name")
    gc1, gc2 = st.columns(2)
    with gc1:
        g_amt = st.number_input("Target Amount (₪)", min_value=1.0, value=float(goal["target"]), step=500.0, format="%.2f", key="edit_goal_amt")
    with gc2:
        g_due = st.date_input("Due Date", value=goal["due_date"], format="DD/MM/YYYY", key="edit_goal_due")
    g_prio = mobile_selectbox("Priority", options=GOAL_PRIORITIES, index=GOAL_PRIORITIES.index(goal["priority"]), key="edit_goal_prio")
    bc1, bc2 = st.columns(2)
    with bc1:
        if st.button("Save", key="edit_goal_save", type="primary", **FULL):
            if not g_name.strip():
                st.error("Please enter a goal name.")
            else:
                _save_goal_row(g_name.strip(), g_amt, g_due.strftime("%Y-%m-%d"), g_prio, old_name=goal["name"])
                _rerun_app()
    with bc2:
        if st.button("Cancel", key="edit_goal_cancel", **FULL):
            _rerun_app()


@st.dialog("Reading a goal card")
def open_goal_info_popup():
    today = datetime.date.today()
    due = today + datetime.timedelta(days=243)
    sample = {
        "col": "#8b5cf6", "p_col": PRIORITY_STYLE["Medium"][1], "priority": "Medium", "due_lbl": f"{due:%d/%m/%y}",
        "time_lbl": "8 months left", "name": "New laptop", "target": 6000, "s_bg": "rgba(245,158,11,0.20)", "s_fg": "#d97706",
        "status": "At risk", "conf": "met only if cash flow lands high",
        "eta_lbl": f"Reachable around {(due + datetime.timedelta(days=61)):%m/%y} (+2 mo)", "fill_pct": 72,
        "filled_now": 1500, "free_at_due": 4300, "gap": ("Gap", "₪1,700"),
        "tap_hint": "",
    }
    st.markdown('<div class="gi-fig"><div class="gi-stage">' + goal_card_html(sample, badges=True) + "</div></div>", unsafe_allow_html=True)
    items = [
        ("Priority and due date", "Cash is handed out High first, then Medium, then Low, even when a lower-priority goal is due sooner. "
                                  "The due date is when you need the money, followed by how long is left."),
        ("Name", "The goal's name. Each goal keeps its own colour."),
        ("Target", "The amount you need by the due date."),
        ("Status and confidence", "<b>On track</b>: the projected cash covers the target in time. <b>At risk</b>: it only works out if your "
                                  "cash flow lands at the high end of the error bars. <b>Not met</b>: the projection falls short. The text "
                                  "next to it says how solid that is: OKwallet reruns the projection at the low and high ends of the error bars."),
        ("Timeline", "When the cash requirement is met, or the month the goal becomes affordable if it is late."),
        ("Pie", "Share of the target that the projected cash covers on the due date."),
        ("Filled today", "The part of your free cash set aside for this goal now, after higher-priority goals take their share."),
        ("Free at due", "Projected cash available to this goal on its due date, after every higher-priority goal is paid."),
        ("Buffer / Gap", "Free at due minus the target: a buffer when you will have extra, a gap when you will be short."),
    ]
    st.markdown(
        '<div class="gi-list">' + "".join(
            f'<div class="gi-row"><span class="gi-n">{i}</span><div><b>{t}</b><br>{d}</div></div>' for i, (t, d) in enumerate(items, start=1)
        ) + '<div class="gi-row"><span class="gi-n gi-plain">·</span><div><b>Tap the card</b><br>Opens it. A goal short of its target shows the quickest ways to close the gap; '
            'at the bottom you can change the priority, edit the goal or delete it. Tap again to close.</div></div></div>',
        unsafe_allow_html=True,
    )
    st.caption("Projections use the months, categories and error-bar setting chosen in Analytics → Projection.")


@st.dialog("Delete goal")
def open_delete_goal_confirm_popup(goal_name):
    st.markdown(f'<div class="danger-confirm-banner">Delete goal <b>{esc(goal_name)}</b>?</div>', unsafe_allow_html=True)
    gc1, gc2 = st.columns(2)
    with gc1:
        if st.button("Yes, Delete Goal", key="confirm_del_goal_yes", type="primary", **FULL):
            u_curr = load_updates_db()
            u_curr["Goals"] = u_curr["Goals"][u_curr["Goals"]["name"].astype(str) != goal_name].reset_index(drop=True)
            write_updates_db(u_curr, commit_msg=f"Delete goal {goal_name}")
            _rerun_app()
    with gc2:
        if st.button("Cancel", key="confirm_del_goal_no", **FULL):
            _rerun_app()


@st.dialog("Prediction settings")
def open_prediction_settings_popup(info):
    st.markdown(
        f"""
        <div class="pred-settings-card">
            <div class="pred-row"><div class="pred-row-lbl">Base Date Range</div><div class="pred-row-val">{esc(info['date_range'])}</div></div>
            <div class="pred-row"><div class="pred-row-lbl">Expenses ({esc(info['exp_avg_lbl'])})</div><div class="pred-row-val">{esc(info['exp_cats_lbl'])}</div></div>
            <div class="pred-row"><div class="pred-row-lbl">Income ({esc(info['inc_avg_lbl'])})</div><div class="pred-row-val">{esc(info['inc_cats_lbl'])}</div></div>
            <div class="pred-row"><div class="pred-row-lbl">Planned savings deposits</div><div class="pred-row-val">{esc(info['sav_monthly_lbl'])}</div></div>
            <div class="pred-row"><div class="pred-row-lbl">Trips in Prediction</div><div class="pred-row-val">{esc(info['trips_status_lbl'])}</div></div>
            <div>
                <div class="pred-row"><div class="pred-row-lbl">Error bars</div><div class="pred-row-val">{esc(info['err_lbl'])}</div></div>
                <div class="pred-row" style="margin-top:6px;"><div class="pred-row-lbl">Opt / Pess</div><div class="pred-row-val">{info['opt_pess']:+.0f}%</div></div>
            </div>
            <div class="pred-net-highlight"><div class="pred-row-lbl">Projected net cash per month</div><div class="pred-row-val">{info['net_lbl']}</div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption("These settings come from Analytics → Projection. Change them there and tap **Save projection settings for Goals**.")


def _log_budget_change(u_curr, category, limit):
    """Keeps a dated log of budget limits so Budget History uses the limit that applied in each month."""
    now = datetime.datetime.now()
    log = u_curr["Budget_Log"]
    eff = now.strftime("%Y-%m")
    log = log[~((log["category"].astype(str) == category) & (log["effective_ym"].astype(str) == eff))]
    u_curr["Budget_Log"] = pd.concat([log, pd.DataFrame([{
        "category": category, "monthly_limit": float(limit), "effective_ym": eff,
        "changed_at": now.strftime("%Y-%m-%d %H:%M:%S"),
    }])], ignore_index=True)


def save_budget(category, limit):
    u_curr = load_updates_db()
    b = u_curr["Budgets"]
    b = b[b["category"].astype(str) != category]
    u_curr["Budgets"] = pd.concat([b, pd.DataFrame([{"category": category, "monthly_limit": float(limit)}])], ignore_index=True)
    _log_budget_change(u_curr, category, limit)
    write_updates_db(u_curr, commit_msg=f"Set budget {category} = ₪{float(limit):,.0f}")


def remove_budget(category):
    u_curr = load_updates_db()
    u_curr["Budgets"] = u_curr["Budgets"][u_curr["Budgets"]["category"].astype(str) != category].reset_index(drop=True)
    _log_budget_change(u_curr, category, 0.0)
    write_updates_db(u_curr, commit_msg=f"Remove budget {category}")


def budget_limit_for(category, ym, log_df, current_limits):
    """Limit that applied to `category` in month `ym`. Months before the first change use the first limit set."""
    entries = log_df[log_df["category"].astype(str) == category] if log_df is not None and not log_df.empty else pd.DataFrame()
    if entries.empty:
        return float(current_limits.get(category, 0.0))
    entries = entries.sort_values(["effective_ym", "changed_at"])
    before = entries[entries["effective_ym"].astype(str) <= ym]
    row = before.iloc[-1] if not before.empty else entries.iloc[0]
    return float(pd.to_numeric(row["monthly_limit"], errors="coerce") or 0.0)


def _nav_to(tab_id):
    st.session_state["active_tab"] = tab_id
    st.session_state["menu_open"] = False


def _toggle_menu():
    st.session_state["menu_open"] = not st.session_state.get("menu_open", False)


def _toggle_lang():
    new = "en" if is_he() else "he"
    # Dropdowns and choice lists send back the label shown on screen. Writing each current value again makes
    # the app send it to the screen in the new language (otherwise an old-language label could come back).
    for k in list(st.session_state.keys()):
        try:
            v = st.session_state[k]
            if isinstance(v, str) or (isinstance(v, (list, tuple)) and v and all(isinstance(x, str) for x in v)):
                st.session_state[k] = v
        except Exception:
            pass
    st.session_state["lang"] = new
    st.session_state["menu_open"] = False
    try:
        save_app_settings({"language": new}, commit_msg=f"Language: {new}")
    except Exception:
        pass


def _close_menu():
    st.session_state["menu_open"] = False


def _jump_to_activity_tx(tx_key, ym=None, pm=None):
    """Callback: opens Activity scrolled to a transaction, widening filters if the tx would be hidden."""
    st.session_state["jump_to_tx_key"] = tx_key
    st.session_state["jump_to_activity"] = True
    st.session_state["active_tab"] = "Activity"
    st.session_state["act_search"] = ""
    st.session_state["act_type_filter"] = "All Activity"
    st.session_state["act_cat_filter"] = "All Categories"
    st.session_state["act_sort_col"] = "date"
    st.session_state["act_sort_asc"] = False
    rng = st.session_state.get("selected_ym_range")
    if ym and rng and not (rng[0] <= ym <= rng[1]):
        st.session_state["_pending_period_sel"] = "All Time"
        st.session_state["_reset_range_full"] = True
    cur_pm = st.session_state.get("pm_sel", "All Accounts")
    if pm and cur_pm not in ("All Accounts", pm):
        st.session_state["_pending_pm_sel"] = "All Accounts"


_CAT_LIST_ROWS = 25


def _cat_list_html(cat_df, tx_df):
    """'Spending by category' as plain HTML drop-downs: they open on the phone at once. Tapping a transaction
    jumps to it in Activity through the bridge (one trip to the server, as before). Each list shows its 25 biggest
    transactions and a row that opens the rest in Activity. Kept until the data or the rows shown change."""
    key = (tuple(cat_df["category"].astype(str)), tuple(cat_df["Total"].round(2)), len(tx_df),
           int(tx_df["id"].sum()) if "id" in tx_df and not tx_df.empty else 0)
    return _memo("cat_list_html", key, lambda: _cat_list_html_now(cat_df, tx_df))


def _cat_list_html_now(cat_df, tx_df):
    out = []
    for _, crow in cat_df.iterrows():
        cat_name = str(crow["category"])
        icon, color_hex = get_cat_icon_color(cat_name)
        rows = []
        txs = tx_df[tx_df["category"] == cat_name].sort_values(by=["amount", "date_dt"], ascending=[False, False])
        n_all = len(txs)
        txs = txs.head(_CAT_LIST_ROWS)
        sav = txs["is_savings"].fillna(0).astype(int).tolist() if "is_savings" in txs else [0] * len(txs)
        for tid, ym, pm, desc, dt, amt, sv in zip(txs["id"], txs.get("ym", [""] * len(txs)), txs.get("payment_method", [""] * len(txs)),
                                                  txs["description"], txs["date"], txs["amount"], sav):
            jump = f'jump|{"Savings" if sv == 1 else "Expense"}_{int(tid)}|{ym}|{pm}'
            rows.append(
                f'<div class="cl-row" data-ftsend="{esc(jump)}"><span class="cl-desc">{esc(desc)}</span>'
                f'<span class="cl-date">{fmt_short_date(dt)}</span><span class="cl-amt">₪{amt:,.2f}</span></div>'
            )
        if n_all > _CAT_LIST_ROWS:
            rows.append(f'<div class="cl-row cl-more" data-ftsend="{esc("cat|" + cat_name)}">'
                        f'<span class="cl-desc">All {n_all} in Activity</span><span class="cl-amt">›</span></div>')
        out.append(
            f'<details class="cl-det"><summary><div class="cl-sum"><span class="cl-chev">▸</span>'
            f'<span class="cl-name">{esc(cat_name)}</span><span class="cl-n">({int(crow["Count"])})</span>'
            f'<span class="cl-tot">₪{crow["Total"]:,.0f} <span class="cl-pct">({crow["Pct"]:.1f}%)</span></span></div>'
            f'<div class="cat-bar-bg"><div style="width:{min(100.0, crow["Pct"]):.1f}%;height:100%;background:{color_hex};border-radius:999px;"></div></div>'
            f'</summary><div class="cl-list">{"".join(rows)}</div></details>'
        )
    return '<div class="cl-wrap">' + "".join(out) + "</div>"


def _close_cards_marker():
    """After a save, tells the phone to fold the cards listed in _ft_close_cards (read once)."""
    ids = st.session_state.pop("_ft_close_cards", None)
    if ids:
        st.markdown(f'<div class="ft-marker" data-ftclose="{esc(" ".join(ids))}" data-ftn="{datetime.datetime.now().timestamp():.3f}"></div>',
                    unsafe_allow_html=True)


def _ft_bridge_cb():
    """A tap on plain HTML, sent by the helper script as 'action|args...|nonce' (see __ftSend)."""
    raw = str(st.session_state.get("_ft_bridge") or "")
    st.session_state["_ft_bridge"] = ""
    parts = raw.split("|")
    if len(parts) >= 5 and parts[0] == "jump":
        _jump_to_activity_tx(parts[1], ym=parts[2] or None, pm="|".join(parts[3:-1]) or None)
    elif len(parts) >= 3 and parts[0] == "cat":
        _jump_to_activity_category("|".join(parts[1:-1]))


def _jump_to_activity_category(cat):
    """Callback: opens Activity showing one category's expenses."""
    st.session_state["jump_to_tx_key"] = None
    st.session_state["active_tab"] = "Activity"
    st.session_state["act_search"] = ""
    st.session_state["act_type_filter"] = "All Activity"
    st.session_state["act_cat_filter"] = cat
    st.session_state["act_sort_col"] = "amount"
    st.session_state["act_sort_asc"] = False
    st.session_state["activity_page"] = 1


def _jump_to_activity_search(text):
    st.session_state["jump_to_tx_key"] = None
    st.session_state["active_tab"] = "Activity"
    st.session_state["act_search"] = text
    st.session_state["act_type_filter"] = "All Activity"
    st.session_state["act_cat_filter"] = "All Categories"
    st.session_state["activity_page"] = 1
    st.session_state["_pending_period_sel"] = "All Time"
    st.session_state["_reset_range_full"] = True
    st.session_state["_pending_pm_sel"] = "All Accounts"


# ==============================================================================
# 6. LOAD DATA, THEME, HEADER & SIDE MENU
# ==============================================================================
if st.session_state.get("_flash"):
    st.toast(st.session_state.pop("_flash"))
auto_sync_res = auto_sync_repo_statement_files(".")
if auto_sync_res is not None:
    st.toast(f"Imported statement files (+{auto_sync_res[0]} expenses, +{auto_sync_res[1]} incomes)")

init_sqlite_db()
_db_mtime_now = _db_mtime()
_pre = _cached_load_preprocessed_data(SQLITE_DB, _db_mtime_now)
db = _pre["db"]
expenses_df = _pre["expenses_df"]
incomes_df = _pre["incomes_df"]
defined_savings_types = _pre["defined_savings_types"]
defined_trips = _pre["defined_trips"]
all_time_net_liquid_flow = _pre["all_time_net_liquid_flow"]
initial_cash_offset = _pre["initial_cash_offset"]
current_liquid_cash = _pre["current_liquid_cash"]
all_yms = _pre["all_yms"]
full_ym_list = _pre["full_ym_list"]
all_categories = _pre["all_categories"]
pm_options = _pre["pm_options"]
TODAY = datetime.date.today()
acct_settings = get_account_settings(db, [a for a in pm_options if a != "All Accounts"])
card_accounts = {a for a, c in acct_settings.items() if c["is_card"]}
card_pending = _memo("card_pending", (TODAY, repr(sorted(acct_settings.items()))),
                     lambda: compute_card_pending(expenses_df, incomes_df, acct_settings, TODAY))
# current_liquid_cash = cash after every recorded charge (incl. card charges not billed yet);
# bank_cash_now = what the bank holds today (unbilled card charges are still in the account)
bank_cash_now = current_liquid_cash + card_pending["total"]

# ---- Screen settings live in the page URL too. If the phone drops the connection long enough for the server to
# end the session (or the app restarts), the new session reads them back: same tab, filters and chart settings.
_URL_STATE_KEYS = (
    "active_tab", "dark_mode", "lang", "period_sel", "pm_sel", "selected_ym_range", "home_mix_mode", "home_mix_kind", "home_mix_hidden",
    "budget_month", "act_type_filter", "act_cat_filter", "act_sort_col", "act_sort_asc", "act_page_size",
    "selected_trip_view", "an_show_expenses", "an_selected_cats", "an_ym_range", "an_show_income", "an_selected_inc_cats",
    "an_show_savings", "an_selected_sav_accts", "an_ignore_trips", "an_proj_enabled", "an_proj_months", "an_proj_conf",
    "an_proj_opt_pess", "an_proj_monthly_savings",
)


def _encode_url_state():
    out = {}
    for k in _URL_STATE_KEYS:
        if k not in st.session_state:
            continue
        v = st.session_state[k]
        if isinstance(v, (set, tuple)):
            v = sorted(v) if isinstance(v, set) else list(v)
        if v is None or isinstance(v, (bool, int, float, str, list)):
            out[k] = v
    raw = json.dumps(out, separators=(",", ":"), ensure_ascii=False, default=str).encode("utf-8")
    return base64.urlsafe_b64encode(zlib.compress(raw, 9)).decode("ascii").rstrip("=")


def _restore_url_state(token):
    try:
        data = json.loads(zlib.decompress(base64.urlsafe_b64decode(token + "=" * (-len(token) % 4))).decode("utf-8"))
    except Exception:
        return
    if not isinstance(data, dict):
        return
    for k, v in data.items():
        if k not in _URL_STATE_KEYS:
            continue
        if k in ("selected_ym_range", "an_ym_range"):
            if isinstance(v, list) and len(v) == 2 and v[0] in full_ym_list and v[1] in full_ym_list and v[0] <= v[1]:
                st.session_state[k] = (v[0], v[1])
        elif k == "home_mix_hidden":
            if isinstance(v, list):
                st.session_state[k] = set(str(x) for x in v)
        elif k in ("an_selected_cats", "an_selected_inc_cats", "an_selected_sav_accts"):
            if v is None or isinstance(v, list):
                st.session_state[k] = v
        else:
            dflt = _STATE_DEFAULTS.get(k)
            if dflt is None or isinstance(v, type(dflt)) or (isinstance(dflt, float) and isinstance(v, int)):
                st.session_state[k] = v
    if any(k.startswith("an_") for k in data):
        st.session_state["_an_proj_settings_loaded"] = True  # the URL holds this session's settings; don't reload saved ones


if not st.session_state.get("_url_state_read"):
    st.session_state["_url_state_read"] = True
    _tok = st.query_params.get("s")
    if _tok:
        _restore_url_state(str(_tok))
        for _k in _KEEP_WIDGET_KEYS:
            if _k in st.session_state:
                st.session_state["_keep_" + _k] = st.session_state[_k]

if "lang" not in st.session_state:
    st.session_state["lang"] = "he" if get_app_setting(db, "language", "en") == "he" else "en"
st._ft_tr, st._ft_is_he, st._ft_tr_fig = tr, is_he, _tr_fig

st.session_state["_data_changed"] = False  # a full run reloads everything
dark_mode = bool(st.session_state["dark_mode"])
inject_theme_css(dark_mode)
THEME = get_theme()

if st.session_state.get("active_tab") not in NAV_LABELS:
    st.session_state["active_tab"] = "Home"
active_tab = st.session_state["active_tab"]

hdr_l, hdr_r = st.columns([5, 1], vertical_alignment="center")
with hdr_l:
    st.markdown(
        f'<div class="app-title-hdr"><span class="name">OKwallet</span>'
        f'<span class="tab">· {esc(NAV_LABELS[active_tab])}</span></div>',
        unsafe_allow_html=True,
    )
with hdr_r:
    st.button("☰", key="menu_btn", on_click=_toggle_menu, help="Menu")
st.text_input("bridge", key="_ft_bridge", label_visibility="collapsed", on_change=_ft_bridge_cb)
st.markdown(
    '<div class="moved-banner"><span>This app is no longer supported.</span> '
    f'<a href="{NEW_APP_URL}" target="_blank" rel="noopener">{esc(tr("Open the new app"))} ↗</a></div>',
    unsafe_allow_html=True,
)


MENU_SETTINGS = [
    ("cash", "Bank balance"),
    ("import", "Import statements"),
    ("sources", "Data sources"),
    ("categories", "Categories"),
    ("sync", "GitHub sync"),
    ("backup", "Backup & restore"),
]
if IN_BROWSER:
    MENU_SETTINGS = [m for m in MENU_SETTINGS if m[0] != "sync"]


def _open_menu_dialog(name):
    st.session_state["open_dlg"] = name
    st.session_state["menu_open"] = False


def _rerun_dialog(name):
    """Reruns only the open dialog; falls back to a full rerun that re-opens it."""
    try:
        st.rerun(scope="fragment")
    except Exception:
        st.session_state["open_dlg"] = name
        _rerun_app()


def render_side_menu():
    with st.container():
        marker("side-backdrop-marker")
        st.button(" ", key="menu_backdrop_btn", on_click=_close_menu)

    with st.container():
        marker("side-drawer-marker")
        t_l, t_m, t_r = st.columns([2.0, 1.5, 0.8], vertical_alignment="center")
        with t_l:
            st.markdown('<div class="drawer-title">Menu</div>', unsafe_allow_html=True)
        with t_m:
            st.toggle("\u2600\ufe0f" if dark_mode else "\U0001F319", value=dark_mode, key="_w_dark_mode",
                      on_change=_sync_widget_to_state, args=("dark_mode", "_w_dark_mode"))
        with t_r:
            st.button("✕", key="menu_close_btn", on_click=_close_menu, help="Close menu")

        with st.container():
            marker("drawer-nav")
            for tid, _lbl in NAV_TABS:
                st.button(tid, key=f"nav_{tid}", type="primary" if tid == active_tab else "secondary",
                          on_click=_nav_to, args=(tid,), **FULL)
            st.markdown('<div class="drawer-section">Settings</div>', unsafe_allow_html=True)
            st.button("🌐 English" if is_he() else "🌐 עברית", key="menu_lang_btn", on_click=_toggle_lang, **FULL)
            for dkey, dlbl in MENU_SETTINGS:
                st.button(dlbl, key=f"menu_dlg_{dkey}", on_click=_open_menu_dialog, args=(dkey,), **FULL)
        with st.container():
            marker("drawer-foot-box")
            st.button(f"V{APP_VERSION} · What's new", key="menu_whatsnew_btn", icon=":material/auto_awesome:",
                      on_click=_open_menu_dialog, args=("whatsnew",), **FULL)
            st.button("Add a suggestion", key="menu_suggest_btn", icon=":material/lightbulb:",
                      on_click=_open_menu_dialog, args=("suggest",), **FULL)


def _category_counts():
    cnt = {}
    for df_ in (expenses_df, incomes_df):
        if not df_.empty:
            for c, n in df_["category"].astype(str).value_counts().items():
                cnt[c] = cnt.get(c, 0) + int(n)
    return cnt


def _erase_category(name, move_to):
    """Erases a category. With move_to, its transactions (and its rules and budget) go to that category."""
    u_curr = load_updates_db()
    hidden = [h for h in get_json_setting(u_curr, "hidden_categories", []) if h != name] + [name]
    custom = [c for c in get_json_setting(u_curr, "custom_categories", []) if c != name]
    moves = {k: v for k, v in get_json_setting(u_curr, "category_moves", {}).items() if k != name}
    if move_to:
        moves[name] = move_to
        rules = u_curr["Custom_Rules"]
        if not rules.empty:
            rules.loc[rules["assigned_category"].astype(str) == name, "assigned_category"] = move_to
        tx_up = u_curr["Transaction_Updates"]
        if not tx_up.empty and "category" in tx_up.columns:
            tx_up.loc[tx_up["category"].astype(str) == name, "category"] = move_to
    bud = u_curr.get("Budgets")
    if bud is not None and not bud.empty:
        u_curr["Budgets"] = bud[bud["category"].astype(str) != name].reset_index(drop=True)
    s_df = u_curr["App_Settings"]
    keys = {"hidden_categories", "custom_categories", "category_moves"}
    s_df = s_df[~s_df["key"].astype(str).isin(keys)]
    u_curr["App_Settings"] = pd.concat([s_df, pd.DataFrame([
        {"key": "hidden_categories", "value": json.dumps(hidden, ensure_ascii=False)},
        {"key": "custom_categories", "value": json.dumps(custom, ensure_ascii=False)},
        {"key": "category_moves", "value": json.dumps(moves, ensure_ascii=False)},
    ])], ignore_index=True)
    write_updates_db(u_curr, commit_msg=f"Erase category {name}" + (f" -> {move_to}" if move_to else ""))


def _add_category(name):
    u_curr = load_updates_db()
    custom = [c for c in get_json_setting(u_curr, "custom_categories", []) if c != name] + [name]
    hidden = [h for h in get_json_setting(u_curr, "hidden_categories", []) if h != name]
    moves = {k: v for k, v in get_json_setting(u_curr, "category_moves", {}).items() if k != name}
    s_df = u_curr["App_Settings"]
    s_df = s_df[~s_df["key"].astype(str).isin({"hidden_categories", "custom_categories", "category_moves"})]
    u_curr["App_Settings"] = pd.concat([s_df, pd.DataFrame([
        {"key": "hidden_categories", "value": json.dumps(hidden, ensure_ascii=False)},
        {"key": "custom_categories", "value": json.dumps(custom, ensure_ascii=False)},
        {"key": "category_moves", "value": json.dumps(moves, ensure_ascii=False)},
    ])], ignore_index=True)
    write_updates_db(u_curr, commit_msg=f"Add category {name}")


@st.dialog("Categories")
def open_categories_dialog():
    counts = _category_counts()
    cats = sorted(all_categories, key=lambda c: str(c).lower())
    flash = st.session_state.pop("cat_flash", "")
    if flash:
        st.markdown(f'<div class="cat-flash">{esc(flash)}</div>', unsafe_allow_html=True)

    a1, a2 = st.columns([2.2, 1], vertical_alignment="bottom")
    with a1:
        new_cat = st.text_input("New category", placeholder="e.g., Pets", max_chars=40, key="cat_new_name")
    with a2:
        if st.button("Add", key="cat_add_btn", type="primary", **FULL):
            nm = new_cat.strip()
            if not nm:
                st.session_state["cat_flash"] = "Type a name first."
            elif nm in cats:
                st.session_state["cat_flash"] = f"'{nm}' already exists."
            else:
                _add_category(nm)
                st.session_state["cat_flash"] = f"Added '{nm}'."
                st.session_state.pop("cat_new_name", None)
            st.session_state["open_dlg"] = "categories"
            _rerun_app()

    pending = st.session_state.get("cat_del_pending")
    if pending and pending in cats:
        n = counts.get(pending, 0)
        with st.container(border=True, key="cat_del_box"):
            if n:
                st.markdown(f"**Erase '{esc(pending)}'?** {n} transaction{'s' if n != 1 else ''} use it. Move them to:")
                others = [c for c in cats if c != pending]
                tgt = mobile_selectbox("Move to", options=others, label_visibility="collapsed", key="cat_move_to",
                                       index=others.index("Other") if "Other" in others else 0)
            else:
                st.markdown(f"**Erase '{esc(pending)}'?** No transactions use it.")
                tgt = None
            d1, d2 = st.columns(2)
            with d1:
                if st.button("Erase" + (" & move" if n else ""), key="cat_del_yes", type="primary", **FULL):
                    _erase_category(pending, tgt)
                    st.session_state.pop("cat_del_pending", None)
                    st.session_state["cat_flash"] = (f"Erased '{pending}'. {n} transaction{'s' if n != 1 else ''} moved to '{tgt}'."
                                                     if n else f"Erased '{pending}'.")
                    st.session_state["open_dlg"] = "categories"
                    _rerun_app()
            with d2:
                if st.button("Cancel", key="cat_del_no", **FULL):
                    st.session_state.pop("cat_del_pending", None)
                    st.rerun(scope="fragment")

    st.markdown(f'<div class="cat-sub">{len(cats)} categories · tap 🗑️ to erase one</div>', unsafe_allow_html=True)
    for i, c in enumerate(cats):
        icon, col = get_cat_icon_color(c)
        r1, r2 = st.columns([5, 1], vertical_alignment="center")
        with r1:
            n = counts.get(c, 0)
            st.markdown(f'<div class="cat-row"><span class="cat-dot" style="background:{col};"></span>{icon} <b>{esc(c)}</b>'
                        f'<span class="cat-n">{n} tx</span></div>', unsafe_allow_html=True)
        with r2:
            if st.button("🗑️", key=f"cat_del_{i}", help=f"Erase {c}", **FULL):
                st.session_state["cat_del_pending"] = c
                st.rerun(scope="fragment")


@st.dialog("Bank balance")
def open_cash_dialog():
    cur_bank = float(round(bank_cash_now, 2))
    new_bank = st.number_input("Bank balance today (₪)", value=cur_bank, step=100.0, format="%.2f", key=f"opt_liq_{cur_bank}",
                               help="Enter what your bank account shows. Card charges that are not billed yet are still in it.")
    pend = card_pending["total"]
    st.caption(
        f"Card charges not billed yet: ₪{pend:,.0f} → free cash after the card bills: **₪{new_bank - pend:,.0f}**. "
        f"Card charges are paid on each card's payment day of the following month (set it in Data sources)."
    )
    if st.button("Save", key="opt_save_liq_btn", type="primary", **FULL):
        save_app_settings(
            {"initial_cash_offset": f"{float(new_bank) - pend - all_time_net_liquid_flow:.2f}"},
            commit_msg=f"Set bank balance to ₪{new_bank:,.2f}",
        )
        _rerun_app()


def _import_result_html(sums, hever_renamed):
    """The import result: one clear banner, then a small card per file (no table to scroll)."""
    def n_(v):
        try:
            return int(v)
        except Exception:
            return 0
    new_exp = sum(n_(x.get("New Expenses")) for x in sums)
    new_inc = sum(n_(x.get("New Incomes")) for x in sums)
    dup = sum(n_(x.get("Duplicates Skipped")) for x in sums)
    errs = [x for x in sums if str(x.get("Status", "")).startswith("Error")]
    if not any("Hever" in str(x.get("Detected Source", "")) for x in sums):
        hever_renamed = 0      # only a Hever orders file renames charges
    ok_files = len(sums) - len(errs)
    tot_new = new_exp + new_inc
    if errs and not ok_files:
        head_cls, head_icon, head = "bad", "✕", "Import failed"
    else:
        head_cls, head_icon = ("warn", "!") if errs else ("ok", "✓")
        head = f"Upload complete · {ok_files} of {len(sums)} file{'s' if len(sums) != 1 else ''} read" if errs else (
            f"Upload complete · {len(sums)} file{'s' if len(sums) != 1 else ''} imported")
    big = []
    if tot_new:
        big.append(f'<div class="imp-num"><b>{tot_new:,}</b><span>new transaction{"s" if tot_new != 1 else ""}</span></div>')
    if hever_renamed:
        big.append(f'<div class="imp-num"><b>{hever_renamed:,}</b><span>renamed from Hever</span></div>')
    if dup:
        big.append(f'<div class="imp-num dim"><b>{dup:,}</b><span>already there, skipped</span></div>')
    if not big and not errs:
        big.append('<div class="imp-num dim"><b>0</b><span>new · everything was already imported</span></div>')
    split = []
    if new_exp:
        split.append(f"{new_exp:,} expense{'s' if new_exp != 1 else ''}")
    if new_inc:
        split.append(f"{new_inc:,} income{'s' if new_inc != 1 else ''}")
    out = [f'<div class="imp-banner {head_cls}"><div class="imp-head"><span class="imp-ico">{head_icon}</span>{esc(head)}</div>'
           f'<div class="imp-nums">{"".join(big)}</div>'
           + (f'<div class="imp-split">{" · ".join(split)}</div>' if split else "") + "</div>"]
    for x in sums:
        st_txt = str(x.get("Status", ""))
        bad = st_txt.startswith("Error")
        chips = []
        if not bad:
            ne, ni, nd = n_(x.get("New Expenses")), n_(x.get("New Incomes")), n_(x.get("Duplicates Skipped"))
            if "Hever" in str(x.get("Detected Source", "")):
                chips.append(f'<span class="imp-chip">{esc(st_txt)}</span>')
            else:
                if ne:
                    chips.append(f'<span class="imp-chip add">+{ne:,} expenses</span>')
                if ni:
                    chips.append(f'<span class="imp-chip add">+{ni:,} incomes</span>')
                if nd:
                    chips.append(f'<span class="imp-chip">{nd:,} already there</span>')
                if not (ne or ni or nd):
                    chips.append('<span class="imp-chip">no transactions found</span>')
        else:
            err_txt = re.sub(r"^Error:\s*", "", st_txt)[:160]
            chips.append(f'<span class="imp-chip bad">{esc(err_txt)}</span>')
        span = str(x.get("Date Span", "") or "")
        src = "Couldn't read this file" if bad else str(x.get("Detected Source", ""))
        meta = esc(src) + (f" · {esc(span)}" if span and span != "N/A" and not bad else "")
        out.append(f'<div class="imp-file {"bad" if bad else "ok"}"><span class="imp-ico">{"✕" if bad else "✓"}</span>'
                   f'<div class="imp-body"><div class="imp-name">{esc(x.get("File", ""))}</div><div class="imp-meta">{meta}</div>'
                   f'<div class="imp-chips">{"".join(chips)}</div></div></div>')
    return "".join(out)


@st.dialog("Import statements")
def open_import_dialog():
    up_files = st.file_uploader(
        "Isracard (.xlsx), FIBI (.xls/.xlsx), Hever (.pdf), or any source you mapped (.xlsx/.xls/.csv)",
        type=["xlsx", "xls", "pdf", "csv"],
        accept_multiple_files=True,
        key=f"top_opt_uploader_{st.session_state['uploader_nonce']}",
    )
    if up_files:
        file_sig = tuple((uf.name, getattr(uf, "size", 0)) for uf in up_files)
        if st.session_state.get("upload_preview_sig") != file_sig:
            with st.spinner(f"Importing {len(up_files)} file(s)..."):
                db_raw = load_db(apply_updates=False)
                prev_h = len(db_raw["Hever_Catalog"])
                sums = process_uploaded_files_into_db(up_files, db_raw)
                tot_exp = sum(int(s.get("New Expenses", 0)) for s in sums)
                tot_inc = sum(int(s.get("New Incomes", 0)) for s in sums)
                h_added = max(0, len(db_raw["Hever_Catalog"]) - prev_h)
                h_matched = int(st.session_state.get("_last_hever_matches_updated", 0))
                st.session_state["upload_preview_sig"] = file_sig
                st.session_state["upload_preview_sums"] = sums
                st.session_state["upload_preview_hever"] = h_matched
                if tot_exp + tot_inc > 0 or h_added > 0 or h_matched > 0:
                    write_main_db(db_raw, commit_msg=f"Import statements (+{tot_exp} exp, +{tot_inc} inc)")
                    st.session_state["open_dlg"] = "import"
                    _rerun_app()
        sums = st.session_state.get("upload_preview_sums") or []
        if sums:
            st.markdown(_import_result_html(sums, int(st.session_state.get("upload_preview_hever") or 0)), unsafe_allow_html=True)
        if st.button("Clear upload list", key="opt_clear_up_btn", **FULL):
            st.session_state["uploader_nonce"] += 1
            st.session_state["upload_preview_sig"] = None
            st.session_state["upload_preview_sums"] = None
            _rerun_dialog("import")
    elif st.session_state.get("upload_preview_sig") is not None:
        st.session_state["upload_preview_sig"] = None
        st.session_state["upload_preview_sums"] = None
    st.caption("A bank or card the app doesn't recognise? Open **Data sources** in the menu and tap **Add a new data source** to map its columns once.")


@st.dialog("GitHub sync")
def open_sync_dialog():
    if st.button("Sync now", key="opt_manual_sync_now_btn", type="primary", **FULL):
        with st.spinner("Syncing fintrack.db to GitHub..."):
            ok_now, msg_now = sync_sqlite_to_github_now()
        if ok_now:
            st.success("fintrack.db synced to GitHub.")
        else:
            st.warning(f"GitHub sync skipped or failed: {msg_now}")
    gh = get_github_sync_status()
    if gh["state"] == "syncing":
        st.caption("Syncing fintrack.db to GitHub in the background...")
    elif gh["ok"] is True:
        st.caption("Synced to GitHub.")
    elif gh["ok"] is False and gh["msg"]:
        st.caption(f"Saved locally ({gh['msg']})")


@st.dialog("Data sources", width="large")
def open_sources_dialog():
    if st.button("Add a new data source", key="ds_add_btn", type="primary", **FULL):
        st.session_state["open_dlg"] = "source"
        _rerun_app()
    accounts = [a for a in pm_options if a != "All Accounts"]
    _close_cards_marker()
    if not accounts:
        st.caption("No statements imported yet.")
        return
    cur_ym = TODAY.strftime("%Y-%m")
    for i, a in enumerate(accounts):
        cfg = acct_settings[a]
        e = expenses_df[expenses_df["payment_method"] == a] if not expenses_df.empty else pd.DataFrame(columns=["date", "date_dt", "ym", "amount"])
        inc = incomes_df[incomes_df["payment_method"] == a] if not incomes_df.empty else pd.DataFrame(columns=["date", "date_dt", "ym", "amount"])
        dates = pd.concat([e["date_dt"], inc["date_dt"]]).dropna()
        cov = f"{fmt_short_date(dates.min())} → {fmt_short_date(dates.max())} · {len(e) + len(inc)} transactions" if not dates.empty else "No transactions"
        lines = [f'<div class="ds-line">{cov}</div>']
        if cfg["is_card"]:
            cycle = float(e[e["ym"] == cur_ym]["amount"].sum()) - float(inc[inc["ym"] == cur_ym]["amount"].sum())
            pend = card_pending["by_account"].get(a, {})
            nxt = pend.get("bills", [])[:1]
            lines.append(f'<div class="ds-line">Paid on the {ordinal(cfg["payment_day"])} of the following month'
                         + (f' · next bill ₪{nxt[0][1]:,.0f} on {nxt[0][0]:%d/%m}' if nxt else "") + "</div>")
            if cfg["credit_limit"] > 0:
                pct = max(0.0, cycle) / cfg["credit_limit"] * 100
                col = "#ef4444" if pct >= 90 else ("#f59e0b" if pct >= 70 else "#10b981")
                lines.append(
                    f'<div class="ds-line">Ceiling ₪{cfg["credit_limit"]:,.0f} · used this month ₪{max(0.0, cycle):,.0f} ({pct:.0f}%)</div>'
                    f'<div class="ft-bar-bg" style="margin-top:4px;"><div class="ft-bar" style="width:{min(100.0, pct):.1f}%;background:{col};"></div></div>'
                )
            else:
                lines.append(f'<div class="ds-line">Charged this month ₪{max(0.0, cycle):,.0f} · no ceiling set</div>')
        kind = "Credit card" if cfg["is_card"] else "Account"
        hint = "Payment day & ceiling" if cfg["is_card"] else "Account type"
        hint_html = f'<span class="ft-when-closed">{hint} ▾</span><span class="ft-when-open">{hint} ▴</span>'
        ftid = f"ds_{i}"
        card_box = st.container()
        card_box.markdown(f'<div class="ft-marker tap-card" data-ftmk="{ftid}"></div>', unsafe_allow_html=True)
        card_box.markdown(
            f'<div class="ft-card ds-card" data-ftcard="{ftid}"><div class="row-head"><span>{esc(a)}</span>'
            f'<span class="ds-kind {"card" if cfg["is_card"] else ""}">{kind}{"" if cfg["saved"] else " (guessed)"}</span></div>'
            + "".join(lines) + f'<div class="ds-hint">{hint_html}</div></div>',
            unsafe_allow_html=True,
        )
        card_box.button(" ", key=f"ds_tap_{i}", **FULL)
        if True:
            with st.container(key=f"ds_ctrl_{i}"):
                is_card = st.checkbox("This is a credit card", value=cfg["is_card"], key=f"ds_card_{i}")
                pday, lim = cfg["payment_day"], cfg["credit_limit"]
                if is_card:
                    d1, d2 = st.columns(2)
                    with d1:
                        pday = mobile_selectbox("Payment day", list(range(1, 29)), index=cfg["payment_day"] - 1,
                                                format_func=lambda d: f"{ordinal(d)} of each month", key=f"ds_pday_{i}")
                    with d2:
                        lim = st.number_input("Ceiling (₪, 0 = none)", min_value=0.0, value=float(cfg["credit_limit"]),
                                              step=500.0, format="%.0f", key=f"ds_lim_{i}")
                if st.button("Save", key=f"ds_save_{i}", type="primary", **FULL):
                    save_account_setting(a, is_card, pday, lim)
                    st.session_state["_ft_close_cards"] = [f"ds_{i}"]      # the phone folds the card after saving
                    st.session_state["open_dlg"] = "sources"
                    _rerun_app()
    if not incomes_df.empty:
        st.caption(f"All income: {fmt_short_date(incomes_df['date'].min())} → {fmt_short_date(incomes_df['date'].max())} ({len(incomes_df)} entries)")


def _full_backup_bytes():
    """The whole database as one file (transactions, edits, goals, budgets, rules and settings)."""
    if not IN_BROWSER:
        conn = _get_sqlite_conn()
        try:
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE);")
        finally:
            conn.close()
    with open(SQLITE_DB, "rb") as fp:
        return fp.read()


def _restore_full_backup(raw):
    """Replaces the database with a full backup file. Returns an error text, or None when it worked."""
    if not raw.startswith(b"SQLite format 3\x00"):
        return "This is not an OKwallet backup file (.db)."
    tmp = SQLITE_DB + ".restore"
    with open(tmp, "wb") as fp:
        fp.write(raw)
    try:
        conn = sqlite3.connect(tmp)
        try:
            names = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        finally:
            conn.close()
    except Exception:
        names = set()
    if "main_Expenses" not in names:
        os.remove(tmp)
        return "This file has no OKwallet data in it."
    for ext in ("-wal", "-shm"):
        if os.path.exists(SQLITE_DB + ext):
            os.remove(SQLITE_DB + ext)
    os.replace(tmp, SQLITE_DB)
    init_sqlite_db()  # adds any tables or columns newer than the backup
    enqueue_github_sync(SQLITE_DB, commit_msg="Restore full backup into fintrack.db")
    return None


@st.dialog("Backup & restore")
def open_backup_dialog():
    st.markdown("**Full backup**")
    st.download_button(
        "Download full backup (one file)", data=_full_backup_bytes(),
        file_name=f"okwallet-backup-{datetime.date.today():%Y-%m-%d}.db", mime="application/octet-stream",
        type="primary", key="opt_full_backup_dl", **FULL,
    )
    full_up = st.file_uploader("Restore a full backup (.db)", type=["db"], key="opt_restore_full")
    if full_up is not None and st.button("Restore full backup", key="opt_restore_full_btn", **FULL):
        err = _restore_full_backup(full_up.getvalue())
        if err:
            st.error(err)
        else:
            st.session_state["_flash"] = "Backup restored."
            _rerun_app()
    st.caption("Keeps everything: transactions, edits, goals, budgets, rules and settings."
               + (" On the phone this is the only copy of your data, so download one every week or two." if IN_BROWSER else ""))
    st.markdown("**Excel files**")
    dl_c1, dl_c2 = st.columns(2)
    with dl_c1:
        st.download_button(
            "Main DB", data=_cached_export_excel_bytes(SQLITE_DB, _db_mtime_now, "main"),
            file_name="financial_database.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **FULL,
        )
    with dl_c2:
        st.download_button(
            "Updates DB", data=_cached_export_excel_bytes(SQLITE_DB, _db_mtime_now, "upd"),
            file_name="user_updates.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **FULL,
        )
    restore_xlsx = st.file_uploader("Restore Main DB (financial_database.xlsx)", type=["xlsx"], key="opt_restore_xlsx")
    if restore_xlsx is not None and st.button("Load Main DB", key="opt_load_xlsx_btn", **FULL):
        restored = _read_excel_workbook_raw(restore_xlsx, SHEETS_SCHEMA)
        write_main_db(restored, commit_msg="Restore Main DB into fintrack.db")
        u_rest = load_updates_db()
        for s in META_SHEETS:
            u_rest[s] = _merge_meta(u_rest[s], restored[s], s)
        write_updates_db(u_rest, commit_msg="Restore metadata from Main DB backup")
        st.success("Main database restored.")
        _rerun_app()
    restore_upd = st.file_uploader("Restore Updates DB (user_updates.xlsx)", type=["xlsx"], key="opt_restore_upd")
    if restore_upd is not None and st.button("Load Updates DB", key="opt_load_upd_btn", **FULL):
        write_updates_db(_read_excel_workbook_raw(restore_upd, UPDATES_SCHEMA), commit_msg="Restore Updates DB into fintrack.db")
        st.success("Updates database restored.")
        _rerun_app()
    confirm_reset = st.checkbox("I understand this removes all imported transactions", key="opt_reset_confirm")
    if st.button("Reset Main DB", key="opt_reset_db", disabled=not confirm_reset, **FULL):
        write_main_db({s: pd.DataFrame(columns=SHEETS_SCHEMA[s]) for s in MAIN_DATA_SHEETS}, commit_msg="Reset Main DB")
        _rerun_app()


# The menu always takes the same slot (empty when closed). Otherwise closing it shifted every element after it,
# Streamlit could not match old and new elements, and both tabs showed at once until the new one finished.
_menu_slot = st.container()
if st.session_state.get("menu_open"):
    with _menu_slot:
        render_side_menu()

@st.dialog("Add a new data source", width="large")
def open_new_source_dialog():
    st.caption(
        "Upload a statement from any bank or credit card (.xlsx, .xls or .csv) and point out which column holds what. "
        "OKwallet remembers the layout, so later files from this source import automatically through Import statements."
    )
    saved = load_source_mappings()
    if saved:
        with st.expander(f"Saved sources ({len(saved)})"):
            for i_m, mp in enumerate(saved):
                c1, c2 = st.columns([3, 1], vertical_alignment="center")
                c1.markdown(f"**{esc(mp.get('name', ''))}** <span class='ft-sub'>· {esc(mp.get('date', ''))} / "
                            f"{esc(mp.get('description', ''))}</span>", unsafe_allow_html=True)
                if c2.button("Remove", key=f"src_rm_{i_m}", **FULL):
                    remove_source_mapping(mp.get("name", ""))
                    _rerun_dialog("source")

    nonce = int(st.session_state.get("src_nonce", 0))
    up = st.file_uploader("Statement file", type=["xlsx", "xls", "csv"], key=f"src_up_{nonce}")
    if up is None:
        return
    try:
        raw = read_raw_table(up)
    except Exception as e:
        st.error(f"Could not read this file: {e}")
        return
    if raw.empty:
        st.error("This file has no rows.")
        return

    guess_h = guess_header_row(raw)
    h = int(st.number_input("Header row (the row with the column titles)", min_value=1, max_value=int(min(len(raw), 80)),
                            value=int(guess_h + 1), step=1, key=f"src_h_{nonce}")) - 1
    data = table_from_header(raw, h)
    cols = list(data.columns)
    st.dataframe(data.head(5).astype(str), hide_index=True, height=180, **FULL)

    NONE = "(none)"
    opts = [NONE] + cols
    used = set()
    ksuf = f"{nonce}_{h}"

    def pick(label, field, required=False, help_txt=None, allow_guess=True):
        g = guess_source_column(cols, field, used) if allow_guess else None
        v = mobile_selectbox(label + (" *" if required else ""), options=opts, index=opts.index(g) if g in opts else 0,
                             key=f"src_{field}_{ksuf}", help=help_txt)
        if v != NONE:
            used.add(v)
        return None if v == NONE else v

    src_name = st.text_input("Source name (shown as the account)", value=os.path.splitext(up.name)[0][:40],
                             key=f"src_name_{nonce}", placeholder="e.g. Leumi checking, Max card 1234").strip()
    st.markdown("**Required fields**")
    r1, r2 = st.columns([1.6, 1])
    with r1:
        date_c = pick("Date", "date", True)
    with r2:
        date_order = mobile_selectbox("Date order", ["Day first (31/12)", "Month first (12/31)"], key=f"src_dayfirst_{nonce}")
    desc_c = pick("Name / description", "description", True)
    g_amt = guess_source_column(cols, "amount", used)
    g_deb, g_cred = guess_source_column(cols, "debit", used), guess_source_column(cols, "credit", used)
    layout_opts = ["One amount column", "Separate money-out and money-in columns"]
    layout = st.radio("Amount layout", layout_opts, index=1 if (g_deb and g_cred and not g_amt) else 0,
                      horizontal=True, key=f"src_layout_{ksuf}")
    split = layout == layout_opts[1]
    amt_c = deb_c = cred_c = None
    positive_is = "expense"
    if split:
        a1, a2 = st.columns(2)
        with a1:
            deb_c = pick("Money out (debit)", "debit", True)
        with a2:
            cred_c = pick("Money in (credit)", "credit", True)
    else:
        a1, a2 = st.columns([1.3, 1])
        with a1:
            amt_c = pick("Amount", "amount", True)
        with a2:
            pos = mobile_selectbox("Positive amounts are", ["Expenses (money out)", "Income (money in)"], key=f"src_pos_{nonce}",
                                   help="Credit cards usually list charges as positive numbers; bank exports often show money out as negative.")
            positive_is = "income" if pos.startswith("Income") else "expense"

    st.markdown("**Optional fields**")
    o1, o2 = st.columns(2)
    with o1:
        cur_c = pick("Currency column", "currency")
    with o2:
        def_cur = mobile_selectbox("Currency when not listed", SOURCE_CURRENCIES, key=f"src_defcur_{nonce}")
    o3, o4 = st.columns(2)
    with o3:
        cat_c = pick("Category", "category", help_txt="Leave as (none) to let OKwallet categorise with its own rules.", allow_guess=False)
    with o4:
        ref_c = pick("Reference / transaction ID", "reference", help_txt="Helps skip duplicates when the same statement is imported twice.")
    note_c = pick("Notes", "notes")

    st.markdown("**Account type**")
    is_card = st.checkbox("This source is a credit card", value=guess_is_card(f"{src_name} {up.name}"), key=f"src_iscard_{nonce}")
    pay_day, credit_limit, skip_bills = DEFAULT_CARD_PAY_DAY, 0.0, False
    if is_card:
        pay_day = mobile_selectbox("Payment day", list(range(1, 29)), index=DEFAULT_CARD_PAY_DAY - 1,
                                   format_func=lambda d: f"{ordinal(d)} of each month", key=f"src_pday_{nonce}",
                                   help="The card bill for a month's charges leaves your bank on this day of the next month.")
        credit_limit = st.number_input("Credit ceiling (₪, optional, 0 = none)", min_value=0.0, value=0.0, step=500.0, format="%.0f",
                                       key=f"src_limit_{nonce}")
    else:
        skip_bills = st.checkbox("Skip credit-card bill payments (so card spending is not counted twice)",
                                 value=False, key=f"src_skip_{nonce}")

    missing = []
    if not src_name:
        missing.append("source name")
    if not date_c:
        missing.append("date")
    if not desc_c:
        missing.append("name")
    if split and not (deb_c or cred_c):
        missing.append("money out / money in")
    if not split and not amt_c:
        missing.append("amount")

    mp = {
        "name": src_name, "header_row": h, "signature": header_signature(raw, h),
        "date": date_c, "dayfirst": date_order.startswith("Day"), "description": desc_c,
        "amount_mode": "split" if split else "single", "amount": amt_c, "positive_is": positive_is,
        "debit": deb_c, "credit": cred_c, "currency": cur_c, "default_currency": def_cur,
        "category": cat_c, "reference": ref_c, "notes": note_c, "skip_card_bills": bool(skip_bills),
    }
    e_df = i_df = pd.DataFrame()
    if missing:
        st.info("Still needed: " + ", ".join(missing) + ".")
    else:
        try:
            e_df, i_df = parse_with_mapping(raw, mp, up.name, get_custom_rules_from_db(db))
        except Exception as ex:
            st.error(f"Could not read transactions with this mapping: {ex}")
        n_e, n_i = len(e_df), len(i_df)
        if n_e + n_i == 0:
            st.warning("No transactions found. Check the header row, the date column and the amount columns.")
        else:
            dates = (e_df["date"].tolist() if n_e else []) + (i_df["date"].tolist() if n_i else [])
            st.markdown(
                f'<div class="ft-banner blue"><b>{n_e}</b> expenses (₪{(e_df["amount"].sum() if n_e else 0):,.0f}) · '
                f'<b>{n_i}</b> income (₪{(i_df["amount"].sum() if n_i else 0):,.0f}) · '
                f'{fmt_short_date(min(dates))} → {fmt_short_date(max(dates))}</div>', unsafe_allow_html=True,
            )
            prev_rows = []
            if n_e:
                prev_rows += [{"Date": r["date"], "Name": r["description"], "Amount": -float(r["amount"]), "Category": r["category"]}
                              for _, r in e_df.head(4).iterrows()]
            if n_i:
                prev_rows += [{"Date": r["date"], "Name": r["description"], "Amount": float(r["amount"]), "Category": r["category"]}
                              for _, r in i_df.head(2).iterrows()]
            st.dataframe(pd.DataFrame(prev_rows), hide_index=True, **FULL)

    remember = st.checkbox("Remember this layout for future files", value=True, key=f"src_remember_{nonce}")
    if st.button("Import transactions", key=f"src_import_{nonce}", type="primary",
                 disabled=bool(missing) or (len(e_df) + len(i_df) == 0), **FULL):
        if remember:
            save_source_mapping(mp)
        save_account_setting(src_name, is_card, pay_day, credit_limit)
        db_raw = load_db(apply_updates=False)
        sums = process_uploaded_files_into_db([up], db_raw, mapping_override=mp)
        n_new_e = sum(int(x.get("New Expenses", 0)) for x in sums)
        n_new_i = sum(int(x.get("New Incomes", 0)) for x in sums)
        if n_new_e + n_new_i > 0:
            write_main_db(db_raw, commit_msg=f"Import {src_name} (+{n_new_e} exp, +{n_new_i} inc)")
        err = next((x["Status"] for x in sums if str(x.get("Status", "")).startswith("Error")), None)
        st.session_state["src_nonce"] = nonce + 1
        st.session_state["_flash"] = err or (
            f"{src_name}: imported {n_new_e} expenses and {n_new_i} income entries"
            + (" (the rest were already imported)" if (n_new_e + n_new_i) < (len(e_df) + len(i_df)) else "") + "."
        )
        _rerun_app()


def _fmt_wn_date(d):
    try:
        ts = pd.Timestamp(d)
        return f"{ts.day} {ts:%b %Y}"
    except Exception:
        return str(d)


@st.dialog("OKwallet has moved")
def open_moved_dialog():
    st.markdown(
        '<div class="moved-box">'
        '<div class="moved-text">OKwallet now lives in a new, faster web app. This app will no longer be updated or supported.</div>'
        f'<a class="moved-link" href="{NEW_APP_URL}" target="_blank" rel="noopener">{esc(tr("Open the new OKwallet"))} ↗</a>'
        f'<div class="moved-url">{esc(NEW_APP_URL)}</div>'
        '<div class="moved-text small">To bring your data: download a backup here, then in the new app open that file.</div></div>',
        unsafe_allow_html=True,
    )
    try:
        st.download_button(
            "Download my data", data=_full_backup_bytes(),
            file_name=f"okwallet-backup-{datetime.date.today():%Y-%m-%d}.db", mime="application/octet-stream",
            key="moved_backup_dl", use_container_width=True,
        )
    except Exception:
        pass
    if st.button("Close", key="moved_close", use_container_width=True):
        st.rerun()


@st.dialog("What's new")
def open_whats_new_dialog():
    parts = ['<div class="wn-list">']
    for i, (ver, date, items) in enumerate(WHATS_NEW):
        badge = '<span class="wn-new">Latest</span>' if i == 0 else ""
        lis = "".join(f"<li>{html_lib.escape(t)}</li>" for t in items)
        parts.append(
            f'<div class="wn-item"><div class="wn-head"><span class="wn-ver">V{html_lib.escape(ver)}</span>'
            f'<span class="wn-date">{html_lib.escape(_fmt_wn_date(date))}</span>{badge}</div><ul>{lis}</ul></div>'
        )
    parts.append("</div>")
    st.markdown("".join(parts), unsafe_allow_html=True)


def _html_snippet(code, height):
    """Runs a small HTML/JS snippet in an iframe (st.iframe on new Streamlit, components.html on older)."""
    if hasattr(st, "iframe"):
        try:
            st.iframe(code, height=height)
            return
        except Exception:
            pass
    components.html(code, height=height)


_SUGGEST_SEND_JS = r"""<style>html,body{margin:0;background:transparent}</style><div id="m" style="font:14px/1.4 system-ui,-apple-system,Segoe UI,sans-serif;color:__COLOR__;padding:4px 2px 0"></div>
<script>
(function () {
  const p = __PAYLOAD__, m = document.getElementById("m"), w = window.parent;
  const done = (w.__okwSuggest = w.__okwSuggest || {});
  const show = (t) => { m.textContent = t; };
  if (done[p.nonce]) { show(done[p.nonce]); return; }
  if (!navigator.onLine) { show("You're offline. Your text is still in the box: send it again when you're online."); return; }
  done[p.nonce] = "Sending…"; show(done[p.nonce]);
  fetch("https://api.web3forms.com/submit", {
    method: "POST",
    headers: { "Content-Type": "application/json", "Accept": "application/json" },
    body: JSON.stringify(p.body),
  }).then((r) => r.json().catch(() => ({})).then((j) => {
    const ok = r.ok && j && j.success !== false;
    done[p.nonce] = ok ? "Sent. Thanks for the suggestion!"
      : "Couldn't send it" + (j && j.message ? " (" + j.message + ")" : "") + ". Tap Send to try again.";
    show(done[p.nonce]);
  })).catch(() => {
    done[p.nonce] = "Couldn't reach the mail service. Check your internet and tap Send again.";
    show(done[p.nonce]);
  });
})();
</script>"""


def _queue_suggestion():
    text = str(st.session_state.get("suggest_text", "")).strip()
    if len(text) < 3:
        st.session_state["_suggest_err"] = "Write your suggestion first."
        return
    st.session_state.pop("_suggest_err", None)
    n = int(st.session_state.get("_suggest_nonce", 0)) + 1
    st.session_state["_suggest_nonce"] = n
    st.session_state["_suggest_payload"] = {
        "nonce": f"s{n}_{abs(hash(text)) % 10**8}",
        "body": {
            "access_key": WEB3FORMS_KEY,
            "subject": f"OKwallet suggestion (V{APP_VERSION})",
            "from_name": "OKwallet app",
            "message": text,
            "app_version": APP_VERSION,
            "app_kind": "phone (offline)" if IN_BROWSER else "online",
        },
    }


@st.dialog("Add a suggestion")
def open_suggest_dialog():
    st.caption("What would make OKwallet better? Your idea goes straight to the developer's email.")
    st.text_area("Your suggestion", key="suggest_text", height=150, label_visibility="collapsed",
                 placeholder="Your idea for a future update")
    if not WEB3FORMS_KEY:
        st.info("Sending isn't connected yet. It will work after the next update.")
        return
    st.button("Send", key="suggest_send_btn", type="primary", on_click=_queue_suggestion, **FULL)
    err = st.session_state.pop("_suggest_err", None)
    if err:
        st.markdown(f'<div class="sg-err">{html_lib.escape(err)}</div>', unsafe_allow_html=True)
    payload = st.session_state.get("_suggest_payload")
    if payload:
        js = (_SUGGEST_SEND_JS
              .replace("__PAYLOAD__", json.dumps(payload).replace("</", "<\\/"))
              .replace("__COLOR__", get_theme()["text_main"]))
        if is_he():
            for en_t, he_t in (
                ("You're offline. Your text is still in the box: send it again when you're online.",
                 "אין חיבור לאינטרנט. הטקסט שלך עדיין בתיבה: שלחו שוב כשתהיו מחוברים."),
                ("Sending…", "שולח…"), ("Sent. Thanks for the suggestion!", "נשלח. תודה על ההצעה!"),
                ("Couldn't send it", "לא ניתן היה לשלוח"), (". Tap Send to try again.", ". הקישו שליחה כדי לנסות שוב."),
                ("Couldn't reach the mail service. Check your internet and tap Send again.",
                 "אין גישה לשירות הדואר. בדקו את החיבור לאינטרנט והקישו שליחה שוב."),
            ):
                js = js.replace(en_t, he_t)
        _html_snippet(js, 48)


_MENU_DIALOGS = {
    "cash": open_cash_dialog,
    "import": open_import_dialog,
    "source": lambda: open_new_source_dialog(),
    "sources": open_sources_dialog,
    "sync": open_sync_dialog,
    "backup": open_backup_dialog,
    "whatsnew": open_whats_new_dialog,
    "suggest": open_suggest_dialog,
    "categories": open_categories_dialog,
}
_dlg_name = st.session_state.pop("open_dlg", None)
if _dlg_name != "suggest":
    st.session_state.pop("_suggest_payload", None)
if _dlg_name in _MENU_DIALOGS:
    _MENU_DIALOGS[_dlg_name]()
elif not st.session_state.get("_moved_shown"):
    # Every time the app opens: OKwallet has moved to the web app
    st.session_state["_moved_shown"] = True
    st.session_state["_wn_checked"] = True
    open_moved_dialog()
elif (not (expenses_df.empty and incomes_df.empty)
      and not st.session_state.get("_wn_checked")
      and get_app_setting(db, "whats_new_seen", "") != APP_VERSION):
    # First open after an update: show What's new once, and remember that this version was seen.
    st.session_state["_wn_checked"] = True
    try:
        save_app_settings({"whats_new_seen": APP_VERSION}, commit_msg=f"Seen What's new V{APP_VERSION}")
    except Exception:
        pass
    # This setting changes no figures; without this, the Home fragments would restart the run and close the pop-up.
    st.session_state["_data_changed"] = False
    open_whats_new_dialog()

if expenses_df.empty and incomes_df.empty:
    st.info("Tap **☰** in the top right (or swipe left), open **Import statements**, and upload your Isracard, FIBI, or Hever statements. For any other bank or card, open **Data sources** → **Add a new data source**.")
    inject_mobile_ux_scripts(dark_mode=dark_mode)
    st.stop()


# ==============================================================================
# 7. TIME INTERVAL & ACCOUNT FILTERS (shown on Home & Activity)
# ==============================================================================
def get_period_ym_range(period_str, all_yms_desc):
    if not all_yms_desc:
        return []
    max_p = pd.Period(all_yms_desc[0], freq="M")
    min_p = pd.Period(all_yms_desc[-1], freq="M")
    if period_str == "Last 12 Months":
        start_p, end_p = max_p - 11, max_p
    elif period_str == "Last 6 Months":
        start_p, end_p = max_p - 5, max_p
    elif period_str == "Last 3 Months":
        start_p, end_p = max_p - 2, max_p
    elif re.fullmatch(r"\d{4}", str(period_str)):
        start_p, end_p = pd.Period(f"{period_str}-01", freq="M"), pd.Period(f"{period_str}-12", freq="M")
    elif re.fullmatch(r"\d{2}/\d{2}", str(period_str).strip()):
        # Single month option "MM/YY"
        m = re.fullmatch(r"(\d{2})/(\d{2})", str(period_str).strip())
        if not m:
            start_p, end_p = min_p, max_p
        else:
            start_p = end_p = pd.Period(f"20{m.group(2)}-{m.group(1)}", freq="M")
    else:
        start_p, end_p = min_p, max_p
    return [str(p) for p in pd.period_range(start_p, end_p, freq="M")]


def _clamp_range_to_spine(ym_list, spine):
    if not spine:
        return ("", "")
    if not ym_list:
        return (spine[0], spine[-1])
    s_ym = min(max(ym_list[0], spine[0]), spine[-1])
    e_ym = min(max(ym_list[-1], spine[0]), spine[-1])
    return (s_ym, e_ym) if s_ym <= e_ym else (e_ym, s_ym)


_years_in_data = sorted({ym[:4] for ym in all_yms}, reverse=True)
period_options = (
    ["All Time", "Last 12 Months", "Last 6 Months", "Last 3 Months"]
    + _years_in_data
    + ["Custom Range"]
    + [fmt_short_ym(ym) for ym in all_yms]
)

if st.session_state.pop("_reset_range_full", False) and full_ym_list:
    st.session_state["selected_ym_range"] = (full_ym_list[0], full_ym_list[-1])
if full_ym_list:
    cur_rng = st.session_state.get("selected_ym_range")
    if not cur_rng or len(cur_rng) != 2 or cur_rng[0] not in full_ym_list or cur_rng[1] not in full_ym_list:
        st.session_state["selected_ym_range"] = (full_ym_list[0], full_ym_list[-1])

st.session_state.setdefault("period_sel", "All Time")
st.session_state.setdefault("pm_sel", "All Accounts")
if "_pending_period_sel" in st.session_state:
    _pv = st.session_state.pop("_pending_period_sel")
    if _pv in period_options:
        st.session_state["period_sel"] = _pv
if "_pending_pm_sel" in st.session_state:
    _pmv = st.session_state.pop("_pending_pm_sel")
    if _pmv in pm_options:
        st.session_state["pm_sel"] = _pmv
if st.session_state["period_sel"] not in period_options:
    st.session_state["period_sel"] = "All Time"
if st.session_state["pm_sel"] not in pm_options:
    st.session_state["pm_sel"] = "All Accounts"


def _prime_widget(widget_key, state_key):
    """Pushes a value changed elsewhere (slider, jumps) into a keyed widget so the on-screen value updates too."""
    if st.session_state.get(widget_key) != st.session_state.get(state_key):
        st.session_state[widget_key] = st.session_state[state_key]


def _on_period_change():
    p_sel = st.session_state.get("_w_period_sel", "All Time")
    if p_sel not in period_options:
        # Never trust an unexpected value from the widget; keep the current selection
        st.session_state["_w_period_sel"] = st.session_state.get("period_sel", "All Time")
        return
    st.session_state["period_sel"] = p_sel
    if p_sel != "Custom Range" and full_ym_list:
        st.session_state["selected_ym_range"] = _clamp_range_to_spine(get_period_ym_range(p_sel, all_yms), full_ym_list)


# Each tab gets its own keyed container, so a tab switch replaces the page as a whole
# instead of patching the old tab's elements one by one (which briefly mixed both layouts).
_page_box = st.container(key=f"page_{active_tab.lower()}")
_page_box.__enter__()

hero_container = st.container() if active_tab == "Home" else None
if active_tab in ("Home", "Activity"):
    ctrl_c1, ctrl_c2 = st.columns([1.3, 1.0])
    with ctrl_c1:
        # Option labels are static on purpose: a label that changes with the slider confused newer Streamlit versions
        _prime_widget("_w_period_sel", "period_sel")
        mobile_selectbox(
            "Time Interval", options=period_options,
            label_visibility="collapsed", key="_w_period_sel", on_change=_on_period_change,
        )
    with ctrl_c2:
        _prime_widget("_w_pm_sel", "pm_sel")
        mobile_selectbox(
            "Account", options=pm_options,
            label_visibility="collapsed", key="_w_pm_sel", on_change=_sync_widget_to_state, args=("pm_sel", "_w_pm_sel"),
        )
selected_period = st.session_state["period_sel"]
selected_pm = st.session_state["pm_sel"]
try:
    URL_STATE_TOKEN = _encode_url_state()  # written into the address bar by the page script (replaceState, no history entry)
except Exception:
    URL_STATE_TOKEN = ""
if active_tab == "Activity" and selected_period == "Custom Range" and full_ym_list:
    _cr = st.session_state["selected_ym_range"]
    st.caption(f"Custom range: {fmt_short_ym(_cr[0])} → {fmt_short_ym(_cr[1])}")

if full_ym_list:
    sel_start_ym, sel_end_ym = st.session_state["selected_ym_range"]
    target_ym_list = [ym for ym in full_ym_list if sel_start_ym <= ym <= sel_end_ym]
else:
    target_ym_list = get_period_ym_range(selected_period, all_yms)
target_ym_set = set(target_ym_list)

# Account filter now applies to BOTH expenses and incomes
pm_expenses_all = expenses_df.copy() if not expenses_df.empty else pd.DataFrame(columns=list(expenses_df.columns) + ["ym"])
pm_incomes_all = incomes_df.copy() if not incomes_df.empty else pd.DataFrame(columns=list(incomes_df.columns) + ["ym"])
if selected_pm != "All Accounts":
    if not pm_expenses_all.empty:
        pm_expenses_all = pm_expenses_all[pm_expenses_all["payment_method"] == selected_pm]
    if not pm_incomes_all.empty:
        pm_incomes_all = pm_incomes_all[pm_incomes_all["payment_method"] == selected_pm]

filtered_expenses = pm_expenses_all[pm_expenses_all["ym"].isin(target_ym_set)].copy() if not pm_expenses_all.empty else pd.DataFrame()
filtered_incomes = pm_incomes_all[pm_incomes_all["ym"].isin(target_ym_set)].copy() if not pm_incomes_all.empty else pd.DataFrame()
pure_expenses = filtered_expenses[filtered_expenses["is_savings"] == 0].copy() if not filtered_expenses.empty else pd.DataFrame()
savings_transfers = filtered_expenses[filtered_expenses["is_savings"] == 1].copy() if not filtered_expenses.empty else pd.DataFrame()
income_savings = filtered_incomes[filtered_incomes["is_savings"] == 1].copy() if not filtered_incomes.empty else pd.DataFrame()

total_spend = float(pure_expenses["amount"].sum()) if not pure_expenses.empty else 0.0
total_saved = (float(savings_transfers["amount"].sum()) if not savings_transfers.empty else 0.0) + (
    float(income_savings["amount"].sum()) if not income_savings.empty else 0.0
)
total_inc = float(filtered_incomes["amount"].sum()) if not filtered_incomes.empty else 0.0
net_surplus = total_inc - total_spend - total_saved

# Load saved projection settings (used by Analytics & Goals) once per session
if not st.session_state.get("_an_proj_settings_loaded", False):
    st.session_state["_an_proj_settings_loaded"] = True

    def _load_int(key, state_key, lo, hi):
        v = get_app_setting(db, key, "")
        if v != "":
            try:
                st.session_state[state_key] = max(lo, min(hi, int(float(v))))
            except Exception:
                pass

    _load_int("goal_pred_conf", "an_proj_conf", 1, 2)
    _load_int("goal_pred_opt_pess", "an_proj_opt_pess", -100, 100)
    for _key, _skey in (("goal_pred_show_expenses", "an_show_expenses"), ("goal_pred_show_income", "an_show_income"),
                        ("goal_pred_show_savings", "an_show_savings"), ("goal_pred_ignore_trips", "an_ignore_trips")):
        _v = get_app_setting(db, _key, "")
        if _v != "":
            st.session_state[_skey] = _v.lower() == "true"
    _msav = get_app_setting(db, "goal_pred_monthly_savings", "")
    if _msav != "":
        try:
            st.session_state["an_proj_monthly_savings"] = max(0.0, float(_msav))
        except Exception:
            pass
    _rng = get_app_setting(db, "goal_pred_ym_range", "")
    if _rng and full_ym_list:
        try:
            _sr = json.loads(_rng)
            if isinstance(_sr, list) and len(_sr) == 2 and _sr[0] in full_ym_list and _sr[1] in full_ym_list:
                st.session_state["an_ym_range"] = (_sr[0], _sr[1])
        except Exception:
            pass

    def _load_exclusions(key, state_key, available):
        raw = get_app_setting(db, key, "")
        if not raw:
            return
        try:
            excl = set(json.loads(raw))
            st.session_state[state_key] = [a for a in available if a not in excl] if excl else None
        except Exception:
            pass

    if not expenses_df.empty:
        _load_exclusions("goal_pred_excluded_cats", "an_selected_cats",
                         sorted(expenses_df[expenses_df["is_savings"] == 0]["category"].dropna().astype(str).unique().tolist()))
    if not incomes_df.empty:
        _load_exclusions("goal_pred_excluded_inc_cats", "an_selected_inc_cats",
                         sorted(incomes_df["category"].dropna().astype(str).unique().tolist()))


def budget_status(month_ym):
    """Spent vs limit for each budgeted category in a month (all accounts)."""
    b_df = db.get("Budgets", pd.DataFrame(columns=UPDATES_SCHEMA["Budgets"]))
    if b_df is None or b_df.empty:
        return []
    month_exp = expenses_df[(expenses_df["is_savings"] == 0) & (expenses_df["ym"] == month_ym)] if not expenses_df.empty else pd.DataFrame()
    spent_by_cat = month_exp.groupby("category")["amount"].sum().to_dict() if not month_exp.empty else {}
    out = []
    for _, b in b_df.iterrows():
        lim = float(pd.to_numeric(b["monthly_limit"], errors="coerce") or 0.0)
        if lim <= 0:
            continue
        cat = str(b["category"])
        spent = float(spent_by_cat.get(cat, 0.0))
        out.append({"category": cat, "limit": lim, "spent": spent, "pct": spent / lim * 100.0})
    return sorted(out, key=lambda r: -r["pct"])


def _x_axis_categories(fig, labels, n_for_angle=None):
    n = n_for_angle if n_for_angle is not None else len(labels)
    fig.update_xaxes(type="category", categoryorder="array", categoryarray=list(labels), tickangle=-35 if n > 7 else 0)


def projection_inputs():
    """Expense/income rows and months chosen in the projection settings (Analytics → Projection), all accounts.
    Kept until the data or one of those settings changes."""
    ss = st.session_state
    key = tuple(repr(ss.get(k)) for k in ("an_proj_conf", "an_ym_range", "an_ignore_trips", "an_selected_cats", "an_show_expenses",
                                         "an_selected_inc_cats", "an_show_income", "an_proj_opt_pess", "an_proj_monthly_savings"))
    return _memo("projection_inputs", key, _projection_inputs_now)


def _projection_inputs_now():
    conf = int(st.session_state.get("an_proj_conf", 1)) if int(st.session_state.get("an_proj_conf", 1)) in CONF_OPTIONS else 1
    rng = st.session_state.get("an_ym_range")
    if full_ym_list and rng and len(rng) == 2 and rng[0] in full_ym_list and rng[1] in full_ym_list:
        ym_list = [ym for ym in full_ym_list if rng[0] <= ym <= rng[1]] or full_ym_list
    else:
        ym_list = full_ym_list
    ignore_trips = bool(st.session_state.get("an_ignore_trips", False))
    pure = expenses_df[expenses_df["is_savings"] == 0].copy() if not expenses_df.empty else pd.DataFrame(columns=["ym", "amount", "category", "trip_name", "date_dt", "payment_method"])
    if ignore_trips and not pure.empty:
        pure = pure[pure["trip_name"].astype(str).str.strip().isin(["", "nan", "None"])]
    all_exp_cats = sorted(pure["category"].dropna().astype(str).unique().tolist()) if not pure.empty else []
    sel_exp = st.session_state.get("an_selected_cats")
    if not bool(st.session_state.get("an_show_expenses", True)):
        pure = pure.iloc[0:0]
        exp_lbl = "Off (excluded)"
    elif sel_exp is None:
        exp_lbl = f"All ({len(all_exp_cats)})"
    else:
        valid = [c for c in sel_exp if c in all_exp_cats]
        pure = pure[pure["category"].astype(str).isin(valid)]
        exp_lbl = ", ".join(short_cat(c) for c in valid) or "None selected"
    inc = incomes_df.copy() if not incomes_df.empty else pd.DataFrame(columns=["ym", "amount", "category", "date_dt", "payment_method"])
    all_inc_cats = sorted(inc["category"].dropna().astype(str).unique().tolist()) if not inc.empty else []
    sel_inc = st.session_state.get("an_selected_inc_cats")
    if not bool(st.session_state.get("an_show_income", True)):
        inc = inc.iloc[0:0]
        inc_lbl = "Off (excluded)"
    elif sel_inc is None:
        inc_lbl = f"All ({len(all_inc_cats)})"
    else:
        valid = [c for c in sel_inc if c in all_inc_cats]
        inc = inc[inc["category"].astype(str).isin(valid)]
        inc_lbl = ", ".join(valid) or "None selected"
    sig = (conf, tuple(ym_list), ignore_trips, bool(st.session_state.get("an_show_expenses", True)),
           tuple(sel_exp) if sel_exp is not None else None, bool(st.session_state.get("an_show_income", True)),
           tuple(sel_inc) if sel_inc is not None else None,
           float(st.session_state.get("an_proj_opt_pess", 0)), float(st.session_state.get("an_proj_monthly_savings", 0.0)))
    return {"sig": sig, "conf": conf, "ym_list": ym_list, "ignore_trips": ignore_trips, "pure": pure, "inc": inc,
            "exp_lbl": exp_lbl, "inc_lbl": inc_lbl,
            "op": float(st.session_state.get("an_proj_opt_pess", 0)),
            "msav": max(0.0, float(st.session_state.get("an_proj_monthly_savings", 0.0)))}


def certainty_label(band, value):
    rel = band / max(abs(value), 1.0)
    return ("High", "high") if rel <= 0.10 else (("Medium", "med") if rel <= 0.25 else ("Low", "low"))


def _month_remainders(df, hist, frac, key_col=None):
    """For each history month: amount after the same point of the month (frac of its days), and the whole month."""
    rem_rows, full_rows = {}, {}
    for ym in hist:
        n = calendar.monthrange(int(ym[:4]), int(ym[5:7]))[1]
        t = round(frac * n)
        sub = df[df["ym"] == ym] if not df.empty else df
        if sub.empty:
            rem_rows[ym], full_rows[ym] = pd.Series(dtype=float), pd.Series(dtype=float)
            continue
        keys = sub[key_col].astype(str) if key_col else pd.Series("total", index=sub.index)
        late = sub["date_dt"].dt.day > t
        rem_rows[ym] = sub[late].groupby(keys[late])["amount"].sum()
        full_rows[ym] = sub.groupby(keys)["amount"].sum()
    rem = pd.DataFrame(rem_rows).T.reindex(hist).fillna(0.0)
    full = pd.DataFrame(full_rows).T.reindex(hist).fillna(0.0)
    return rem, full


def _band(series, z):
    n = len(series)
    if n >= 2:
        return float(z * series.std(ddof=1) * math.sqrt(1 + 1 / n))
    return float(0.25 * abs(series.mean())) if n else 0.0


def predict_current_month(pi, today):
    """This month's expenses (total and by category) and income, from what is in so far plus the usual rest of a month."""
    cur_ym = today.strftime("%Y-%m")
    days_cur = calendar.monthrange(today.year, today.month)[1]
    pure, inc, z = pi["pure"], pi["inc"], pi["conf"]
    dates = pd.concat([expenses_df["date_dt"] if not expenses_df.empty else pd.Series(dtype="datetime64[ns]"),
                       incomes_df["date_dt"] if not incomes_df.empty else pd.Series(dtype="datetime64[ns]")]).dropna()
    data_through = dates.max().date() if not dates.empty else None
    d = data_through.day if (data_through is not None and data_through.strftime("%Y-%m") == cur_ym) else 0
    frac = d / days_cur
    hist = [ym for ym in pi["ym_list"] if ym < cur_ym]
    if len(hist) < 2:
        hist = [ym for ym in full_ym_list if ym < cur_ym][-6:]
    # A past month whose data stops early (statement not imported to its end yet) would drag the averages down
    if data_through is not None and data_through.strftime("%Y-%m") < cur_ym:
        last_days = calendar.monthrange(data_through.year, data_through.month)[1]
        if data_through.day < last_days - 2:
            hist = [ym for ym in hist if ym != data_through.strftime("%Y-%m")] or hist
    n = len(hist)
    out = {"cur_ym": cur_ym, "data_through": data_through, "day": d, "hist": hist, "z": z}

    # ---- expenses ----
    cur_e = pure[pure["ym"] == cur_ym] if not pure.empty else pure
    so_far_cat = cur_e.groupby(cur_e["category"].astype(str))["amount"].sum() if not cur_e.empty else pd.Series(dtype=float)
    rem_c, full_c = _month_remainders(pure, hist, frac, "category")
    rem_tot = rem_c.sum(axis=1) if not rem_c.empty else pd.Series([0.0] * n, index=hist, dtype=float)
    full_tot = full_c.sum(axis=1) if not full_c.empty else pd.Series([0.0] * n, index=hist, dtype=float)
    cats = sorted(set(so_far_cat.index) | set(rem_c.columns))
    cat_rows = []
    for c in cats:
        sf = float(so_far_cat.get(c, 0.0))
        r = rem_c[c] if c in rem_c.columns else pd.Series([0.0] * n, index=hist)
        pred = sf + (float(r.mean()) if n else 0.0)
        if pred >= 1 or sf >= 1:
            cat_rows.append({"cat": c, "so_far": sf, "pred": pred, "band": _band(r, z) if n else 0.0})
    cat_rows.sort(key=lambda x: -x["pred"])
    exp_so_far = float(so_far_cat.sum())
    exp_rem = float(rem_tot.mean()) if n else 0.0
    out.update({
        "exp_so_far": exp_so_far, "exp_rem": exp_rem, "exp_pred": exp_so_far + exp_rem, "exp_band": _band(rem_tot, z) if n else 0.0,
        "cats": cat_rows,
        "typical_share": (1 - float(rem_tot.sum()) / float(full_tot.sum())) if float(full_tot.sum()) > 0 else frac,
    })
    # share of spending that goes on credit cards (their bills leave the bank next month)
    hist_e = pure[pure["ym"].isin(hist)] if not pure.empty else pure
    tot_h = float(hist_e["amount"].sum()) if not hist_e.empty else 0.0
    out["card_share"] = float(hist_e[hist_e["payment_method"].isin(card_accounts)]["amount"].sum()) / tot_h if tot_h > 0 else 0.0

    # ---- income: the paycheck arrives on the 1st; one posted in the last days of a month counts for the next ----
    inc = inc.copy()
    if not inc.empty:
        inc["pay_ym"] = (inc["date_dt"] + pd.Timedelta(days=4)).dt.strftime("%Y-%m")
    is_pay = inc["category"].astype(str) == "Paycheck" if not inc.empty else pd.Series(dtype=bool)
    pay, other = (inc[is_pay], inc[~is_pay]) if not inc.empty else (inc, inc)
    pay_hist = pay.groupby("pay_ym")["amount"].sum().reindex(hist).fillna(0.0) if not pay.empty else pd.Series([0.0] * n, index=hist, dtype=float)
    pay_recv = float(pay[pay["pay_ym"] == cur_ym]["amount"].sum()) if not pay.empty else 0.0
    pay_avg = float(pay_hist.mean()) if n else 0.0
    pay_pred = max(pay_recv, pay_avg)
    pay_band = 0.0 if pay_recv >= pay_avg * 0.98 else _band(pay_hist, z)
    oth_so_far = float(other[other["ym"] == cur_ym]["amount"].sum()) if not other.empty else 0.0
    rem_o, _ = _month_remainders(other, hist, frac)
    rem_o_tot = rem_o.sum(axis=1) if not rem_o.empty else pd.Series([0.0] * n, index=hist, dtype=float)
    oth_rem = float(rem_o_tot.mean()) if n else 0.0
    oth_band = _band(rem_o_tot, z) if n else 0.0
    out.update({
        "pay_recv": pay_recv, "pay_avg": pay_avg, "pay_pred": pay_pred,
        "inc_so_far": pay_recv + oth_so_far, "inc_pred": pay_pred + oth_so_far + oth_rem,
        "inc_band": float(math.sqrt(pay_band ** 2 + oth_band ** 2)),
    })

    # ---- bank balance at month end ----
    month_end = datetime.date(today.year, today.month, days_cur)
    bills_due = sum(a for dd, a, _ in card_pending["bills"] if dd <= month_end)
    exp_rem_bank = exp_rem * (1 - out["card_share"])
    inc_rem = out["inc_pred"] - out["inc_so_far"]
    out.update({
        "bills_due": bills_due, "exp_rem_bank": exp_rem_bank, "inc_rem": inc_rem,
        "bank_end": bank_cash_now + inc_rem - exp_rem_bank - bills_due,
        "bank_band": float(math.sqrt((out["exp_band"] * (1 - out["card_share"])) ** 2 + out["inc_band"] ** 2)),
    })
    return out


def _bank_at_month_end(ym):
    """Bank balance at the end of a past month: today's cash minus everything after that month, plus card charges
    that were still waiting for their bill on that day."""
    y, m = int(ym[:4]), int(ym[5:7])
    m_end = datetime.date(y, m, calendar.monthrange(y, m)[1])
    end_ts = pd.Timestamp(m_end)
    after_e = expenses_df[expenses_df["date_dt"] > end_ts] if not expenses_df.empty else expenses_df
    after_i = incomes_df[incomes_df["date_dt"] > end_ts] if not incomes_df.empty else incomes_df
    flow_after = (
        (float(after_i[after_i["is_savings"] == 0]["amount"].sum()) if not after_i.empty else 0.0)
        - (float(after_e["amount"].sum()) if not after_e.empty else 0.0)
    )
    upto_e = expenses_df[expenses_df["date_dt"] <= end_ts] if not expenses_df.empty else expenses_df
    upto_i = incomes_df[incomes_df["date_dt"] <= end_ts] if not incomes_df.empty else incomes_df
    pending = compute_card_pending(upto_e, upto_i, acct_settings, m_end)["total"]
    return current_liquid_cash - flow_after + pending


def _month_actuals(pi, ym):
    return _memo("month_actuals", (pi["sig"], ym, TODAY), lambda: _month_actuals_calc(pi, ym))


def _month_actuals_calc(pi, ym):
    """What a finished month looked like, counted the same way as the This month estimate."""
    pure, inc = pi["pure"], pi["inc"]
    e = pure[pure["ym"] == ym] if not pure.empty else pure
    cats = e.groupby(e["category"].astype(str))["amount"].sum() if not e.empty else pd.Series(dtype=float)
    inc_tot = 0.0
    if not inc.empty:
        is_pay = inc["category"].astype(str) == "Paycheck"
        pay_ym = (inc["date_dt"] + pd.Timedelta(days=4)).dt.strftime("%Y-%m")
        inc_tot = float(inc[is_pay & (pay_ym == ym)]["amount"].sum()) + float(inc[~is_pay & (inc["ym"] == ym)]["amount"].sum())
    return {"ym": ym, "exp": float(e["amount"].sum()) if not e.empty else 0.0, "inc": inc_tot,
            "cats": cats, "n": len(e), "bank_end": _bank_at_month_end(ym)}


def _pm_delta(cur, other, other_ym, up_is_good):
    """'▲₪120 9% vs Nov', coloured by whether the change is good news."""
    lbl = pd.Timestamp(f"{other_ym}-01").strftime("%b")
    d = cur - other
    if abs(d) < 1:
        return f'<span class="pm-d same">= {lbl}</span>'
    good = (d > 0) == up_is_good
    pct = f" {abs(d) / abs(other) * 100:.0f}%" if abs(other) >= 1 else ""
    return f'<span class="pm-d {"good" if good else "bad"}">{"▲" if d > 0 else "▼"}₪{abs(d):,.0f}{pct} vs {lbl}</span>'


def _swipe_peeks(prev_html, next_html, prev_id, next_id):
    """The neighbouring cards, drawn just outside the swipe zone on both sides, so a swipe drags them in with the finger."""
    parts = []
    if prev_html:
        parts.append(f'<div class="ft-peek ft-peek-prev" data-target="{esc(prev_id)}">{prev_html}</div>')
    if next_html:
        parts.append(f'<div class="ft-peek ft-peek-next" data-target="{esc(next_id)}">{next_html}</div>')
    st.markdown('<div class="ft-peeks" aria-hidden="true">' + "".join(parts) + "</div>", unsafe_allow_html=True)


def _trip_hero_html(name):
    """The summary card at the top of a trip's screen ('' when the trip has no transactions yet)."""
    tt = expenses_df[expenses_df["trip_name"] == name] if not expenses_df.empty else pd.DataFrame()
    if tt.empty:
        return ""
    t_sum = float(tt["amount"].sum())
    min_dt, max_dt = tt["date_dt"].min(), tt["date_dt"].max()
    span_days = max(1, int((max_dt - min_dt).days) + 1) if (pd.notna(min_dt) and pd.notna(max_dt)) else 1
    return squash_html(f"""
        <div class="fintech-hero" data-ftid="{esc(name)}">
            <div class="hero-subtitle">{esc(name)} • {fmt_short_date(tt['date'].min())} → {fmt_short_date(tt['date'].max())}</div>
            <div class="hero-balance"><span>₪{t_sum:,.0f}</span><span class="hero-badge">{len(tt)} tx</span></div>
            <div class="hero-kpi-strip">
                <div class="hero-kpi-item"><div class="hero-kpi-label">Days</div><div class="hero-kpi-val">{span_days}</div></div>
                <div class="hero-kpi-item"><div class="hero-kpi-label">Daily Avg</div><div class="hero-kpi-val">₪{t_sum / span_days:,.0f}</div></div>
                <div class="hero-kpi-item"><div class="hero-kpi-label">Categories</div><div class="hero-kpi-val">{tt['category'].nunique()}</div></div>
            </div>
        </div>""")


def _set_pm_month(ym):
    if ym:
        st.session_state["home_pm_ym"] = ym


@_st_fragment
def render_month_prediction():
    _fragment_guard()
    pi = projection_inputs()
    cur_ym = TODAY.strftime("%Y-%m")
    months = [ym for ym in full_ym_list if ym < cur_ym] + [cur_ym]
    sel = st.session_state.get("home_pm_ym")
    if sel not in months:
        sel = cur_ym
    idx = months.index(sel)
    prev_ym = months[idx - 1] if idx > 0 else None
    next_ym = months[idx + 1] if idx + 1 < len(months) else None
    is_cur = sel == cur_ym

    st.markdown(f"##### {'This month' if is_cur else 'Month by month'}")
    with st.container():
        st.markdown('<div class="ft-marker ft-swipe-zone" data-prev="pm_prev_btn" data-next="pm_next_btn"></div>',
                    unsafe_allow_html=True)

        def _pm_peek(ym):
            if not ym:
                return ""
            i = months.index(ym)
            p_, n_ = (months[i - 1] if i > 0 else None), (months[i + 1] if i + 1 < len(months) else None)
            body = _current_month_card_html(pi, p_) if ym == cur_ym else _past_month_card_html(pi, ym, p_, n_)
            hint = "now · swipe for past months" if ym == cur_ym else "swipe or tap ‹ ›"
            return f'<div class="pm-nav ft-peek-nav"><b>{pd.Timestamp(f"{ym}-01"):%B %Y}</b><span>{hint}</span></div>' + body
        _swipe_peeks(_pm_peek(prev_ym), _pm_peek(next_ym), prev_ym, next_ym)
        n1, n2, n3 = st.columns([0.55, 3, 0.55], vertical_alignment="center")
        with n1:
            st.button("›" if is_he() else "‹", key="pm_prev_btn", disabled=prev_ym is None, on_click=_set_pm_month, args=(prev_ym,), **FULL)
        with n2:
            title = pd.Timestamp(f"{sel}-01").strftime("%B %Y")
            hint = "now · swipe for past months" if is_cur else "swipe or tap ‹ ›"
            st.markdown(f'<div class="pm-nav"><b>{title}</b><span>{hint}</span></div>', unsafe_allow_html=True)
        with n3:
            st.button("‹" if is_he() else "›", key="pm_next_btn", disabled=next_ym is None, on_click=_set_pm_month, args=(next_ym,), **FULL)
        if is_cur:
            _render_current_month_card(pi, prev_ym)
        else:
            _render_past_month_card(pi, sel, prev_ym, next_ym)


def _past_month_card_html(pi, ym, prev_ym, next_ym):
    cur_ym = TODAY.strftime("%Y-%m")
    a = _month_actuals(pi, ym)
    pa = _month_actuals(pi, prev_ym) if prev_ym else None
    na = _month_actuals(pi, next_ym) if (next_ym and next_ym != cur_ym) else None
    mname = pd.Timestamp(f"{ym}-01").strftime("%B")

    def deltas(key, up_good):
        out = []
        if pa is not None:
            out.append(_pm_delta(a[key], pa[key], prev_ym, up_good))
        if na is not None:
            out.append(_pm_delta(a[key], na[key], next_ym, up_good))
        return "".join(f'<div class="pm-sub">{d}</div>' for d in out)

    net = a["inc"] - a["exp"]
    if pa is not None and na is not None:
        cmp_txt = "Arrows compare it with the month before and the month after."
    elif pa is not None:
        cmp_txt = "Arrows compare it with the month before" + (
            f" ({pd.Timestamp(f'{cur_ym}-01'):%B} is still running)." if next_ym == cur_ym else ".")
    elif na is not None:
        cmp_txt = "Arrows compare it with the month after."
    else:
        cmp_txt = ""
    note = f"{mname} in full: {a['n']} expenses, net {fmt_ils(net, signed=True)}. {cmp_txt} Counted with your prediction settings."
    return squash_html(f"""
        <div class="ft-card pm-card" data-ftid="{ym}">
          <div class="row-head"><span>{mname}: actual</span><span class="cert done">Final</span></div>
          <div class="pm-grid">
            <div class="pm-cell"><div class="pm-lbl">Expenses</div><div class="pm-val">₪{a['exp']:,.0f}</div>{deltas('exp', False)}</div>
            <div class="pm-cell"><div class="pm-lbl">Income</div><div class="pm-val">₪{a['inc']:,.0f}</div>{deltas('inc', True)}</div>
            <div class="pm-cell"><div class="pm-lbl">Month-end bank</div><div class="pm-val">₪{a['bank_end']:,.0f}</div>{deltas('bank_end', True)}</div>
          </div>
          <div class="pm-note">{esc(note)}</div>
          {_past_month_cats_html(a, pa, na, prev_ym, next_ym)}
        </div>""")


def _pm_cats_details(rows):
    """'Month by category' as a fold-out at the bottom of the month card (plain HTML: opens without the server)."""
    if not rows:
        return ""
    return ('<details class="pm-det"><summary><span class="pm-det-chev">›</span>Month by category</summary>'
            '<div class="pm-cats">' + "".join(rows) + "</div></details>")


def _past_month_cats_html(a, pa, na, prev_ym, next_ym):
    cats = a["cats"][a["cats"] >= 1].sort_values(ascending=False)
    if cats.empty:
        return ""
    if True:
        top = float(cats.iloc[0])
        rows = []
        for c, v in list(cats.items())[:12]:
            icon, col = get_cat_icon_color(c)
            ds = []
            if pa is not None:
                ds.append(_pm_delta(v, float(pa["cats"].get(c, 0.0)), prev_ym, False))
            if na is not None:
                ds.append(_pm_delta(v, float(na["cats"].get(c, 0.0)), next_ym, False))
            rows.append(
                f'<div class="pm-cat"><div class="row-head"><span>{icon} {esc(short_cat(c))}</span><span>₪{v:,.0f}</span></div>'
                f'<div class="ft-bar-bg"><div class="ft-bar" style="width:{v / top * 100:.1f}%;background:{col};"></div></div>'
                f'<div class="pm-cat-d">{"".join(ds)}</div></div>'
            )
        if len(cats) > 12:
            rest = cats.iloc[12:]
            rows.append(f'<div class="pm-note">+{len(rest)} more: ₪{float(rest.sum()):,.0f}</div>')
        return _pm_cats_details(rows)


def _render_past_month_card(pi, ym, prev_ym, next_ym):
    st.markdown(_past_month_card_html(pi, ym, prev_ym, next_ym), unsafe_allow_html=True)


def _current_month_card_html(pi, prev_ym):
    pr = _memo("predict_month", (pi["sig"], TODAY), lambda: predict_current_month(pi, TODAY))
    mname = pd.Timestamp(f"{pr['cur_ym']}-01").strftime("%B")
    if not pr["hist"]:
        return ""
    pa = _month_actuals(pi, prev_ym) if prev_ym else None
    e_lbl, e_cls = certainty_label(pr["exp_band"], pr["exp_pred"])
    i_lbl, i_cls = certainty_label(pr["inc_band"], pr["inc_pred"])
    worst = min((e_lbl, e_cls), (i_lbl, i_cls), key=lambda x: ["low", "med", "high"].index(x[1]))
    sig = CONF_OPTIONS[pr["z"]].split(" ")[0]
    pct = min(100.0, pr["exp_so_far"] / pr["exp_pred"] * 100) if pr["exp_pred"] > 0 else 0.0
    if pr["data_through"] is None:
        thru = "No data yet"
    elif pr["day"] == 0:
        thru = f"No {mname} data yet (latest {pr['data_through']:%d/%m/%y}), so this is a full-month estimate"
    else:
        thru = f"Based on data through <b>{pr['data_through']:%d/%m/%y}</b> (day {pr['day']})"
    pay_note = ""
    if pr["pay_avg"] > 0:
        pay_note = (f"Paycheck ₪{pr['pay_recv']:,.0f} received" if pr["pay_recv"] >= pr["pay_avg"] * 0.98
                    else f"Paycheck ~₪{pr['pay_avg']:,.0f} expected on the 1st" + (" (not in the data yet)" if pr["pay_recv"] <= 0 else ""))
    parts = [thru + "."]
    if pr["day"] > 0:
        parts.append(f"By day {pr['day']} you usually have spent {pr['typical_share'] * 100:.0f}% of a month.")
    extra = [x for x in (esc(pay_note), f"card bills due by month end ₪{pr['bills_due']:,.0f}" if abs(pr["bills_due"]) >= 1 else "") if x]
    if extra:
        parts.append(" · ".join(extra) + ".")
    if pa is not None:
        parts.append(f"Arrows compare the expected month with {pd.Timestamp(f'{prev_ym}-01'):%B}.")
    parts.append(f"History: {fmt_short_ym(pr['hist'][0])} → {fmt_short_ym(pr['hist'][-1])} ({len(pr['hist'])} months), {sig}, from your prediction settings.")
    note = " ".join(parts)

    def vs(val, key, up_good):
        return f'<div class="pm-sub">{_pm_delta(val, pa[key], prev_ym, up_good)}</div>' if pa is not None else ""

    return squash_html(f"""
        <div class="ft-card pm-card" data-ftid="{pr['cur_ym']}">
          <div class="row-head"><span>{mname}: so far → expected</span><span class="cert {worst[1]}">{worst[0]} certainty</span></div>
          <div class="pm-grid">
            <div class="pm-cell"><div class="pm-lbl">Expenses</div><div class="pm-val">₪{pr['exp_pred']:,.0f}</div>
              <div class="pm-sub">₪{pr['exp_so_far']:,.0f} so far · ±₪{pr['exp_band']:,.0f}</div>{vs(pr['exp_pred'], 'exp', False)}<div class="pm-cert {e_cls}">{e_lbl}</div></div>
            <div class="pm-cell"><div class="pm-lbl">Income</div><div class="pm-val">₪{pr['inc_pred']:,.0f}</div>
              <div class="pm-sub">₪{pr['inc_so_far']:,.0f} so far · ±₪{pr['inc_band']:,.0f}</div>{vs(pr['inc_pred'], 'inc', True)}<div class="pm-cert {i_cls}">{i_lbl}</div></div>
            <div class="pm-cell"><div class="pm-lbl">Month-end bank</div><div class="pm-val">₪{pr['bank_end']:,.0f}</div>
              <div class="pm-sub">now ₪{bank_cash_now:,.0f} · ±₪{pr['bank_band']:,.0f}</div>{vs(pr['bank_end'], 'bank_end', True)}</div>
          </div>
          <div class="ft-bar-bg" style="margin-top:8px;"><div class="ft-bar" style="width:{pct:.1f}%;background:#ef4444;"></div></div>
          <div class="pm-note">{note}</div>
          {_current_month_cats_html(pr, pa, prev_ym)}
        </div>""")


def _current_month_cats_html(pr, pa, prev_ym):
    if pr["cats"]:
        if True:
            rows = []
            for r in pr["cats"][:12]:
                icon, col = get_cat_icon_color(r["cat"])
                w = min(100.0, r["so_far"] / r["pred"] * 100) if r["pred"] > 0 else 0.0
                d_html = (f'<div class="pm-cat-d">{_pm_delta(r["pred"], float(pa["cats"].get(r["cat"], 0.0)), prev_ym, False)}</div>'
                          if pa is not None else "")
                rows.append(
                    f'<div class="pm-cat"><div class="row-head"><span>{icon} {esc(short_cat(r["cat"]))}</span>'
                    f'<span>₪{r["so_far"]:,.0f} <span class="pm-dim">→ ₪{r["pred"]:,.0f}</span></span></div>'
                    f'<div class="ft-bar-bg"><div class="ft-bar" style="width:{w:.1f}%;background:{col};"></div></div>{d_html}</div>'
                )
            if len(pr["cats"]) > 12:
                rest = pr["cats"][12:]
                rows.append(f'<div class="pm-note">+{len(rest)} more: ₪{sum(r["so_far"] for r in rest):,.0f} → ₪{sum(r["pred"] for r in rest):,.0f}</div>')
            return _pm_cats_details(rows)
    return ""


def _render_current_month_card(pi, prev_ym):
    html_card = _current_month_card_html(pi, prev_ym)
    if html_card:
        st.markdown(html_card, unsafe_allow_html=True)


# ==============================================================================
# 8. TABS
# ==============================================================================

# ----------------- HOME -----------------
if active_tab == "Home":
    if hero_container is not None:
        denom = max(total_inc, total_spend + total_saved, 1.0)
        spend_pct = min(100.0, max(0.0, total_spend / denom * 100.0))
        saved_pct = min(100.0 - spend_pct, max(0.0, total_saved / denom * 100.0))
        surplus_pct = max(0.0, 100.0 - spend_pct - saved_pct)
        hero_period_lbl = (
            f"{fmt_short_ym(target_ym_list[0])} → {fmt_short_ym(target_ym_list[-1])}"
            if (selected_period == "Custom Range" and target_ym_list) else selected_period
        )
        if selected_pm == "All Accounts":
            start_ym = target_ym_list[0] if target_ym_list else ""
            before_flow = 0.0
            if start_ym:
                b_exp = expenses_df[expenses_df["ym"] < start_ym] if not expenses_df.empty else pd.DataFrame()
                b_inc = incomes_df[incomes_df["ym"] < start_ym] if not incomes_df.empty else pd.DataFrame()
                before_flow = (
                    (float(b_inc["amount"].sum()) if not b_inc.empty else 0.0)
                    - (float(b_exp["amount"].sum()) if not b_exp.empty else 0.0)
                    - (float(b_inc[b_inc["is_savings"] == 1]["amount"].sum()) if not b_inc.empty else 0.0)
                )
            start_cash = initial_cash_offset + before_flow
            end_cash = start_cash + net_surplus
            hero_title = f"NET LIQUID CASH • {esc(hero_period_lbl)}"
            hero_value = fmt_ils(end_cash)
            baseline_html = (
                f"<span>Initial baseline: <b>{fmt_ils(start_cash)}</b></span>"
                f"<span>Period flow: <b>{fmt_ils(net_surplus, signed=True)}</b></span>"
            )
            if target_ym_list and target_ym_list[-1] >= (all_yms[0] if all_yms else "") and abs(card_pending["total"]) >= 1:
                nb = card_pending["bills"][0][0] if card_pending["bills"] else None
                baseline_html += (
                    f'</div><div class="hero-baseline-row"><span>In the bank today: <b>{fmt_ils(bank_cash_now)}</b></span>'
                    f'<span>Card bills to pay: <b>{fmt_ils(card_pending["total"])}</b>{f" (next {nb:%d/%m})" if nb else ""}</span>'
                )
        else:
            hero_title = f"NET FLOW • {esc(selected_pm)} • {esc(hero_period_lbl)}"
            hero_value = fmt_ils(net_surplus, signed=True)
            baseline_html = "<span>Liquid cash is shown for All Accounts</span><span></span>"
        with hero_container:
            st.markdown(
                f"""
                <div class="fintech-hero">
                    <div class="hero-subtitle">{hero_title}</div>
                    <div class="hero-balance"><span>{hero_value}</span><span class="hero-badge">{spend_pct:.0f}% Spent</span></div>
                    <div class="hero-baseline-row">{baseline_html}</div>
                    <div class="hero-bar-bg">
                        <div style="width:{spend_pct:.1f}%;background:#ef4444;"></div>
                        <div style="width:{saved_pct:.1f}%;background:#3b82f6;"></div>
                        <div style="width:{surplus_pct:.1f}%;background:#10b981;"></div>
                    </div>
                    <div class="hero-kpi-strip">
                        <div class="hero-kpi-item"><div class="hero-kpi-label">Spent</div><div class="hero-kpi-val">₪{total_spend:,.0f}</div></div>
                        <div class="hero-kpi-item"><div class="hero-kpi-label">Saved</div><div class="hero-kpi-val">₪{total_saved:,.0f}</div></div>
                        <div class="hero-kpi-item"><div class="hero-kpi-label">Income</div><div class="hero-kpi-val">₪{total_inc:,.0f}</div></div>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # Budget warnings for the last month of the selected range
    if target_ym_list:
        b_rows = budget_status(target_ym_list[-1])
        over = [r for r in b_rows if r["pct"] >= 100]
        near = [r for r in b_rows if 85 <= r["pct"] < 100]
        if over or near:
            parts = []
            for r in over:
                parts.append(f"<b>{esc(short_cat(r['category']))}</b> ₪{r['spent']:,.0f} / ₪{r['limit']:,.0f}")
            for r in near:
                parts.append(f"{esc(short_cat(r['category']))} {r['pct']:.0f}%")
            cls = "red" if over else "amber"
            head = f"<b>{len(over)} over budget</b>" if over else "<b>Close to budget</b>"
            st.markdown(
                f'<div class="ft-banner {cls}">{head} in {fmt_short_ym(target_ym_list[-1])}: {" • ".join(parts)}</div>',
                unsafe_allow_html=True,
            )

    render_month_prediction()

    st.markdown("##### Cash Flow Trend")
    pure_exp_all = pm_expenses_all[pm_expenses_all["is_savings"] == 0] if not pm_expenses_all.empty else pd.DataFrame()
    sav_parts_all = [
        d[["ym", "amount"]] for d in (
            pm_expenses_all[pm_expenses_all["is_savings"] == 1] if not pm_expenses_all.empty else pd.DataFrame(),
            pm_incomes_all[pm_incomes_all["is_savings"] == 1] if not pm_incomes_all.empty else pd.DataFrame(),
        ) if not d.empty
    ]
    sav_combined_all = pd.concat(sav_parts_all, ignore_index=True) if sav_parts_all else pd.DataFrame(columns=["ym", "amount"])

    def _monthly(df, name):
        if df is None or df.empty:
            return pd.DataFrame(columns=["ym", name])
        return df.groupby("ym")["amount"].sum().reset_index().rename(columns={"amount": name})

    cf_df = pd.DataFrame({"ym": full_ym_list})
    for part in (_monthly(pure_exp_all, "Expenses"), _monthly(sav_combined_all, "Savings"), _monthly(pm_incomes_all, "Income")):
        cf_df = pd.merge(cf_df, part, on="ym", how="left")
    cf_df = cf_df.fillna(0.0)
    cf_df["label"] = cf_df["ym"].map(fmt_short_ym)
    cf_df["is_selected"] = cf_df["ym"].isin(target_ym_set)
    has_unselected = not bool(cf_df["is_selected"].all())

    def build_cashflow_fig(df, gray_unselected):
        sel = df["is_selected"] if gray_unselected else pd.Series(True, index=df.index)
        fig = go.Figure()
        fig.add_trace(go.Bar(
            x=df["label"], y=df["Expenses"], name="Spent",
            marker_color=["#ef4444" if s else THEME["gray_bar"] for s in sel], marker_cornerradius=5,
            text=[fmt_compact(v) if (v > 0 and s and len(df) <= 14) else "" for v, s in zip(df["Expenses"], sel)],
            textposition="outside", textfont=dict(size=9),
            hovertemplate="<b>%{x}</b><br>Spent: ₪%{y:,.0f}<extra></extra>",
        ))
        if df["Savings"].sum() > 0:
            fig.add_trace(go.Bar(
                x=df["label"], y=df["Savings"], name="Saved",
                marker_color=["#3b82f6" if s else THEME["gray_soft"] for s in sel], marker_cornerradius=5,
                hovertemplate="<b>%{x}</b><br>Saved: ₪%{y:,.0f}<extra></extra>",
            ))
        if gray_unselected:
            fig.add_trace(go.Scatter(
                x=df["label"], y=df["Income"], mode="lines+markers", showlegend=False, hoverinfo="skip",
                line=dict(color=THEME["gray_line"], width=1.8, dash="dot", shape="spline"), marker=dict(size=4, color=THEME["gray_line"]),
            ))
        fig.add_trace(go.Scatter(
            x=df["label"], y=[v if s else None for v, s in zip(df["Income"], sel)], name="Income", mode="lines+markers",
            line=dict(color="#10b981", width=2.5, dash="dot", shape="spline"), marker=dict(size=6, color="#10b981"),
            hovertemplate="<b>%{x}</b><br>Income: ₪%{y:,.0f}<extra></extra>",
        ))
        _x_axis_categories(fig, df["label"])
        fig.update_yaxes(range=[0, max(df["Expenses"].max(), df["Income"].max(), df["Savings"].max(), 100.0) * 1.25])
        return fig

    if not cf_df.empty:
        with st.container():
            marker("range-chart-marker", "grp-home")
            render_mobile_chart(build_cashflow_fig(cf_df[cf_df["is_selected"]].reset_index(drop=True), False), height=245, show_legend=True, key="home_cf_zoom")
            if has_unselected:
                render_mobile_chart(build_cashflow_fig(cf_df, True), height=245, show_legend=True, key="home_cf_full")

        if len(full_ym_list) >= 2:
            with st.container():
                marker("range-slider-marker", "grp-home")
                cur_val = tuple(st.session_state["selected_ym_range"])
                new_rng = st.select_slider(
                    "Cash Flow Month Range", options=full_ym_list, value=cur_val,
                    format_func=fmt_short_ym, label_visibility="collapsed",
                )
            st.markdown('<div class="range-hint">Hold the slider to see the full timeline</div>', unsafe_allow_html=True)
            if tuple(new_rng) != cur_val:
                st.session_state["selected_ym_range"] = tuple(new_rng)
                s_ym, e_ym = new_rng
                if s_ym == full_ym_list[0] and e_ym == full_ym_list[-1]:
                    st.session_state["_pending_period_sel"] = "All Time"
                elif s_ym == e_ym and fmt_short_ym(s_ym) in period_options:
                    st.session_state["_pending_period_sel"] = fmt_short_ym(s_ym)
                else:
                    st.session_state["_pending_period_sel"] = "Custom Range"
                st.rerun()

    # ---- All categories per month (continuous stacked area) ----
    st.markdown("##### Categories by Month")
    if not pure_expenses.empty and not pure_exp_all.empty:
        # Largest categories (in the selected range) sit at the bottom of the stack
        cat_rank = pure_expenses.groupby("category")["amount"].sum().sort_values(ascending=False)
        other_cats = [c for c in pure_exp_all["category"].dropna().unique().tolist() if c not in cat_rank.index]
        series_order = cat_rank.index.tolist() + sorted(other_cats)
        mix_piv = (
            pure_exp_all.pivot_table(index="ym", columns="category", values="amount", aggfunc="sum", fill_value=0.0)
            .reindex(index=full_ym_list, columns=series_order, fill_value=0.0)
        )
        size_order = list(series_order)
        # Smooth each category over the months (1-2-1 weights) so the stack reads as calm bands instead of spikes and gaps.
        # No point moves by more than 5% of that month's total, and each month's total stays the same. Hover shows real amounts.
        mix_raw = mix_piv.copy()
        if len(mix_raw) >= 3:
            sm = 0.25 * mix_raw.shift(1).fillna(mix_raw) + 0.5 * mix_raw + 0.25 * mix_raw.shift(-1).fillna(mix_raw)
            tot = mix_raw.sum(axis=1)
            lo, hi = mix_raw.sub(0.05 * tot, axis=0).clip(lower=0), mix_raw.add(0.05 * tot, axis=0)
            for _ in range(4):
                sm = sm.clip(lower=lo, upper=hi)
                sm = sm.mul(tot / sm.sum(axis=1).replace(0, 1), axis=0)
            mix_piv = sm.clip(lower=lo, upper=hi)
        # Steadiest categories at the bottom, the jumpiest on top, so swings don't ripple through every band
        _sub = mix_raw.loc[target_ym_list] if target_ym_list else mix_raw
        _mean = _sub.mean()
        _cv = (_sub.std() / _mean.where(_mean > 0)).fillna(99.0)
        series_order = sorted(series_order, key=lambda c: (round(float(_cv.get(c, 99.0)), 3), -float(_sub[c].sum())))

        mode_opts = ["₪", "%"]
        kind_opts = ["Continuous", "Columns"]
        if st.session_state.get("home_mix_kind") not in kind_opts:
            st.session_state["home_mix_kind"] = "Continuous"
        mk1, mk2 = st.columns([1, 1.6], vertical_alignment="center")
        with mk1:
            st.radio(
                "Show as", options=mode_opts, index=mode_opts.index(st.session_state.get("home_mix_mode", "₪")),
                horizontal=True, label_visibility="collapsed", key="_w_home_mix_mode",
                on_change=_sync_widget_to_state, args=("home_mix_mode", "_w_home_mix_mode"),
            )
        with mk2:
            st.radio(
                "Chart type", options=kind_opts, index=kind_opts.index(st.session_state["home_mix_kind"]),
                horizontal=True, label_visibility="collapsed", key="_w_home_mix_kind",
                on_change=_sync_widget_to_state, args=("home_mix_kind", "_w_home_mix_kind"),
            )
        as_columns = st.session_state.get("home_mix_kind") == "Columns"
        pct_mode = st.session_state.get("home_mix_mode", "₪") == "%"
        mix_hidden = set(st.session_state.get("home_mix_hidden", set()))

        def _hex_rgba(hex_col, alpha):
            h = hex_col.lstrip("#")
            return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{alpha})"

        def build_mix_fig(yms, gray_unselected):
            sub = mix_piv.loc[yms]
            labels = [fmt_short_ym(y) for y in yms]
            fig = go.Figure()
            for cat in series_order:
                if cat in mix_hidden or float(sub[cat].sum()) <= 0:
                    continue
                col = get_cat_icon_color(cat)[1]
                if as_columns:
                    # Columns show each month's real amounts (no smoothing)
                    fig.add_trace(go.Bar(
                        x=labels, y=mix_raw.loc[yms, cat].tolist(), name=short_cat(cat), marker_color=col,
                        marker_line_width=0, customdata=mix_raw.loc[yms, cat].tolist(),
                        hovertemplate=f"{esc(short_cat(cat))}: ₪%{{customdata:,.0f}}<extra></extra>",
                    ))
                    continue
                fig.add_trace(go.Scatter(
                    x=labels, y=sub[cat].tolist(), name=short_cat(cat), mode="lines",
                    stackgroup="one", groupnorm="percent" if pct_mode else "",
                    line=dict(color=col, width=1.2, shape="spline", smoothing=1.0),
                    fillcolor=_hex_rgba(col, 0.78), customdata=mix_raw.loc[yms, cat].tolist(),
                    hovertemplate=f"{esc(short_cat(cat))}: ₪%{{customdata:,.0f}}<extra></extra>",
                ))
            if as_columns:
                fig.update_layout(barmode="stack", barnorm="percent" if pct_mode else None, bargap=0.18)
            _x_axis_categories(fig, labels)
            if gray_unselected:
                # Dim the months outside the selected range
                for i, y in enumerate(yms):
                    if y not in target_ym_set:
                        fig.add_vrect(x0=i - 0.5, x1=i + 0.5, fillcolor=THEME["bg_main"], opacity=0.62, line_width=0, layer="above")
            if pct_mode:
                fig.update_yaxes(range=[0, 100], ticksuffix="%")
            return fig

        with st.container():
            marker("range-chart-marker", "grp-home")
            render_mobile_chart(build_mix_fig(target_ym_list, False), height=245, key="home_mix_zoom")
            if has_unselected:
                render_mobile_chart(build_mix_fig(full_ym_list, True), height=245, key="home_mix_full")
        # Tappable category tags: tap to hide / show a category in the chart
        def _toggle_mix_cat(cat):
            h = set(st.session_state.get("home_mix_hidden", set()))
            h.symmetric_difference_update({cat})
            st.session_state["home_mix_hidden"] = h

        def _show_all_mix():
            st.session_state["home_mix_hidden"] = set()

        legend_cats = [c for c in size_order if float(mix_raw.loc[target_ym_list, c].sum()) > 0]
        leg_css = []
        for c in legend_cats:
            k = "mixleg_" + hashlib.md5(c.encode("utf-8")).hexdigest()[:10]
            col = get_cat_icon_color(c)[1]
            if c in mix_hidden:
                leg_css.append(
                    f".stApp .st-key-{k} button {{ background: transparent !important; border: 1px dashed var(--border-col) !important; opacity: 0.55; }}"
                    f".stApp .st-key-{k} button p {{ text-decoration: line-through; color: var(--text-sub) !important; }}"
                    f".stApp .st-key-{k} button::before {{ background: transparent !important; border: 1.5px solid {col}; }}"
                )
            else:
                leg_css.append(
                    f".stApp .st-key-{k} button {{ background: {col}22 !important; border: 1px solid {col}77 !important; }}"
                    f".stApp .st-key-{k} button::before {{ background: {col} !important; }}"
                )
        with st.container():
            st.markdown(f'<div class="ft-marker mix-legend"></div><style>{"".join(leg_css)}</style>', unsafe_allow_html=True)
            for c in legend_cats:
                k = "mixleg_" + hashlib.md5(c.encode("utf-8")).hexdigest()[:10]
                st.button(short_cat(c), key=k, on_click=_toggle_mix_cat, args=(c,),
                          help=("Show " if c in mix_hidden else "Hide ") + c)
            if mix_hidden & set(legend_cats):
                st.button("Show all", key="mixleg_show_all", on_click=_show_all_mix)
    else:
        st.caption("No expenses in this period.")

    # ---- Spending by category ----
    st.markdown("##### Spending by Category")
    st.caption("Tap a category to expand, then tap any transaction to jump to it in Activity.")
    if not pure_expenses.empty:
        cat_df = (
            pure_expenses.groupby("category").agg(Total=("amount", "sum"), Count=("id", "count"))
            .reset_index().sort_values(by="Total", ascending=False)
        )
        cat_df["Pct"] = cat_df["Total"] / max(total_spend, 1.0) * 100.0
        fig_donut = go.Figure(data=[go.Pie(
            labels=cat_df["category"], values=cat_df["Total"], hole=0.68,
            marker=dict(colors=[get_cat_icon_color(c)[1] for c in cat_df["category"]], line=dict(color=THEME["bg_card"], width=2)),
            textinfo="none", hovertemplate="<b>%{label}</b><br>₪%{value:,.0f} (%{percent})<extra></extra>",
        )])
        fig_donut.update_layout(annotations=[dict(
            text=f"<b>{fmt_compact(total_spend)}</b><br><span style='font-size:11px;color:{THEME['text_sub']}'>Total Spend</span>",
            x=0.5, y=0.5, font_size=16, showarrow=False,
        )])
        render_mobile_chart(fig_donut, height=205, key="home_donut")

        st.markdown(_cat_list_html(cat_df, pure_expenses), unsafe_allow_html=True)
    else:
        st.info("No expenses in this period.")


# ----------------- ACTIVITY -----------------
elif active_tab == "Activity":
    if st.session_state.get("pending_delete_tx_df") is not None:
        open_delete_tx_confirm_popup(st.session_state["pending_delete_tx_df"])
    elif st.session_state.get("pending_edit_tx_df") is not None:
        _reset_widget_keys("popup_edit_")
        open_transaction_edit_popup(st.session_state.pop("pending_edit_tx_df"), all_categories, defined_trips, defined_savings_types)

    exp_l = filtered_expenses.copy() if not filtered_expenses.empty else pd.DataFrame()
    if not exp_l.empty:
        exp_l["type"] = exp_l["is_savings"].apply(lambda v: "Savings" if v == 1 else "Expense")
    inc_l = filtered_incomes.copy() if not filtered_incomes.empty else pd.DataFrame()
    if not inc_l.empty:
        inc_l["type"] = "Income"
        inc_l["original_merchant"] = inc_l["description"]
        inc_l["hever_order_id"] = ""
        inc_l["voucher_id"] = ""
        inc_l["notes"] = "Deposit / Credit"
        inc_l["trip_name"] = ""
    master_tx_df = pd.concat([exp_l, inc_l], ignore_index=True) if (not exp_l.empty or not inc_l.empty) else pd.DataFrame()

    if st.button("Add Transaction", key="act_open_add_tx_btn", type="primary", **FULL):
        _reset_widget_keys("add_tx_")
        open_add_transaction_popup(all_categories, defined_trips, defined_savings_types)

    if not master_tx_df.empty:
        master_tx_df["row_key"] = master_tx_df["type"] + "_" + master_tx_df["id"].astype(str)
        master_tx_df["trip_name"] = master_tx_df["trip_name"].fillna("").astype(str)

        def _toggle_tx_sel(rk):
            sel = set(st.session_state.get("act_sel", set()))
            if rk in sel:
                sel.discard(rk)
            else:
                sel.add(rk)
            st.session_state["act_sel"] = sel

        def _set_page(p):
            st.session_state["activity_page"] = int(p)

        def _on_page_select(wkey):
            _set_page(st.session_state.get(wkey, 1))

        def _set_page_size(opt):
            st.session_state["act_page_size"] = opt
            st.session_state["activity_page"] = 1

        if st.session_state.get("act_cat_filter") not in ["All Categories"] + all_categories:
            st.session_state.pop("act_cat_filter", None)
        if st.session_state.get("act_type_filter") not in ["All Activity", "Expenses", "Income", "Savings", "Trips Only"]:
            st.session_state.pop("act_type_filter", None)

        @_st_fragment
        def _render_activity_fragment():
            ledger_search = st.text_input("Search", placeholder="Search merchant, category, trip...", label_visibility="collapsed", key="act_search")
            flt_c1, flt_c2 = st.columns(2)
            with flt_c1:
                type_filter = mobile_selectbox(
                    "Type", options=["All Activity", "Expenses", "Income", "Savings", "Trips Only"],
                    label_visibility="collapsed", key="act_type_filter",
                )
            with flt_c2:
                cat_filter = mobile_selectbox("Category", options=["All Categories"] + all_categories, label_visibility="collapsed", key="act_cat_filter")

            disp_tx = master_tx_df
            if type_filter == "Expenses":
                disp_tx = disp_tx[disp_tx["type"] == "Expense"]
            elif type_filter == "Income":
                disp_tx = disp_tx[disp_tx["type"] == "Income"]
            elif type_filter == "Savings":
                disp_tx = disp_tx[(disp_tx["type"] == "Savings") | (disp_tx["is_savings"] == 1)]
            elif type_filter == "Trips Only":
                disp_tx = disp_tx[disp_tx["trip_name"].str.strip() != ""]
            if cat_filter != "All Categories":
                disp_tx = disp_tx[disp_tx["category"] == cat_filter]
            if ledger_search.strip():
                s = ledger_search.strip().lower()
                disp_tx = disp_tx[
                    disp_tx["description"].astype(str).str.lower().str.contains(s, regex=False)
                    | disp_tx["original_merchant"].astype(str).str.lower().str.contains(s, regex=False)
                    | disp_tx["category"].astype(str).str.lower().str.contains(s, regex=False)
                    | disp_tx["trip_name"].astype(str).str.lower().str.contains(s, regex=False)
                ]

            sort_col = st.session_state.get("act_sort_col", "date")
            sort_asc = bool(st.session_state.get("act_sort_asc", False))
            if sort_col == "name":
                disp_tx = disp_tx.assign(_nk=disp_tx["description"].astype(str).str.strip().str.lower()).sort_values(
                    by=["_nk", "date_dt"], ascending=[sort_asc, False]).drop(columns=["_nk"])
            elif sort_col == "amount":
                disp_tx = disp_tx.sort_values(by=["amount", "date_dt"], ascending=[sort_asc, False])
            else:
                disp_tx = disp_tx.sort_values(by=["date_dt", "id"], ascending=[sort_asc, sort_asc])
            disp_tx = disp_tx.reset_index(drop=True)
            total_rows = len(disp_tx)

            # Selection (persists across pages; pruned to the current period)
            valid_keys = set(master_tx_df["row_key"])
            sel = {k for k in st.session_state.get("act_sel", set()) if k in valid_keys}
            st.session_state["act_sel"] = sel
            sel_df = master_tx_df[master_tx_df["row_key"].isin(sel)]
            n_sel = len(sel_df)

            jump_key = st.session_state.get("jump_to_tx_key")
            if jump_key and total_rows > 0:
                j_match = disp_tx[disp_tx["row_key"] == jump_key]
                if not j_match.empty:
                    jr = j_match.iloc[0]
                    st.markdown(
                        f'<div class="act-jump-banner"><b>{esc(jr["description"])}</b> • {fmt_short_date(jr["date"])} • '
                        f'<b>₪{jr["amount"]:,.2f}</b> ({esc(jr["category"])})</div>',
                        unsafe_allow_html=True,
                    )
                    jc1, jc2 = st.columns([2.2, 1.0])
                    with jc1:
                        if st.button("Edit This Transaction", key="act_edit_jumped_btn", type="primary", **FULL):
                            st.session_state["pending_edit_tx_df"] = j_match.copy()
                            _rerun_app()
                    with jc2:
                        if st.button("Dismiss", key="act_dismiss_jumped_btn", **FULL):
                            st.session_state["jump_to_tx_key"] = None
                            st.rerun()

            sb_c1, sb_c2, sb_c3 = st.columns([1.0, 1.0, 1.0])
            with sb_c1:
                csv_cols = ["date", "type", "description", "category", "amount", "payment_method", "trip_name", "is_savings", "savings_account"]
                csv_df = disp_tx[[c for c in csv_cols if c in disp_tx.columns]]
                st.download_button(
                    "CSV", data=csv_df.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"fintrack_activity_{datetime.date.today():%Y%m%d}.csv", mime="text/csv",
                    key="act_csv_btn", **FULL,
                )

            ps_opts = ["30", "60", "120"]
            cur_ps = str(st.session_state.get("act_page_size", "30"))
            if cur_ps not in ps_opts:
                cur_ps = "30"
                st.session_state["act_page_size"] = cur_ps
            page_size = int(cur_ps)
            tot_pages = max(1, (total_rows + page_size - 1) // page_size)
            if jump_key and st.session_state.get("jump_to_activity") and total_rows > 0:
                match_idx = disp_tx.index[disp_tx["row_key"] == jump_key].tolist()
                if match_idx:
                    st.session_state["activity_page"] = match_idx[0] // page_size + 1
            if st.session_state["activity_page"] > tot_pages or st.session_state["activity_page"] < 1:
                st.session_state["activity_page"] = 1
            cur_p = st.session_state["activity_page"]
            start_i = (cur_p - 1) * page_size
            page_df = disp_tx.iloc[start_i:min(start_i + page_size, total_rows)].reset_index(drop=True)

            with sb_c2:
                page_keys = set(page_df["row_key"])
                all_on_page = bool(page_keys) and page_keys.issubset(sel)
                if st.button("☐ None" if all_on_page else "☑ Page", key="act_sel_page_btn", **FULL):
                    st.session_state["act_sel"] = (sel - page_keys) if all_on_page else (sel | page_keys)
                    st.rerun()
            with sb_c3:
                if st.button("Clear", key="act_clear_sel_btn", disabled=(n_sel == 0), **FULL):
                    st.session_state["act_sel"] = set()
                    st.rerun()
            if n_sel:
                st.markdown(f'<div class="act-selbar"><span>{n_sel} selected</span><span>₪{sel_df["amount"].sum():,.2f}</span></div>', unsafe_allow_html=True)

            ps_lbl, ps_c1, ps_c2, ps_c3 = st.columns([1.6, 0.9, 0.9, 0.9], vertical_alignment="center")
            with ps_lbl:
                st.markdown(f'<div class="pg-size-marker" style="font-size:0.74rem;font-weight:600;color:var(--text-sub);">{total_rows} tx · per page:</div>', unsafe_allow_html=True)
            for pcol, p_opt in zip((ps_c1, ps_c2, ps_c3), ps_opts):
                with pcol:
                    st.button(p_opt, key=f"act_ps_btn_{p_opt}", type="primary" if cur_ps == p_opt else "secondary",
                              on_click=_set_page_size, args=(p_opt,), **FULL)

            def _pagination(pos_tag):
                if tot_pages <= 1:
                    return
                p_prev, p_mid, p_next = st.columns([1.0, 1.7, 1.0], vertical_alignment="center")
                with p_prev:
                    st.button("▶" if is_he() else "◀", key=f"pg_prev_{pos_tag}", disabled=(cur_p <= 1), on_click=_set_page, args=(cur_p - 1,), **FULL)
                with p_mid:
                    wkey = f"pg_sel_{pos_tag}_{cur_p}_{tot_pages}"
                    mobile_selectbox(
                        "Page", options=list(range(1, tot_pages + 1)), index=cur_p - 1,
                        format_func=lambda p: f"Page {p} / {tot_pages}", label_visibility="collapsed",
                        key=wkey, on_change=_on_page_select, args=(wkey,),
                    )
                with p_next:
                    st.button("◀" if is_he() else "▶", key=f"pg_next_{pos_tag}", disabled=(cur_p >= tot_pages), on_click=_set_page, args=(cur_p + 1,), **FULL)

            _pagination("top")

            # Column header row: edit (above the checkboxes), then sort by date, name and amount
            def _set_sort(col):
                if st.session_state.get("act_sort_col", "date") == col:
                    st.session_state["act_sort_asc"] = not bool(st.session_state.get("act_sort_asc", False))
                else:
                    st.session_state["act_sort_col"] = col
                    st.session_state["act_sort_asc"] = col == "name"
                st.session_state["activity_page"] = 1

            def _sort_lbl(col, text):
                if sort_col != col:
                    return text
                return f"{text} {'↑' if sort_asc else '↓'}"

            h_edit, h_date, h_name, h_amt = st.columns([0.55, 0.72, 2.33, 1.1], vertical_alignment="center")
            with h_edit:
                marker("act-sort-hdr")
                if st.button("✏️", key="act_edit_sel_btn", disabled=(n_sel == 0), help="Edit selected transactions"):
                    st.session_state["pending_edit_tx_df"] = sel_df.copy()
                    _rerun_app()
            with h_date:
                st.button(_sort_lbl("date", "Date"), key="act_sort_date", on_click=_set_sort, args=("date",), **FULL)
            with h_name:
                st.button(_sort_lbl("name", "Name"), key="act_sort_name", on_click=_set_sort, args=("name",), **FULL)
            with h_amt:
                st.button(_sort_lbl("amount", "Amount"), key="act_sort_amount", on_click=_set_sort, args=("amount",), **FULL)

            if page_df.empty:
                st.info("No transactions match these filters.")
            for _, r in page_df.iterrows():
                rk = r["row_key"]
                is_income = r["type"] == "Income"
                is_sav = r["type"] == "Savings" or int(r.get("is_savings", 0) or 0) == 1
                if is_income:
                    icon = "💎" if is_sav else get_cat_icon_color(str(r["category"]))[0]
                    amt_txt, amt_cls = f"+₪{r['amount']:,.0f}", "inc"
                elif is_sav:
                    icon, amt_txt, amt_cls = "🔵", f"⇄₪{r['amount']:,.0f}", "sav"
                else:
                    icon = get_cat_icon_color(str(r["category"]))[0]
                    amt_txt, amt_cls = f"-₪{r['amount']:,.0f}", "exp"
                meta_parts = [fmt_short_date(r["date"]), short_cat(r["category"])]
                if str(r.get("payment_method", "")).strip():
                    meta_parts.append(str(r["payment_method"]))
                if r["trip_name"].strip():
                    meta_parts.append(f"Trip: {r['trip_name']}")
                cls = "ft-card tx-card" + (" sel" if rk in sel else "") + (" tx-highlight" if rk == jump_key else "")
                card_html = (
                    f'<div class="{cls}" id="tx-row-{_safe_dom_key(rk)}">'
                    f'<div class="tx-check">{"✓" if rk in sel else ""}</div>'
                    f'<div class="tx-icon">{icon}</div>'
                    f'<div class="tx-main"><div class="tx-desc">{esc(r["description"])}</div>'
                    f'<div class="tx-meta">{esc(" · ".join(meta_parts))}</div></div>'
                    f'<div class="tx-amt {amt_cls}">{amt_txt}</div></div>'
                )
                with st.container():
                    marker("tap-card")
                    st.markdown(card_html, unsafe_allow_html=True)
                    st.button(" ", key=f"txc_{rk}", on_click=_toggle_tx_sel, args=(rk,), **FULL)
            _pagination("bot")

        _render_activity_fragment()
    else:
        st.info("No transactions found for this period.")


# ----------------- WEALTH -----------------
elif active_tab == "Wealth":
    st.markdown("##### Wealth & Savings Portfolio")
    sav_cols = ["id", "date", "date_dt", "ym", "amount", "savings_type", "savings_account"]
    sav_parts = []
    if not expenses_df.empty:
        sav_parts.append(expenses_df[expenses_df["is_savings"] == 1][sav_cols])
    if not incomes_df.empty:
        sav_parts.append(incomes_df[incomes_df["is_savings"] == 1][sav_cols])
    sav_parts = [p for p in sav_parts if not p.empty]
    all_savings_df = pd.concat(sav_parts, ignore_index=True).sort_values(by="date_dt").reset_index(drop=True) if sav_parts else pd.DataFrame()

    if not all_savings_df.empty:
        tot_wealth = float(all_savings_df["amount"].sum())
        all_savings_df["account_label"] = all_savings_df.apply(resolve_savings_account_label, axis=1)
        palette = ["#3b82f6", "#10b981", "#f59e0b", "#8b5cf6", "#ec4899", "#06b6d4", "#ef4444", "#14b8a6", "#f97316"]
        acct_order = all_savings_df.groupby("account_label")["amount"].sum().sort_values(ascending=False).index.tolist()
        acct_color = {n: palette[i % len(palette)] for i, n in enumerate(acct_order)}
        sav_yms = sorted(all_savings_df["ym"].dropna().unique().tolist())
        if sav_yms:
            spine = [str(p) for p in pd.period_range(pd.Period(sav_yms[0], freq="M"), pd.Period(sav_yms[-1], freq="M"), freq="M")]
            labels = [fmt_short_ym(y) for y in spine]
            monthly = all_savings_df.groupby("ym")["amount"].sum().reindex(spine, fill_value=0.0)
            cumulative = monthly.cumsum()
            piv = all_savings_df.pivot_table(index="ym", columns="account_label", values="amount", aggfunc="sum", fill_value=0.0).reindex(spine, fill_value=0.0)
            fig_w = go.Figure()
            for acct in acct_order:
                fig_w.add_trace(go.Bar(
                    x=labels, y=piv[acct].tolist() if acct in piv.columns else [0.0] * len(spine), name=acct,
                    marker_color=acct_color[acct], marker_cornerradius=4,
                    hovertemplate=f"<b>%{{x}}</b><br>{esc(acct)}: ₪%{{y:,.0f}}<extra></extra>",
                ))
            fig_w.add_trace(go.Scatter(
                x=labels, y=cumulative.tolist(), name="Total Saved", mode="lines+markers", fill="tozeroy",
                line=dict(color=THEME["accent_line"], width=2.8, shape="spline"), marker=dict(size=5, color=THEME["accent_line"]),
                fillcolor="rgba(59, 130, 246, 0.12)", hovertemplate="<b>%{x}</b><br>Total Portfolio: ₪%{y:,.0f}<extra></extra>",
            ))
            fig_w.update_layout(barmode="stack")
            _x_axis_categories(fig_w, labels)
            fig_w.update_yaxes(range=[0, max(float(cumulative.max()), float(monthly.max()), 100.0) * 1.18])
            render_mobile_chart(fig_w, height=265, show_legend=True, key="wealth_chart")

        st.markdown("##### Allocation by Savings Account")
        s_accts = (
            all_savings_df.groupby("account_label").agg(Total=("amount", "sum"), Count=("id", "count"))
            .reset_index().sort_values(by="Total", ascending=False)
        )
        for _, srow in s_accts.iterrows():
            acct_lbl = str(srow["account_label"])
            col = acct_color.get(acct_lbl, "#3b82f6")
            pct = srow["Total"] / max(tot_wealth, 1.0) * 100.0
            st.markdown(
                f'<div class="ft-card row-card" style="{_bl()}:4px solid {col};">'
                f'<div class="row-head"><span><span style="color:{col};">●</span> {esc(acct_lbl)} <span class="ft-sub">({int(srow["Count"])})</span></span>'
                f'<span>₪{srow["Total"]:,.0f} <span class="ft-sub">{pct:.1f}%</span></span></div>'
                f'<div class="ft-bar-bg"><div class="ft-bar" style="width:{min(100.0, pct):.1f}%;background:{col};"></div></div></div>',
                unsafe_allow_html=True,
            )
    else:
        st.info("No transfers routed to Savings yet. Select transfers in **Activity**, tap the pencil button, and check **Route to Savings Account**.")


# ----------------- TRIPS -----------------
elif active_tab == "Trips":
    trips_meta_df = db["Trips"].copy()

    def _trip_cards():
        key = (tuple(defined_trips), repr(trips_meta_df.values.tolist()) if not trips_meta_df.empty else "")
        return _memo("trip_cards", key, _trip_cards_now)

    def _trip_cards_now():
        cards = []
        for t_name in defined_trips:
            t_tx = expenses_df[expenses_df["trip_name"] == t_name] if not expenses_df.empty else pd.DataFrame()
            if not t_tx.empty:
                d_min, d_max = str(t_tx["date"].min()), str(t_tx["date"].max())
            else:
                meta_m = trips_meta_df[trips_meta_df["name"].astype(str) == t_name]
                d_min = str(meta_m.iloc[0]["start_date"]) if not meta_m.empty else ""
                d_max = str(meta_m.iloc[0]["end_date"]) if not meta_m.empty else ""
            cards.append({
                "name": t_name,
                "date_lbl": f"{fmt_short_date(d_min)} → {fmt_short_date(d_max)}" if (d_min and d_max) else "No dates",
                "sort_date": d_max or d_min or "0000-00-00",
                "count": len(t_tx),
                "cost": float(t_tx["amount"].sum()) if not t_tx.empty else 0.0,
            })
        cards.sort(key=lambda x: x["sort_date"], reverse=True)
        return cards

    def _open_trip(name):
        st.session_state["selected_trip_view"] = name
        st.session_state["open_trip_category"] = None

    sel_trip_view = st.session_state.get("selected_trip_view")
    if sel_trip_view and sel_trip_view not in defined_trips:
        st.session_state["selected_trip_view"] = None
        sel_trip_view = None

    if sel_trip_view:
        @_st_fragment
        def _trip_detail_fragment():
            _fragment_guard()
            sel_trip_view = st.session_state.get("selected_trip_view")
            if not sel_trip_view:
                _rerun_app()
            trip_tx = expenses_df[expenses_df["trip_name"] == sel_trip_view].sort_values(by="date_dt").copy() if not expenses_df.empty else pd.DataFrame()
            meta_row = trips_meta_df[trips_meta_df["name"].astype(str) == sel_trip_view]
            trip_meta = meta_row.iloc[0].to_dict() if not meta_row.empty else {}

            b1, b2, b3, b4 = st.columns([1.3, 2.4, 0.7, 0.7], vertical_alignment="center")
            with b1:
                if st.button("← Trips", key="trip_back_btn", **FULL):
                    st.session_state["selected_trip_view"] = None
                    st.session_state["open_trip_category"] = None
                    st.rerun()
            with b2:
                st.markdown(f"<div style='font-size:1.0rem;font-weight:700;text-align:center;'>{esc(sel_trip_view)}</div>", unsafe_allow_html=True)
            with b3:
                if st.button("✏️", key="trip_edit_btn", help="Rename / edit dates", **FULL):
                    tx_dates = (trip_tx["date_dt"].min().date(), trip_tx["date_dt"].max().date()) if not trip_tx.empty else None
                    open_edit_trip_popup(sel_trip_view, trip_meta, tx_dates)
            with b4:
                if st.button("🗑️", key="trip_delete_req_btn", help="Delete trip", **FULL):
                    open_delete_trip_confirm_popup(sel_trip_view, len(trip_tx))

            with st.container():
                if len(_trip_cards()) > 1:
                    st.markdown('<div class="ft-marker ft-swipe-zone" data-prev="trip_prev_btn" data-next="trip_next_btn"></div>',
                                unsafe_allow_html=True)
                _order = [c["name"] for c in _trip_cards()]
                if len(_order) > 1 and sel_trip_view in _order:
                    _ti = _order.index(sel_trip_view)
                    _prev_t, _next_t = _order[(_ti - 1) % len(_order)], _order[(_ti + 1) % len(_order)]
                    tn1, tn2, tn3 = st.columns([0.55, 3, 0.55], vertical_alignment="center")
                    with tn1:
                        st.button("›" if is_he() else "‹", key="trip_prev_btn", on_click=_open_trip, args=(_prev_t,), help=L("Previous: {name}", name=_prev_t), **FULL)
                    with tn2:
                        st.markdown(f'<div class="pm-nav"><span>Trip {_ti + 1} of {len(_order)} · swipe left or right</span></div>',
                                    unsafe_allow_html=True)
                    with tn3:
                        st.button("‹" if is_he() else "›", key="trip_next_btn", on_click=_open_trip, args=(_next_t,), help=L("Next: {name}", name=_next_t), **FULL)

                    def _trip_peek(name):
                        j = _order.index(name)
                        nav = f'<div class="pm-nav ft-peek-nav"><span>Trip {j + 1} of {len(_order)} · swipe left or right</span></div>'
                        return nav + (_trip_hero_html(name) or f'<div class="ft-card" data-ftid="{esc(name)}"><b>{esc(name)}</b></div>')
                    _swipe_peeks(_trip_peek(_prev_t), _trip_peek(_next_t), _prev_t, _next_t)

                if not trip_tx.empty:
                    t_sum = float(trip_tx["amount"].sum())
                    min_dt, max_dt = trip_tx["date_dt"].min(), trip_tx["date_dt"].max()
                    span_days = max(1, int((max_dt - min_dt).days) + 1) if (pd.notna(min_dt) and pd.notna(max_dt)) else 1
                    st.markdown(_trip_hero_html(sel_trip_view), unsafe_allow_html=True)
                    if trip_meta.get("notes"):
                        st.caption(f"{trip_meta['notes']}")

                    st.markdown("##### Daily Expenditure")
                    daily_spend = trip_tx.groupby("date")["amount"].sum().reset_index().rename(columns={"amount": "Spent"})
                    if span_days <= 45:
                        full_days = pd.DataFrame({"date": [d.strftime("%Y-%m-%d") for d in pd.date_range(min_dt, max_dt, freq="D")]})
                        daily_df = pd.merge(full_days, daily_spend, on="date", how="left").fillna(0.0)
                    else:
                        daily_df = daily_spend.sort_values(by="date").reset_index(drop=True)
                    daily_df["label"] = daily_df["date"].apply(fmt_short_date)
                    fig_daily = go.Figure(go.Bar(
                        x=daily_df["label"], y=daily_df["Spent"], marker_color="#ef4444", marker_cornerradius=5,
                        text=[fmt_compact(v) if v > 0 else "" for v in daily_df["Spent"]], textposition="outside", textfont=dict(size=9),
                        hovertemplate="<b>%{x}</b><br>Spent: ₪%{y:,.0f}<extra></extra>",
                    ))
                    _x_axis_categories(fig_daily, daily_df["label"], n_for_angle=len(daily_df) + 1 if len(daily_df) > 6 else 0)
                    fig_daily.update_yaxes(range=[0, max(float(daily_df["Spent"].max()), 100.0) * 1.25])
                    render_mobile_chart(fig_daily, height=235, key="trip_daily")

                    st.markdown("##### Spending by Category")
                    st.caption("Tap a category to expand, then tap any transaction to jump to it in Activity.")
                    t_cat_df = (
                        trip_tx.groupby("category").agg(Total=("amount", "sum"), Count=("id", "count"))
                        .reset_index().sort_values(by="Total", ascending=False)
                    )
                    t_cat_df["Pct"] = t_cat_df["Total"] / max(t_sum, 1.0) * 100.0
                    fig_t = go.Figure(data=[go.Pie(
                        labels=t_cat_df["category"], values=t_cat_df["Total"], hole=0.68,
                        marker=dict(colors=[get_cat_icon_color(c)[1] for c in t_cat_df["category"]], line=dict(color=THEME["bg_card"], width=2)),
                        textinfo="none", hovertemplate="<b>%{label}</b><br>₪%{value:,.0f} (%{percent})<extra></extra>",
                    )])
                    fig_t.update_layout(annotations=[dict(
                        text=f"<b>{fmt_compact(t_sum)}</b><br><span style='font-size:11px;color:{THEME['text_sub']}'>Trip Spend</span>",
                        x=0.5, y=0.5, font_size=16, showarrow=False,
                    )])
                    render_mobile_chart(fig_t, height=205, key="trip_donut")

                    st.markdown(_cat_list_html(t_cat_df, trip_tx), unsafe_allow_html=True)
                else:
                    st.info(f"No transactions assigned to **{sel_trip_view}** yet. Select transactions in **Activity** and assign them to this trip.")
        _trip_detail_fragment()

    else:
        st.markdown("##### Trips & Travel")
        with st.expander("Create Trip or Auto-Tag by Dates", expanded=(len(defined_trips) == 0)):
            new_trip_name = st.text_input("Trip Name (e.g., US Road Trip, Poland):", key="t_name_v3")
            tc1, tc2 = st.columns(2)
            min_date_val = expenses_df["date_dt"].min().date() if not expenses_df.empty else datetime.date(2025, 1, 1)
            max_date_val = expenses_df["date_dt"].max().date() if not expenses_df.empty else datetime.date.today()
            t_start = tc1.date_input("Start", value=min_date_val, format="DD/MM/YYYY", key="t_s_v3")
            t_end = tc2.date_input("End", value=max_date_val, format="DD/MM/YYYY", key="t_e_v3")
            t_auto = st.checkbox("Auto-assign all expenses in this date window", value=True, key="t_auto_v3")
            if st.button("Save Trip", type="primary", key="t_save_v3", **FULL):
                if new_trip_name.strip():
                    t_clean = new_trip_name.strip()
                    s_str, e_str = t_start.strftime("%Y-%m-%d"), t_end.strftime("%Y-%m-%d")
                    now_iso = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    u_curr = load_updates_db()
                    tr_df = u_curr["Trips"][u_curr["Trips"]["name"].astype(str) != t_clean]
                    u_curr["Trips"] = pd.concat([tr_df, pd.DataFrame([{
                        "id": next_id(tr_df), "name": t_clean, "start_date": s_str, "end_date": e_str, "notes": "",
                    }])], ignore_index=True)
                    if t_auto and not expenses_df.empty:
                        e_df = load_db(apply_updates=True)["Expenses"]
                        mask = (e_df["date"].astype(str) >= s_str) & (e_df["date"].astype(str) <= e_str) & (
                            pd.to_numeric(e_df["is_savings"], errors="coerce").fillna(0) == 0
                        )
                        u_curr = upsert_transaction_updates(u_curr, [exp_update_row(r, now_iso, trip_name=t_clean) for _, r in e_df[mask].iterrows()])
                    write_updates_db(u_curr, commit_msg=f"Create trip {t_clean}")
                    st.rerun()

        if defined_trips:
            cards = _trip_cards()
            for i_row, t_info in enumerate(cards):
                with st.container():
                    marker("tap-card")
                    st.markdown(
                        f'<div class="ft-card trip-card"><div class="trip-card-left">{esc(t_info["name"])}</div>'
                        f'<div class="trip-card-right"><div class="trip-card-dates">{t_info["date_lbl"]}</div>'
                        f'<div class="trip-card-money">₪{t_info["cost"]:,.0f} <span class="trip-card-tx">• {t_info["count"]} tx</span></div></div></div>',
                        unsafe_allow_html=True,
                    )
                    st.button(" ", key=f"open_trip_card_{i_row}", on_click=_open_trip, args=(t_info["name"],), **FULL)
        else:
            st.info("No trips defined yet. Use **Create Trip** above or assign transactions to a trip in **Activity**.")


# ----------------- ANALYTICS (all accounts) -----------------
elif active_tab == "Analytics":
    st.markdown("##### Cash Flow & Category Analytics")

    @_st_fragment
    def _render_analytics_fragment():
        if full_ym_list:
            cur = st.session_state.get("an_ym_range")
            if not cur or len(cur) != 2 or cur[0] not in full_ym_list or cur[1] not in full_ym_list:
                st.session_state["an_ym_range"] = (full_ym_list[0], full_ym_list[-1])
            an_s, an_e = st.session_state["an_ym_range"]
            an_target = {ym for ym in full_ym_list if an_s <= ym <= an_e}
        else:
            an_target = set()

        pure_exp_all = expenses_df[expenses_df["is_savings"] == 0].copy() if not expenses_df.empty else pd.DataFrame(columns=["ym", "amount", "category", "trip_name"])
        exp_cats_avail = sorted(pure_exp_all["category"].dropna().astype(str).unique().tolist()) if not pure_exp_all.empty else []
        show_exp = bool(st.session_state.get("an_show_expenses", True))
        raw_sel_cats = st.session_state.get("an_selected_cats")
        cur_sel_cats = None if raw_sel_cats is None else [c for c in raw_sel_cats if c in exp_cats_avail]
        if raw_sel_cats is not None:
            st.session_state["an_selected_cats"] = cur_sel_cats
        active_exp_cats = exp_cats_avail if cur_sel_cats is None else cur_sel_cats
        an_exp = pure_exp_all[pure_exp_all["category"].isin(active_exp_cats)] if (show_exp and active_exp_cats and not pure_exp_all.empty) else pure_exp_all.iloc[0:0]

        inc_all = incomes_df if not incomes_df.empty else pd.DataFrame(columns=["ym", "amount", "category"])
        inc_cats_avail = sorted(inc_all["category"].dropna().astype(str).unique().tolist()) if not inc_all.empty else []
        show_inc = bool(st.session_state.get("an_show_income", True))
        raw_sel_inc = st.session_state.get("an_selected_inc_cats")
        cur_sel_inc = None if raw_sel_inc is None else [c for c in raw_sel_inc if c in inc_cats_avail]
        if raw_sel_inc is not None:
            st.session_state["an_selected_inc_cats"] = cur_sel_inc
        active_inc_cats = inc_cats_avail if cur_sel_inc is None else cur_sel_inc
        an_inc = inc_all[inc_all["category"].isin(active_inc_cats)] if (show_inc and active_inc_cats and not inc_all.empty) else inc_all.iloc[0:0]

        sav_parts = []
        if not expenses_df.empty:
            sav_parts.append(expenses_df[expenses_df["is_savings"] == 1][["ym", "amount", "savings_account", "savings_type"]])
        if not incomes_df.empty:
            sav_parts.append(incomes_df[incomes_df["is_savings"] == 1][["ym", "amount", "savings_account", "savings_type"]])
        sav_parts = [p for p in sav_parts if not p.empty]
        all_sav = pd.concat(sav_parts, ignore_index=True) if sav_parts else pd.DataFrame(columns=["ym", "amount", "savings_account", "savings_type"])
        if not all_sav.empty:
            all_sav["account_label"] = all_sav.apply(resolve_savings_account_label, axis=1)
            sav_accts_avail = sorted(all_sav["account_label"].unique().tolist())
        else:
            all_sav["account_label"] = []
            sav_accts_avail = []
        show_sav = bool(st.session_state.get("an_show_savings", False))
        raw_sel_sav = st.session_state.get("an_selected_sav_accts")
        cur_sel_sav = None if raw_sel_sav is None else [a for a in raw_sel_sav if a in sav_accts_avail]
        if raw_sel_sav is not None:
            st.session_state["an_selected_sav_accts"] = cur_sel_sav
        active_sav = sav_accts_avail if cur_sel_sav is None else cur_sel_sav
        an_sav = all_sav[all_sav["account_label"].isin(active_sav)] if (show_sav and active_sav and not all_sav.empty) else all_sav.iloc[0:0]

        ignore_trips = bool(st.session_state.get("an_ignore_trips", False))
        if ignore_trips and not an_exp.empty:
            an_exp = an_exp[an_exp["trip_name"].astype(str).str.strip().isin(["", "nan", "None"])]

        proj_active = bool(st.session_state.get("an_proj_enabled", False) or st.session_state.get("an_proj_opts_open", False))
        proj_months = int(st.session_state.get("an_proj_months", 6))
        proj_conf = int(st.session_state.get("an_proj_conf", 1)) if int(st.session_state.get("an_proj_conf", 1)) in CONF_OPTIONS else 1
        proj_op = float(st.session_state.get("an_proj_opt_pess", 0))
        proj_msav = max(0.0, float(st.session_state.get("an_proj_monthly_savings", 0.0)))

        an_df = pd.DataFrame({"ym": full_ym_list})
        for df_part, name in ((an_exp, "Expenses"), (an_inc, "Income"), (an_sav, "Savings")):
            m = df_part.groupby("ym")["amount"].sum().reset_index().rename(columns={"amount": name}) if not df_part.empty else pd.DataFrame(columns=["ym", name])
            an_df = pd.merge(an_df, m, on="ym", how="left")
        an_df = an_df.fillna(0.0)
        if an_df.empty:
            st.info("No data available for analytics.")
            return
        an_df["label"] = an_df["ym"].map(fmt_short_ym)
        an_df["is_selected"] = an_df["ym"].isin(an_target)
        sel_rows = an_df[an_df["is_selected"]].reset_index(drop=True)
        hist_exp, hist_inc = sel_rows["Expenses"].tolist(), sel_rows["Income"].tolist()
        sel_labels = sel_rows["label"].tolist()
        last_sel_ym = sel_rows["ym"].iloc[-1] if not sel_rows.empty else full_ym_list[-1]
        show_exp_bars = show_exp and len(active_exp_cats) > 0
        show_inc_line = show_inc and len(active_inc_cats) > 0
        show_sav_bars = show_sav and len(active_sav) > 0

        trend = compute_cashflow_projection(hist_exp, hist_inc, last_sel_ym, n_months=0)
        proj = compute_cashflow_projection(
            hist_exp if show_exp_bars else [], hist_inc if show_inc_line else [], last_sel_ym,
            n_months=proj_months if proj_active else 0, conf_z=proj_conf, opt_pess=proj_op, monthly_savings=proj_msav,
        )
        fut_labels = [f"{fmt_short_ym(ym)}*" for ym in proj["future_yms"]] if proj_active else []

        def build_an_fig(rows, gray_unselected):
            sel = rows["is_selected"] if gray_unselected else pd.Series(True, index=rows.index)
            fig = go.Figure()
            max_vals = [100.0]
            if show_exp_bars:
                max_vals.append(float(rows["Expenses"].max()))
                fig.add_trace(go.Bar(
                    x=rows["label"], y=rows["Expenses"], name="Spent",
                    marker_color=["#ef4444" if s else THEME["gray_bar"] for s in sel], marker_cornerradius=5,
                    text=[fmt_compact(v) if (v > 0 and s and len(rows) <= 14) else "" for v, s in zip(rows["Expenses"], sel)],
                    textposition="outside", textfont=dict(size=9), hovertemplate="<b>%{x}</b><br>Spent: ₪%{y:,.0f}<extra></extra>",
                ))
                if sel_labels:
                    fig.add_trace(go.Scatter(
                        x=sel_labels, y=trend["hist_exp_trend"], name="Exp Trend", mode="lines",
                        line=dict(color="#f97316", width=2.4, dash="dash"), hovertemplate="<b>%{x}</b><br>Exp Trend: ₪%{y:,.0f}<extra></extra>",
                    ))
            if show_sav_bars:
                max_vals.append(float(rows["Savings"].max()))
                fig.add_trace(go.Bar(
                    x=rows["label"], y=rows["Savings"], name="Saved",
                    marker_color=["#3b82f6" if s else THEME["gray_soft"] for s in sel], marker_cornerradius=5,
                    hovertemplate="<b>%{x}</b><br>Saved: ₪%{y:,.0f}<extra></extra>",
                ))
            if show_inc_line:
                max_vals.append(float(rows["Income"].max()))
                if gray_unselected:
                    fig.add_trace(go.Scatter(
                        x=rows["label"], y=rows["Income"], mode="lines+markers", showlegend=False, hoverinfo="skip",
                        line=dict(color=THEME["gray_line"], width=1.6, dash="dot", shape="spline"), marker=dict(size=4, color=THEME["gray_line"]),
                    ))
                fig.add_trace(go.Scatter(
                    x=rows["label"], y=[v if s else None for v, s in zip(rows["Income"], sel)], name="Income", mode="lines+markers",
                    line=dict(color="#10b981", width=2.4, dash="dot", shape="spline"), marker=dict(size=6, color="#10b981"),
                    hovertemplate="<b>%{x}</b><br>Income: ₪%{y:,.0f}<extra></extra>",
                ))
                if sel_labels:
                    fig.add_trace(go.Scatter(
                        x=sel_labels, y=trend["hist_inc_trend"], name="Inc Trend", mode="lines",
                        line=dict(color="#059669", width=2.2, dash="dash"), hovertemplate="<b>%{x}</b><br>Inc Trend: ₪%{y:,.0f}<extra></extra>",
                    ))
            if fut_labels:
                if show_exp_bars:
                    max_vals.extend(proj["exp_high"])
                    fig.add_trace(go.Bar(
                        x=fut_labels, y=proj["exp_proj"], name="Proj. Exp", marker_color="rgba(239, 68, 68, 0.42)",
                        marker_line=dict(color="#ef4444", width=1.2), marker_cornerradius=5,
                        error_y=dict(type="data", array=proj["exp_err"], visible=True, color="#b91c1c", thickness=1.5, width=5),
                        customdata=proj["exp_err"],
                        hovertemplate="<b>%{x}</b><br>Proj. Spent: ₪%{y:,.0f} ± ₪%{customdata:,.0f}<extra></extra>",
                    ))
                if show_sav_bars and proj_msav > 0:
                    max_vals.extend(proj["sav_proj"])
                    fig.add_trace(go.Bar(
                        x=fut_labels, y=proj["sav_proj"], name="Proj. Sav", marker_color="rgba(59, 130, 246, 0.42)",
                        marker_line=dict(color="#3b82f6", width=1.2), marker_cornerradius=5,
                        hovertemplate="<b>%{x}</b><br>Proj. Savings: ₪%{y:,.0f}<extra></extra>",
                    ))
                if show_inc_line:
                    max_vals.extend(v + e for v, e in zip(proj["inc_proj"], proj["inc_err"]))
                    fig.add_trace(go.Scatter(
                        x=fut_labels, y=proj["inc_proj"], name="Proj. Inc", mode="lines+markers",
                        line=dict(color="#10b981", width=2.4), marker=dict(size=5, color="#10b981"),
                        error_y=dict(type="data", array=proj["inc_err"], visible=True, color="#047857", thickness=1.5, width=5),
                        customdata=proj["inc_err"],
                        hovertemplate="<b>%{x}</b><br>Proj. Income: ₪%{y:,.0f} ± ₪%{customdata:,.0f}<extra></extra>",
                    ))
            all_labels = list(rows["label"]) + fut_labels
            _x_axis_categories(fig, all_labels)
            fig.update_yaxes(range=[0, max(max_vals) * 1.24])
            return fig

        has_unsel = not bool(an_df["is_selected"].all())
        with st.container():
            with st.container():
                marker("range-chart-marker", "grp-an", "an-sticky-chart-marker")
                render_mobile_chart(build_an_fig(sel_rows, False), height=255, show_legend=True, key="an_chart_zoom")
                if has_unsel:
                    render_mobile_chart(build_an_fig(an_df, True), height=255, show_legend=True, key="an_chart_full")

        with st.container():
            marker("an-below-chart-wrap")
            if len(full_ym_list) >= 2:
                with st.container():
                    marker("range-slider-marker", "grp-an")
                    cur_val = tuple(st.session_state["an_ym_range"])
                    new_rng = st.select_slider(
                        "Analytics Month Range", options=full_ym_list, value=cur_val,
                        format_func=fmt_short_ym, label_visibility="collapsed", key=f"an_slider_{cur_val[0]}_{cur_val[1]}",
                    )
                if tuple(new_rng) != cur_val:
                    st.session_state["an_ym_range"] = tuple(new_rng)
                    st.rerun()
                st.markdown(
                    '<div class="range-hint">Hold the slider to see the full timeline' + (" • * = projected" if fut_labels else "") + "</div>",
                    unsafe_allow_html=True,
                )

            st.checkbox("Show Expenses", value=show_exp, key="_w_an_show_expenses",
                        on_change=_sync_widget_to_state, args=("an_show_expenses", "_w_an_show_expenses"))
            if st.session_state.get("an_show_expenses", True) and exp_cats_avail:
                with st.container():
                    marker("an-cat-grid-wrap")
                    per_row = 5
                    for i_r in range(0, len(exp_cats_avail), per_row):
                        b_cols = st.columns(per_row)
                        for j_c, cid in enumerate(exp_cats_avail[i_r:i_r + per_row]):
                            with b_cols[j_c]:
                                if st.button(get_cat_icon_color(cid)[0], key=f"an_cat_icon_{i_r}_{j_c}",
                                             type="primary" if (cur_sel_cats is None or cid in cur_sel_cats) else "secondary",
                                             help=cid, **FULL):
                                    cur_active = list(exp_cats_avail) if cur_sel_cats is None else list(cur_sel_cats)
                                    cur_active.remove(cid) if cid in cur_active else cur_active.append(cid)
                                    st.session_state["an_selected_cats"] = None if set(cur_active) == set(exp_cats_avail) else cur_active
                                    st.rerun()

            st.checkbox("Show Income", value=show_inc, key="_w_an_show_income",
                        on_change=_sync_widget_to_state, args=("an_show_income", "_w_an_show_income"))
            if st.session_state.get("an_show_income", True) and inc_cats_avail:
                with st.container():
                    marker("an-pill-grid-wrap")
                    per_row = min(3, max(1, len(inc_cats_avail)))
                    for i_r in range(0, len(inc_cats_avail), per_row):
                        b_cols = st.columns(per_row)
                        for j_c, icat in enumerate(inc_cats_avail[i_r:i_r + per_row]):
                            with b_cols[j_c]:
                                short_ic = icat.replace(" & Reimbursements", "").replace(" Income", "")
                                if st.button(short_ic, key=f"an_inc_cat_{i_r}_{j_c}",
                                             type="primary" if (cur_sel_inc is None or icat in cur_sel_inc) else "secondary",
                                             help=icat, **FULL):
                                    cur_i = list(inc_cats_avail) if cur_sel_inc is None else list(cur_sel_inc)
                                    cur_i.remove(icat) if icat in cur_i else cur_i.append(icat)
                                    st.session_state["an_selected_inc_cats"] = None if set(cur_i) == set(inc_cats_avail) else cur_i
                                    st.rerun()

            st.checkbox("Show Savings", value=show_sav, key="_w_an_show_savings",
                        on_change=_sync_widget_to_state, args=("an_show_savings", "_w_an_show_savings"))
            if st.session_state.get("an_show_savings", False):
                if sav_accts_avail:
                    with st.container():
                        marker("an-pill-grid-wrap")
                        per_row = min(2, max(1, len(sav_accts_avail)))
                        for i_r in range(0, len(sav_accts_avail), per_row):
                            b_cols = st.columns(per_row)
                            for j_c, sacct in enumerate(sav_accts_avail[i_r:i_r + per_row]):
                                with b_cols[j_c]:
                                    if st.button(f"{sacct}", key=f"an_sav_acct_{i_r}_{j_c}",
                                                 type="primary" if (cur_sel_sav is None or sacct in cur_sel_sav) else "secondary",
                                                 help=sacct, **FULL):
                                        cur_s = list(sav_accts_avail) if cur_sel_sav is None else list(cur_sel_sav)
                                        cur_s.remove(sacct) if sacct in cur_s else cur_s.append(sacct)
                                        st.session_state["an_selected_sav_accts"] = None if set(cur_s) == set(sav_accts_avail) else cur_s
                                        st.rerun()
                else:
                    st.caption("No savings accounts recorded yet.")

            st.checkbox("Ignore trips", value=ignore_trips, key="_w_an_ignore_trips",
                        on_change=_sync_widget_to_state, args=("an_ignore_trips", "_w_an_ignore_trips"))

        sav_tag = f" • Sav ₪{proj_msav:,.0f}/m" if proj_msav > 0 else ""
        if st.button(f"{'▾' if proj_active else '▸'} Projection ({proj_months}m • ±{proj_conf}σ • {proj_op:+.0f}%{sav_tag})",
                     key="an_proj_opts_btn", type="primary" if proj_active else "secondary", **FULL):
            st.session_state["an_proj_opts_open"] = not proj_active
            st.session_state["an_proj_enabled"] = not proj_active
            st.rerun()

        if proj_active:
            p_exp = proj["exp_sum"] if show_exp_bars else 0.0
            p_inc = proj["inc_sum"] if show_inc_line else 0.0
            p_net = p_inc - p_exp - proj["sav_sum"]
            avg_cells = [("Expenses", f"₪{proj['exp_avg']:,.0f}", f"± ₪{proj['exp_err_m']:,.0f}", "")]
            if show_inc_line:
                avg_cells.append(("Income", f"₪{proj['inc_avg']:,.0f}", f"± ₪{proj['inc_err_m']:,.0f}", ""))
            if proj_msav > 0:
                avg_cells.append(("Savings", f"₪{proj_msav:,.0f}", "planned", ""))
            tot_cells = [("Expenses", f"₪{p_exp:,.0f}", "", "")]
            if show_inc_line:
                tot_cells.append(("Income", f"₪{p_inc:,.0f}", "", ""))
            tot_cells.append(("Net", fmt_ils(p_net, signed=True), "", "pos" if p_net >= 0 else "neg"))

            def _ps_row(title, cells):
                return (f'<div class="ps-title">{title}</div><div class="ps-grid">'
                        + "".join(f'<div class="ps-cell"><div class="ps-lbl">{a}</div><div class="ps-val {c}">{b}</div>'
                                  + (f'<div class="ps-sub">{d}</div>' if d else "") + "</div>" for a, b, d, c in cells)
                        + "</div>")
            st.markdown('<div class="ps-box">' + _ps_row("Average per month", avg_cells)
                        + _ps_row(f"Next {proj_months} months in total", tot_cells) + "</div>", unsafe_allow_html=True)
            a1, a2 = st.columns(2)
            with a1:
                st.slider("Months Ahead", 1, 36, value=proj_months, step=1, key="_w_an_proj_months",
                          on_change=_sync_widget_to_state, args=("an_proj_months", "_w_an_proj_months"))
            with a2:
                _prime_widget("_w_an_proj_conf", "an_proj_conf")
                mobile_selectbox("Error bars", options=list(CONF_OPTIONS), format_func=lambda z: CONF_OPTIONS[z],
                                 key="_w_an_proj_conf", on_change=_sync_widget_to_state, args=("an_proj_conf", "_w_an_proj_conf"),
                                 help="Error bars come from how much your monthly spending and income varied in the selected months.")
            a3, a4 = st.columns(2)
            with a3:
                st.slider("Optimism / Pessimism", -100, 100, value=int(proj_op), step=5, format="%d%%", key="_w_an_proj_opt_pess",
                          on_change=_sync_widget_to_state, args=("an_proj_opt_pess", "_w_an_proj_opt_pess"))
            with a4:
                st.number_input("Monthly Savings (₪)", min_value=0.0, value=proj_msav, step=100.0, format="%.0f",
                                key="_w_an_proj_monthly_savings", on_change=_sync_widget_to_state,
                                args=("an_proj_monthly_savings", "_w_an_proj_monthly_savings"))
            if st.button("Save projection settings for Goals", key="an_save_goal_proj_btn", type="primary", **FULL):
                save_app_settings({
                    "goal_pred_show_expenses": str(bool(st.session_state.get("an_show_expenses", True))),
                    "goal_pred_excluded_cats": json.dumps([c for c in exp_cats_avail if c not in active_exp_cats]),
                    "goal_pred_show_income": str(bool(st.session_state.get("an_show_income", True))),
                    "goal_pred_excluded_inc_cats": json.dumps([c for c in inc_cats_avail if c not in active_inc_cats]),
                    "goal_pred_show_savings": str(bool(st.session_state.get("an_show_savings", False))),
                    "goal_pred_excluded_sav_accts": json.dumps([a for a in sav_accts_avail if a not in active_sav]),
                    "goal_pred_ignore_trips": str(bool(st.session_state.get("an_ignore_trips", False))),
                    "goal_pred_conf": str(int(st.session_state.get("an_proj_conf", 1))),
                    "goal_pred_opt_pess": str(int(st.session_state.get("an_proj_opt_pess", 0))),
                    "goal_pred_monthly_savings": f"{float(st.session_state.get('an_proj_monthly_savings', 0.0)):.2f}",
                    "goal_pred_ym_range": json.dumps(list(st.session_state.get("an_ym_range", [full_ym_list[0], full_ym_list[-1]]))),
                }, commit_msg="Save goal projection settings")
                st.toast("Saved projection settings for Goals!")

    _render_analytics_fragment()


# ----------------- GOALS -----------------
elif active_tab == "Goals":
    @_st_fragment
    def _goals_tab_fragment():
        _fragment_guard()
        with st.container():
            marker("title-row")
            st.markdown("##### Financial Goals")
            if st.button("i", key="goals_info_btn", help="How to read a goal card"):
                open_goal_info_popup()
        gb1, gb2 = st.columns(2)
        with gb1:
            if st.button("Add Goal", key="goals_open_add_btn", type="primary", **FULL):
                open_add_goal_popup()
        with gb2:
            pred_btn = st.button("Prediction settings", key="goals_pred_settings_btn", **FULL)
        if abs(card_pending["total"]) >= 1:
            st.caption(f"Free cash now: **{fmt_ils(current_liquid_cash)}** = bank {fmt_ils(bank_cash_now)} minus card bills not paid yet "
                       f"{fmt_ils(card_pending['total'])} (set the bank balance in ☰ → Bank balance)")
        else:
            st.caption(f"Free cash now: **{fmt_ils(current_liquid_cash)}** (set the bank balance in ☰ → Bank balance)")

        # Forecast inputs follow the Analytics settings, across all accounts
        _pi = projection_inputs()
        g_conf, g_op, g_msav, g_ym_list = _pi["conf"], _pi["op"], _pi["msav"], _pi["ym_list"]
        g_ignore_trips, pure_exp_g, inc_g = _pi["ignore_trips"], _pi["pure"], _pi["inc"]
        g_exp_lbl, g_inc_lbl = _pi["exp_lbl"], _pi["inc_lbl"]

        g_hist = pd.DataFrame({"ym": g_ym_list})
        for df_part, name in ((pure_exp_g, "Expenses"), (inc_g, "Income")):
            m = df_part.groupby("ym")["amount"].sum().reset_index().rename(columns={"amount": name}) if not df_part.empty else pd.DataFrame(columns=["ym", name])
            g_hist = pd.merge(g_hist, m, on="ym", how="left")
        g_hist = g_hist.fillna(0.0)
        g_exp_hist, g_inc_hist = g_hist["Expenses"].tolist(), g_hist["Income"].tolist()
        g_last_ym = g_hist["ym"].iloc[-1] if not g_hist.empty else datetime.date.today().strftime("%Y-%m")

        preview = compute_cashflow_projection(g_exp_hist, g_inc_hist, g_last_ym, n_months=12, conf_z=g_conf, opt_pess=g_op, monthly_savings=g_msav)
        n1 = preview["net_proj"][0] if preview["net_proj"] else 0.0
        n12 = preview["net_proj"][-1] if preview["net_proj"] else 0.0
        net_lbl = (
            f"Mo 1: <b>{fmt_ils(n1, True)}</b> → Mo 12: <b>{fmt_ils(n12, True)}</b>" if abs(n12 - n1) >= 1
            else f"<b>{fmt_ils(n1, True)} / mo</b> (steady)"
        )
        if pred_btn:
            open_prediction_settings_popup({
                "date_range": f"{fmt_short_ym(g_ym_list[0])} → {fmt_short_ym(g_ym_list[-1])} ({len(g_ym_list)}m)" if g_ym_list else "All Time",
                "exp_cats_lbl": g_exp_lbl,
                "exp_avg_lbl": f"₪{preview['exp_avg']:,.0f}/mo avg",
                "inc_cats_lbl": g_inc_lbl,
                "inc_avg_lbl": f"₪{preview['inc_avg']:,.0f}/mo avg",
                "sav_monthly_lbl": f"₪{g_msav:,.0f}/mo deducted from cash",
                "trips_status_lbl": "Ignored (excluded from expenses)" if g_ignore_trips else "Included in expenses",
                "err_lbl": f"{CONF_OPTIONS[g_conf]}: Exp ± ₪{preview['exp_err_m']:,.0f}, Inc ± ₪{preview['inc_err_m']:,.0f} per month",
                "opt_pess": g_op,
                "net_lbl": net_lbl,
            })

        goals_df = db.get("Goals", pd.DataFrame(columns=UPDATES_SCHEMA["Goals"]))
        if goals_df.empty:
            st.info("No goals yet. Tap **Add Goal** to set a target amount, due date and priority.")
        else:
            today = datetime.date.today()
            goals = []
            for _, grow in goals_df.iterrows():
                due_dt = pd.to_datetime(grow["due_date"], errors="coerce")
                due_d = due_dt.date() if pd.notna(due_dt) else today
                days_left, due_m = months_until(due_d, today)
                prio = str(grow.get("priority", "") or "Medium")
                goals.append({
                    "id": int(grow["id"]), "name": str(grow["name"]),
                    "target": max(1.0, float(pd.to_numeric(grow["target_amount"], errors="coerce") or 1.0)),
                    "due_date": due_d, "due_str": due_d.strftime("%Y-%m-%d"), "days_left": days_left, "due_m": due_m,
                    "priority": prio if prio in GOAL_PRIORITIES else "Medium",
                })

            horizon = min(480, max(g["due_m"] for g in goals) + 240)
            g_proj = compute_cashflow_projection(g_exp_hist, g_inc_hist, g_last_ym, n_months=horizon, conf_z=g_conf, opt_pess=g_op, monthly_savings=g_msav)
            res_base, _ = simulate_goal_allocation(goals, current_liquid_cash, g_proj["net_proj"])
            res_pess, _ = simulate_goal_allocation(goals, current_liquid_cash, g_proj["net_low"])
            res_opt, _ = simulate_goal_allocation(goals, current_liquid_cash, g_proj["net_high"])
            alloc_now = allocate_current_cash(goals, current_liquid_cash)

            rec_df = _memo("recurring", TODAY, lambda: detect_recurring_charges(expenses_df))
            rec_disc = rec_df[rec_df["active"] & ~rec_df["category"].isin(ESSENTIAL_CATEGORIES)] if not rec_df.empty else rec_df
            rec_monthly = float(rec_disc["monthly_equiv"].sum()) if not rec_disc.empty else 0.0
            rec_examples = ", ".join(rec_disc["name"].head(2).map(lambda s: re.sub(r"\s*\(#.*?#\)", "", str(s))[:18]).tolist()) if not rec_disc.empty else ""
            n_months_hist = max(1, len(g_ym_list))
            cat_avgs = (pure_exp_g.groupby("category")["amount"].sum() / n_months_hist).to_dict() if not pure_exp_g.empty else {}

            def month_to_date(m_idx):
                return today + datetime.timedelta(days=int(round(m_idx * 30.4375)))

            def goal_suggestions(g, r):
                tips = []
                gap = r["shortfall"]
                months = r["due_m"]
                need_pm = gap / max(1, months)
                if months >= 1:
                    disc = sorted(((c, v) for c, v in cat_avgs.items() if c not in ESSENTIAL_CATEGORIES and v > 0), key=lambda x: -x[1])
                    singles = [(c, v, need_pm / v) for c, v in disc if need_pm / v <= 0.6]
                    if singles:
                        c, v, frac = min(singles, key=lambda x: x[2])
                        tips.append(L("Cut <b>{cat}</b> by <b>{pct}</b> (≈{need}/mo of your {avg}/mo average)", cat=esc(short_cat(c)),
                                      pct=f"{frac * 100:.0f}%", need=f"₪{need_pm:,.0f}", avg=f"₪{v:,.0f}"))
                    elif len(disc) >= 2:
                        top = disc[:3]
                        frac = need_pm / sum(v for _, v in top)
                        if frac <= 0.6:
                            names = ", ".join(esc(tr(short_cat(c))) for c, _ in top)
                            tips.append(L("Trim {names} by <b>{pct}</b> each (≈{need}/mo together)", names=names,
                                          pct=f"{frac * 100:.0f}%", need=f"₪{need_pm:,.0f}"))
                if r["eta_m"] is not None:
                    late = r["eta_m"] - r["due_m"]
                    tips.append(f"Move the due date to <b>{month_to_date(r['eta_m']):%m/%y}</b> (+{late} month{'s' if late != 1 else ''})")
                if g["priority"] != "High":
                    alt_goals = [dict(x, priority=("High" if x["name"] == g["name"] else x["priority"])) for x in goals]
                    r_alt, _ = simulate_goal_allocation(alt_goals, current_liquid_cash, g_proj["net_proj"])
                    if r_alt[g["name"]]["met"]:
                        delayed = [x["name"] for x in goals if x["name"] != g["name"] and res_base[x["name"]]["met"] and not r_alt[x["name"]]["met"]]
                        tips.append("Raise its priority to <b>High</b>" + (f" (this would delay: {esc(', '.join(delayed))})" if delayed else " (no other goal gets delayed)"))
                if g_msav > 0 and months >= 1 and g_msav * months >= 0.3 * gap:
                    use = min(g_msav, need_pm)
                    tips.append(f"Redirect ₪{use:,.0f}/mo of your planned savings deposits (covers {min(100.0, use * months / gap * 100):.0f}% of the gap)")
                if rec_monthly > 0 and months >= 1 and rec_monthly * months >= 0.25 * gap:
                    tips.append(f"Review recurring charges (₪{rec_monthly:,.0f}/mo{', e.g. ' + esc(rec_examples) if rec_examples else ''}): cancelling covers {min(100.0, rec_monthly * months / gap * 100):.0f}% of the gap")
                if r["available"] >= 1:
                    tips.append(f"Lower the target to <b>₪{r['available']:,.0f}</b>, the cash projected to be free by the due date")
                if months >= 1:
                    tips.append(f"Add ₪{need_pm:,.0f}/mo of extra income until {g['due_date']:%m/%y}")
                return tips[:4]

            n_met = sum(1 for g in goals if res_base[g["name"]]["met"])
            st.markdown(
                f'<div class="ft-banner {"green" if n_met == len(goals) else "amber"}">'
                f'<b>{n_met} of {len(goals)}</b> goals funded on time. Cash goes to High, then Medium, then Low priority goals, '
                f'using your projected net cash of {fmt_ils(preview["net_proj"][0] if preview["net_proj"] else 0, True)}/mo.</div>',
                unsafe_allow_html=True,
            )

            used_colors = set()
            # Cards are listed by due date; cash is still allocated by priority (see simulate_goal_allocation)
            for g in sorted(goals, key=lambda x: (x["due_date"], x["name"])):
                r = res_base[g["name"]]
                met_p, met_o = res_pess[g["name"]]["met"], res_opt[g["name"]]["met"]
                col = get_unique_goal_color(g["name"], used_colors)
                p_col = PRIORITY_STYLE[g["priority"]][1]
                if g["days_left"] < 0:
                    time_lbl = f"past due ({fmt_months_days(abs(g['days_left']))})"
                elif g["days_left"] == 0:
                    time_lbl = "due today"
                else:
                    time_lbl = f"{fmt_months_days(g['days_left'])} left"

                if r["met"] and met_p:
                    status, s_bg, s_fg, conf = "On track", "rgba(16,185,129,0.18)", "#10b981", "even at the low end of the error bars"
                elif r["met"]:
                    status, s_bg, s_fg, conf = "On track", "rgba(16,185,129,0.18)", "#10b981", "at risk if cash flow lands low"
                elif met_o:
                    status, s_bg, s_fg, conf = "At risk", "rgba(245,158,11,0.20)", "#d97706", "met only if cash flow lands high"
                else:
                    status, s_bg, s_fg, conf = "Not met by due date", "rgba(239,68,68,0.16)", "#ef4444", f"short ₪{r['shortfall']:,.0f}"

                if r["met"]:
                    eta_lbl = f"Cash requirement met by {g['due_date']:%d/%m/%y}"
                elif r["eta_m"] is not None:
                    eta_lbl = f"Reachable around {month_to_date(r['eta_m']):%m/%y} (+{r['eta_m'] - r['due_m']} mo)"
                else:
                    eta_lbl = f"Not reachable within {horizon // 12} years at the current rate"

                fill_pct = 100.0 if r["met"] else min(100.0, r["available"] / g["target"] * 100.0)
                gap_val = r["available"] - g["target"]
                gap_lbl = ("Buffer", fmt_ils(gap_val)) if gap_val >= 0 else ("Gap", fmt_ils(-gap_val))
                # Every card is drawn with its tips and its priority / edit / delete bar; the phone opens and closes it
                # by itself (no trip to the server). The hint row stays in the open card, so it closes to its final height.
                ftid = f"goal_{g['id']}"
                tips = goal_suggestions(g, r) if not r["met"] else []
                if tips:
                    tips_html = '<div class="goal-tips ft-when-open"><b>Ways to reach it</b><ol>' + "".join(f"<li>{t}</li>" for t in tips) + "</ol></div>"
                else:
                    tips_html = '<div class="goal-tips ft-when-open" style="background:rgba(16,185,129,0.10);border-color:rgba(16,185,129,0.4);">This goal is funded on time. No changes needed.</div>'
                tap_hint = ('<div class="goal-meta goal-hint"><span class="ft-when-closed">Tap for details ▾</span>'
                            '<span class="ft-when-open">Tap to close ▴</span></div>')

                goal_box = st.container()
                goal_box.markdown(
                    f'<div class="ft-marker tap-card" data-ftmk="{ftid}"></div>'
                    f'<style>.st-key-goal_ctrl_{g["id"]} {{ {_bl()}-color: {col} !important; }}</style>',
                    unsafe_allow_html=True,
                )
                goal_box.markdown(goal_card_html({
                    "col": col, "p_col": p_col, "priority": g["priority"], "due_lbl": f"{g['due_date']:%d/%m/%y}",
                    "time_lbl": time_lbl, "name": g["name"], "target": g["target"], "s_bg": s_bg, "s_fg": s_fg,
                    "status": status, "conf": conf, "eta_lbl": eta_lbl, "fill_pct": fill_pct,
                    "filled_now": alloc_now.get(g["name"], 0), "free_at_due": r["available"], "gap": gap_lbl,
                    "tap_hint": tap_hint, "tips_html": tips_html, "ftid": ftid,
                }), unsafe_allow_html=True)
                goal_box.button(" ", key=f"goal_tap_{g['id']}", **FULL)
                if True:
                    with st.container(key=f"goal_ctrl_{g['id']}"):
                        c1, c2, c3 = st.columns([1.7, 1, 1], vertical_alignment="center")
                        with c1:
                            marker("goal-ctrl-marker")
                            wkey = f"goal_prio_{g['id']}_{hashlib.md5(g['name'].encode('utf-8')).hexdigest()[:8]}_{g['priority']}"
                            mobile_selectbox(
                                "Priority", options=GOAL_PRIORITIES, index=GOAL_PRIORITIES.index(g["priority"]),
                                format_func=lambda p: f"{p} priority", label_visibility="collapsed",
                                key=wkey, on_change=_set_goal_priority, args=(g["name"], wkey, g["target"], g["due_str"]),
                            )
                        with c2:
                            if st.button("✏️ Edit", key=f"edit_goal_btn_{g['id']}", help=f"Edit {g['name']}", **FULL):
                                open_edit_goal_popup(g)
                        with c3:
                            if st.button("🗑️ Delete", key=f"del_goal_btn_{g['id']}", help=f"Delete {g['name']}", **FULL):
                                open_delete_goal_confirm_popup(g["name"])


    # ----------------- BUDGETS -----------------
    _goals_tab_fragment()


elif active_tab == "Budgets":
    st.markdown("##### Monthly Budgets")
    if all_yms:
        if st.session_state.get("budget_month") not in all_yms:
            st.session_state["budget_month"] = all_yms[0]
        mobile_selectbox(
            "Month", options=all_yms, index=all_yms.index(st.session_state["budget_month"]),
            format_func=lambda y: f"{fmt_short_ym(y)}", label_visibility="collapsed",
            key="_w_budget_month", on_change=_sync_widget_to_state, args=("budget_month", "_w_budget_month"),
        )
        bm = st.session_state["budget_month"]
        rows = budget_status(bm)
        today = datetime.date.today()
        is_current = bm == today.strftime("%Y-%m")
        month_frac = today.day / pd.Period(bm, freq="M").days_in_month if is_current else 1.0

        if rows:
            tot_lim = sum(r["limit"] for r in rows)
            tot_sp = sum(r["spent"] for r in rows)
            n_over = sum(1 for r in rows if r["pct"] >= 100)
            st.markdown(
                f'<div class="ft-card row-card"><div class="row-head"><span>Budgeted spend · {fmt_short_ym(bm)}</span>'
                f'<span>₪{tot_sp:,.0f} / ₪{tot_lim:,.0f}</span></div>'
                f'<div class="ft-bar-bg"><div class="ft-bar" style="width:{min(100.0, tot_sp / max(tot_lim, 1) * 100):.1f}%;'
                f'background:{"#ef4444" if tot_sp > tot_lim else "#10b981"};"></div></div>'
                f'<div class="ft-sub" style="margin-top:4px;">{n_over} over budget • {len(rows)} budgets</div></div>',
                unsafe_allow_html=True,
            )
            for r in rows:
                icon, ccol = get_cat_icon_color(r["category"])
                bar_col = "#ef4444" if r["pct"] >= 100 else ("#f59e0b" if r["pct"] >= 85 else "#10b981")
                left = r["limit"] - r["spent"]
                sub = f"₪{left:,.0f} left" if left >= 0 else f"<b style='color:#ef4444 !important;'>₪{-left:,.0f} over</b>"
                if is_current and month_frac < 1 and r["spent"] > 0:
                    pace = r["spent"] / max(month_frac, 0.01)
                    sub += f" • on pace for ₪{pace:,.0f}" + (" (over the limit)" if pace > r["limit"] else "")
                st.markdown(
                    f'<div class="ft-card row-card" style="{_bl()}:4px solid {ccol};">'
                    f'<div class="row-head"><span>{esc(r["category"])}</span><span>₪{r["spent"]:,.0f} <span class="ft-sub">/ ₪{r["limit"]:,.0f}</span></span></div>'
                    f'<div class="ft-bar-bg"><div class="ft-bar" style="width:{min(100.0, r["pct"]):.1f}%;background:{bar_col};"></div></div>'
                    f'<div class="ft-sub" style="margin-top:4px;">{r["pct"]:.0f}% used • {sub}</div></div>',
                    unsafe_allow_html=True,
                )
        else:
            st.info("No budgets yet. Set a monthly limit for a category below.")

        with st.expander("Set or change a budget", expanded=not rows):
            income_cats = {"Paycheck", "Other Income", "Refunds & Reimbursements", "Savings & Investments"}
            exp_cats = sorted({c for c in all_categories if c not in income_cats})
            if st.session_state.get("bud_cat_sel") not in exp_cats:
                st.session_state.pop("bud_cat_sel", None)
            b_cat = mobile_selectbox("Category", options=exp_cats, key="bud_cat_sel")
            last3 = all_yms[:3]
            hist3 = expenses_df[(expenses_df["is_savings"] == 0) & (expenses_df["category"] == b_cat) & (expenses_df["ym"].isin(last3))] if not expenses_df.empty else pd.DataFrame()
            avg3 = float(hist3["amount"].sum()) / max(1, len(last3)) if not hist3.empty else 0.0
            b_df_cur = db.get("Budgets", pd.DataFrame(columns=UPDATES_SCHEMA["Budgets"]))
            existing = b_df_cur[b_df_cur["category"].astype(str) == b_cat]
            cur_lim = float(existing.iloc[0]["monthly_limit"]) if not existing.empty else 0.0
            st.caption(f"Average over the last {len(last3)} months: ₪{avg3:,.0f}/mo" + (f" • current budget ₪{cur_lim:,.0f}" if cur_lim else ""))
            default_lim = cur_lim or max(100.0, round(avg3 / 50.0) * 50.0)
            b_amt = st.number_input("Monthly limit (₪)", min_value=0.0, value=float(default_lim), step=50.0, format="%.0f", key=f"bud_amt_{b_cat}")
            bc1, bc2 = st.columns(2)
            with bc1:
                if st.button("Save budget", key="bud_save_btn", type="primary", disabled=b_amt <= 0, **FULL):
                    save_budget(b_cat, b_amt)
                    st.rerun()
            with bc2:
                if st.button("Remove", key="bud_remove_btn", disabled=existing.empty, **FULL):
                    remove_budget(b_cat)
                    st.rerun()

        # ---- Budget History: every month, met or missed, using the limit that applied at the time ----
        st.markdown("##### Budget History")
        b_now = db.get("Budgets", pd.DataFrame(columns=UPDATES_SCHEMA["Budgets"]))
        b_log = db.get("Budget_Log", pd.DataFrame(columns=UPDATES_SCHEMA["Budget_Log"]))
        cur_limits = {str(r["category"]): float(r["monthly_limit"]) for _, r in b_now.iterrows()}
        hist_cats = sorted(set(cur_limits) | (set(b_log["category"].astype(str)) if not b_log.empty else set()))
        if not hist_cats:
            st.caption("Set a budget to start tracking its history.")
        else:
            pure_all = expenses_df[expenses_df["is_savings"] == 0] if not expenses_df.empty else pd.DataFrame(columns=["ym", "category", "amount"])
            spent_tbl = pure_all.groupby(["ym", "category"])["amount"].sum().to_dict() if not pure_all.empty else {}
            this_ym = datetime.date.today().strftime("%Y-%m")
            hist_rows = []
            for ym in all_yms:
                items = []
                for c in hist_cats:
                    lim = budget_limit_for(c, ym, b_log, cur_limits)
                    if lim <= 0:
                        continue
                    sp = float(spent_tbl.get((ym, c), 0.0))
                    items.append({"category": c, "limit": lim, "spent": sp, "met": sp <= lim})
                if items:
                    hist_rows.append((ym, items))

            if not hist_rows:
                st.caption("No months to show yet.")
            else:
                rate_html = []
                for c in hist_cats:
                    done = [it for ym, its in hist_rows if ym != this_ym for it in its if it["category"] == c]
                    if done:
                        n_ok = sum(1 for it in done if it["met"])
                        pct = n_ok / len(done) * 100
                        colr = "#10b981" if pct >= 75 else ("#f59e0b" if pct >= 50 else "#ef4444")
                        rate_html.append(
                            f'<span class="ft-pill" style="background:{colr}22;border:1px solid {colr}66;">'
                            f'{esc(short_cat(c))}: met {n_ok}/{len(done)} months</span>'
                        )
                if rate_html:
                    st.markdown(f'<div style="margin:-2px 0 6px 0;">{" ".join(rate_html)}</div>', unsafe_allow_html=True)

                def _hist_card(ym, items):
                    n_ok = sum(1 for it in items if it["met"])
                    if ym == this_ym:
                        head_col, head_txt = "#3b82f6", f"In progress · {n_ok} of {len(items)} within budget so far"
                    elif n_ok == len(items):
                        head_col, head_txt = "#10b981", f"All {len(items)} met"
                    else:
                        head_col, head_txt = ("#f59e0b" if n_ok else "#ef4444"), f"{n_ok} of {len(items)} met"
                    lines = "".join(
                        f'<div class="bh-line"><span><span class="bh-mark {"ok" if it["met"] else "bad"}">{"✓" if it["met"] else "✗"}</span>{esc(short_cat(it["category"]))}</span>'
                        f'<span class="{"" if it["met"] else "bh-over"}">₪{it["spent"]:,.0f} <span class="ft-sub">/ ₪{it["limit"]:,.0f}</span></span></div>'
                        for it in sorted(items, key=lambda x: (x["met"], -x["spent"] / max(x["limit"], 1)))
                    )
                    return (
                        f'<div class="ft-card row-card" style="{_bl()}:4px solid {head_col};">'
                        f'<div class="row-head"><span>{fmt_short_ym(ym)}</span><span style="color:{head_col} !important;font-size:0.78rem;">{head_txt}</span></div>'
                        f'{lines}</div>'
                    )

                for ym, items in hist_rows[:6]:
                    st.markdown(_hist_card(ym, items), unsafe_allow_html=True)
                if len(hist_rows) > 6:
                    with st.expander(f"Older months ({len(hist_rows) - 6})"):
                        for ym, items in hist_rows[6:]:
                            st.markdown(_hist_card(ym, items), unsafe_allow_html=True)
                st.caption("Months before a budget was first set use that first limit, so you can see how you would have done.")
    else:
        st.info("No transactions yet.")


# ----------------- RECURRING -----------------
elif active_tab == "Recurring":
    st.markdown("##### Recurring Charges & Subscriptions")
    st.caption("Bills and subscriptions: the same merchant, or a similar name, charged 3+ times in different months, "
               "however far apart. Dining, groceries, shopping and canteens are left out. Tap one to see all its charges.")
    rec_df = _memo("recurring", TODAY, lambda: detect_recurring_charges(expenses_df))
    if rec_df.empty:
        st.info("No recurring charges detected yet. OKwallet needs at least 3 charges from the same merchant in different months.")
    else:
        active_rec = rec_df[rec_df["active"]]
        ended_rec = rec_df[~rec_df["active"]]
        mon_tot = float(active_rec["monthly_equiv"].sum()) if not active_rec.empty else 0.0
        st.markdown(
            f"""
            <div class="fintech-hero">
                <div class="hero-subtitle">ACTIVE RECURRING CHARGES</div>
                <div class="hero-balance"><span>₪{mon_tot:,.0f}<span style="font-size:0.9rem;font-weight:600;"> / mo</span></span><span class="hero-badge">{len(active_rec)} active</span></div>
                <div class="hero-kpi-strip">
                    <div class="hero-kpi-item"><div class="hero-kpi-label">Per year</div><div class="hero-kpi-val">₪{mon_tot * 12:,.0f}</div></div>
                    <div class="hero-kpi-item"><div class="hero-kpi-label">Ended</div><div class="hero-kpi-val">{len(ended_rec)}</div></div>
                    <div class="hero-kpi-item"><div class="hero-kpi-label">Categories</div><div class="hero-kpi-val">{active_rec['category'].nunique() if not active_rec.empty else 0}</div></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        def _render_rec_cards(df, prefix):
            # Each card is a <details> box: it opens and closes in the phone, with no trip to the server
            cards = []
            for i, r in df.reset_index(drop=True).iterrows():
                icon, ccol = get_cat_icon_color(r["category"])
                clean_name = re.sub(r"\s*\(#.*?#\)", "", str(r["name"])).strip()
                next_lbl = f"next ~{r['next']:%d/%m/%y}" if r["active"] else f"last {r['last']:%d/%m/%y}"
                # Bills that are not monthly (or vary) also show what they cost per month
                eq = f"≈₪{r['monthly_equiv']:,.0f}/mo" if abs(r["monthly_equiv"] - r["typical"]) > 0.1 * r["typical"] else ""
                rows_html = "".join(
                    f'<div class="rec-tx"><span class="rec-tx-date">{fmt_short_date(t["date"])}</span>'
                    f'<span class="rec-tx-desc">{esc(t["description"])}</span>'
                    f'<span class="rec-tx-amt">₪{t["amount"]:,.2f}</span></div>'
                    for t in r["txs"]
                )
                total = sum(t["amount"] for t in r["txs"])
                cards.append(
                    f'<details class="rec-det"><summary>'
                    f'<div class="ft-card rec-card" style="{_bl()}:4px solid {ccol};">'
                    f'<div class="tx-icon">{icon}</div>'
                    f'<div class="rec-main"><div class="rec-name">{esc(clean_name)}</div>'
                    f'<div class="tx-meta">{next_lbl} • {r["count"]} charges</div></div>'
                    f'<div class="rec-right"><div class="rec-amt">₪{r["typical"]:,.0f}</div><div class="ft-sub">{eq}</div></div>'
                    f'<div class="rec-chev">▸</div></div></summary>'
                    f'<div class="ft-card rec-tx-list" style="{_bl()}:4px solid {ccol};">{rows_html}'
                    f'<div class="rec-tx rec-tx-total"><span class="rec-tx-date"></span><span class="rec-tx-desc">Total ({len(r["txs"])} charges)</span>'
                    f'<span class="rec-tx-amt">₪{total:,.2f}</span></div></div></details>'
                )
            st.markdown('<div class="rec-list">' + "".join(cards) + "</div>", unsafe_allow_html=True)

        if not active_rec.empty:
            _render_rec_cards(active_rec, "rec_act")
        if not ended_rec.empty:
            with st.expander(f"Ended or paused ({len(ended_rec)})"):
                _render_rec_cards(ended_rec, "rec_end")


# Inject JS (keyboard-free dropdowns, sticky Analytics chart, slider long-press reveal, jump scroll)
inject_mobile_ux_scripts(
    dark_mode=dark_mode,
    jump_to_activity=st.session_state.get("jump_to_activity", False),
    jump_to_tx_key=st.session_state.get("jump_to_tx_key"),
    url_state=URL_STATE_TOKEN,
)
if st.session_state.get("jump_to_activity"):
    st.session_state["jump_to_activity"] = False
