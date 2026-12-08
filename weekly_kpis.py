"""
Lemlist Weekly KPIs
-------------------
Double-click run_kpis.bat (or run: python weekly_kpis.py).

A small window opens:
  * pick the week (defaults to LAST full week, Sunday -> Saturday)
  * "All KPIs (Pro + Aca)"  -> every running campaign, Pro and Academic
  * "Choose my own"          -> tick the campaigns you want, then Run

It writes ONE Excel file (plus a PNG picture of the same table, ready to
drop into Slack) to the output folder, and opens it.

Columns match lemlist's Performance tab for the week:
  Sent = Delivered, Open = Opened, Clicks = Clicked,
  Bounces = Bounced, Opt Outs = Unsubscribed, Replies = Replied

Headless use (Task Scheduler, every Monday):
  python weekly_kpis.py --all              (last week, Pro + Aca)
  python weekly_kpis.py --all --week 2026-11-22   (week starting that Sunday)
"""

import base64
import json
import os
import re
import sys
import time
import shutil
import threading
import traceback
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, time as dtime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
CONFIG_FILE = HERE / "config.txt"
API = "https://api.lemlist.com/api"

COLUMNS = ["Sent", "Open", "Clicks", "Bounces", "Opt Outs", "Replies"]

# ---------------------------------------------------------------------------
# Pro / Academic folders in lemlist (from the folder list, Dec 2026).
# A campaign inside one of these folders (or a sub-folder) goes in that group.
# Extra folder IDs can be added in config.txt (PRO_FOLDERS / ACA_FOLDERS).
# Campaigns in no known folder: name containing "Aca" -> Academic, else Pro.
# ---------------------------------------------------------------------------
DEFAULT_PRO_FOLDERS = {
    "cfo_vo79rawkK3wxyGAaf",  # Pro - Year end
    "cfo_2k2FKTxPkYZhKt6op",  # Nicolas FLOW
    "cfo_6WSojPbRWdmq2kKi9",  # Nicolas SIM
    "cfo_8uhPdEeuwMc76HQB4",  # Nicolas WH
    "cfo_wWF988NsmmnuHkyF4",  # Stefan FLOW
    "cfo_MJN2yS68KakBWj9iN",  # Stefan SIM
    "cfo_ZRJZnvwSxnnNK5QAc",  # Stefan WH
    "cfo_MrPh5iz6KyETGo6sb",  # Adison FLOW
    "cfo_q5WhKd4E3ENYtiJHK",  # Adison SIM
    "cfo_tWAWM7Fjiot9tsSQz",  # Adison WH
    "cfo_zTXkTS6dgwiHiKWb5",  # Pro - General
}
DEFAULT_ACA_FOLDERS = {
    "cfo_otzFwEqJ8q9PqPiqJ",  # Aca- Year end
    "cfo_xYzEgRJgQQMvxyfqp",  # Shaan
    "cfo_rnrQwKbyGKWunPq5x",  # Kendal
    "cfo_FzxnfHEsSWyhj2yJM",  # Nicolas (Aca)
    "cfo_XRph4PsoLzx3C6YY8",  # Aca - General
}

# Row order inside each group: by region, then by campaign type (like the
# hand-made sheet), then by name.
REGION_ORDER = ["EU", "DACH", "NA", "Rest of World", "Other"]
TYPE_ORDER = [
    "ye - cold", "ye - inbound", "growth - flow", "growth accounts - sim",
    "non-converted inbound leads - sim", "growth accounts,",
    "non-converted inbound whl", "existing cold",
    "request for quote", "request for evaluation", "other leads",
]


# ---------------------------------------------------------------- config ---
def _find_config():
    # Notepad often saves "config.txt" as "config.txt.txt" (extensions hidden)
    for name in ("config.txt", "config.txt.txt", "config", "Config.txt"):
        p = HERE / name
        if p.is_file():
            return p
    return None


def _read_text(p):
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            text = raw.decode(enc)
            if "=" in text:
                return text
        except UnicodeError:
            pass
    return raw.decode("utf-8", "ignore")


def load_config():
    cfg = {}
    path = _find_config()
    if path:
        for line in _read_text(path).splitlines():
            line = line.strip().lstrip("﻿")
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = re.sub(r"[^A-Z_]", "", k.strip().upper().replace(" ", "_"))
            cfg[k] = v.strip().strip('"').strip("'").strip()
    # accept the dashboard's spelling too
    key = (cfg.get("LEMLIST_API_KEY") or cfg.get("API_KEY") or
           cfg.get("LEMLIST_KEY") or cfg.get("KEY") or "")
    if not key:  # any other line that looks like an API key setting
        key = next((v for k, v in cfg.items() if ("KEY" in k or "API" in k or
                    "TOKEN" in k) and v and "PASTE" not in v.upper()), "")
    key = re.sub(r"\s+", "", key)
    cfg["LEMLIST_API_KEY"] = key
    if not key or "PASTE" in key.upper():
        if not path:
            where = f"There is no config.txt in:\n{HERE}"
        elif not key:
            where = (f"I read {path.name} in:\n{HERE}\n\nbut found no line that "
                     "starts with LEMLIST_API_KEY=")
        else:
            where = (f"I read {path.name} in:\n{HERE}\n\nbut it still says "
                     "PASTE_YOUR_KEY_HERE. Did you save it (Ctrl+S)?")
        raise SystemExit(
            "No lemlist API key found.\n\n" + where +
            "\n\nThe line must look like this (no spaces, no quotes needed):\n"
            "LEMLIST_API_KEY=abc123yourkey"
        )
    return cfg


def default_output_folder():
    home = Path(os.environ.get("USERPROFILE") or Path.home())
    # OneDrive-redirected Desktop first (common on company laptops)
    for p in sorted(home.glob("OneDrive*")):
        if (p / "Desktop").is_dir():
            return p / "Desktop" / "Lemlist KPIs"
    return home / "Desktop" / "Lemlist KPIs"


# ----------------------------------------------------------------- dates ---
def last_full_week(today=None):
    """Sunday..Saturday of the most recent COMPLETE week before today.
    Monday Dec 7 2026 -> Sun Nov 29 .. Sat Dec 5 2026."""
    today = today or date.today()
    # Python: Monday=0 .. Sunday=6. Days since the most recent Sunday:
    since_sunday = (today.weekday() + 1) % 7
    this_sunday = today - timedelta(days=since_sunday)
    start = this_sunday - timedelta(days=7)
    return start, start + timedelta(days=6)


def week_label(start, end):
    """'Nov 22-28 2026', 'Nov 29-Dec 5 2026', 'Dec 27 2026-Jan 2 2027'."""
    if start.year != end.year:
        return f"{start:%b} {start.day} {start.year}-{end:%b} {end.day} {end.year}"
    if start.month != end.month:
        return f"{start:%b} {start.day}-{end:%b} {end.day} {end.year}"
    return f"{start:%b} {start.day}-{end.day} {end.year}"


def get_tz(name):
    try:
        from zoneinfo import ZoneInfo
        return ZoneInfo(name)
    except Exception:
        # Windows without the tzdata package: fall back to Eastern Standard Time
        return timezone(timedelta(hours=-5))


def utc_bounds(start, end, tz):
    s = datetime.combine(start, dtime(0, 0, 0), tz)
    e = datetime.combine(end, dtime(23, 59, 59, 999000), tz)
    fmt = lambda d: d.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.") + \
        f"{d.astimezone(timezone.utc).microsecond // 1000:03d}Z"
    return fmt(s), fmt(e)


# ------------------------------------------------------------------- API ---
class Lemlist:
    def __init__(self, api_key):
        token = base64.b64encode(f":{api_key}".encode()).decode()
        self.headers = {"Authorization": f"Basic {token}", "Accept": "application/json"}

    def get(self, path, params=None):
        url = API + path
        if params:
            url += "?" + urllib.parse.urlencode(params)
        for attempt in range(6):
            req = urllib.request.Request(url, headers=self.headers)
            try:
                with urllib.request.urlopen(req, timeout=60) as r:
                    return json.loads(r.read().decode("utf-8"))
            except urllib.error.HTTPError as e:
                if e.code == 429 or e.code >= 500:      # rate limit / hiccup
                    wait = float(e.headers.get("Retry-After") or 2 * (attempt + 1))
                    time.sleep(min(wait, 30))
                    continue
                if e.code == 401:
                    raise SystemExit("lemlist refused the API key (401). Check config.txt.")
                body = e.read().decode("utf-8", "ignore")[:300]
                raise RuntimeError(f"lemlist error {e.code} on {path}: {body}")
            except urllib.error.URLError:
                time.sleep(2 * (attempt + 1))
        raise RuntimeError(f"lemlist did not answer for {path}")

    def running_campaigns(self):
        out, offset = [], 0
        while True:
            page = self.get("/campaigns", {"version": "v2", "status": "running",
                                           "limit": 100, "offset": offset})
            if isinstance(page, dict):
                page = page.get("campaigns") or page.get("data") or []
            out.extend(page)
            if len(page) < 100:
                break
            offset += 100
        # the status filter should already do this; double-check anyway
        return [c for c in out if str(c.get("status", "running")).lower() == "running"]

    def stats(self, campaign_id, start_iso, end_iso):
        return self.get(f"/v2/campaigns/{campaign_id}/stats",
                        {"startDate": start_iso, "endDate": end_iso})


def _num(*vals):
    for v in vals:
        if isinstance(v, (int, float)):
            return int(v)
    return 0


def kpis_from_stats(s):
    """Map lemlist stats -> the six sheet columns (email channel, like the
    Performance tab). Works with the REST shape and the nested shape."""
    mm = s.get("messageMetrics") or {}
    pc = s.get("perChannel") or mm.get("perChannel") or {}
    em = pc.get("email") or {}
    ot = pc.get("others") or {}
    lm = s.get("leadMetrics") or {}
    return {
        "Sent":     _num(em.get("delivered"), s.get("delivered"), mm.get("delivered")),
        "Open":     _num(em.get("opened"), s.get("opened"), mm.get("opened")),
        "Clicks":   _num(em.get("clicked"), s.get("clicked"), mm.get("clicked")),
        "Bounces":  _num(em.get("bounced"), s.get("messagesBounced"), mm.get("bounced")),
        "Opt Outs": _num(ot.get("unsubscribed"), s.get("nbLeadsUnsubscribed"),
                         lm.get("unsubscribed"), em.get("unsubscribed")),
        "Replies":  _num(s.get("replied"), mm.get("replied"), em.get("replied")),
    }


# -------------------------------------------------------- classification ---
def split_ids(text):
    return {x.strip() for x in re.split(r"[,\s]+", text or "") if x.strip()}


def classify(c, pro_folders, aca_folders):
    folder = c.get("folderId") or ""
    if folder in aca_folders:
        return "Academic"
    if folder in pro_folders:
        return "Pro"
    name = (c.get("name") or "").lower()
    if re.search(r"\baca(demic)?\b", name):
        return "Academic"
    return "Pro"


def region_of(name):
    n = name.lower()
    if "dach" in n:
        return "DACH"
    if re.search(r"\bna\b", n):
        return "NA"
    if "rowa" in n or re.search(r"\brow\b", n):
        return "Rest of World"
    if re.search(r"\beu\b|\bfr\b|french|\beng\b|english", n):
        return "EU"
    return "Other"


def sort_key(name):
    n = name.lower()
    t = next((i for i, k in enumerate(TYPE_ORDER) if n.startswith(k) or k in n), 99)
    return (REGION_ORDER.index(region_of(name)), t, n)


def tidy_name(name):
    return re.sub(r"\s{2,}", " ", name).strip()


# ----------------------------------------------------------------- Excel ---
def write_excel(path, label, groups):
    """groups: list of (group_name, [ (campaign_name, kpis), ... ])"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    blue = PatternFill("solid", fgColor="DDEBF7")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold = Font(name="Calibri", size=11, bold=True)
    normal = Font(name="Calibri", size=11)

    wb = Workbook()
    ws = wb.active
    ws.title = "Weekly KPIs"
    ws.column_dimensions["A"].width = 46
    for col in "BCDEFG":
        ws.column_dimensions[col].width = 12

    row = 1
    multi = len(groups) > 1
    for gname, rows in groups:
        ws.cell(row, 1, f"{gname} - {label}" if multi else label).font = bold
        ws.cell(row, 1).border = box
        for j, h in enumerate(COLUMNS, start=2):
            c = ws.cell(row, j, h)
            c.fill, c.font, c.border = blue, normal, box
        first = row + 1
        for name, k in rows:
            row += 1
            c = ws.cell(row, 1, name)
            c.fill, c.font, c.border = green, normal, box
            for j, h in enumerate(COLUMNS, start=2):
                v = ws.cell(row, j, k[h])
                v.font, v.border = normal, box
                v.alignment = Alignment(horizontal="right")
        row += 1
        c = ws.cell(row, 1, "Total")
        c.fill, c.font, c.border = green, bold, box
        for j in range(2, 2 + len(COLUMNS)):
            col = ws.cell(row, j).column_letter
            t = ws.cell(row, j, f"=SUM({col}{first}:{col}{row - 1})" if rows else 0)
            t.font, t.border = bold, box
        row += 3 if multi else 1
    ws.freeze_panes = "B2"
    wb.save(path)


# ------------------------------------------------------------------- PNG ---
def write_png(path, label, groups):
    """A picture of the same table, so nobody has to screenshot."""
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return None

    def font(bold=False, size=15):
        names = (["calibrib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf"] if bold
                 else ["calibri.ttf", "arial.ttf", "DejaVuSans.ttf"])
        for n in names:
            for base in [Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts", Path("")]:
                try:
                    return ImageFont.truetype(str(base / n), size)
                except Exception:
                    pass
        return ImageFont.load_default()

    f, fb = font(False), font(True)
    wa, wc, rh, pad = 430, 92, 26, 8
    multi = len(groups) > 1
    n_rows = sum(len(r) + 2 for _, r in groups) + (len(groups) - 1)
    W, H = wa + wc * len(COLUMNS) + 2, n_rows * rh + 2
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    line = (191, 191, 191)

    def cell(x, y, w, text, fill=None, fnt=f, right=False):
        if fill:
            d.rectangle([x, y, x + w, y + rh], fill=fill)
        d.rectangle([x, y, x + w, y + rh], outline=line)
        text = str(text)
        tw = d.textlength(text, font=fnt)
        while tw > w - 2 * pad and len(text) > 3:
            text = text[:-2] + "…"
            tw = d.textlength(text, font=fnt)
        tx = x + w - pad - tw if right else x + pad
        d.text((tx, y + 4), text, fill="black", font=fnt)

    y = 0
    for gname, rows in groups:
        cell(0, y, wa, f"{gname} - {label}" if multi else label, fnt=fb)
        for j, h in enumerate(COLUMNS):
            cell(wa + j * wc, y, wc, h, fill=(221, 235, 247))
        y += rh
        for name, k in rows:
            cell(0, y, wa, name, fill=(226, 239, 218))
            for j, h in enumerate(COLUMNS):
                cell(wa + j * wc, y, wc, k[h], right=True)
            y += rh
        cell(0, y, wa, "Total", fill=(226, 239, 218), fnt=fb)
        for j, h in enumerate(COLUMNS):
            cell(wa + j * wc, y, wc, sum(k[h] for _, k in rows), fnt=fb, right=True)
        y += rh * 2
    img = img.crop((0, 0, W, y - rh + 1))
    img.save(path)
    return path


# ------------------------------------------------------------------- run ---
def build(cfg, campaigns, start, end, progress=lambda msg: None):
    """campaigns: list of dicts with _id, name, group. Returns (xlsx, png)."""
    api = Lemlist(cfg["LEMLIST_API_KEY"])
    tz = get_tz(cfg.get("TIMEZONE") or "America/Toronto")
    s_iso, e_iso = utc_bounds(start, end, tz)
    label = week_label(start, end)

    results = {"Pro": [], "Academic": []}
    failed = []
    for i, c in enumerate(campaigns, 1):
        progress(f"Pulling {i}/{len(campaigns)}: {c['name']}")
        try:
            k = kpis_from_stats(api.stats(c["_id"], s_iso, e_iso))
            results[c["group"]].append((tidy_name(c["name"]), k))
        except Exception as ex:
            failed.append(f"{c['name']}: {ex}")
        time.sleep(0.12)   # stay well under lemlist's rate limit

    groups = []
    for g in ("Pro", "Academic"):
        if results[g]:
            groups.append((g, sorted(results[g], key=lambda r: sort_key(r[0]))))
    if not groups:
        raise RuntimeError("No data came back.\n" + "\n".join(failed[:10]))

    out_dir = Path(cfg.get("OUTPUT_FOLDER") or default_output_folder()).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)
    which = "" if len(groups) == 2 else f" {groups[0][0]}"
    stem = f"{label} Lemlist stats{which}"
    xlsx = out_dir / f"{stem}.xlsx"
    try:
        write_excel(xlsx, label, groups)
    except PermissionError:
        xlsx = out_dir / f"{stem} ({datetime.now():%H%M}).xlsx"   # file open in Excel
        write_excel(xlsx, label, groups)
    png = write_png(out_dir / f"{stem}.png", label, groups)

    shared = cfg.get("SHARED_COPY", "").strip()
    if shared:
        try:
            Path(shared).mkdir(parents=True, exist_ok=True)
            shutil.copy2(xlsx, Path(shared) / xlsx.name)
        except Exception as ex:
            failed.append(f"Could not copy to SHARED_COPY: {ex}")
    return xlsx, png, failed


def load_campaigns(cfg):
    api = Lemlist(cfg["LEMLIST_API_KEY"])
    pro = DEFAULT_PRO_FOLDERS | split_ids(cfg.get("PRO_FOLDERS"))
    aca = DEFAULT_ACA_FOLDERS | split_ids(cfg.get("ACA_FOLDERS"))
    camps = []
    for c in api.running_campaigns():
        cid = c.get("_id") or c.get("id")
        if not cid:
            continue
        camps.append({"_id": cid, "name": c.get("name", cid),
                      "group": classify(c, pro, aca)})
    camps.sort(key=lambda c: (c["group"] != "Pro", sort_key(c["name"])))
    return camps


def open_file(p):
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(p))
        elif sys.platform == "darwin":
            os.system(f'open "{p}"')
    except Exception:
        pass


# ------------------------------------------------------------------- GUI ---
def run_gui(cfg):
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.title("Lemlist Weekly KPIs")
    root.geometry("560x620")
    root.minsize(480, 420)

    # --- week picker: last full week + 7 before it
    s0, _ = last_full_week()
    weeks = [(s0 - timedelta(days=7 * i), s0 - timedelta(days=7 * i) + timedelta(days=6))
             for i in range(8)]
    week_names = [f"{week_label(s, e)}" + ("   (last week)" if i == 0 else "")
                  for i, (s, e) in enumerate(weeks)]

    top = ttk.Frame(root, padding=16)
    top.pack(fill="x")
    ttk.Label(top, text="Lemlist Weekly KPIs", font=("Segoe UI", 16, "bold")).pack(anchor="w")
    ttk.Label(top, text="Week (Sunday to Saturday):").pack(anchor="w", pady=(10, 2))
    week_var = tk.StringVar(value=week_names[0])
    ttk.Combobox(top, textvariable=week_var, values=week_names, state="readonly",
                 width=32).pack(anchor="w")

    btns = ttk.Frame(root, padding=(16, 6))
    btns.pack(fill="x")
    status = tk.StringVar(value="")
    body = ttk.Frame(root, padding=(16, 0))
    body.pack(fill="both", expand=True)
    ttk.Label(root, textvariable=status, foreground="#555", padding=(16, 8),
              wraplength=520).pack(fill="x")

    state = {"campaigns": None, "vars": {}, "busy": False}

    def chosen_week():
        return weeks[week_names.index(week_var.get())]

    def set_busy(b, msg=""):
        state["busy"] = b
        status.set(msg)
        for w in btns.winfo_children():
            w.configure(state="disabled" if b else "normal")

    def ui(fn, *a):
        root.after(0, lambda: fn(*a))

    def finish(xlsx, png, failed):
        set_busy(False, f"Saved: {xlsx}")
        msg = f"Done!\n\nExcel: {xlsx.name}"
        if png:
            msg += f"\nPicture for Slack: {Path(png).name}"
        msg += f"\n\nFolder: {xlsx.parent}"
        if failed:
            msg += "\n\nSkipped:\n" + "\n".join(failed[:8])
        messagebox.showinfo("Weekly KPIs", msg)
        open_file(xlsx)

    def fail(err):
        set_busy(False, "")
        messagebox.showerror("Weekly KPIs", str(err))

    def worker(selected_ids=None):
        try:
            if state["campaigns"] is None:
                ui(status.set, "Loading running campaigns from lemlist...")
                state["campaigns"] = load_campaigns(cfg)
            camps = state["campaigns"]
            if selected_ids is not None:
                camps = [c for c in camps if c["_id"] in selected_ids]
            start, end = chosen_week()
            xlsx, png, failed = build(cfg, camps, start, end,
                                      progress=lambda m: ui(status.set, m))
            ui(finish, xlsx, png, failed)
        except BaseException as ex:  # SystemExit from config/API too
            ui(fail, ex)

    def run_all():
        if state["busy"]:
            return
        set_busy(True, "Starting...")
        threading.Thread(target=worker, daemon=True).start()

    def show_picker(camps):
        set_busy(False, "Tick the campaigns you want, then press Run KPIs.")
        for w in body.winfo_children():
            w.destroy()
        canvas = tk.Canvas(body, highlightthickness=0)
        sb = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        state["vars"] = {}
        for g in ("Pro", "Academic"):
            members = [c for c in camps if c["group"] == g]
            if not members:
                continue
            gvar = tk.BooleanVar(value=False)

            def toggle(gv=gvar, ms=members):
                for c in ms:
                    state["vars"][c["_id"]].set(gv.get())
            ttk.Checkbutton(inner, text=f"{g.upper()}  - select all ({len(members)})",
                            variable=gvar, command=toggle).pack(anchor="w", pady=(10, 2))
            for c in members:
                v = tk.BooleanVar(value=False)
                state["vars"][c["_id"]] = v
                ttk.Checkbutton(inner, text=tidy_name(c["name"]), variable=v).pack(
                    anchor="w", padx=22)

        run_btn = ttk.Button(btns, text="Run KPIs for ticked campaigns", command=run_selected)
        run_btn.pack(side="left", padx=(10, 0))

    def run_selected():
        if state["busy"]:
            return
        ids = {cid for cid, v in state["vars"].items() if v.get()}
        if not ids:
            messagebox.showwarning("Weekly KPIs", "Tick at least one campaign.")
            return
        set_busy(True, "Starting...")
        threading.Thread(target=worker, args=(ids,), daemon=True).start()

    def choose_own():
        if state["busy"]:
            return
        set_busy(True, "Loading running campaigns from lemlist...")

        def load():
            try:
                if state["campaigns"] is None:
                    state["campaigns"] = load_campaigns(cfg)
                ui(show_picker, state["campaigns"])
            except BaseException as ex:
                ui(fail, ex)
        threading.Thread(target=load, daemon=True).start()

    ttk.Button(btns, text="All KPIs (Pro + Aca)", command=run_all).pack(side="left")
    ttk.Button(btns, text="Choose my own campaigns", command=choose_own).pack(
        side="left", padx=(10, 0))
    root.mainloop()


def main():
    args = sys.argv[1:]
    try:
        cfg = load_config()
    except SystemExit as ex:
        if "--all" in args:
            raise
        import tkinter as tk
        from tkinter import messagebox
        tk.Tk().withdraw()
        messagebox.showerror("Weekly KPIs", str(ex))
        return

    if "--all" in args:          # no window: for Task Scheduler
        start, end = last_full_week()
        if "--week" in args:
            start = date.fromisoformat(args[args.index("--week") + 1])
            end = start + timedelta(days=6)
        camps = load_campaigns(cfg)
        xlsx, png, failed = build(cfg, camps, start, end, progress=print)
        print(f"\nSaved {xlsx}" + (f"\nSaved {png}" if png else ""))
        for f in failed:
            print("Skipped:", f)
        return
    run_gui(cfg)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        if "--all" not in sys.argv:
            input("\nSomething went wrong (details above). Press Enter to close.")
        sys.exit(1)
