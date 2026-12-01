"""Artwork Production Tracker - simple Flask app.
Run locally:  pip install flask openpyxl   then   python3 Artwork_production_tracker.py   and open http://127.0.0.1:5000
Web host (e.g. PythonAnywhere): point the WSGI file at  `app`  from this module. See DEPLOY_PYTHONANYWHERE.md.
First login: admin / admin123  (change it on the Team page straight away).
Data lives in production.db next to this file. Download a copy any time with Team > Download Backup.
"""
import io, json, math, os, secrets, sqlite3, tempfile, datetime as dt
from functools import wraps
from flask import Flask, session, request, redirect, url_for, render_template, flash, send_file
from jinja2 import DictLoader
from markupsafe import Markup
from openpyxl import Workbook
from werkzeug.security import generate_password_hash, check_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE_DIR, "production.db")  # always next to this file, wherever the app is started from


def load_secret_key():
    """Secret key for login sessions: SECRET_KEY env var, or a random key saved once in secret.key."""
    if os.environ.get("SECRET_KEY"):
        return os.environ["SECRET_KEY"]
    path = os.path.join(BASE_DIR, "secret.key")
    if not os.path.exists(path):
        with open(path, "w") as fh:
            fh.write(secrets.token_hex(32))
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass
    with open(path) as fh:
        return fh.read().strip()


app = Flask(__name__)
app.secret_key = load_secret_key()
DAY_HOURS = 8.0  # 100% productivity = this many hours of standard work
LEAVE_TYPES = ["Personal Leave", "Office Holiday", "Optional Holiday"]

# (group, label, hours per unit). Rates marked 0 are NOT known yet - set them on the Rates page.
SEED_TASKS = [
    ("Redraw A", "Very Simple", 0.1), ("Redraw A", "Simple", 0.2),
    ("Redraw A", "Medium", 0.4), ("Redraw A", "Complex", 1.0),
    ("Redraw B", "Very Simple", 0), ("Redraw B", "Simple", 0),
    ("Redraw B", "Medium", 0), ("Redraw B", "Complex", 0),
    ("Relable", "Simple", 0), ("Relable", "Medium", 0),
    ("Revises", "Simple", 0), ("Revises", "Medium", 0),
    ("Prepress", "Conversion", 0), ("Asset Tracker", "Upload", 0),
]


def conn():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c


def init_db():
    c = conn()
    had_clients = bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='clients'").fetchone())
    had_stages = bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='stages'").fetchone())
    c.executescript("""
    CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, name TEXT, pw TEXT, role TEXT);
    CREATE TABLE IF NOT EXISTS tasks(id INTEGER PRIMARY KEY, grp TEXT, label TEXT, rate REAL);
    CREATE TABLE IF NOT EXISTS entries(id INTEGER PRIMARY KEY, user_id INTEGER, day TEXT, client TEXT,
        project TEXT, leave INTEGER, qty TEXT, hours REAL, prod REAL);
    CREATE TABLE IF NOT EXISTS projects(id INTEGER PRIMARY KEY, day TEXT, client TEXT, title TEXT, stage TEXT,
        arts INTEGER, due TEXT, user_id INTEGER, status TEXT, checklist TEXT);
    CREATE TABLE IF NOT EXISTS clients(id INTEGER PRIMARY KEY, name TEXT UNIQUE COLLATE NOCASE);
    CREATE TABLE IF NOT EXISTS stages(id INTEGER PRIMARY KEY, name TEXT UNIQUE COLLATE NOCASE);
    CREATE TABLE IF NOT EXISTS remarks(id INTEGER PRIMARY KEY, project_id INTEGER, user_id INTEGER, day TEXT, text TEXT);
    CREATE TABLE IF NOT EXISTS statuses(id INTEGER PRIMARY KEY, name TEXT UNIQUE COLLATE NOCASE);
    """)
    if "closed" not in [r["name"] for r in c.execute("PRAGMA table_info(projects)")]:
        c.execute("ALTER TABLE projects ADD COLUMN closed INTEGER DEFAULT 0")
        c.execute("ALTER TABLE projects ADD COLUMN closed_day TEXT")
    if not had_clients:  # start the list with the client names already used
        c.execute("""INSERT OR IGNORE INTO clients(name)
                     SELECT DISTINCT trim(client) FROM entries WHERE trim(client) <> ''
                     UNION SELECT DISTINCT trim(client) FROM projects WHERE trim(client) <> ''""")
    if not had_stages:
        c.execute("INSERT OR IGNORE INTO stages(name) SELECT DISTINCT trim(stage) FROM projects WHERE trim(stage) <> ''")
    if not c.execute("SELECT 1 FROM statuses").fetchone():
        c.executemany("INSERT OR IGNORE INTO statuses(name) VALUES(?)", [(x,) for x in STATUSES])
    first = "show_dash" not in [r["name"] for r in c.execute("PRAGMA table_info(tasks)")]
    if first:
        c.execute("ALTER TABLE tasks ADD COLUMN show_dash INTEGER DEFAULT 1")
    if not c.execute("SELECT 1 FROM tasks").fetchone():
        c.executemany("INSERT INTO tasks(grp,label,rate) VALUES(?,?,?)", SEED_TASKS)
        first = True
    if first:  # same as before: Prepress and Revises start hidden from the dashboard
        c.execute("UPDATE tasks SET show_dash=0 WHERE lower(trim(grp)) IN ('prepress','revises')")
    if not c.execute("SELECT 1 FROM users").fetchone():
        c.execute("INSERT INTO users(username,name,pw,role) VALUES('admin','Team Lead',?,'admin')",
                  (generate_password_hash("admin123"),))
    c.commit(); c.close()


def login_required(admin=False):
    def deco(f):
        @wraps(f)
        def wrap(*a, **k):
            if "uid" not in session:
                return redirect(url_for("login"))
            if admin and session.get("role") != "admin":
                return redirect(url_for("workspace"))
            return f(*a, **k)
        return wrap
    return deco


@app.route("/")
def home():
    if "uid" not in session:
        return redirect(url_for("login"))
    return redirect(url_for("dashboard" if session.get("role") == "admin" else "workspace"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        c = conn()
        u = c.execute("SELECT * FROM users WHERE username=?", (request.form["username"].strip(),)).fetchone()
        c.close()
        if u and check_password_hash(u["pw"], request.form["password"]):
            session.update(uid=u["id"], name=u["name"], role=u["role"], weak=(u["role"] == "admin" and request.form["password"] == "admin123"))
            return redirect(url_for("dashboard" if u["role"] == "admin" else "workspace"))
        flash("Wrong username or password.")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/entry", methods=["GET", "POST"])
@login_required()
def entry():
    c = conn()
    tasks = c.execute("SELECT * FROM tasks ORDER BY grp COLLATE NOCASE, id").fetchall()
    if request.method == "POST":
        leave = 1 if request.form.get("leave") else 0
        leave_type = request.form.get("leave_type", "")
        if leave and leave_type not in LEAVE_TYPES:
            c.close()
            flash("Please select the leave type.")
            return redirect(url_for("entry", day=request.form["day"]))
        client = request.form.get("client", "").strip()
        if not leave and client not in client_names():
            c.close()
            flash("Please select a client from the list.")
            return redirect(url_for("entry", day=request.form["day"]))
        qty = {str(t["id"]): 0.0 for t in tasks}
        for tid, n in zip(request.form.getlist("task"), request.form.getlist("qty")):
            if tid in qty and n:
                qty[tid] += float(n)
        hours = 0 if leave else round(sum(qty[str(t["id"])] * t["rate"] for t in tasks), 2)
        c.execute("INSERT INTO entries(user_id,day,client,project,leave,qty,hours,prod) VALUES(?,?,?,?,?,?,?,?)",
                  (session["uid"], request.form["day"], "" if leave else client,
                   leave_type if leave else request.form.get("project", "").strip(), leave,
                   json.dumps(qty), hours, round(hours / DAY_HOURS * 100, 1)))
        c.commit()
        flash("Entry saved.")
        return redirect(url_for("entry", day=request.form["day"]))
    groups = {}
    for t in tasks:
        groups.setdefault(t["grp"], []).append({"id": t["id"], "label": t["label"]})
    day = request.args.get("day") or dt.date.today().isoformat()
    rows = c.execute("SELECT * FROM entries WHERE user_id=? AND day=? ORDER BY id DESC",
                     (session["uid"], day)).fetchall()
    c.close()
    names = {t["id"]: f"{t['grp']} - {t['label']}" for t in tasks}
    mine = []
    for e in rows:
        q = json.loads(e["qty"])
        det = "; ".join(f"{names[int(k)]}: {v:g}" for k, v in q.items() if v and int(k) in names)
        mine.append(dict(id=e["id"], day=e["day"], client=e["client"], project=e["project"], details=det or "-"))
    return render_template("entry.html", groups=groups, mine=mine, day=day, clients=client_names())


@app.route("/entry/delete/<int:eid>", methods=["POST"])
@login_required()
def delete_entry(eid):
    c = conn()
    c.execute("DELETE FROM entries WHERE id=? AND user_id=?", (eid, session["uid"]))
    c.commit(); c.close()
    return redirect(request.referrer or url_for("entry"))


def month_bounds(month):
    first = dt.date.fromisoformat(month + "-01")
    nxt = (first.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    return first.isoformat(), (nxt - dt.timedelta(days=1)).isoformat()


def entry_rows(start, end):
    """Every single entry between two dates (ISO text), with readable process details."""
    c = conn()
    tasks = c.execute("SELECT * FROM tasks ORDER BY grp COLLATE NOCASE, id").fetchall()
    ents = c.execute("""SELECT e.*, u.name FROM entries e JOIN users u ON u.id=e.user_id
                        WHERE e.day BETWEEN ? AND ? ORDER BY u.name, e.day, e.id""", (start, end)).fetchall()
    c.close()
    names = {t["id"]: f"{t['grp']} - {t['label']}" for t in tasks}
    rows = []
    for e in ents:
        q = json.loads(e["qty"])
        det = "; ".join(f"{names[int(k)]}: {v:g}" for k, v in q.items() if v and int(k) in names)
        rows.append(dict(name=e["name"], day=e["day"], client=e["client"], project=e["project"],
                         leave=e["leave"], qty=q, details=det or "-", hours=e["hours"], prod=e["prod"]))
    return rows, tasks


def tone(p):
    """Colour class for a total productivity %."""
    if p > 120:
        return "t-orange"
    if p >= 90:
        return "t-green"
    if p >= 36:
        return "t-yellow"
    if p >= 0.1:
        return "t-red"
    return ""


def people_report(start, end):
    """Entries grouped per person, with a total (hours, productivity) for each person."""
    rows, _ = entry_rows(start, end)
    groups = {}
    for r in rows:
        groups.setdefault(r["name"], []).append(r)
    people = []
    for n, rs in groups.items():
        hrs = sum(x["hours"] for x in rs)
        days = len({x["day"] for x in rs if not x["leave"]})
        prod = round(hrs / (days * DAY_HOURS) * 100, 1) if days else 0
        people.append(dict(name=n, rows=rs, hours=round(hrs, 2), days=days,
                           leave=len({x["day"] for x in rs if x["leave"]}), prod=prod, tone=tone(prod)))
    return people


def initials_of(name):
    return "".join(w[0] for w in (name or "").split()[:2]).upper() or "?"


def week_report(mon):
    """Hours per performer for Mon-Sat of the week starting on `mon`, taken from their production entries."""
    days = [mon + dt.timedelta(days=i) for i in range(6)]
    c = conn()
    users = c.execute("SELECT id, name, username, role FROM users ORDER BY name COLLATE NOCASE").fetchall()
    ents = c.execute("SELECT user_id, day, hours, leave FROM entries WHERE day BETWEEN ? AND ?",
                     (days[0].isoformat(), days[-1].isoformat())).fetchall()
    c.close()
    cell = {}
    for e in ents:
        x = cell.setdefault((e["user_id"], e["day"]), dict(h=0.0, leave=False))
        x["h"] += e["hours"] or 0
        x["leave"] = x["leave"] or bool(e["leave"])
    rows = []
    for u in users:
        cells = [cell.get((u["id"], d.isoformat())) for d in days]
        total = sum(x["h"] for x in cells if x)
        if u["role"] != "member" and not total:
            continue  # admins only appear when they logged hours
        rows.append(dict(id=u["id"], name=u["name"], username=u["username"], cells=cells, total=total))
    return dict(days=[dict(name=d.strftime("%a"), date=d.isoformat()) for d in days], rows=rows,
                team=round(sum(r["total"] for r in rows), 1))


@app.route("/admin")
@login_required(admin=True)
def admin():
    day = request.args.get("date") or dt.date.today().isoformat()
    month = request.args.get("month") or dt.date.today().strftime("%Y-%m")
    today = dt.date.today()
    try:
        ref = dt.date.fromisoformat(request.args.get("week") or "")
    except ValueError:
        ref = today
    mon = ref - dt.timedelta(days=ref.weekday())
    this_mon = today - dt.timedelta(days=today.weekday())
    weeks = [dict(mon=m.isoformat(), label=f"{m:%b %d} – {m + dt.timedelta(days=5):%b %d}", on=(m == mon), current=(m == this_mon))
             for m in (mon - dt.timedelta(days=7), mon, mon + dt.timedelta(days=7))]
    return render_template("admin.html", day=day, month=month, week=mon.isoformat(), weeks=weeks, wk=week_report(mon),
                           day_people=people_report(day, day))


@app.route("/export")
@login_required(admin=True)
def export():
    month = request.args.get("month") or dt.date.today().strftime("%Y-%m")
    start, end = month_bounds(month)
    rows, tasks = entry_rows(start, end)
    wb = Workbook(); ws = wb.active; ws.title = month
    ws.append(["Date", "Name", "Client", "Project"] + [f"{t['grp']} - {t['label']}" for t in tasks] + ["Hours", "Productivity %"])
    for r in rows:
        ws.append([r["day"], r["name"], r["client"], r["project"]] +
                  [r["qty"].get(str(t["id"])) or None for t in tasks] + [r["hours"], r["prod"]])
    ws2 = wb.create_sheet("Summary")
    ws2.append(["Name", "Working days", "Leave days", "Total hours", "Productivity %"])
    for p in people_report(start, end):
        ws2.append([p["name"], p["days"], p["leave"], p["hours"], p["prod"]])
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"productivity_{month}.xlsx")


COLORS = ["#0f9488", "#d97706", "#16a34a", "#dc2626", "#db2777", "#0891b2", "#65a30d", "#92400e"]
MN = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def dashboard_data(fy):
    """Units per month (Apr-Mar financial year) for the categories switched on (eye) on the Rates page."""
    c = conn()
    tasks = c.execute("SELECT id, grp, show_dash FROM tasks ORDER BY grp COLLATE NOCASE, id").fetchall()
    ents = c.execute("SELECT user_id, day, qty FROM entries WHERE day BETWEEN ? AND ?",
                     (f"{fy}-04-01", f"{fy + 1}-03-31")).fetchall()
    c.close()
    groups, grp_of, allg = [], {}, []
    for t in tasks:
        if t["grp"] not in allg:
            allg.append(t["grp"])
        if not t["show_dash"]:
            continue
        grp_of[str(t["id"])] = t["grp"]
        if t["grp"] not in groups:
            groups.append(t["grp"])
    keys = [(f"{fy if m >= 4 else fy + 1}-{m:02d}", m, fy if m >= 4 else fy + 1)
            for m in (4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3)]
    sums = {k: dict.fromkeys(groups, 0) for k, _, _ in keys}
    who = set()
    for e in ents:
        k = e["day"][:7]
        for tid, v in json.loads(e["qty"]).items():
            if v and tid in grp_of and k in sums:
                sums[k][grp_of[tid]] += v
                who.add(e["user_id"])
    months = []
    for k, m, y in keys:
        vals = [sums[k][g] for g in groups]
        months.append(dict(label=f"{MN[m]} {y}", short=f"{MN[m]}'{str(y)[2:]}", vals=vals, total=sum(vals)))
    peak = max(months, key=lambda x: x["total"])
    if peak["total"]:
        peak["peak"] = True
    gtotals = {g: sum(m["vals"][i] for m in months) for i, g in enumerate(groups)}
    total = sum(gtotals.values())
    return dict(groups=groups, colors=[COLORS[allg.index(g) % len(COLORS)] for g in groups], months=months,
                halves=[dict(title="Month (H1)", rows=months[:6]), dict(title="Month (H2)", rows=months[6:])],
                gtotals=gtotals, total=total, active=sum(1 for m in months if m["total"]) or 1,
                people=len(who), per_person=total / len(who) if who else 0)


def chart_svg(d):
    W, H, L, T, B = 780, 320, 52, 26, 36
    mx = max([m["total"] for m in d["months"]] + [1])
    step = 10 ** (len(str(int(mx))) - 1)
    top = math.ceil(mx * 1.05 / step) * step
    ph, slot = H - T - B, (W - L - 10) / 12
    bw = slot * 0.6
    out = [f'<svg viewBox="0 0 {W} {H}" style="width:100%;min-width:560px;height:auto" role="img" aria-label="Monthly deliverable volume">']
    for i in range(5):
        v = top * i / 4
        y = T + ph - ph * v / top
        out.append(f'<line x1="{L}" x2="{W - 10}" y1="{y:.1f}" y2="{y:.1f}" stroke="#e4e7ec"/>'
                   f'<text x="{L - 6}" y="{y + 4:.1f}" font-size="11" text-anchor="end" fill="#667085">{v:,.0f}</text>')
    for i, m in enumerate(d["months"]):
        x = L + slot * i + (slot - bw) / 2
        base = T + ph
        for j, v in enumerate(m["vals"]):
            if v:
                h = ph * v / top
                base -= h
                out.append(f'<rect x="{x:.1f}" y="{base:.1f}" width="{bw:.1f}" height="{h:.1f}" fill="{d["colors"][j]}"/>')
        if m["total"]:
            out.append(f'<text x="{x + bw / 2:.1f}" y="{base - 5:.1f}" font-size="11" text-anchor="middle" fill="#1c2430">{m["total"]:,.0f}</text>')
        out.append(f'<text x="{x + bw / 2:.1f}" y="{H - 14}" font-size="11" text-anchor="middle" fill="#667085">{m["short"]}</text>')
    out.append("</svg>")
    return Markup("".join(out))


STATUSES = ["YTS", "WIP", "In QC", "Moved to Pagination", "Completed"]
CORE_STATUSES = ("YTS", "WIP", "Completed")  # the workflow relies on these, so they cannot be deleted
PERF_COLORS = ["#4f46e5", "#059669", "#d97706", "#9333ea", "#e11d48", "#0891b2"]


def parse_arts(f):
    """Number of artworks, or None when it is not known yet (YTC)."""
    if f.get("arts_mode") == "YTC":
        return None
    try:
        return max(1, int(float(f.get("arts") or 1)))
    except ValueError:
        return 1


def due_info(p):
    """(kind, text) when a not-yet-completed project is overdue or due within 3 days."""
    if p.get("status") == "Completed" or p.get("closed") or not p.get("due"):
        return None
    try:
        n = (dt.date.fromisoformat(p["due"]) - dt.date.today()).days
    except ValueError:
        return None
    if n < 0:
        return "over", f"Overdue by {-n} day{'' if n == -1 else 's'}"
    if n == 0:
        return "today", "Due today"
    if n <= 3:
        return "soon", f"Due in {n} day{'' if n == 1 else 's'}"
    return None


def dflag(p):
    i = due_info(p)
    return Markup(f'<div><span class="due d-{i[0]}">{i[1]}</span></div>') if i else ""


def team_members():
    c = conn()
    rows = c.execute("SELECT id, name FROM users WHERE role='member' ORDER BY name COLLATE NOCASE").fetchall()
    c.close()
    return rows


def shift_month(ym, k):
    i = int(ym[:4]) * 12 + int(ym[5:7]) - 1 + k
    return f"{i // 12}-{i % 12 + 1:02d}"


def month_name(ym, fmt="%b %Y"):
    return dt.date(int(ym[:4]), int(ym[5:7]), 1).strftime(fmt)


def project_overview(month, basis):
    """Everything the project sections at the top of the Dashboard need."""
    c = conn()
    allp = [dict(r) for r in c.execute("""SELECT p.*, COALESCE(u.name, 'Unassigned') AS who FROM projects p
                                          LEFT JOIN users u ON u.id = p.user_id ORDER BY p.due, p.id""")]
    rmap = {}
    for r in c.execute("""SELECT r.id, r.project_id, r.day, r.text, COALESCE(u.name, 'Unknown') AS who FROM remarks r
                          LEFT JOIN users u ON u.id = r.user_id ORDER BY r.day DESC, r.id DESC"""):
        rmap.setdefault(r["project_id"], []).append(dict(id=r["id"], day=r["day"], text=r["text"], who=r["who"]))
    for p in allp:
        p["remarks"] = rmap.get(p["id"], [])
    c.close()
    arts = lambda ps: sum(p["arts"] or 0 for p in ps)
    wip = [p for p in allp if p["status"] == "WIP"]
    yts = [p for p in allp if p["status"] == "YTS"]
    rev = [p for p in allp if p["status"] not in CORE_STATUSES]
    work = []
    for u in team_members():
        mine = [p for p in allp if p["user_id"] == u["id"]]
        w = arts([p for p in mine if p["status"] == "WIP"])
        y = arts([p for p in mine if p["status"] == "YTS"])
        r = arts([p for p in mine if p["status"] not in CORE_STATUSES])
        work.append(dict(id=u["id"], name=u["name"], wip=w, yts=y, rev=r, total=w + y + r))
    mx = max([w["total"] for w in work] + [1])
    for w in work:
        w.update(pw=w["wip"] * 100 / mx, py=w["yts"] * 100 / mx, pr=w["rev"] * 100 / mx)
    aw, ay, ar = arts(wip), arts(yts), arts(rev)
    tot = aw + ay + ar
    pw = round(aw * 100 / tot) if tot else 0
    py = round(ay * 100 / tot) if tot else 0
    pr = max(0, 100 - pw - py) if tot else 0
    al = []
    for p in allp:
        i = due_info(p)
        if i:
            al.append(dict(p, kind=i[0], text=i[1], days=(dt.date.fromisoformat(p["due"]) - dt.date.today()).days))
    al.sort(key=lambda a: a["days"])
    key = "due" if basis == "due" else "day"
    log = sorted((p for p in allp if (p[key] or "").startswith(month)), key=lambda p: (p["day"], p["id"]))
    return dict(workload=work, wip=wip, yts=yts, wip_arts=aw, yts_arts=ay, rev_arts=ar, total=tot,
                pct=dict(wip=pw, yts=py, rev=pr), log=log, alerts=al[:10], n_alert=len(al), n_over=sum(1 for a in al if a["kind"] == "over"),
                n_soon=sum(1 for a in al if a["kind"] != "over"), log_arts=arts(log),
                log_done=sum(1 for p in log if p["status"] == "Completed"))


@app.route("/project/add", methods=["POST"])
@login_required(admin=True)
def project_add():
    f = request.form
    if f["client"].strip() not in client_names():
        flash("Please select a client from the list. Clients are created under Categories.")
        return redirect(url_for("dashboard"))
    if f.get("stage", "").strip() not in stage_names():
        flash("Please select a stage from the list. Stages are created under Categories.")
        return redirect(url_for("dashboard"))
    valid = {m["id"]: m["name"] for m in team_members()}
    ids = [i for i in dict.fromkeys(int(x) for x in f.getlist("user_ids") if x.isdigit()) if i in valid]
    if not ids:
        flash("Please select at least one performer.")
        return redirect(url_for("dashboard"))
    total = parse_arts(f)
    if total is None:
        counts = [None] * len(ids)
    elif len(ids) == 1:
        counts = [total]
    else:
        try:
            counts = [int(f.get(f"split_{i}", "0")) for i in ids]
        except ValueError:
            counts = [0]
        if min(counts) < 1 or sum(counts) != total:
            flash(f"Split the {total} artworks between the selected performers (at least 1 each) so the total matches No. of art.")
            return redirect(url_for("dashboard"))
    remark = f.get("remark", "").strip()[:500]
    c = conn()
    for uid, n in zip(ids, counts):
        cur = c.execute("INSERT INTO projects(day,client,title,stage,arts,due,user_id,status,checklist) VALUES(?,?,?,?,?,?,?,'YTS','')",
                        (f["day"], f["client"].strip(), f["title"].strip(), f["stage"].strip(), n, f["due"], uid))
        if remark:
            c.execute("INSERT INTO remarks(project_id,user_id,day,text) VALUES(?,?,?,?)",
                      (cur.lastrowid, session["uid"], dt.date.today().isoformat(), remark))
    c.commit(); c.close()
    flash("Project assigned. Status: YTS." if len(ids) == 1 else
          f"Project assigned to {len(ids)} performers ({', '.join(valid[i] for i in ids)}). Status: YTS.")
    return redirect(url_for("dashboard"))


@app.route("/project/edit/<int:pid>", methods=["GET", "POST"])
@login_required(admin=True)
def project_edit(pid):
    c = conn()
    p = c.execute("SELECT * FROM projects WHERE id=?", (pid,)).fetchone()
    if not p:
        c.close()
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        f = request.form
        status = f["status"] if f["status"] in status_names() else "YTS"
        check = f.get("checklist", "") if f.get("checklist", "") in ("Yes", "N/A") else ""
        closed = p["closed"] if status == "Completed" else 0
        c.execute("""UPDATE projects SET day=?, due=?, client=?, stage=?, title=?, arts=?, user_id=?, status=?, checklist=?,
                     closed=?, closed_day=? WHERE id=?""",
                  (f["day"], f["due"], f["client"].strip(), f["stage"].strip(), f["title"].strip(),
                   parse_arts(f), int(f["user_id"]), status, check,
                   closed, p["closed_day"] if closed else None, pid))
        c.commit(); c.close()
        flash("Project updated.")
        return redirect(url_for("dashboard"))
    c.close()
    team = team_members()
    return render_template("project_edit.html", p=dict(p), members=team, statuses=status_names(),
                           known=any(m["id"] == p["user_id"] for m in team), clients=client_names(), stages=stage_names())


@app.route("/project/export")
@login_required(admin=True)
def project_export():
    month = "".join(ch for ch in (request.args.get("month") or dt.date.today().strftime("%Y-%m")) if ch.isdigit() or ch == "-")
    basis = "due" if request.args.get("basis") == "due" else "day"
    ov = project_overview(month, basis)
    wb = Workbook(); ws = wb.active; ws.title = month or "Log"
    ws.append(["Entry Date", "Client", "Project Title", "Stage", "No. of Art", "Due Date", "Assigned Performer", "Checklist", "Current Status", "Remarks"])
    for p in ov["log"]:
        ws.append([p["day"], p["client"], p["title"], p["stage"], p["arts"] or "YTC", p["due"], p["who"], p["checklist"] or "",
                   "Completed (Closed)" if p["status"] == "Completed" and p["closed"] else p["status"],
                   "\n".join(f"{r['day']} ({r['who']}): {r['text']}" for r in p["remarks"])])
    ws.append([])
    ws.append(["Total artworks", "", "", "", ov["log_arts"]])
    ws.append(["Completed titles", "", "", "", ov["log_done"]])
    for col, w in zip("ABCDEFGHIJ", (12, 22, 32, 16, 11, 12, 22, 10, 20, 60)):
        ws.column_dimensions[col].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"production_report_{month}_{'by_due_date' if basis == 'due' else 'by_entry_date'}.xlsx")


@app.route("/project/delete/<int:pid>", methods=["POST"])
@login_required(admin=True)
def project_delete(pid):
    c = conn()
    c.execute("DELETE FROM projects WHERE id=?", (pid,))
    c.execute("DELETE FROM remarks WHERE project_id=?", (pid,))
    c.commit(); c.close()
    flash("Project entry deleted.")
    return redirect(url_for("dashboard"))


@app.route("/dashboard")
@login_required(admin=True)
def dashboard():
    t = dt.date.today()
    cur = t.year if t.month >= 4 else t.year - 1
    fy = int(request.args.get("fy") or cur)
    d = dashboard_data(fy)
    this = t.strftime("%Y-%m")
    month = request.args.get("month") or this
    try:
        dt.date.fromisoformat(month + "-01")
    except ValueError:
        month = this
    basis = "due" if request.args.get("basis") == "due" else "day"
    return render_template("dashboard.html", d=d, fy=fy, chart=chart_svg(d),
                           fys=sorted(set(range(cur - 3, cur + 1)) | {fy}),
                           ov=project_overview(month, basis), month=month, basis=basis,
                           month_title=month_name(month, "%B %Y"), members=team_members(), clients=client_names(), stages=stage_names(),
                           qmonths=[dict(ym=shift_month(this, k), label=month_name(shift_month(this, k))) for k in (-1, 0, 1)],
                           today=t.isoformat(), due_default=(t + dt.timedelta(days=7)).isoformat())


@app.route("/backup")
@login_required(admin=True)
def backup():
    """Download a consistent copy of the whole database."""
    fd, tmp = tempfile.mkstemp(suffix=".db")
    os.close(fd)
    try:
        src, dst = sqlite3.connect(DB), sqlite3.connect(tmp)
        src.backup(dst)
        src.close(); dst.close()
        with open(tmp, "rb") as fh:
            data = io.BytesIO(fh.read())
    finally:
        os.remove(tmp)
    return send_file(data, as_attachment=True, mimetype="application/octet-stream",
                     download_name=f"production_backup_{dt.date.today().isoformat()}.db")


@app.route("/team", methods=["GET", "POST"])
@login_required(admin=True)
def team():
    c = conn()
    if request.method == "POST":
        try:
            c.execute("INSERT INTO users(username,name,pw,role) VALUES(?,?,?,?)",
                      (request.form["username"].strip(), request.form["name"].strip(),
                       generate_password_hash(request.form["password"]), request.form["role"]))
            c.commit(); flash("User added.")
        except sqlite3.IntegrityError:
            flash("That username already exists.")
    users = c.execute("SELECT id, username, name, role FROM users ORDER BY id").fetchall()
    c.close()
    return render_template("team.html", users=users)


@app.route("/team/edit/<int:uid>", methods=["GET", "POST"])
@login_required(admin=True)
def team_edit(uid):
    c = conn()
    u = c.execute("SELECT id, username, name, role FROM users WHERE id=?", (uid,)).fetchone()
    if not u:
        c.close()
        return redirect(url_for("team"))
    if request.method == "POST":
        role, name = request.form["role"], request.form["name"].strip()
        other_admins = c.execute("SELECT COUNT(*) FROM users WHERE role='admin' AND id<>?", (uid,)).fetchone()[0]
        if u["role"] == "admin" and role != "admin" and other_admins == 0:
            flash("There must be at least one admin.")
        else:
            try:
                c.execute("UPDATE users SET name=?, username=?, role=? WHERE id=?",
                          (name, request.form["username"].strip(), role, uid))
                if request.form.get("password"):
                    c.execute("UPDATE users SET pw=? WHERE id=?", (generate_password_hash(request.form["password"]), uid))
                c.commit(); c.close()
                if uid == session["uid"]:
                    session.update(name=name, role=role)
                    if request.form.get("password") and request.form["password"] != "admin123":
                        session.pop("weak", None)
                flash("User updated.")
                return redirect(url_for("team"))
            except sqlite3.IntegrityError:
                flash("That username already exists.")
    c.close()
    return render_template("team_edit.html", u=u)


@app.route("/team/delete/<int:uid>", methods=["POST"])
@login_required(admin=True)
def team_delete(uid):
    if uid == session["uid"]:
        flash("You cannot delete your own account.")
    else:
        c = conn()
        c.execute("DELETE FROM entries WHERE user_id=?", (uid,))
        c.execute("DELETE FROM users WHERE id=?", (uid,))
        c.commit(); c.close()
        flash("User and their entries deleted.")
    return redirect(url_for("team"))


def client_names():
    c = conn()
    names = [r["name"] for r in c.execute("SELECT name FROM clients ORDER BY name COLLATE NOCASE")]
    c.close()
    return names


@app.route("/clients", methods=["GET", "POST"])
@login_required(admin=True)
def clients():
    if request.method == "POST":
        name = request.form["name"].strip()
        c = conn()
        try:
            if name:
                c.execute("INSERT INTO clients(name) VALUES(?)", (name,))
                c.commit()
                flash("Client added.")
        except sqlite3.IntegrityError:
            flash("That client already exists.")
        c.close()
    return redirect(url_for("categories", open="clients") + "#clients")


def stage_names():
    c = conn()
    names = [r["name"] for r in c.execute("SELECT name FROM stages ORDER BY name COLLATE NOCASE")]
    c.close()
    return names


@app.route("/stages", methods=["GET", "POST"])
@login_required(admin=True)
def stages():
    if request.method == "POST":
        name = request.form["name"].strip()
        c = conn()
        try:
            if name:
                c.execute("INSERT INTO stages(name) VALUES(?)", (name,))
                c.commit()
                flash("Stage added.")
        except sqlite3.IntegrityError:
            flash("That stage already exists.")
        c.close()
    return redirect(url_for("categories", open="stages") + "#stages")


@app.route("/stages/delete/<int:sid>", methods=["POST"])
@login_required(admin=True)
def stages_delete(sid):
    c = conn()
    c.execute("DELETE FROM stages WHERE id=?", (sid,))
    c.commit(); c.close()
    flash("Stage deleted.")
    return redirect(url_for("categories", open="stages") + "#stages")


def status_names():
    c = conn()
    names = [r["name"] for r in c.execute("SELECT name FROM statuses ORDER BY (lower(name)='completed'), id")]
    c.close()
    return names


@app.route("/statuses", methods=["GET", "POST"])
@login_required(admin=True)
def statuses():
    if request.method == "POST":
        name = request.form["name"].strip()
        c = conn()
        try:
            if name:
                c.execute("INSERT INTO statuses(name) VALUES(?)", (name,))
                c.commit()
                flash("Status added. Users can now select it on their Active Assigned Projects.")
        except sqlite3.IntegrityError:
            flash("That status already exists.")
        c.close()
    return redirect(url_for("categories", open="statuses") + "#statuses")


@app.route("/statuses/delete/<int:sid>", methods=["POST"])
@login_required(admin=True)
def statuses_delete(sid):
    c = conn()
    r = c.execute("SELECT name FROM statuses WHERE id=?", (sid,)).fetchone()
    if r and r["name"].lower() in {x.lower() for x in CORE_STATUSES}:
        flash(f"{r['name']} is part of the workflow and cannot be deleted.")
    elif r:
        c.execute("DELETE FROM statuses WHERE id=?", (sid,))
        c.commit()
        flash("Status deleted.")
    c.close()
    return redirect(url_for("categories", open="statuses") + "#statuses")


def back_to_log():
    return url_for("dashboard", month=request.values.get("month") or None, basis=request.values.get("basis") or None,
                   fy=request.values.get("fy") or None) + "#mlog"


@app.route("/remark/add/<int:pid>", methods=["POST"])
@login_required(admin=True)
def remark_add(pid):
    text = request.form.get("remark", "").strip()[:500]
    c = conn()
    if text and c.execute("SELECT 1 FROM projects WHERE id=?", (pid,)).fetchone():
        c.execute("INSERT INTO remarks(project_id,user_id,day,text) VALUES(?,?,?,?)",
                  (pid, session["uid"], dt.date.today().isoformat(), text))
        c.commit()
        flash("Remark added.")
    c.close()
    return redirect(back_to_log())


@app.route("/remark/edit/<int:rid>", methods=["GET", "POST"])
@login_required(admin=True)
def remark_edit(rid):
    c = conn()
    r = c.execute("""SELECT r.*, COALESCE(u.name, 'Unknown') AS who, p.title FROM remarks r
                     LEFT JOIN users u ON u.id = r.user_id LEFT JOIN projects p ON p.id = r.project_id WHERE r.id=?""", (rid,)).fetchone()
    if r and request.method == "POST":
        text = request.form.get("remark", "").strip()[:500]
        if text:
            c.execute("UPDATE remarks SET text=? WHERE id=?", (text, rid))
            c.commit()
            flash("Remark updated.")
    c.close()
    if not r or request.method == "POST":
        return redirect(back_to_log())
    return render_template("remark_edit.html", r=dict(r), back=back_to_log())


@app.route("/remark/delete/<int:rid>", methods=["POST"])
@login_required(admin=True)
def remark_delete(rid):
    c = conn()
    c.execute("DELETE FROM remarks WHERE id=?", (rid,))
    c.commit(); c.close()
    flash("Remark deleted.")
    return redirect(back_to_log())


@app.route("/categories")
@login_required(admin=True)
def categories():
    c = conn()
    cl = c.execute("SELECT id, name FROM clients ORDER BY name COLLATE NOCASE").fetchall()
    tasks = c.execute("SELECT * FROM tasks ORDER BY grp COLLATE NOCASE, id").fetchall()
    st = c.execute("SELECT id, name FROM stages ORDER BY name COLLATE NOCASE").fetchall()
    status_list = [dict(id=r["id"], name=r["name"], locked=r["name"].lower() in {x.lower() for x in CORE_STATUSES})
                   for r in c.execute("SELECT id, name FROM statuses ORDER BY (lower(name)='completed'), id")]
    c.close()
    return render_template("categories.html", clients=cl, tasks=tasks, stages=st, groups=sorted({t["grp"] for t in tasks}),
                           op=request.args.get("open", ""), status_list=status_list)


@app.route("/clients/delete/<int:cid>", methods=["POST"])
@login_required(admin=True)
def clients_delete(cid):
    c = conn()
    c.execute("DELETE FROM clients WHERE id=?", (cid,))
    c.commit(); c.close()
    flash("Client deleted.")
    return redirect(url_for("clients"))


@app.route("/workspace")
@login_required()
def workspace():
    if session.get("role") == "admin":
        return redirect(url_for("dashboard"))
    this = dt.date.today().strftime("%Y-%m")
    cm = request.args.get("cm") or this
    if cm != "ALL":
        try:
            dt.date.fromisoformat(cm + "-01")
        except ValueError:
            cm = this
    c = conn()
    mine = [dict(r) for r in c.execute("SELECT * FROM projects WHERE user_id=? ORDER BY due, id", (session["uid"],))]
    rem = {}
    for r in c.execute("""SELECT r.project_id, r.day, r.text, COALESCE(u.name, 'Unknown') AS who FROM remarks r
                          JOIN projects p ON p.id = r.project_id LEFT JOIN users u ON u.id = r.user_id
                          WHERE p.user_id=? ORDER BY r.day DESC, r.id DESC""", (session["uid"],)):
        rem.setdefault(r["project_id"], []).append(dict(day=r["day"], text=r["text"], who=r["who"]))
    c.close()
    active = [p for p in mine if not p["closed"]]
    ref = lambda p: p["closed_day"] or p["due"] or p["day"] or ""
    closed = sorted((p for p in mine if p["closed"] and (cm == "ALL" or ref(p).startswith(cm))), key=ref, reverse=True)
    infos = [due_info(p) for p in active]
    return render_template("workspace.html", remarks=rem, active=active, n_over=sum(1 for i in infos if i and i[0] == "over"),
                           n_soon=sum(1 for i in infos if i and i[0] != "over"), closed=closed, cm=cm, statuses=status_names(),
                           closed_arts=sum(p["arts"] or 0 for p in closed), name=session["name"],
                           cm_title="" if cm == "ALL" else month_name(cm, "%B %Y"),
                           qmonths=[dict(ym=shift_month(this, k), label=month_name(shift_month(this, k))) for k in (-2, -1, 0)])


def own_open_project(c, pid):
    return c.execute("SELECT * FROM projects WHERE id=? AND user_id=? AND COALESCE(closed, 0)=0",
                     (pid, session["uid"])).fetchone()


@app.route("/workspace/status/<int:pid>", methods=["POST"])
@login_required()
def workspace_status(pid):
    c = conn()
    p, st = own_open_project(c, pid), request.form.get("status")
    if p and st in status_names():
        c.execute("UPDATE projects SET status=?, checklist=CASE WHEN ?='Completed' THEN checklist ELSE '' END WHERE id=?",
                  (st, st, pid))
        c.commit()
        flash("Status set to Completed. Select the Checklist (Yes / N/A) to enable Close." if st == "Completed"
              else f"Updated \"{p['title']}\" status to {st}.")
    c.close()
    return redirect(url_for("workspace") + "#active")


@app.route("/workspace/checklist/<int:pid>", methods=["POST"])
@login_required()
def workspace_checklist(pid):
    c = conn()
    p, v = own_open_project(c, pid), request.form.get("checklist", "")
    if p and p["status"] == "Completed" and v in ("", "Yes", "N/A"):
        c.execute("UPDATE projects SET checklist=? WHERE id=?", (v, pid))
        c.commit()
        if v:
            flash(f"Checklist set to {v}. The Close button is now enabled.")
    c.close()
    return redirect(url_for("workspace") + "#active")


@app.route("/workspace/remark/<int:pid>", methods=["POST"])
@login_required()
def workspace_remark(pid):
    c = conn()
    p, text = own_open_project(c, pid), request.form.get("remark", "").strip()[:500]
    if p and text:
        c.execute("INSERT INTO remarks(project_id,user_id,day,text) VALUES(?,?,?,?)",
                  (pid, session["uid"], dt.date.today().isoformat(), text))
        c.commit()
        flash("Remark added. The admin can see it on the Dashboard.")
    c.close()
    return redirect(url_for("workspace") + "#active")


@app.route("/workspace/close/<int:pid>", methods=["POST"])
@login_required()
def workspace_close(pid):
    c = conn()
    p = own_open_project(c, pid)
    if p and p["status"] == "Completed" and p["checklist"] in ("Yes", "N/A"):
        c.execute("UPDATE projects SET closed=1, closed_day=? WHERE id=?", (dt.date.today().isoformat(), pid))
        c.commit()
        flash(f"Closed \"{p['title']}\". It moved to your Completed Archive.")
    c.close()
    return redirect(url_for("workspace") + "#active")


@app.route("/rates", methods=["GET", "POST"])
@login_required(admin=True)
def rates():
    if request.method == "POST":
        c = conn()
        if request.form.get("delete"):
            c.execute("DELETE FROM tasks WHERE id=?", (int(request.form["delete"]),))
            flash("Category deleted.")
        elif request.form.get("action") == "add":
            grp, label = request.form["grp"].strip(), request.form["label"].strip()
            if grp and label:
                c.execute("INSERT INTO tasks(grp,label,rate) VALUES(?,?,?)",
                          (grp, label, float(request.form.get("rate") or 0)))
                flash("Category added.")
        else:
            for k, v in request.form.items():
                if k[0] == "r" and k[1:].isdigit():
                    c.execute("UPDATE tasks SET rate=? WHERE id=?", (float(v or 0), int(k[1:])))
            if request.form.get("toggle"):
                c.execute("UPDATE tasks SET show_dash = 1 - COALESCE(show_dash, 1) WHERE id=?",
                          (int(request.form["toggle"]),))
                flash("Dashboard view updated.")
            else:
                flash("Rates saved. New entries use them; old entries keep their hours.")
        c.commit()
        c.close()
    return redirect(url_for("categories", open="rates") + "#rates")


BASE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1"><title>Artwork Production Tracker</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
:root{--bg:#f8fafc;--ink:#0f172a;--mute:#64748b;--line:#e2e8f0;--acc:#4f46e5;--card:#fff}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 'Inter',-apple-system,BlinkMacSystemFont,system-ui,sans-serif;-webkit-font-smoothing:antialiased;font-variant-numeric:tabular-nums}::selection{background:#e0e7ff;color:#312e81}
header{position:sticky;top:0;z-index:30;background:rgba(255,255,255,.95);backdrop-filter:blur(8px);border-bottom:1px solid var(--line);box-shadow:0 1px 2px rgba(15,23,42,.04)}
.hwrap{max-width:1240px;margin:0 auto;padding:.7rem 1rem;display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:.8rem}
.brand{display:flex;align-items:center;gap:.75rem}.brand .bi{width:40px;height:40px;border-radius:12px;background:#0f172a;color:#818cf8;display:flex;align-items:center;justify-content:center}
.brand h1{margin:0;font-size:1.08rem;font-weight:800;letter-spacing:-.01em;line-height:1.2}.brand p{margin:0;font-size:.75rem;color:var(--mute)}
.tabs{display:inline-flex;flex-wrap:wrap;gap:2px;background:#f1f5f9;border:1px solid var(--line);border-radius:12px;padding:4px}
.tabs a{padding:.45rem .85rem;border-radius:9px;font-weight:600;font-size:.84rem;color:#475569;text-decoration:none}.tabs a:hover{color:var(--ink)}
.tabs a.on{background:#0f172a;color:#fff;box-shadow:0 1px 2px rgba(15,23,42,.15)}
main{max-width:1240px;margin:1.5rem auto;padding:0 1rem 7rem}
.foot{position:fixed;left:14px;right:14px;bottom:12px;display:flex;align-items:center;justify-content:space-between;mix-blend-mode:multiply;pointer-events:none}
.wm{color:#98a2b3;font-size:1rem;letter-spacing:.05em;user-select:none}.corner{width:220px}
@media(max-width:600px){.corner{width:140px}}h1{font-size:1.5rem;margin:.2rem 0 1rem}
h2{font-size:1.05rem;margin:1.2rem 0 .5rem}
.card{background:var(--card);border:1px solid var(--line);border-radius:16px;box-shadow:0 1px 2px rgba(15,23,42,.05);padding:1.1rem;margin-bottom:1rem}
label{display:block;font-size:.75rem;font-weight:700;color:#334155}label input,label select{margin-top:.25rem}
input,select{font:inherit;font-size:.9rem;font-weight:500;padding:.5rem .75rem;border:1px solid #cbd5e1;border-radius:12px;width:100%;background:#fff;color:var(--ink)}
select:disabled{background:#f1f5f9;color:#94a3b8;cursor:not-allowed;opacity:.8}
input:focus,select:focus,button:focus-visible,a:focus-visible{outline:2px solid var(--acc);outline-offset:1px}
.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:.8rem}
.qty{grid-template-columns:repeat(auto-fit,minmax(110px,1fr))}
button,.btn{font:inherit;font-size:.85rem;font-weight:700;background:var(--acc);color:#fff;border:0;border-radius:12px;padding:.55rem 1.1rem;cursor:pointer;text-decoration:none;display:inline-block}
button:hover,.btn:hover{filter:brightness(.92)}button:disabled:hover{filter:none}
button.link{background:none;color:#a33;padding:0}
table{width:100%;border-collapse:collapse;font-size:.88rem}th,td{text-align:left;padding:.65rem .75rem;border-bottom:1px solid #f1f5f9}
th{color:#64748b;font-weight:700;font-size:.68rem;text-transform:uppercase;letter-spacing:.06em;background:#f8fafc;border-bottom:1px solid var(--line)}
tr:hover>td{background:#f8fafc}
.msg{background:#eef2ff;border:1px solid #c7d2fe;color:#3730a3;font-weight:500;padding:.65rem .9rem;border-radius:12px;margin-bottom:1rem}
.chk{display:flex;gap:.5rem;align-items:center;color:var(--ink)}.chk input{width:auto}
.scroll{overflow-x:auto}.bar{height:8px;background:var(--line);border-radius:4px;min-width:80px}.bar i{display:block;height:100%;background:var(--acc);border-radius:4px}
.icon{display:inline-block;font-size:1.15rem;line-height:1;padding:.35rem .5rem;border-radius:4px;background:none;color:#a33;text-decoration:none}
.icon:hover{background:#ececec}.icon.edit,.icon.eye{color:var(--acc)}.icon.eye.off{color:#98a2b3}
table.report{table-layout:fixed;min-width:760px}table.report td{overflow-wrap:anywhere}
.t-green{color:#168a3a!important}.t-orange{color:#e8710a!important}.t-yellow{color:#c99700!important}.t-red{color:#d3202f!important}
table.report tr:last-child th{font-weight:700;font-size:.92rem;text-transform:none;letter-spacing:0;color:var(--ink);background:#f8fafc}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:.7rem;margin:1rem 0}
.kpi{background:color-mix(in srgb,var(--c) 9%,#fff);border:1px solid var(--line);border-top:4px solid var(--c);border-radius:12px;padding:.7rem .9rem}
.kpi small{display:block;font-weight:700;color:#475467}.kpi b{display:block;font-size:1.9rem;line-height:1.25;color:var(--c)}.kpi span{font-size:.85rem;color:var(--mute)}
.sw{display:inline-block;width:12px;height:12px;margin-right:.35rem;vertical-align:-1px}
.halves{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:1rem}
table.dash th{background:#1f3a8a;color:#fff}table.dash tr+tr th{background:none;color:var(--ink);text-transform:none;font-size:.9rem;letter-spacing:0}
table.dash .n{text-align:right}table.dash tr.peak th,table.dash tr.peak td{background:#fff3c4;font-weight:700}
.pill{display:inline-block;padding:.1rem .55rem;border-radius:8px;font-size:.78rem;font-weight:700;border:1px solid #e2e8f0;background:#f1f5f9;color:#334155;white-space:nowrap}
.s-YTS{background:#eef2ff;color:#4338ca;border-color:#c7d2fe}.s-WIP{background:#fffbeb;color:#92400e;border-color:#fde68a}
.s-In-QC{background:#faf5ff;color:#7e22ce;border-color:#e9d5ff}.s-Moved-to-Pagination{background:#f0f9ff;color:#0369a1;border-color:#bae6fd}
.s-Completed,.s-Yes{background:#ecfdf5;color:#047857;border-color:#a7f3d0}.s-NA{background:#f2f4f7;color:#475467;border-color:var(--line)}
.dot{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:.4rem;vertical-align:0}
.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:1rem;margin-bottom:1rem}.two>.card{margin:0}
.qh{display:flex;align-items:center;padding:.7rem 1rem;border-bottom:1px solid var(--line)}.qh b{font-size:.98rem}
.track{display:flex;height:14px;background:#eef0f3;border-radius:7px;overflow:hidden}.track i{display:block;height:100%}
table.proj td{vertical-align:top}.stage{font-size:.75rem;background:#f2f4f7;border:1px solid var(--line);border-radius:5px;padding:0 .35rem;margin-left:.3rem}
.sub{color:var(--mute);font-size:.85rem}.qm{display:inline-flex;gap:.25rem;background:#e9ecef;border-radius:8px;padding:.2rem}
.qm a{padding:.3rem .7rem;border-radius:6px;text-decoration:none;color:var(--ink);font-size:.9rem}.qm a.on{background:var(--acc);color:#fff}
.sumbar{display:flex;justify-content:space-between;flex-wrap:wrap;gap:.5rem;background:#f2f4f7;border:1px solid var(--line);border-radius:12px;padding:.5rem .8rem;margin:.8rem 0;font-size:.92rem}
.wsh{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:.8rem;padding:1rem 1.2rem;border-bottom:1px solid var(--line);background:rgba(248,250,252,.8)}
table.ws td{vertical-align:middle}.sel{min-width:150px;font-weight:700}
.closebtn{background:#059669}.closebtn:disabled{background:#f1f5f9;color:#94a3b8;border:1px solid var(--line);cursor:not-allowed;opacity:.8}
.arch{background:#064e3b;color:#fff;padding:1rem 1.2rem;display:flex;flex-wrap:wrap;justify-content:space-between;gap:1rem;align-items:center}
.ai{width:36px;height:36px;border-radius:12px;background:rgba(16,185,129,.2);border:1px solid rgba(52,211,153,.3);color:#6ee7b7;display:flex;align-items:center;justify-content:center;font-weight:800}
.qm.dark{background:#022c22;border-color:#047857}.qm.dark a{color:#a7f3d0}.qm.dark a.on{background:#059669;color:#fff}
.due{display:inline-block;margin-top:.2rem;padding:.05rem .45rem;border-radius:6px;font-size:.7rem;font-weight:700;white-space:normal;max-width:100%;overflow-wrap:anywhere;line-height:1.25;text-align:center}
.d-over{background:#fee2e2;color:#b91c1c}.d-today{background:#ffedd5;color:#c2410c}.d-soon{background:#fef3c7;color:#92400e}
.alertbox{background:#fff7ed;border-color:#fed7aa}.alertbox .alist{margin-top:.5rem;font-size:.88rem;line-height:1.8}
.alertstrip{padding:.55rem 1.2rem;background:#fff7ed;border-bottom:1px solid #fed7aa;color:#9a3412;font-size:.85rem;font-weight:600}
.combo{display:flex;gap:.4rem}.combo select{width:6.4rem;flex:none}
.fl{font-size:.75rem;font-weight:700;color:#334155}
.ms{position:relative;margin-top:.25rem}.ms summary{list-style:none;cursor:pointer;border:1px solid #cbd5e1;border-radius:12px;padding:.5rem .75rem;background:#fff;font-size:.9rem;font-weight:500;color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;padding-right:1.8rem;position:relative}
.ms summary::-webkit-details-marker{display:none}.ms summary::after{content:"";position:absolute;right:.85rem;top:50%;margin-top:-3px;width:0;height:0;border-left:5px solid transparent;border-right:5px solid transparent;border-top:6px solid #64748b}.ms summary.ph{color:#94a3b8}
.msl{position:absolute;z-index:20;left:0;right:0;min-width:210px;background:#fff;border:1px solid var(--line);border-radius:12px;box-shadow:0 8px 24px rgba(15,23,42,.12);padding:.4rem;max-height:240px;overflow:auto}
.msl label{display:flex;gap:.5rem;align-items:center;padding:.35rem .5rem;border-radius:8px;font-weight:500;color:var(--ink);font-size:.9rem;cursor:pointer}
.msl label:hover{background:#f1f5f9}.msl input{width:auto;margin:0}
.splitbox{margin-top:.8rem;padding:.8rem 1rem;border:1px dashed #a5b4fc;border-radius:12px;background:#eef2ff}
.acc{background:#fff;border:1px solid var(--line);border-radius:16px;box-shadow:0 1px 2px rgba(15,23,42,.05);margin-bottom:1rem;overflow:hidden}
.acc summary{cursor:pointer;list-style:none;padding:1rem 1.2rem;font-weight:800;font-size:1.02rem;display:flex;align-items:center;gap:.6rem}
.acc summary::-webkit-details-marker{display:none}.acc summary::before{content:"";width:0;height:0;border-top:5px solid transparent;border-bottom:5px solid transparent;border-left:6px solid #64748b}.acc[open] summary::before{border-left:5px solid transparent;border-right:5px solid transparent;border-top:6px solid #64748b;border-bottom:0}
.acc[open] summary{border-bottom:1px solid var(--line)}.acc .cnt{background:#eef2ff;color:#4338ca;border-radius:8px;font-size:.75rem;padding:.05rem .5rem}
.acc .hint{margin-left:auto;font-weight:500;font-size:.78rem;color:var(--mute)}.accb{padding:1.1rem}.accb .card{box-shadow:none}
.remf{display:flex;gap:.4rem}.remf input{min-width:150px}.remf button{padding:.45rem .8rem}
.rem{font-size:.8rem;color:#475569;margin-top:.3rem;background:#f8fafc;border-left:3px solid #c7d2fe;padding:.15rem .5rem;border-radius:4px;overflow-wrap:anywhere}.rem b{color:#4338ca;margin-right:.3rem}
.rem .by{font-weight:700;color:#0f172a}.icon.sm{font-size:.9rem;padding:.05rem .3rem}
table.log,table.ws2{table-layout:fixed;min-width:1000px;font-size:.76rem}
table.log th,table.ws2 th{font-size:.62rem;padding:.5rem .4rem}table.log td,table.ws2 td{padding:.45rem .4rem;overflow-wrap:anywhere}
table.log .pill{font-size:.68rem;padding:.05rem .4rem}table.log .rem,table.ws2 .rem{font-size:.72rem}
table.log .remf input,table.ws2 .remf input{min-width:0;flex:1;font-size:.74rem;padding:.3rem .5rem}table.log .remf button,table.ws2 .remf button{padding:.3rem .6rem;font-size:.72rem}
table.ws2 select.sel{min-width:0;width:100%;font-size:.72rem;padding:.3rem .35rem}table.ws2 .closebtn{padding:.35rem .6rem;font-size:.72rem}
table.log th,table.ws2 th{vertical-align:top}
table.log th:nth-child(n+4):nth-child(-n+9),table.log td:nth-child(n+4):nth-child(-n+9),
table.ws2 th:nth-child(n+4):nth-child(-n+8),table.ws2 td:nth-child(n+4):nth-child(-n+8){text-align:center}
table.ws2 .stage{margin-left:0}table.ws2 select.sel{text-align:center;text-align-last:center}
table.log .due,table.ws2 .due{font-size:.64rem;padding:.05rem .3rem}
.wkh{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:.8rem;padding:1rem 1.2rem;border-bottom:1px solid var(--line);background:rgba(248,250,252,.8)}
.wki{width:40px;height:40px;border-radius:12px;background:#eef2ff;border:1px solid #c7d2fe;color:#4f46e5;display:flex;align-items:center;justify-content:center}
.wkpills{display:inline-flex;flex-wrap:wrap;gap:2px;background:#f1f5f9;border:1px solid var(--line);border-radius:12px;padding:4px}
.wkpills a{padding:.4rem .85rem;border-radius:9px;font-weight:600;font-size:.8rem;color:#475569;text-decoration:none}.wkpills a.on{background:#0f172a;color:#fff}
.wkbar{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:.5rem;padding:.6rem 1.2rem;border-bottom:1px solid var(--line)}
.teamtot{border:1px solid var(--line);border-radius:10px;padding:.25rem .7rem;font-size:.82rem;background:#fff}
table.wkt{min-width:880px}table.wkt th,table.wkt td{text-align:center;vertical-align:middle;padding:.7rem .5rem}table.wkt th.l,table.wkt td.l{text-align:left;padding-left:1.2rem}
.who{display:flex;align-items:center;gap:.7rem}.av{width:36px;height:36px;border-radius:10px;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:800;font-size:.8rem;flex:none}
.hc{display:inline-block;min-width:3.2rem;background:#f1f5f9;border-radius:8px;padding:.15rem .5rem;font-weight:700;font-size:.8rem}.hc.hi{background:#fce7f3;color:#be185d}.hc.none{background:none;color:#cbd5e1}.hc.lv{background:#fef3c7;color:#92400e;font-size:.7rem}
.wtot{display:inline-block;background:#0f172a;color:#fff;border-radius:8px;padding:.25rem .7rem;font-weight:800;font-size:.82rem}
</style></head><body>
<header><div class="hwrap"><div class="brand"><div class="bi"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><rect x="4" y="4" width="6" height="7" rx="1"/><rect x="14" y="4" width="6" height="4" rx="1"/><rect x="4" y="15" width="6" height="5" rx="1"/><rect x="14" y="12" width="6" height="8" rx="1"/></svg></div>
<div><h1>Artwork Production Tracker</h1><p>Admin Assignment &bull; Performer Workflow &bull; Monthly Archive</p></div></div>
{% if session.uid %}{% set ep = request.endpoint %}<nav class="tabs">
{% if session.role == 'admin' %}<a href="{{ url_for('dashboard') }}" class="{% if ep == 'dashboard' %}on{% endif %}">Dashboard</a>{% else %}<a href="{{ url_for('workspace') }}" class="{% if ep == 'workspace' %}on{% endif %}">Dashboard</a>{% endif %}
<a href="{{ url_for('entry') }}" class="{% if ep == 'entry' %}on{% endif %}">My entries</a>
{% if session.role == 'admin' %}<a href="{{ url_for('admin') }}" class="{% if ep == 'admin' %}on{% endif %}">Team report</a><a href="{{ url_for('team') }}" class="{% if ep in ('team', 'team_edit') %}on{% endif %}">Team</a><a href="{{ url_for('categories') }}" class="{% if ep == 'categories' %}on{% endif %}">Categories</a>{% endif %}
<a href="{{ url_for('logout') }}">Log out ({{ session.name }})</a></nav>{% endif %}</div></header>
<main>{% if session.weak %}<div class="msg" style="background:#fef3c7;border-color:#fcd34d;color:#92400e">Security warning: you are still using the default admin password. Change it now on the Team page (the &#9998; button next to your name).</div>{% endif %}{% for m in get_flashed_messages() %}<div class="msg">{{ m }}</div>{% endfor %}{% block body %}{% endblock %}</main><div class="foot"><span class="wm">Developed by Ponraj</span>{% if session.uid %}<img class="corner" src="{{ url_for('static', filename='newgenlogo.png') }}" alt="Newgen KnowledgeWorks">{% endif %}</div></body></html>"""

LOGIN = """{% extends 'base.html' %}{% block body %}<div style="text-align:center;margin-top:2rem"><img src="{{ url_for('static', filename='newgenlogo.png') }}" alt="Newgen KnowledgeWorks" style="width:240px;max-width:80%;mix-blend-mode:multiply"></div>
<div class="card" style="max-width:360px;margin:1rem auto 3rem">
<h1>Log in</h1><form method="post"><label>Username<input name="username" autofocus required></label><br>
<label>Password<input name="password" type="password" required></label><br><button>Log in</button></form></div>{% endblock %}"""

ENTRY = """{% extends 'base.html' %}{% block body %}<h1>Today's production</h1>
<form method="post" class="card"><div class="row">
<label>Date<input type="date" name="day" value="{{ day }}" onchange="location.search='?day='+this.value" required></label>
<label>Client<select name="client" id="cl" required><option value="">Select client</option>{% for c in clients %}<option>{{ c }}</option>{% endfor %}</select>{% if not clients %}<span class="sub">No clients yet. Ask the admin to add clients.</span>{% endif %}</label>
<label>Project<input name="project" placeholder="e.g. Project1"></label></div><br>
<label class="chk"><input type="checkbox" name="leave" onchange="var on=this.checked;document.getElementById('cl').required=!on;var l=document.getElementById('lt');l.style.display=on?'':'none';l.querySelector('select').required=on"> I was on leave (no production)</label>
<label id="lt" style="display:none;max-width:260px;margin-top:.5rem">Leave type<select name="leave_type"><option value="">Select leave type</option><option>Personal Leave</option><option>Office Holiday</option><option>Optional Holiday</option></select></label>
<h2>Process details</h2><div id="lines"></div>
<button type="button" id="add" style="background:#fff;color:var(--acc);border:1px solid var(--acc)">Add another process</button>
<br><br><button>Save entry</button></form>
<script>
const G={{ groups|tojson }}, box=document.getElementById('lines');
function addLine(){
 const d=document.createElement('div'); d.className='row'; d.style.marginBottom='.6rem';
 d.innerHTML='<label>Process<select class="p">'+Object.keys(G).map(k=>'<option>'+k+'</option>').join('')+'</select></label>'
  +'<label>Complexity<select name="task" class="c"></select></label>'
  +'<label>Units<input type="number" name="qty" min="0" step="any" inputmode="decimal"></label>'
  +'<div style="align-self:end"><button type="button" class="icon" title="Remove" aria-label="Remove">✕</button></div>';
 const p=d.querySelector('.p'), c=d.querySelector('.c');
 const fill=()=>{c.innerHTML=G[p.value].map(t=>'<option value="'+t.id+'">'+t.label+'</option>').join('')};
 p.onchange=fill; fill();
 d.querySelector('.icon').onclick=()=>{if(box.children.length>1)d.remove()};
 box.appendChild(d);
}
document.getElementById('add').onclick=addLine; addLine();
</script>
<h2>My entries on {{ day }}</h2><div class="card scroll"><table><tr><th>Date</th><th>Client</th><th>Project</th><th>Process details</th><th></th></tr>
{% for e in mine %}<tr><td>{{ e.day }}</td><td>{{ e.client }}</td><td>{{ e.project }}</td><td>{{ e.details }}</td>
<td><form method="post" action="{{ url_for('delete_entry', eid=e.id) }}" onsubmit="return confirm('Delete this entry?')"><button class="icon" title="Delete" aria-label="Delete">✕</button></form></td></tr>
{% else %}<tr><td colspan="5">No entries on this date.</td></tr>{% endfor %}</table></div>{% endblock %}"""

ADMIN = """{% extends 'base.html' %}{% block body %}
{% macro report(people, empty) %}{% for p in people %}<h3 style="margin:1rem 0 .4rem;font-size:1.05rem">{{ p.name }}</h3>
<div class="card scroll"><table class="report"><colgroup><col style="width:105px"><col style="width:13%"><col><col style="width:28%"><col style="width:80px"><col style="width:110px"></colgroup>
<tr><th>Date</th><th>Client</th><th>Project</th><th>Process details</th><th>Hours</th><th>Productivity</th></tr>
{% for r in p.rows %}<tr><td>{{ r.day }}</td><td>{{ r.client }}</td><td>{{ r.project }}</td><td>{{ r.details }}</td><td>{{ r.hours }}</td><td>{{ r.prod }}%</td></tr>{% endfor %}
<tr><th colspan="4">Total</th><th class="{{ p.tone }}">{{ p.hours }}</th><th class="{{ p.tone }}">{{ p.prod }}%</th></tr></table></div>
{% else %}<div class="card">{{ empty }}</div>{% endfor %}{% endmacro %}
<h1>Team report</h1><h2>Production on a date</h2>
<form method="get" class="card row" style="align-items:end"><input type="hidden" name="month" value="{{ month }}"><input type="hidden" name="week" value="{{ week }}">
<label>Date<input type="date" name="date" value="{{ day }}"></label><div><button>Show</button></div></form>
{{ report(day_people, 'No entries on this date.') }}
<div class="card" id="weekly" style="padding:0;overflow:hidden;margin-top:2rem">
<div class="wkh"><div style="display:flex;gap:.75rem;align-items:center"><div class="wki"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg></div>
<div><div style="display:flex;gap:.5rem;align-items:center;flex-wrap:wrap"><h2 style="margin:0">Weekly Performer Production Hours</h2></div>
<div class="sub">Daily production hour breakdown (Mon&ndash;Sat) across performers</div></div></div>
<div class="wkpills">{% for w in weeks %}<a href="{{ url_for('admin', week=w.mon, date=day, month=month) }}#weekly" class="{% if w.on %}on{% endif %}">{{ w.label }}{% if w.current %} (Current){% endif %}</a>{% endfor %}</div></div>
<div class="wkbar"><span class="sub">Hours are totalled from the production entries each performer submits.</span><span class="teamtot">Team Total: <b>{{ '%.1f'|format(wk.team) }} hrs</b></span></div>
<div class="scroll"><table class="wkt"><tr><th class="l">Performer</th>{% for d in wk.days %}<th title="{{ d.date }}">{{ d.name }}</th>{% endfor %}<th>Weekly Total</th></tr>
{% for r in wk.rows %}<tr><td class="l"><div class="who"><span class="av" style="background:{{ pcolor(r.id) }}">{{ initials(r.name) }}</span><div><b>{{ r.name }}</b><div class="sub">{{ r.username }}</div></div></div></td>
{% for x in r.cells %}<td>{% if x is none %}<span class="hc none">&ndash;</span>{% elif x.leave and not x.h %}<span class="hc lv">Leave</span>{% else %}<span class="hc{% if x.h|round(1) >= 9 %} hi{% endif %}">{{ '%.1f'|format(x.h) }}h</span>{% endif %}</td>{% endfor %}
<td><span class="wtot">{{ '%.1f'|format(r.total) }} hrs</span></td></tr>
{% else %}<tr><td colspan="8" class="sub">No performers yet. Add team members on the Team page.</td></tr>{% endfor %}</table></div></div>
<h2 style="margin-top:2rem">Monthly production report</h2>
<form method="get" class="card row" style="align-items:end"><input type="hidden" name="date" value="{{ day }}"><input type="hidden" name="week" value="{{ week }}">
<label>Month<input type="month" name="month" value="{{ month }}" onchange="this.form.submit()"></label>
<div><a class="btn" href="{{ url_for('export', month=month) }}">Download Excel</a></div></form>
{% endblock %}"""

TEAM = """{% extends 'base.html' %}{% block body %}<h1>Team</h1>
<div class="card" style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:.8rem"><div><b>Backup</b>
<div class="sub">Download a copy of the whole database (users, entries, projects, remarks and categories). Keep the file private.</div></div>
<a class="btn" href="{{ url_for('backup') }}">&#8595; Download Backup</a></div>
<form method="post" class="card"><div class="row"><label>Full name<input name="name" required></label>
<label>Username<input name="username" required></label><label>Password<input name="password" required></label>
<label>Role<select name="role"><option value="member">Member</option><option value="admin">Admin</option></select></label></div>
<br><button>Add user</button></form>
<div class="card scroll"><table><tr><th>Name</th><th>Username</th><th>Role</th><th></th></tr>
{% for u in users %}<tr><td>{{ u.name }}</td><td>{{ u.username }}</td><td>{{ u.role }}</td>
<td><a class="icon edit" href="{{ url_for('team_edit', uid=u.id) }}" title="Edit" aria-label="Edit">✎</a>{% if u.id != session.uid %} &nbsp;
<form method="post" action="{{ url_for('team_delete', uid=u.id) }}" style="display:inline" onsubmit="return confirm('Delete this user and all their entries?')"><button class="icon" title="Delete" aria-label="Delete">✕</button></form>{% endif %}</td></tr>{% endfor %}</table></div>{% endblock %}"""

PROJ = """{% macro queue(title, color, items, empty, arts) %}
<div class="card" style="padding:0"><div class="qh"><i class="dot" style="background:{{ color }}"></i><b>{{ title }}</b>
<span class="pill" style="margin-left:auto;background:#f2f4f7;border-color:var(--line)">{{ items|length }} &middot; {{ arts }} Arts</span></div>
<div class="scroll"><table class="proj"><tr><th>Client, Title &amp; Stage</th><th>Art</th><th>Performer</th><th>Due</th><th></th></tr>
{% for p in items %}<tr><td><b>{{ p.client }}</b>{% if p.stage %}<span class="stage">{{ p.stage }}</span>{% endif %}<div class="sub">{{ p.title }}</div>
{% if p.remarks %}<div class="rem"><b>{{ sd(p.remarks[0].day) }}</b> <span class="by">{{ p.remarks[0].who }}</span>: {{ p.remarks[0].text }}{% if p.remarks|length > 1 %} <span class="sub">(+{{ p.remarks|length - 1 }} more in the log below)</span>{% endif %}</div>{% endif %}</td>
<td><b>{{ artlabel(p.arts) }}</b></td><td><i class="dot" style="background:{{ pcolor(p.user_id) }}"></i>{{ p.who }}</td><td>{{ sd(p.due) }}{{ dflag(p) }}</td>
<td><a class="icon edit" href="{{ url_for('project_edit', pid=p.id) }}" title="Edit" aria-label="Edit">&#9998;</a></td></tr>
{% else %}<tr><td colspan="5" class="sub">{{ empty }}</td></tr>{% endfor %}</table></div></div>
{% endmacro %}
<div class="card"><div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:.5rem;border-bottom:1px solid var(--line);padding-bottom:.7rem;margin-bottom:.8rem">
<div><h2 style="margin:0">Assign New Artwork Project</h2><div class="sub">Assigned projects start as <b>YTS</b> until their progress is updated.</div></div>
<span class="pill s-YTS" style="align-self:start">Default Status: YTS</span></div>
{% if members %}<form method="post" action="{{ url_for('project_add') }}" onsubmit="return checkAssign()"><div class="row" style="align-items:end">
<label>Entry date<input type="date" name="day" value="{{ today }}" required></label>
<label>Client<select name="client" required><option value="">Select client</option>{% for c in clients %}<option>{{ c }}</option>{% endfor %}</select>{% if not clients %}<span class="sub">Add clients under Categories first.</span>{% endif %}</label>
<label>Project title<input name="title" placeholder="Enter Title or Book" required></label>
<label>Stage<select name="stage" required><option value="" disabled selected>Which Stage</option>{% for s in stages %}<option>{{ s }}</option>{% endfor %}</select>{% if not stages %}<span class="sub">Add stages under Categories first.</span>{% endif %}</label>
<label>No. of art<span class="combo"><select name="arts_mode" onchange="var n=this.nextElementSibling;n.disabled=this.value=='YTC';n.style.visibility=n.disabled?'hidden':'visible'"><option value="NUM">Number</option><option value="YTC">YTC</option></select><input type="number" name="arts" min="1" value="1" required></span></label>
<label>Due date<input type="date" name="due" value="{{ due_default }}" required></label>
<div class="fl">Assign to<details class="ms" id="ms"><summary id="mssum" class="ph">Select Performer</summary><div class="msl">{% for m in members %}<label><input type="checkbox" name="user_ids" value="{{ m.id }}" data-name="{{ m.name }}"> {{ m.name }}</label>{% endfor %}</div></details></div>
<label style="grid-column:span 2">Remarks<input name="remark" maxlength="500" placeholder="Notes about this project (optional)"></label>
<div><button>Assign</button></div></div>
<div id="splitbox" class="splitbox" style="display:none"><div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:.5rem;align-items:center">
<b>Split No. of art between the selected performers</b><span id="splitstat" class="pill"></span></div><div id="splitrows" class="row" style="margin-top:.6rem"></div></div></form>
{% else %}<div class="sub">Add team members with the <b>Member</b> role on the Team page first, then assign projects to them here.</div>{% endif %}</div>

<div class="two">
<div class="card"><h2 style="margin:0">Workload by Performer (Artworks)</h2><div class="sub">Live distribution across assigned team members</div>
<div style="display:flex;gap:1rem;flex-wrap:wrap;font-size:.88rem;margin:.6rem 0 .8rem">
<span><i class="sw" style="background:#f59e0b"></i>WIP</span><span><i class="sw" style="background:#6366f1"></i>YTS</span><span><i class="sw" style="background:#a855f7"></i>QC / Other</span></div>
{% for w in ov.workload %}<div style="margin-bottom:.8rem"><div style="display:flex;justify-content:space-between;font-size:.92rem;margin-bottom:.25rem">
<span><i class="dot" style="background:{{ pcolor(w.id) }}"></i><b>{{ w.name }}</b></span><b>{{ w.total }} Artworks</b></div>
<div class="track"><i style="width:{{ w.pw }}%;background:#f59e0b" title="WIP: {{ w.wip }} Arts"></i><i style="width:{{ w.py }}%;background:#6366f1" title="YTS: {{ w.yts }} Arts"></i><i style="width:{{ w.pr }}%;background:#a855f7" title="QC / Other: {{ w.rev }} Arts"></i></div></div>
{% else %}<div class="sub">No performers yet. Add team members on the Team page.</div>{% endfor %}</div>
<div class="card"><h2 style="margin:0">Production Status Breakdown</h2><div class="sub">Artwork volume share by current stage</div>
<div class="track" style="height:22px;margin:1rem 0">{% if ov.total %}<i style="width:{{ ov.pct.wip }}%;background:#f59e0b"></i><i style="width:{{ ov.pct.yts }}%;background:#6366f1"></i><i style="width:{{ ov.pct.rev }}%;background:#a855f7"></i>{% endif %}</div>
<div class="row" style="grid-template-columns:repeat(3,1fr)">
<div class="card" style="margin:0;background:#fffbeb"><div class="sub" style="color:#92400e;font-weight:700">WIP</div><b style="font-size:1.4rem">{{ ov.pct.wip }}%</b><div class="sub">{{ ov.wip_arts }} Arts</div></div>
<div class="card" style="margin:0;background:#eef2ff"><div class="sub" style="color:#4338ca;font-weight:700">YTS</div><b style="font-size:1.4rem">{{ ov.pct.yts }}%</b><div class="sub">{{ ov.yts_arts }} Arts</div></div>
<div class="card" style="margin:0;background:#faf5ff"><div class="sub" style="color:#7e22ce;font-weight:700">QC / Other</div><b style="font-size:1.4rem">{{ ov.pct.rev }}%</b><div class="sub">{{ ov.rev_arts }} Arts</div></div></div>
<div class="sub" style="margin-top:.8rem">Completed projects are not counted here. They stay in the Monthly Production Log below.</div></div></div>

{% if ov.alerts %}<div class="card alertbox"><b>&#9888; Due date alerts</b> &mdash; {{ ov.n_over }} overdue &middot; {{ ov.n_soon }} due within 3 days
<div class="alist">{% for a in ov.alerts %}<div><span class="due d-{{ a.kind }}" style="margin:0">{{ a.text }}</span> <b>{{ a.client }}</b> &ndash; {{ a.title }} <span class="sub">({{ a.who }})</span></div>{% endfor %}
{% if ov.n_alert > ov.alerts|length %}<div class="sub">+ {{ ov.n_alert - ov.alerts|length }} more in the queues below</div>{% endif %}</div></div>{% endif %}
<div class="two">{{ queue('WIP — Active Queue', '#f59e0b', ov.wip, 'No active WIP projects.', ov.wip_arts) }}
{{ queue('YTS — Assigned Queue', '#6366f1', ov.yts, 'No YTS projects waiting.', ov.yts_arts) }}</div>

<div class="card" id="mlog"><div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:.8rem;align-items:start">
<div><h2 style="margin:0">Monthly Production Log &amp; Report</h2><div class="sub">Inspect any month's entries with assigned performer, checklist and live status</div></div>
<a class="btn" href="{{ url_for('project_export', month=month, basis=basis) }}">&#8595; Download Report</a></div>
<div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:.8rem;align-items:end;margin-top:.8rem">
<form method="get" action="{{ url_for('dashboard') }}#mlog" style="display:flex;gap:.6rem;flex-wrap:wrap;align-items:end">
<input type="hidden" name="fy" value="{{ fy }}">
<div class="qm">{% for q in qmonths %}<a href="{{ url_for('dashboard', month=q.ym, basis=basis, fy=fy) }}#mlog" class="{% if q.ym == month %}on{% endif %}">{{ q.label }}</a>{% endfor %}</div>
<label>Month<input type="month" name="month" value="{{ month }}" onchange="this.form.submit()"></label>
<label>Date basis<select name="basis" onchange="this.form.submit()"><option value="day" {% if basis == 'day' %}selected{% endif %}>By Entry Date</option><option value="due" {% if basis == 'due' %}selected{% endif %}>By Due Date</option></select></label></form>
<label style="flex:1;min-width:240px;max-width:420px">Search<input type="search" id="qlog" placeholder="Search anything in these entries..." autocomplete="off"></label></div>
<div class="sumbar"><b>{{ month_title }} ({{ 'by Due Date' if basis == 'due' else 'by Entry Date' }}) &mdash; {{ ov.log|length }} Titles</b> <span id="logcount" class="sub"></span>
<span>Total Artworks: <b>{{ ov.log_arts }}</b> &nbsp;&middot;&nbsp; Completed: <b>{{ ov.log_done }}</b></span></div>
<div class="scroll"><table class="proj log" id="logtbl"><colgroup><col style="width:66px"><col style="width:90px"><col><col style="width:80px"><col style="width:52px"><col style="width:92px"><col style="width:96px"><col style="width:66px"><col style="width:96px"><col style="width:260px"><col style="width:34px"></colgroup><tr><th>Entry Date</th><th>Client</th><th>Project Title</th><th>Stage</th><th>No. of Art</th><th>Due Date</th><th>Assigned Performer</th><th>Checklist</th><th>Current Status</th><th>Remarks</th><th></th></tr>
{% for p in ov.log %}<tr class="lr"><td>{{ sd(p.day) }}</td><td>{{ p.client }}</td><td><b>{{ p.title }}</b></td><td>{{ p.stage or '—' }}</td><td><b>{{ artlabel(p.arts) }}</b></td><td>{{ sd(p.due) }}{{ dflag(p) }}</td>
<td><i class="dot" style="background:{{ pcolor(p.user_id) }}"></i>{{ p.who }}</td>
<td>{% if p.checklist %}<span class="pill s-{{ p.checklist|replace('/', '') }}">{{ p.checklist }}</span>{% else %}<span class="sub">—</span>{% endif %}</td>
<td><span class="pill s-{{ p.status|replace(' ', '-') }}">{{ 'Completed (Closed)' if p.status == 'Completed' and p.closed else p.status }}</span></td>
<td>{% for r in p.remarks %}<div class="rem"><b>{{ sd(r.day) }}</b> <span class="by">{{ r.who }}</span>: {{ r.text }}
<a class="icon edit sm" href="{{ url_for('remark_edit', rid=r.id, month=month, basis=basis, fy=fy) }}" title="Edit remark" aria-label="Edit remark">&#9998;</a></div>{% endfor %}
<form method="post" action="{{ url_for('remark_add', pid=p.id) }}" class="remf"><input type="hidden" name="month" value="{{ month }}"><input type="hidden" name="basis" value="{{ basis }}"><input type="hidden" name="fy" value="{{ fy }}">
<input name="remark" maxlength="500" placeholder="Add remark..." required aria-label="Add remark for {{ p.title }}"><button>Add</button></form></td>
<td><a class="icon edit" href="{{ url_for('project_edit', pid=p.id) }}" title="Edit" aria-label="Edit">&#9998;</a></td></tr>
{% else %}<tr><td colspan="11" class="sub">No project entries found for <b>{{ month_title }}</b>.</td></tr>{% endfor %}
<tr id="lognone" style="display:none"><td colspan="11" class="sub">No entries match your search.</td></tr></table></div></div>
<script>
(function(){var q=document.getElementById('qlog');if(!q)return;
var rows=[].slice.call(document.querySelectorAll('#logtbl tr.lr')),none=document.getElementById('lognone'),cnt=document.getElementById('logcount');
q.addEventListener('input',function(){var t=q.value.trim().toLowerCase(),n=0;
rows.forEach(function(r){var m=!t||r.textContent.toLowerCase().indexOf(t)>-1;r.style.display=m?'':'none';if(m)n++;});
none.style.display=(rows.length&&!n)?'':'none';cnt.textContent=t?('- '+n+' of '+rows.length+' match'):'';});})();
</script>
<script>
(function(){
var f=document.querySelector('form[action$="/project/add"]');if(!f)return;
var boxes=[].slice.call(f.querySelectorAll('input[name=user_ids]')),sum=document.getElementById('mssum'),sb=document.getElementById('splitbox'),
rows=document.getElementById('splitrows'),stat=document.getElementById('splitstat'),mode=f.elements['arts_mode'],tot=f.elements['arts'];
function sel(){return boxes.filter(function(b){return b.checked;});}
function total(){return mode.value==='YTC'?0:(parseInt(tot.value,10)||0);}
function used(){var u=0;[].slice.call(rows.querySelectorAll('input')).forEach(function(i){u+=parseInt(i.value,10)||0;});return u;}
function status(){var t=total(),u=used();stat.textContent='Assigned '+u+' of '+t;stat.className='pill '+(u===t&&t>0?'s-Completed':'d-over');}
function resplit(){var s=sel(),t=total();
sum.textContent=s.length?s.map(function(b){return b.dataset.name;}).join(', '):'Select Performer';sum.className=s.length?'':'ph';
if(s.length<2||mode.value==='YTC'){sb.style.display='none';rows.innerHTML='';return;}
var base=Math.floor(t/s.length),extra=t%s.length;rows.innerHTML='';
s.forEach(function(b,i){var l=document.createElement('label');l.textContent=b.dataset.name;var inp=document.createElement('input');
inp.type='number';inp.min='1';inp.name='split_'+b.value;inp.value=base+(i<extra?1:0);inp.addEventListener('input',status);l.appendChild(inp);rows.appendChild(l);});
sb.style.display='';status();}
boxes.forEach(function(b){b.addEventListener('change',resplit);});mode.addEventListener('change',resplit);tot.addEventListener('input',resplit);
document.addEventListener('click',function(e){var d=document.getElementById('ms');if(d&&!d.contains(e.target))d.open=false;});
window.checkAssign=function(){var s=sel();if(!s.length){alert('Please select at least one performer.');return false;}
if(s.length>1&&mode.value!=='YTC'){var ok=true;[].slice.call(rows.querySelectorAll('input')).forEach(function(i){if((parseInt(i.value,10)||0)<1)ok=false;});
if(!ok||used()!==total()){alert('Split the '+total()+' artworks between the selected performers (at least 1 each) so the total matches No. of art.');return false;}}
return true;};
})();
</script>
"""

PROJ_EDIT = """{% extends 'base.html' %}{% block body %}<h1>Edit project</h1>
<form method="post" class="card"><div class="row">
<label>Entry date<input type="date" name="day" value="{{ p.day }}" required></label>
<label>Due date<input type="date" name="due" value="{{ p.due }}" required></label>
<label>Client<select name="client" required>{% if p.client not in clients %}<option selected>{{ p.client }}</option>{% endif %}{% for c in clients %}<option {% if c == p.client %}selected{% endif %}>{{ c }}</option>{% endfor %}</select></label>
<label>Stage<select name="stage" required>{% if p.stage not in stages %}<option selected>{{ p.stage }}</option>{% endif %}{% for s in stages %}<option {% if s == p.stage %}selected{% endif %}>{{ s }}</option>{% endfor %}</select></label>
<label>Project title<input name="title" value="{{ p.title }}" required></label>
<label>No. of art<span class="combo"><select name="arts_mode" onchange="var n=this.nextElementSibling;n.disabled=this.value=='YTC';n.style.visibility=n.disabled?'hidden':'visible'"><option value="NUM" {% if p.arts %}selected{% endif %}>Number</option><option value="YTC" {% if not p.arts %}selected{% endif %}>YTC</option></select><input type="number" name="arts" min="1" value="{{ p.arts or 10 }}" {% if not p.arts %}disabled style="visibility:hidden"{% endif %} required></span></label>
<label>Assigned performer<select name="user_id" required>{% if not known %}<option value="" selected disabled>Select performer</option>{% endif %}
{% for m in members %}<option value="{{ m.id }}" {% if m.id == p.user_id %}selected{% endif %}>{{ m.name }}</option>{% endfor %}</select></label>
<label>Status<select name="status">{% if p.status not in statuses %}<option selected>{{ p.status }}</option>{% endif %}{% for s in statuses %}<option {% if s == p.status %}selected{% endif %}>{{ s }}</option>{% endfor %}</select></label>
<label>Checklist<select name="checklist">{% for v, t in [('', '-- None --'), ('Yes', 'Yes'), ('N/A', 'N/A')] %}<option value="{{ v }}" {% if v == (p.checklist or '') %}selected{% endif %}>{{ t }}</option>{% endfor %}</select></label></div>
<br><button>Save changes</button> <a class="btn" href="{{ url_for('dashboard') }}" style="background:#667085">Cancel</a></form>
<form method="post" action="{{ url_for('project_delete', pid=p.id) }}" onsubmit="return confirm('Delete this project entry?')"><button class="icon" title="Delete entry" aria-label="Delete entry">&#10005;</button></form>{% endblock %}"""

DASH = """{% extends 'base.html' %}{% block body %}
<h1>Dashboard</h1>
{% include 'projects_top.html' %}
<div style="display:flex;justify-content:space-between;align-items:end;flex-wrap:wrap;gap:.5rem;margin-top:2rem"><h2 style="margin:0">Production analytics</h2>
<form method="get"><input type="hidden" name="month" value="{{ month }}"><input type="hidden" name="basis" value="{{ basis }}"><label>Financial year (Apr - Mar)<select name="fy" onchange="this.form.submit()">
{% for y in fys %}<option value="{{ y }}" {% if y == fy %}selected{% endif %}>{{ y }}-{{ y + 1 }}</option>{% endfor %}</select></label></form></div>
<div class="kpis"><div class="kpi" style="--c:#1f3a8a"><small>TOTAL DELIVERABLES</small><b>{{ fmt(d.total) }}</b><span>Across {{ d.groups|length }} process streams</span></div>
{% for g in d.groups %}<div class="kpi" style="--c:{{ d.colors[loop.index0] }}"><small>{{ g|upper }}</small><b>{{ fmt(d.gtotals[g]) }}</b><span>Avg {{ fmt(d.gtotals[g] / d.active) }} / month</span></div>{% endfor %}
<div class="kpi" style="--c:#7c3aed"><small>PER-PERSON OUTPUT</small><b>{{ fmt(d.per_person) }}</b><span>{{ d.people }} people with entries</span></div></div>
<div class="card"><div style="font-weight:600;margin-bottom:.4rem">Monthly Deliverable Volume (Apr {{ fy }} - Mar {{ fy + 1 }})</div>
<div style="display:flex;gap:1rem;flex-wrap:wrap;font-size:.9rem;margin-bottom:.4rem">{% for g in d.groups %}<span><i class="sw" style="background:{{ d.colors[loop.index0] }}"></i>{{ g }} ({{ fmt(d.gtotals[g]) }})</span>{% endfor %}</div>
<div class="scroll">{{ chart }}</div></div>
<h2>MONTHLY PRODUCTION BREAKDOWN (FY {{ fy }}-{{ fy + 1 }})</h2>
<div class="halves">{% for half in d.halves %}<div class="card scroll"><table class="dash"><tr><th>{{ half.title }}</th>{% for g in d.groups %}<th class="n">{{ g }}</th>{% endfor %}</tr>
{% for m in half.rows %}<tr{% if m.peak %} class="peak"{% endif %}><th>{{ m.label }}</th>{% for v in m.vals %}<td class="n">{% if v %}{{ fmt(v) }}{% else %}&mdash;{% endif %}</td>{% endfor %}</tr>{% endfor %}</table></div>{% endfor %}</div>
{% endblock %}"""

TEAM_EDIT = """{% extends 'base.html' %}{% block body %}<h1>Edit user</h1>
<form method="post" class="card"><div class="row"><label>Full name<input name="name" value="{{ u.name }}" required></label>
<label>Username<input name="username" value="{{ u.username }}" required></label>
<label>New password<input name="password" placeholder="Leave empty to keep the current one"></label>
<label>Role<select name="role"><option value="member" {% if u.role == 'member' %}selected{% endif %}>Member</option>
<option value="admin" {% if u.role == 'admin' %}selected{% endif %}>Admin</option></select></label></div>
<br><button>Save changes</button> <a class="btn" href="{{ url_for('team') }}" style="background:#667085">Cancel</a></form>{% endblock %}"""

CATS = """{% extends 'base.html' %}{% block body %}<h1>Categories</h1>
<p class="sub" style="margin-top:-.5rem">Manage the lists used across the tracker. Click a section to expand or collapse it.</p>
<details class="acc" id="clients" {% if op == 'clients' %}open{% endif %}><summary>Clients <span class="cnt">{{ clients|length }}</span><span class="hint">Used in the Client dropdowns</span></summary><div class="accb">
<form method="post" action="{{ url_for('clients') }}"><div class="row" style="align-items:end"><label>Client name<input name="name" placeholder="e.g. OUP" required></label><div><button>Add client</button></div></div></form>
<table style="margin-top:1rem"><tr><th>Client</th><th></th></tr>
{% for r in clients %}<tr><td>{{ r.name }}</td><td><form method="post" action="{{ url_for('clients_delete', cid=r.id) }}" onsubmit="return confirm('Delete this client? Old entries keep their client name.')"><button class="icon" title="Delete" aria-label="Delete">&#10005;</button></form></td></tr>
{% else %}<tr><td colspan="2" class="sub">No clients yet. Add one above.</td></tr>{% endfor %}</table></div></details>
<details class="acc" id="rates" {% if op == 'rates' %}open{% endif %}><summary>Rates <span class="cnt">{{ tasks|length }}</span><span class="hint">Process, complexity, hours per unit and dashboard view</span></summary><div class="accb">
<p class="sub">Productivity = units x hours per unit, added up, divided by 8 hours. 0.2 means 12 minutes per unit.</p>
<form method="post" action="{{ url_for('rates') }}" class="card"><input type="hidden" name="action" value="add"><div class="row">
<label>Process<input name="grp" list="procs" placeholder="e.g. Redraw" required></label>
<label>Complexity<input name="label" placeholder="e.g. Simple" required></label>
<label>Hours per unit<input type="number" name="rate" step="any" min="0" value="0"></label>
<div style="align-self:end"><button>Add category</button></div></div>
<datalist id="procs">{% for g in groups %}<option value="{{ g }}">{% endfor %}</datalist></form>
<form method="post" action="{{ url_for('rates') }}" class="card scroll"><button name="action" value="save" style="display:none"></button>
<table><tr><th>Process</th><th>Complexity</th><th>Hours per unit</th><th>Dashboard view</th><th></th></tr>
{% for t in tasks %}<tr><td>{{ t.grp }}</td><td>{{ t.label }}</td>
<td><input type="number" step="any" min="0" name="r{{ t.id }}" value="{{ t.rate }}" style="max-width:120px"></td>
<td><button class="icon eye {% if t.show_dash %}on{% else %}off{% endif %}" name="toggle" value="{{ t.id }}" aria-label="Dashboard view"
title="{% if t.show_dash %}Shown on dashboard - click to hide{% else %}Hidden from dashboard - click to show{% endif %}">
<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
{% if t.show_dash %}<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>
{% else %}<path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"/><line x1="1" y1="1" x2="23" y2="23"/>{% endif %}</svg></button></td>
<td><button class="icon" name="delete" value="{{ t.id }}" title="Delete" aria-label="Delete" onclick="return confirm('Delete this category?')">✕</button></td></tr>
{% else %}<tr><td colspan="5">No categories yet. Add one above.</td></tr>{% endfor %}</table>
<br><button name="action" value="save">Save rates</button></form></div></details>
<details class="acc" id="stages" {% if op == 'stages' %}open{% endif %}><summary>Stages <span class="cnt">{{ stages|length }}</span><span class="hint">Used in the Stage dropdown of the admin Dashboard</span></summary><div class="accb">
<form method="post" action="{{ url_for('stages') }}"><div class="row" style="align-items:end"><label>Stage name<input name="name" placeholder="e.g. First Proof" required></label><div><button>Add stage</button></div></div></form>
<table style="margin-top:1rem"><tr><th>Stage</th><th></th></tr>
{% for r in stages %}<tr><td>{{ r.name }}</td><td><form method="post" action="{{ url_for('stages_delete', sid=r.id) }}" onsubmit="return confirm('Delete this stage? Existing projects keep their stage name.')"><button class="icon" title="Delete" aria-label="Delete">&#10005;</button></form></td></tr>
{% else %}<tr><td colspan="2" class="sub">No stages yet. Add one above.</td></tr>{% endfor %}</table></div></details>
<details class="acc" id="statuses" {% if op == 'statuses' %}open{% endif %}><summary>Status <span class="cnt">{{ status_list|length }}</span><span class="hint">Used in the Status dropdown of the users' Active Assigned Projects</span></summary><div class="accb">
<form method="post" action="{{ url_for('statuses') }}"><div class="row" style="align-items:end"><label>Status name<input name="name" placeholder="e.g. On Hold" required></label><div><button>Add status</button></div></div></form>
<p class="sub" style="margin-top:.8rem">YTS, WIP and Completed are part of the workflow and cannot be deleted. Completed is always listed last. Any other status counts under "QC / Other" on the Dashboard.</p>
<table style="margin-top:.5rem"><tr><th>Status</th><th></th></tr>
{% for r in status_list %}<tr><td><span class="pill s-{{ r.name|replace(' ', '-') }}">{{ r.name }}</span></td><td>{% if r.locked %}<span class="sub">built in</span>{% else %}<form method="post" action="{{ url_for('statuses_delete', sid=r.id) }}" onsubmit="return confirm('Delete this status? Projects already using it keep it.')"><button class="icon" title="Delete" aria-label="Delete">&#10005;</button></form>{% endif %}</td></tr>{% endfor %}</table></div></details>{% endblock %}"""

RMK_EDIT = """{% extends 'base.html' %}{% block body %}<h1>Edit remark</h1>
<form method="post" class="card"><input type="hidden" name="month" value="{{ request.args.get('month', '') }}"><input type="hidden" name="basis" value="{{ request.args.get('basis', '') }}"><input type="hidden" name="fy" value="{{ request.args.get('fy', '') }}">
<div class="sub" style="margin-bottom:.6rem">Project: <b>{{ r.title }}</b> &middot; added by <b>{{ r.who }}</b> on {{ r.day }}</div>
<label>Remark<input name="remark" maxlength="500" value="{{ r.text }}" required></label><br>
<button>Save changes</button> <a class="btn" href="{{ back }}" style="background:#667085">Cancel</a></form>
<form method="post" action="{{ url_for('remark_delete', rid=r.id) }}" onsubmit="return confirm('Delete this remark?')"><input type="hidden" name="month" value="{{ request.args.get('month', '') }}"><input type="hidden" name="basis" value="{{ request.args.get('basis', '') }}"><input type="hidden" name="fy" value="{{ request.args.get('fy', '') }}">
<button class="icon" title="Delete remark" aria-label="Delete remark">&#10005;</button></form>{% endblock %}"""

WS = """{% extends 'base.html' %}{% block body %}<h1>Dashboard</h1>
<div class="card" id="active" style="padding:0;overflow:hidden"><div class="wsh"><div><h2 style="margin:0">Active Assigned Projects</h2>
<div class="sub">Step 1: Update <b>Status</b> &bull; Step 2: When set to <b>Completed</b>, select <b>Checklist</b> (Yes / N/A) &bull; Step 3: Click <b>Close</b></div></div>
<span class="pill s-YTS" style="font-size:.85rem">{{ active|length }} Active Titles</span></div>
{% if n_over or n_soon %}<div class="alertstrip">&#9888; {% if n_over %}{{ n_over }} overdue{% endif %}{% if n_over and n_soon %} &middot; {% endif %}{% if n_soon %}{{ n_soon }} due within 3 days{% endif %}</div>{% endif %}
<div class="scroll"><table class="proj ws2"><colgroup><col style="width:64px"><col style="width:86px"><col><col style="width:78px"><col style="width:50px"><col style="width:90px"><col style="width:124px"><col style="width:86px"><col style="width:250px"><col style="width:68px"></colgroup><tr><th>Entry Date</th><th>Client</th><th>Project Title</th><th>Stage</th><th>No. of Art</th><th>Due Date</th><th>Status</th><th>Checklist</th><th>Remarks</th><th>Action</th></tr>
{% for p in active %}{% set done = p.status == 'Completed' %}{% set ok = done and p.checklist in ('Yes', 'N/A') %}<tr>
<td>{{ sd(p.day) }}</td><td><b>{{ p.client }}</b></td><td><b>{{ p.title }}</b></td><td>{% if p.stage %}<span class="stage">{{ p.stage }}</span>{% endif %}</td><td><b>{{ artlabel(p.arts) }}</b></td><td>{{ sd(p.due) }}{{ dflag(p) }}</td>
<td><form method="post" action="{{ url_for('workspace_status', pid=p.id) }}"><select name="status" class="sel s-{{ p.status|replace(' ', '-') }}" onchange="this.form.submit()" aria-label="Status for {{ p.title }}">{% if p.status not in statuses %}<option selected>{{ p.status }}</option>{% endif %}{% for s in statuses %}<option {% if s == p.status %}selected{% endif %}>{{ s }}</option>{% endfor %}</select></form></td>
<td><form method="post" action="{{ url_for('workspace_checklist', pid=p.id) }}"><select name="checklist" class="sel" {% if not done %}disabled title="Set Status to Completed first"{% endif %} onchange="this.form.submit()" aria-label="Checklist for {{ p.title }}"><option value="">-- Select --</option><option value="Yes" {% if p.checklist == 'Yes' %}selected{% endif %}>Yes</option><option value="N/A" {% if p.checklist == 'N/A' %}selected{% endif %}>N/A</option></select></form></td>
<td><form method="post" action="{{ url_for('workspace_remark', pid=p.id) }}" class="remf"><input name="remark" maxlength="500" placeholder="Add a remark..." required aria-label="Remark for {{ p.title }}"><button>Add</button></form>
{% for r in remarks.get(p.id, []) %}<div class="rem"><b>{{ sd(r.day) }}</b> <span class="by">{{ r.who }}</span>: {{ r.text }}</div>{% endfor %}</td>
<td><form method="post" action="{{ url_for('workspace_close', pid=p.id) }}"><button class="closebtn" {% if not ok %}disabled title="Set Status to Completed and select Checklist (Yes or N/A) to enable Close"{% endif %}>Close</button></form></td></tr>
{% else %}<tr><td colspan="10" class="sub">All assigned projects are closed. Check your Completed Projects below, or wait for a new assignment.</td></tr>{% endfor %}</table></div></div>

<div class="card" id="archive" style="padding:0;overflow:hidden;border:2px solid #a7f3d0"><div class="arch">
<div style="display:flex;gap:.75rem;align-items:center"><div class="ai">&#10003;</div><div><h2 style="margin:0;color:#fff">My Completed Projects &mdash; Monthly Archive</h2>
<div style="color:#a7f3d0;font-size:.8rem">Closed titles delivered by <b style="color:#fff">{{ name }}</b> filtered by month</div></div></div>
<form method="get" action="{{ url_for('workspace') }}#archive" style="display:flex;gap:.6rem;flex-wrap:wrap;align-items:center">
<div class="qm dark">{% for q in qmonths %}<a href="{{ url_for('workspace', cm=q.ym) }}#archive" class="{% if q.ym == cm %}on{% endif %}">{{ q.label }}</a>{% endfor %}<a href="{{ url_for('workspace', cm='ALL') }}#archive" class="{% if cm == 'ALL' %}on{% endif %}">All Months</a></div>
<label style="color:#a7f3d0">Month<input type="month" name="cm" value="{{ '' if cm == 'ALL' else cm }}" onchange="this.form.submit()"></label></form></div>
<div class="sumbar" style="margin:0;border-radius:0;border-width:1px 0"><b>{{ 'Showing All Completed Months' if cm == 'ALL' else 'Showing ' ~ cm_title }}</b>
<span>Closed Titles: <b>{{ closed|length }}</b> &nbsp;&middot;&nbsp; Closed Artworks: <b>{{ closed_arts }}</b></span></div>
<div class="scroll"><table class="proj ws"><tr><th>Entry Date</th><th>Client</th><th>Project Title</th><th>Stage</th><th>No. of Art</th><th>Due Date</th><th>Checklist</th><th>Status</th></tr>
{% for p in closed %}<tr><td>{{ p.day }}</td><td><b>{{ p.client }}</b></td><td>{{ p.title }}</td><td>{% if p.stage %}<span class="stage">{{ p.stage }}</span>{% endif %}</td><td><b>{{ artlabel(p.arts) }}</b></td><td>{{ p.due }}</td>
<td><span class="pill s-{{ (p.checklist or '')|replace('/', '') }}">{{ p.checklist or '—' }}</span></td><td><span class="pill s-Completed">Completed (Closed)</span></td></tr>
{% else %}<tr><td colspan="8" class="sub">No closed projects found for <b>{{ 'any month' if cm == 'ALL' else cm_title }}</b>.</td></tr>{% endfor %}</table></div></div>{% endblock %}"""

app.jinja_loader = DictLoader({"base.html": BASE, "login.html": LOGIN, "entry.html": ENTRY,
                               "admin.html": ADMIN, "team.html": TEAM, "team_edit.html": TEAM_EDIT, "dashboard.html": DASH, "workspace.html": WS, "categories.html": CATS, "projects_top.html": PROJ, "project_edit.html": PROJ_EDIT, "remark_edit.html": RMK_EDIT})

def short_date(v):
    try:
        return dt.date.fromisoformat(v).strftime("%d %b")
    except (TypeError, ValueError):
        return v or "-"


app.jinja_env.globals.update(fmt=lambda v: f"{v:,.0f}", sd=short_date, dflag=dflag, initials=initials_of, artlabel=lambda a: a if a else "YTC",
                             pcolor=lambda i: PERF_COLORS[(i or 0) % len(PERF_COLORS)])

init_db()  # create the tables on start-up (also when a web host imports this file)

if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG") == "1")
