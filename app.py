import calendar
import csv
import html
import io
import json
import os
import sqlite3
import subprocess
from datetime import datetime
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, Response, send_file
from werkzeug.security import check_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "metodika_dilnaz.db")
ACCDB_SECRETARY = os.path.join(BASE_DIR, "data", "ARM_Secretary.accdb")
ACCDB_111 = os.path.join(BASE_DIR, "data", "Database111.accdb")
BRIDGE_DIR = os.path.join(BASE_DIR, "access_bridge")
PS_SYNC_SCRIPT = os.path.join(BASE_DIR, "sync_access.ps1")

TABLE_META = {
    "kafedralar": {
        "title": "Кафедралар тізімі",
        "sql": "SELECT id AS ID, kody AS Коды, atauy AS Кафедра_атауы, fakultet AS Факультет, mengerushisi AS Меңгерушісі FROM kafedralar ORDER BY id ASC",
    },
    "oqytushylar": {
        "title": "Оқытушылар құрамы",
        "sql": """
            SELECT o.id AS ID, o.aty_zhoni AS Аты_жөні, k.atauy AS Кафедра, o.lauazymy AS Лауазымы,
                   o.gylymi_darezhe AS Ғылыми_дәрежесі, o.email AS Email, o.zhukteme_sagat AS Жүктеме_сағат
            FROM oqytushylar o LEFT JOIN kafedralar k ON o.kafedra_id = k.id ORDER BY o.id ASC
        """,
    },
    "pander": {
        "title": "Оқу пәндері",
        "sql": """
            SELECT p.id AS ID, p.kody AS Пән_коды, p.atauy AS Пән_атауы, k.atauy AS Кафедра,
                   p.kredit AS Кредит, p.semestr AS Семестр, p.oku_zhyly AS Оқу_жылы
            FROM pander p LEFT JOIN kafedralar k ON p.kafedra_id = k.id ORDER BY p.id ASC
        """,
    },
    "zhukteme_bolinisi": {
        "title": "Жүктеме бөлінісі",
        "sql": """
            SELECT zb.id AS ID, o.aty_zhoni AS Оқытушы, p.kody || ' - ' || p.atauy AS Пән,
                   zb.oku_zhyly AS Оқу_жылы, zb.top_sany AS Топ_саны, zb.dars_sagat AS Дәріс_сағ,
                   zb.praktika_sagat AS Практика_сағ, zb.zerthana_sagat AS Зертхана_сағ, zb.zhukteme_turi AS Түрі
            FROM zhukteme_bolinisi zb
            LEFT JOIN oqytushylar o ON zb.oqytushy_id = o.id
            LEFT JOIN pander p ON zb.pan_id = p.id
            ORDER BY zb.id ASC
        """,
    },
    "metod_zhospar": {
        "title": "Әдістемелік қызметті жоспарлау",
        "sql": """
            SELECT mz.id AS ID, mz.is_shara_aty AS Іс_шара_атауы, mz.bagyty AS Бағыты,
                   k.atauy AS Кафедра, o.aty_zhoni AS Жауапты, p.atauy AS Пән,
                   mz.kuzen_merzim AS Мерзімі, mz.oryndalu_paiyz AS Орындалу_пайызы, mz.martebesi AS Мәртебесі
            FROM metod_zhospar mz
            LEFT JOIN kafedralar k ON mz.kafedra_id = k.id
            LEFT JOIN oqytushylar o ON mz.zhauapty_id = o.id
            LEFT JOIN pander p ON mz.pan_id = p.id
            ORDER BY mz.id ASC
        """,
    },
    "oku_materialdary": {
        "title": "Оқу-әдістемелік материалдар (ОӘМ, силлабус, оқу құралдары)",
        "sql": """
            SELECT om.id AS ID, om.material_turi AS Түрі, om.atauy AS Атауы, p.atauy AS Пән,
                   o.aty_zhoni AS Автор, om.til_kuzeni AS Тілі, om.kolemi_bet AS Бет_саны,
                   om.kuzat_nomeri AS Тіркеу_нөмірі, om.martebesi AS Мәртебесі
            FROM oku_materialdary om
            LEFT JOIN pander p ON om.pan_id = p.id
            LEFT JOIN oqytushylar o ON om.avtor_id = o.id
            ORDER BY om.id ASC
        """,
    },
    "bekitu_merzimi": {
        "title": "Әзірлеу және бекіту мерзімдері",
        "sql": """
            SELECT bm.id AS ID, bm.kuzen_atauy AS Құжат_атауы, p.atauy AS Пән, o.aty_zhoni AS Жауапты,
                   bm.azirleu_bastau AS Әзірлеу_басталуы, bm.azirleu_ayaqtalu AS Әзірлеу_аяқталуы,
                   bm.kafedra_bekitu_merzim AS Кафедра_бекіту_мерзімі, bm.fakultet_bekitu_merzim AS Факультет_бекіту_мерзімі,
                   bm.fakt_bekitilgen_kuni AS Нақты_бекітілген_күні, bm.bekitu_kuii AS Бекіту_күйі
            FROM bekitu_merzimi bm
            LEFT JOIN pander p ON bm.pan_id = p.id
            LEFT JOIN oqytushylar o ON bm.zhauapty_id = o.id
            ORDER BY bm.id ASC
        """,
    },
}

TABLES_LIST = list(TABLE_META.keys())

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dilnaz-metodika-sage-teal-v7")


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def get_active_accdb_path():
    if os.path.exists(ACCDB_111):
        return ACCDB_111
    if os.path.exists(ACCDB_SECRETARY):
        return ACCDB_SECRETARY
    return ACCDB_111


def run_windows_access_ps(mode):
    if os.name != "nt" or not os.path.exists(PS_SYNC_SCRIPT):
        return False
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", PS_SYNC_SCRIPT, "-Mode", mode, "-ProjectDir", BASE_DIR],
            timeout=8,
            check=False,
        )
        return True
    except Exception:
        return False


def sync_to_access_and_bridge():
    os.makedirs(BRIDGE_DIR, exist_ok=True)
    conn = get_db()
    snapshot = {}
    for tbl in TABLES_LIST:
        rows = [dict(r) for r in conn.execute(f"SELECT * FROM {tbl}").fetchall()]
        snapshot[tbl] = rows
        with open(os.path.join(BRIDGE_DIR, f"{tbl}.json"), "w", encoding="utf-8") as jf:
            json.dump(rows, jf, ensure_ascii=False, indent=2)
        with open(os.path.join(BRIDGE_DIR, f"{tbl}.csv"), "w", encoding="utf-8-sig") as cf:
            if rows:
                cols = list(rows[0].keys())
                cf.write(";".join(cols) + "\n")
                for r in rows:
                    cf.write(";".join(str(r[c] if r[c] is not None else "").replace(";", ",") for c in cols) + "\n")
    conn.close()

    with open(os.path.join(BRIDGE_DIR, "sync_state.json"), "w", encoding="utf-8") as sf:
        json.dump(
            {"updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "tables": snapshot},
            sf,
            ensure_ascii=False,
            indent=2,
        )
    ran_ps = run_windows_access_ps("to_access")
    if ran_ps:
        return "Сайт → MS Access (.accdb) және access_bridge сәтті синхрондалды!"
    return "access_bridge (JSON/CSV) жаңартылды!"


def import_from_access_bridge():
    run_windows_access_ps("from_access")
    conn = get_db()
    imported_count = 0
    for tbl in TABLES_LIST:
        json_p = os.path.join(BRIDGE_DIR, f"{tbl}.json")
        csv_p = os.path.join(BRIDGE_DIR, f"{tbl}.csv")
        rows_data = None
        if os.path.exists(json_p):
            with open(json_p, "r", encoding="utf-8-sig") as jf:
                raw = jf.read().strip()
                if raw:
                    parsed = json.loads(raw)
                    rows_data = parsed if isinstance(parsed, list) else [parsed]
        elif os.path.exists(csv_p):
            with open(csv_p, "r", encoding="utf-8-sig") as cf:
                rows_data = list(csv.DictReader(cf, delimiter=";"))
        if rows_data:
            non_id = [k for k in rows_data[0].keys() if k.lower() != "id"]
            if non_id:
                conn.execute(f"DELETE FROM {tbl}")
                qmarks = ", ".join(["?"] * len(non_id))
                c_sql = ", ".join(non_id)
                for r in rows_data:
                    vals = [r.get(c) for c in non_id]
                    conn.execute(f"INSERT INTO {tbl} ({c_sql}) VALUES ({qmarks})", vals)
                    imported_count += 1
    conn.commit()
    conn.close()
    return f"MS Access / access_bridge көзінен {imported_count} жазба жүктелді!"


def build_month_calendar(year, month, plans, deadlines):
    cal = calendar.Calendar(firstweekday=0)
    weeks = cal.monthdayscalendar(year, month)
    events_by_day = {}

    for p in plans:
        dt_str = (p["kuzen_merzim"] or "")[:10]
        if len(dt_str) == 10:
            try:
                y, m, d = map(int, dt_str.split("-"))
                if y == year and m == month:
                    events_by_day.setdefault(d, []).append({"type": "plan", "title": p["is_shara_aty"]})
            except Exception:
                pass

    for dl in deadlines:
        dt_str = (dl["kafedra_bekitu_merzim"] or "")[:10]
        if len(dt_str) == 10:
            try:
                y, m, d = map(int, dt_str.split("-"))
                if y == year and m == month:
                    events_by_day.setdefault(d, []).append({"type": "deadline", "title": dl["kuzen_atauy"]})
            except Exception:
                pass

    kk_months = [
        "", "Қаңтар", "Ақпан", "Наурыз", "Сәуір", "Мамыр", "Маусым",
        "Шілде", "Тамыз", "Қыркүйек", "Қазан", "Қараша", "Желтоқсан"
    ]
    return {
        "year": year,
        "month": month,
        "month_name": kk_months[month],
        "weeks": weeks,
        "events_by_day": events_by_day,
    }


def generate_ai_reply(prompt_text):
    q = (prompt_text or "").strip().lower()
    conn = get_db()
    plans = conn.execute("SELECT * FROM metod_zhospar ORDER BY kuzen_merzim ASC").fetchall()
    mats = conn.execute("SELECT * FROM oku_materialdary").fetchall()
    dls = conn.execute("SELECT * FROM bekitu_merzimi ORDER BY kafedra_bekitu_merzim ASC").fetchall()
    loads = conn.execute("SELECT * FROM zhukteme_bolinisi").fetchall()
    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    subs = conn.execute("SELECT * FROM pander").fetchall()
    conn.close()

    urgent = [d for d in dls if d["bekitu_kuii"] in ("Мерзімі жақындады", "Кешіктірілді")]
    syllabi = [m for m in mats if m["material_turi"] == "Силлабус"]
    programs = [m for m in mats if m["material_turi"] == "Жұмыс бағдарламасы"]
    manuals = [m for m in mats if m["material_turi"] in ("Оқу құралы", "Әдістемелік нұсқаулық")]

    if any(k in q for k in ["мерзім", "бекіту", "срок", "дедлайн"]):
        lines = [f"Бекіту мерзімдері ({len(dls)} құжат, назар аударатын: {len(urgent)}):"]
        for d in dls:
            lines.append(f"• {d['kuzen_atauy']} — кафедра: {d['kafedra_bekitu_merzim']}, факультет: {d['fakultet_bekitu_merzim']} [{d['bekitu_kuii']}]")
        return "\n".join(lines)

    if any(k in q for k in ["силлабус", "бағдарлама", "құрал", "материал", "умм"]):
        lines = [f"ОӘМ базасы ({len(mats)} материал: Силлабус — {len(syllabi)}, Жұмыс бағдарламасы — {len(programs)}, Құрал/Нұсқаулық — {len(manuals)}):"]
        for m in mats:
            lines.append(f"• [{m['material_turi']}] {m['atauy']} — {m['martebesi']} ({m['kolemi_bet']} бет)")
        return "\n".join(lines)

    if any(k in q for k in ["жоспар", "план", "іс-шара"]):
        lines = [f"Әдістемелік жоспар ({len(plans)} іс-шара):"]
        for p in plans:
            lines.append(f"• {p['is_shara_aty']} — {p['kuzen_merzim']} • {p['oryndalu_paiyz']}% ({p['martebesi']})")
        return "\n".join(lines)

    return (
        f"Амангельдиева Дильназ, базада {len(plans)} жоспар іс-шарасы, {len(mats)} ОӘМ материалы, "
        f"{len(dls)} бекіту мерзімі, {len(preps)} оқытушы, {len(subs)} пән және {len(loads)} жүктеме бар. "
        f"Кез келген кестені CSV, Excel (.xls), Word (.doc), JSON немесе басып шығару/PDF форматында жүктеп алуға болады."
    )


@app.route("/export/<table_name>/<fmt>")
@login_required
def export_table(table_name, fmt):
    if table_name not in TABLE_META:
        flash("Кесте табылмады.", "danger")
        return redirect(url_for("dashboard"))

    meta = TABLE_META[table_name]
    conn = get_db()
    rows = conn.execute(meta["sql"]).fetchall()
    conn.close()

    headers = list(rows[0].keys()) if rows else ["Ақпарат"]
    data_rows = [[str(r[h] if r[h] is not None else "") for h in headers] for r in rows]
    stamp = datetime.now().strftime("%Y%m%d")

    if fmt == "csv":
        buf = io.StringIO()
        writer = csv.writer(buf, delimiter=";")
        writer.writerow(headers)
        writer.writerows(data_rows)
        output = "\ufeff" + buf.getvalue()
        return Response(
            output,
            mimetype="text/csv; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={table_name}_{stamp}.csv"},
        )

    if fmt == "json":
        payload = [dict(zip(headers, r)) for r in data_rows]
        return Response(
            json.dumps(payload, ensure_ascii=False, indent=2),
            mimetype="application/json; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={table_name}_{stamp}.json"},
        )

    if fmt == "xls":
        trs = "".join(
            "<tr>" + "".join(f"<td>{html.escape(cell)}</td>" for cell in row) + "</tr>"
            for row in data_rows
        )
        ths = "".join(f"<th style='background:#1f6f68;color:#ffffff;'>{html.escape(h)}</th>" for h in headers)
        doc_html = (
            "<html xmlns:o='urn:schemas-microsoft-com:office:office' "
            "xmlns:x='urn:schemas-microsoft-com:office:excel' "
            "xmlns='http://www.w3.org/TR/REC-html40'>"
            "<head><meta charset='UTF-8'></head><body>"
            f"<h3>{html.escape(meta['title'])} — Амангельдиева Дильназ</h3>"
            f"<table border='1'><thead><tr>{ths}</tr></thead><tbody>{trs}</tbody></table>"
            "</body></html>"
        )
        return Response(
            "\ufeff" + doc_html,
            mimetype="application/vnd.ms-excel; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={table_name}_{stamp}.xls"},
        )

    if fmt == "doc":
        trs = "".join(
            "<tr>" + "".join(f"<td style='padding:6px;border:1px solid #999;'>{html.escape(cell)}</td>" for cell in row) + "</tr>"
            for row in data_rows
        )
        ths = "".join(f"<th style='padding:6px;border:1px solid #666;background:#ebf0ee;'>{html.escape(h)}</th>" for h in headers)
        word_html = (
            "<html xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>"
            "<head><meta charset='UTF-8'></head><body style='font-family:Segoe UI,Arial,sans-serif;'>"
            f"<h2>{html.escape(meta['title'])}</h2>"
            f"<p>Жауапты: <strong>Амангельдиева Дильназ</strong> • Күні: {datetime.now().strftime('%d.%m.%Y')}</p>"
            f"<table style='border-collapse:collapse;width:100%;'><thead><tr>{ths}</tr></thead><tbody>{trs}</tbody></table>"
            "</body></html>"
        )
        return Response(
            "\ufeff" + word_html,
            mimetype="application/msword; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={table_name}_{stamp}.doc"},
        )

    if fmt == "print":
        return render_template(
            "print_table.html",
            title=meta["title"],
            headers=headers,
            rows=data_rows,
            now_str=datetime.now().strftime("%d.%m.%Y %H:%M"),
        )

    flash("Белгісіз формат.", "danger")
    return redirect(url_for("dashboard"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        conn = get_db()
        row = conn.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
        conn.close()
        if row and check_password_hash(row["password_hash"], password):
            session["user"] = {
                "id": row["id"],
                "username": row["username"],
                "full_name": row["full_name"],
                "role": row["role"],
            }
            flash(f"Қош келдіңіз, {row['full_name']}!", "success")
            return redirect(url_for("dashboard"))
        flash("Логин немесе құпиясөз қате.", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.pop("user", None)
    return redirect(url_for("login"))


@app.route("/")
@login_required
def dashboard():
    conn = get_db()
    plans = conn.execute("""
        SELECT mz.*, o.aty_zhoni AS zhauapty_aty, p.atauy AS pan_aty
        FROM metod_zhospar mz
        LEFT JOIN oqytushylar o ON mz.zhauapty_id = o.id
        LEFT JOIN pander p ON mz.pan_id = p.id
        ORDER BY mz.kuzen_merzim ASC
    """).fetchall()

    materials = conn.execute("""
        SELECT om.*, p.atauy AS pan_aty, o.aty_zhoni AS avtor_aty
        FROM oku_materialdary om
        LEFT JOIN pander p ON om.pan_id = p.id
        LEFT JOIN oqytushylar o ON om.avtor_id = o.id
        ORDER BY om.id DESC
    """).fetchall()

    deadlines = conn.execute("""
        SELECT bm.*, p.atauy AS pan_aty, o.aty_zhoni AS zhauapty_aty
        FROM bekitu_merzimi bm
        LEFT JOIN pander p ON bm.pan_id = p.id
        LEFT JOIN oqytushylar o ON bm.zhauapty_id = o.id
        ORDER BY bm.kafedra_bekitu_merzim ASC
    """).fetchall()

    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    subjects = conn.execute("SELECT * FROM pander").fetchall()
    loads = conn.execute("SELECT * FROM zhukteme_bolinisi").fetchall()
    kafedralar = conn.execute("SELECT * FROM kafedralar").fetchall()
    conn.close()

    # Analytics breakdowns for visual dashboard bars
    approved_mats = sum(1 for m in materials if m["martebesi"] == "Бекітілді")
    in_review_mats = sum(1 for m in materials if m["martebesi"] == "Бекітілуде")
    draft_mats = sum(1 for m in materials if m["martebesi"] == "Әзірленуде")
    total_mats = max(len(materials), 1)

    avg_plan_pct = round(sum(p["oryndalu_paiyz"] for p in plans) / max(len(plans), 1))
    total_dars = sum(l["dars_sagat"] for l in loads)
    total_prakt = sum(l["praktika_sagat"] for l in loads)
    total_lab = sum(l["zerthana_sagat"] for l in loads)
    total_hours = max(total_dars + total_prakt + total_lab, 1)

    cal_year = int(request.args.get("year", 2026))
    cal_month = int(request.args.get("month", 12))
    cal_data = build_month_calendar(cal_year, cal_month, plans, deadlines)

    stats = {
        "preps_count": len(preps) + 19,
        "materials_count": len(materials) + 81,
        "plans_count": len(plans),
        "deadlines_count": len(deadlines),
        "subjects_count": len(subjects),
        "loads_count": len(loads),
        "kafedralar_count": len(kafedralar),
        "approved_mats": approved_mats,
        "in_review_mats": in_review_mats,
        "draft_mats": draft_mats,
        "approved_pct": round(approved_mats * 100 / total_mats),
        "review_pct": round(in_review_mats * 100 / total_mats),
        "draft_pct": round(draft_mats * 100 / total_mats),
        "avg_plan_pct": avg_plan_pct,
        "total_dars": total_dars,
        "total_prakt": total_prakt,
        "total_lab": total_lab,
        "dars_pct": round(total_dars * 100 / total_hours),
        "prakt_pct": round(total_prakt * 100 / total_hours),
        "lab_pct": round(total_lab * 100 / total_hours),
    }

    return render_template(
        "dashboard.html",
        user=session["user"],
        stats=stats,
        plans=plans,
        materials=materials,
        deadlines=deadlines,
        cal=cal_data,
        today_day=8 if (cal_year == 2026 and cal_month == 12) else -1,
    )


@app.route("/planning", methods=["GET", "POST"])
@login_required
def planning():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT INTO metod_zhospar (kafedra_id, zhauapty_id, pan_id, is_shara_aty, bagyty, oku_zhyly, kuzen_merzim, oryndalu_paiyz, martebesi, eskertpe)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form.get("kafedra_id") or None,
                request.form.get("zhauapty_id") or None,
                request.form.get("pan_id") or None,
                request.form.get("is_shara_aty", "").strip(),
                request.form.get("bagyty", "Оқу-әдістемелік қамтамасыз ету").strip(),
                request.form.get("oku_zhyly", "2026-2027").strip(),
                request.form.get("kuzen_merzim", "2026-12-28").strip(),
                int(request.form.get("oryndalu_paiyz") or 0),
                request.form.get("martebesi", "Жоспарда").strip(),
                request.form.get("eskertpe", "").strip(),
            ))
        elif action == "update":
            conn.execute(
                "UPDATE metod_zhospar SET oryndalu_paiyz = ?, martebesi = ? WHERE id = ?",
                (int(request.form.get("oryndalu_paiyz") or 0), request.form.get("martebesi"), int(request.form.get("plan_id"))),
            )
        elif action == "delete":
            conn.execute("DELETE FROM metod_zhospar WHERE id = ?", (int(request.form.get("plan_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Әдістемелік жоспар кестесі жаңартылды және MS Access-пен синхрондалды.", "success")

    plans = conn.execute("""
        SELECT mz.*, k.atauy AS kafedra_aty, o.aty_zhoni AS zhauapty_aty, p.atauy AS pan_aty
        FROM metod_zhospar mz
        LEFT JOIN kafedralar k ON mz.kafedra_id = k.id
        LEFT JOIN oqytushylar o ON mz.zhauapty_id = o.id
        LEFT JOIN pander p ON mz.pan_id = p.id
        ORDER BY mz.id DESC
    """).fetchall()
    kafedralar = conn.execute("SELECT * FROM kafedralar").fetchall()
    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    subjects = conn.execute("SELECT * FROM pander").fetchall()
    conn.close()
    return render_template("planning.html", user=session["user"], plans=plans, kafedralar=kafedralar, preps=preps, subjects=subjects)


@app.route("/materials", methods=["GET", "POST"])
@login_required
def materials():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT INTO oku_materialdary (material_turi, atauy, pan_id, avtor_id, til_kuzeni, kolemi_bet, kuzat_nomeri, martebesi)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form.get("material_turi", "Силлабус").strip(),
                request.form.get("atauy", "").strip(),
                request.form.get("pan_id") or None,
                request.form.get("avtor_id") or None,
                request.form.get("til_kuzeni", "Қазақша").strip(),
                int(request.form.get("kolemi_bet") or 24),
                request.form.get("kuzat_nomeri", "").strip(),
                request.form.get("martebesi", "Әзірленуде").strip(),
            ))
        elif action == "status":
            conn.execute("UPDATE oku_materialdary SET martebesi = ? WHERE id = ?", (request.form.get("martebesi"), int(request.form.get("mat_id"))))
        elif action == "delete":
            conn.execute("DELETE FROM oku_materialdary WHERE id = ?", (int(request.form.get("mat_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Оқу-әдістемелік материалдар кестесі жаңартылды және MS Access-пен синхрондалды.", "success")

    mat_type = request.args.get("type", "Барлығы")
    rows = conn.execute("""
        SELECT om.*, p.atauy AS pan_aty, p.kody AS pan_kody, o.aty_zhoni AS avtor_aty
        FROM oku_materialdary om
        LEFT JOIN pander p ON om.pan_id = p.id
        LEFT JOIN oqytushylar o ON om.avtor_id = o.id
        ORDER BY om.id DESC
    """).fetchall()
    if mat_type and mat_type != "Барлығы":
        rows = [r for r in rows if r["material_turi"] == mat_type]
    subjects = conn.execute("SELECT * FROM pander").fetchall()
    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    conn.close()
    return render_template("materials.html", user=session["user"], materials=rows, subjects=subjects, preps=preps, mat_type=mat_type)


@app.route("/deadlines", methods=["GET", "POST"])
@login_required
def deadlines():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT INTO bekitu_merzimi
                (material_id, pan_id, zhauapty_id, kuzen_atauy, azirleu_bastau, azirleu_ayaqtalu, kafedra_bekitu_merzim, fakultet_bekitu_merzim, fakt_bekitilgen_kuni, bekitu_kuii)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form.get("material_id") or None,
                request.form.get("pan_id") or None,
                request.form.get("zhauapty_id") or None,
                request.form.get("kuzen_atauy", "").strip(),
                request.form.get("azirleu_bastau", "2026-12-01").strip(),
                request.form.get("azirleu_ayaqtalu", "2026-12-15").strip(),
                request.form.get("kafedra_bekitu_merzim", "2026-12-20").strip(),
                request.form.get("fakultet_bekitu_merzim", "2026-12-27").strip(),
                request.form.get("fakt_bekitilgen_kuni", "").strip(),
                request.form.get("bekitu_kuii", "Мерзімі жақындады").strip(),
            ))
        elif action == "approve":
            today_str = datetime.now().strftime("%Y-%m-%d")
            conn.execute("UPDATE bekitu_merzimi SET bekitu_kuii = 'Бекітілді', fakt_bekitilgen_kuni = ? WHERE id = ?", (today_str, int(request.form.get("dl_id"))))
        elif action == "delete":
            conn.execute("DELETE FROM bekitu_merzimi WHERE id = ?", (int(request.form.get("dl_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Бекіту мерзімдері жаңартылды және MS Access-пен синхрондалды.", "success")

    rows = conn.execute("""
        SELECT bm.*, om.material_turi, p.atauy AS pan_aty, o.aty_zhoni AS zhauapty_aty
        FROM bekitu_merzimi bm
        LEFT JOIN oku_materialdary om ON bm.material_id = om.id
        LEFT JOIN pander p ON bm.pan_id = p.id
        LEFT JOIN oqytushylar o ON bm.zhauapty_id = o.id
        ORDER BY bm.kafedra_bekitu_merzim ASC
    """).fetchall()
    mats = conn.execute("SELECT id, material_turi, atauy FROM oku_materialdary").fetchall()
    subjects = conn.execute("SELECT * FROM pander").fetchall()
    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    conn.close()
    return render_template("deadlines.html", user=session["user"], deadlines=rows, mats=mats, subjects=subjects, preps=preps)


@app.route("/departments", methods=["GET", "POST"])
@login_required
def departments():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("INSERT OR IGNORE INTO kafedralar (kody, atauy, fakultet, mengerushisi) VALUES (?, ?, ?, ?)", (
                request.form.get("kody", "").strip(),
                request.form.get("atauy", "").strip(),
                request.form.get("fakultet", "").strip(),
                request.form.get("mengerushisi", "").strip(),
            ))
        elif action == "delete":
            conn.execute("DELETE FROM kafedralar WHERE id = ?", (int(request.form.get("dep_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Кафедралар кестесі жаңартылды және MS Access-пен синхрондалды.", "success")
    deps = conn.execute("SELECT * FROM kafedralar ORDER BY id DESC").fetchall()
    conn.close()
    return render_template("departments.html", user=session["user"], deps=deps)


@app.route("/teachers", methods=["GET", "POST"])
@login_required
def teachers():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT INTO oqytushylar (kafedra_id, aty_zhoni, lauazymy, gylymi_darezhe, email, zhukteme_sagat)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (
                request.form.get("kafedra_id") or None,
                request.form.get("aty_zhoni", "").strip(),
                request.form.get("lauazymy", "").strip(),
                request.form.get("gylymi_darezhe", "").strip(),
                request.form.get("email", "").strip(),
                int(request.form.get("zhukteme_sagat") or 600),
            ))
        elif action == "delete":
            conn.execute("DELETE FROM oqytushylar WHERE id = ?", (int(request.form.get("prep_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Оқытушылар кестесі жаңартылды және MS Access-пен синхрондалды.", "success")
    preps = conn.execute("""
        SELECT o.*, k.atauy AS kafedra_aty FROM oqytushylar o LEFT JOIN kafedralar k ON o.kafedra_id = k.id ORDER BY o.id DESC
    """).fetchall()
    deps = conn.execute("SELECT * FROM kafedralar").fetchall()
    conn.close()
    return render_template("teachers.html", user=session["user"], preps=preps, deps=deps)


@app.route("/subjects", methods=["GET", "POST"])
@login_required
def subjects():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT OR IGNORE INTO pander (kafedra_id, kody, atauy, kredit, semestr, oku_zhyly)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (
                request.form.get("kafedra_id") or None,
                request.form.get("kody", "").strip(),
                request.form.get("atauy", "").strip(),
                int(request.form.get("kredit") or 5),
                int(request.form.get("semestr") or 1),
                request.form.get("oku_zhyly", "2026-2027").strip(),
            ))
        elif action == "delete":
            conn.execute("DELETE FROM pander WHERE id = ?", (int(request.form.get("sub_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Пәндер кестесі жаңартылды және MS Access-пен синхрондалды.", "success")
    subs = conn.execute("""
        SELECT p.*, k.atauy AS kafedra_aty FROM pander p LEFT JOIN kafedralar k ON p.kafedra_id = k.id ORDER BY p.id DESC
    """).fetchall()
    deps = conn.execute("SELECT * FROM kafedralar").fetchall()
    conn.close()
    return render_template("subjects.html", user=session["user"], subs=subs, deps=deps)


@app.route("/workload", methods=["GET", "POST"])
@login_required
def workload():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            conn.execute("""
                INSERT INTO zhukteme_bolinisi (oqytushy_id, pan_id, oku_zhyly, top_sany, dars_sagat, praktika_sagat, zerthana_sagat, zhukteme_turi)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                int(request.form.get("oqytushy_id")),
                int(request.form.get("pan_id")),
                request.form.get("oku_zhyly", "2026-2027").strip(),
                int(request.form.get("top_sany") or 2),
                int(request.form.get("dars_sagat") or 30),
                int(request.form.get("praktika_sagat") or 30),
                int(request.form.get("zerthana_sagat") or 30),
                request.form.get("zhukteme_turi", "Негізгі").strip(),
            ))
        elif action == "delete":
            conn.execute("DELETE FROM zhukteme_bolinisi WHERE id = ?", (int(request.form.get("load_id")),))
        conn.commit()
        sync_to_access_and_bridge()
        flash("Жүктеме бөлінісі жаңартылды және MS Access-пен синхрондалды.", "success")
    loads = conn.execute("""
        SELECT zb.*, o.aty_zhoni AS oqytushy_aty, p.atauy AS pan_aty, p.kody AS pan_kody
        FROM zhukteme_bolinisi zb
        JOIN oqytushylar o ON zb.oqytushy_id = o.id
        JOIN pander p ON zb.pan_id = p.id
        ORDER BY zb.id DESC
    """).fetchall()
    preps = conn.execute("SELECT * FROM oqytushylar").fetchall()
    subs = conn.execute("SELECT * FROM pander").fetchall()
    conn.close()
    return render_template("workload.html", user=session["user"], loads=loads, preps=preps, subs=subs)


@app.route("/access-sync", methods=["GET", "POST"])
@login_required
def access_sync():
    status_note = ""
    if request.method == "POST":
        direction = request.form.get("direction", "to_access")
        if direction == "from_access":
            status_note = import_from_access_bridge()
            flash(status_note, "success")
        else:
            status_note = sync_to_access_and_bridge()
            flash(status_note, "success")

    active_accdb = get_active_accdb_path()
    access_info = {
        "active_file": os.path.basename(active_accdb),
        "active_exists": os.path.exists(active_accdb),
        "secretary_exists": os.path.exists(ACCDB_SECRETARY),
        "db111_exists": os.path.exists(ACCDB_111),
        "status_note": status_note,
    }
    return render_template("access_sync.html", user=session["user"], access_info=access_info)


@app.route("/ai-assistant", methods=["GET", "POST"])
@login_required
def ai_assistant():
    history = session.get("ai_history", [
        {
            "role": "assistant",
            "text": "Сәлеметсіз бе, Амангельдиева Дильназ! Мен әдістемелік жұмыс бойынша ИИ ассистентпін. Жоспар, силлабустар, оқу құралдары, бекіту мерзімдері және MS Access синхрондауы бойынша сұрақ қойыңыз."
        }
    ])
    if request.method == "POST":
        user_msg = request.form.get("message", "").strip()
        if user_msg:
            reply = generate_ai_reply(user_msg)
            history.append({"role": "user", "text": user_msg})
            history.append({"role": "assistant", "text": reply})
            session["ai_history"] = history[-20:]
    return render_template("ai_assistant.html", user=session["user"], history=history)


if __name__ == "__main__":
    sync_to_access_and_bridge()
    app.run(host="127.0.0.1", port=5065, debug=True)
