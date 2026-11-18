
from fastapi import FastAPI, HTTPException, Request, Form
from fastapi.responses import HTMLResponse, RedirectResponse
from starlette.middleware.sessions import SessionMiddleware
from passlib.context import CryptContext
import os
from pathlib import Path
from datetime import datetime
import sqlite3
import math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from fastapi.responses import StreamingResponse
from io import BytesIO
app = FastAPI(title="AQUA WATCH")

SECRET_KEY = os.getenv("AQUA_SECRET_KEY")

if not SECRET_KEY:
    raise RuntimeError("AQUA_SECRET_KEY topilmadi")

pwd_context = CryptContext(
    schemes=["pbkdf2_sha256"],
    deprecated="auto"
)

ADMIN_USERNAME = "water"
ADMIN_PASSWORD_HASH = os.getenv("AQUA_ADMIN_PASSWORD_HASH")

if not ADMIN_PASSWORD_HASH:
    raise RuntimeError("Administrator parol xeshi topilmadi")

app.add_middleware(
    SessionMiddleware,
    secret_key=SECRET_KEY,
    session_cookie="aqua_session",
    same_site="strict",
    https_only=False
)

DB_PATH = Path(__file__).with_name("aqua_watch.db")


def connect_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    return db


def init_db():
    with connect_db() as db:
        db.execute("""
            CREATE TABLE IF NOT EXISTS readings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                value_ntu REAL NOT NULL,
                created_at TEXT NOT NULL,
                source TEXT NOT NULL
            )
        """)

        columns = [
            row["name"]
            for row in db.execute(
                "PRAGMA table_info(readings)"
            ).fetchall()
        ]

        if "note" not in columns:
            db.execute(
                "ALTER TABLE readings ADD COLUMN note TEXT"
            )

        db.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                id INTEGER PRIMARY KEY CHECK (id=1),
                threshold REAL
            )
        """)

        db.execute("""
            INSERT OR IGNORE INTO settings (id, threshold)
            VALUES (1, NULL)
        """)

        db.execute("""
            CREATE TABLE IF NOT EXISTS alerts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                value_ntu REAL NOT NULL,
                threshold_ntu REAL NOT NULL,
                created_at TEXT NOT NULL,
                resolved_at TEXT,
                status TEXT NOT NULL
            )
        """)


init_db()


def require_admin(request: Request):
    if request.session.get("admin") != ADMIN_USERNAME:
        raise HTTPException(
            status_code=401,
            detail="Avval tizimga kiring"
        )


@app.get("/login", response_class=HTMLResponse)
def login_page():
    return """
    <html lang="uz">
    <head>
        <meta charset="UTF-8">
        <title>AQUA WATCH - Kirish</title>
    </head>
    <body style="font-family:Arial;background:#edf3f8;padding:60px">
        <div style="background:white;padding:30px;max-width:350px;margin:auto;border-radius:12px">
            <h2>AQUA WATCH</h2>
            <h3>Administrator kirishi</h3>
            <form method="post" action="/login">
                <input name="username" placeholder="Login" required>
                <br><br>
                <input name="password" type="password" placeholder="Parol" required>
                <br><br>
                <button type="submit">Kirish</button>
            </form>
        </div>
    </body>
    </html>
    """


@app.post("/login")
def login(
    request: Request,
    username: str = Form(...),
    password: str = Form(...)
):
    if username != ADMIN_USERNAME:
        raise HTTPException(
            status_code=401,
            detail="Login yoki parol noto'g'ri"
        )

    if not pwd_context.verify(password, ADMIN_PASSWORD_HASH):
        raise HTTPException(
            status_code=401,
            detail="Login yoki parol noto'g'ri"
        )

    request.session["admin"] = ADMIN_USERNAME

    return RedirectResponse("/", status_code=303)


@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/login", status_code=303)


@app.get("/", response_class=HTMLResponse)
def dashboard(request: Request):

    if request.session.get("admin") != ADMIN_USERNAME:
        return RedirectResponse("/login", status_code=303)

    return """
<!DOCTYPE html>
<html lang="uz">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AQUA WATCH</title>

<style>
*{box-sizing:border-box}
body{margin:0;background:#edf3f8;color:#17324d;font-family:Arial}
header{background:#075985;color:white;padding:24px;text-align:center}
main{max-width:1000px;margin:25px auto;padding:15px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:16px}
.card{background:white;padding:22px;border-radius:12px;margin-bottom:16px;box-shadow:0 3px 12px #0001}
.value{font-size:40px;color:#0284c7;font-weight:bold}
.muted{color:#64748b;font-size:13px}
input,button{padding:11px;border:1px solid #cbd5e1;border-radius:7px;font-size:15px}
button{background:#0369a1;color:white;border:0;cursor:pointer}
button:hover{background:#075985}
canvas{width:100%;height:260px}
.alert{background:#fee2e2;color:#991b1b;padding:14px;border-radius:8px;margin:8px 0}
.ok{background:#dcfce7;color:#166534;padding:14px;border-radius:8px}
table{width:100%;border-collapse:collapse}
td,th{text-align:left;padding:10px;border-bottom:1px solid #e2e8f0}
@media(max-width:600px){main{padding:10px}.value{font-size:32px}}
</style>
</head>

<body>

<header>
<h1>AQUA WATCH</h1>
<a href="/logout" style="color:white;background:#0c4a6e;padding:10px 18px;border-radius:7px;text-decoration:none;display:inline-block">Tizimdan chiqish</a>
<p>Suv loyqaligini monitoring qilish platformasi</p>
</header>

<main>

<div class="grid">

<section class="card">
<section class="card">
<h2>Excel hisobot</h2>
<p class="muted">
Barcha o‘lchovlar va umumiy statistikani Excel formatida yuklab olish.
</p>
<a href="/api/reports/excel"
style="display:inline-block;background:#15803d;color:white;
padding:12px 20px;border-radius:7px;text-decoration:none;">
Excel hisobotni yuklab olish
</a>
</section>
<h3>Jami o‘lchovlar</h3>
<div class="value" id="totalReadings">0</div>
<p class="muted">Saqlangan o‘lchovlar soni</p>
</section>

<section class="card">
<h3>O‘rtacha loyqalik</h3>
<div class="value" id="averageNtu">0.00</div>
<p class="muted">NTU bo‘yicha o‘rtacha</p>
</section>

<section class="card">
<h3>Eng yuqori loyqalik</h3>
<div class="value" id="maximumNtu">0.00</div>
<p class="muted">Eng yuqori NTU</p>
</section>

<section class="card">
<h3>Joriy loyqalik</h3>
<div class="value" id="current">-- NTU</div>
<p class="muted">Oxirgi saqlangan o‘lchov</p>
</section>

<section class="card">
<h3>Belgilangan chegara</h3>
<div class="value" id="threshold">Sozlanmagan</div>
<p class="muted">Mutaxassis tasdiqlagan qiymat</p>
</section>

</div>

<section class="card">
<h2>Tizim holati</h2>
<p id="system">Ma’lumot yuklanmoqda...</p>
<p class="muted">Hozirgi versiya sinov rejimida. Sensor ulanmagan.</p>
</section>

<section class="card">
<h2>Ogohlantirish holati</h2>
<div id="alarm" class="ok">
Chegara sozlanmagan. Avtomatik baholash faol emas.
</div>
</section>

<section class="card">
<h2>Loyqalik grafigi</h2>
<canvas id="chart" width="900" height="260"></canvas>
<p class="muted">Oxirgi 50 ta saqlangan o‘lchov.</p>
</section>

<section class="card">
<h2>Chegara qiymatini sozlash</h2>
<p class="muted">
Faqat mas’ul mutaxassis tasdiqlagan NTU qiymatini kiriting.
</p>

<input id="limit" type="number" min="0" step="0.01"
placeholder="Tasdiqlangan NTU chegarasi">

<button onclick="saveThreshold()">Chegarani saqlash</button>
<button onclick="clearThreshold()">Chegarani bekor qilish</button>

<p id="settingMessage"></p>
</section>

<section class="card">
<h2>Qo‘lda NTU kiritish</h2>
<p class="muted">
Operator tomonidan o‘lchangan suv loyqaligi qiymatini kiriting.
</p>

<label for="ntu">Suv loyqaligi (NTU)</label><br>

<input id="ntu" type="number" min="0" step="0.01"
placeholder="Masalan: 1.25" required>

<br><br>

<label for="measurementNote">Izoh</label><br>

<input id="measurementNote" type="text"
maxlength="500"
placeholder="O‘lchov haqida izoh">

<br><br>

<button onclick="addReading()">Ma’lumotni saqlash</button>

<p id="message"></p>
</section>

<section class="card">
<h2>Ogohlantirishlar tarixi</h2>
<div id="alerts">Yuklanmoqda...</div>
</section>

<section class="card">
<h2>Oxirgi o‘lchovlar</h2>
<div id="history">Yuklanmoqda...</div>
</section>

<section class="card">
<h2>O‘lchovlarni sana bo‘yicha qidirish</h2>
<label for="dateFrom">Boshlanish sanasi:</label><br>
<input type="date" id="dateFrom">
<br><br>
<label for="dateTo">Tugash sanasi:</label><br>
<input type="date" id="dateTo">
<br><br>
<button onclick="filterReadings()">Qidirish</button>
<button onclick="loadData()">Barchasini ko‘rsatish</button>
<button onclick="downloadFilteredExcel()">Tanlangan davrni Excelga yuklab olish</button>
<div id="filteredHistory"></div>
</section>

</main>

<script>

async function api(url, options={}) {
    const response = await fetch(url, options);
    const data = await response.json();

    if (!response.ok) {
        throw new Error(data.detail || 'Xatolik');
    }

    return data;
}


// HTML xavfsiz chiqarish
function escapeHtml(value) {
    return String(value ?? '').replace(/[&<>"']/g, function(char) {
        return {
            '&': '&amp;',
            '<': '&lt;',
            '>': '&gt;',
            '"': '&quot;',
            "'": '&#39;'
        }[char];
    });
}


async function loadData() {

    try {

        const data = await api('/api/readings');
        const rows = data.readings;

        document.getElementById('totalReadings').textContent = data.total;

        const values = rows.map(r => Number(r.value_ntu));

        const average = values.length
            ? values.reduce((sum, value) => sum + value, 0) / values.length
            : 0;

        const maximum = values.length
            ? Math.max(...values)
            : 0;

        document.getElementById('averageNtu').textContent =
            average.toFixed(2) + ' NTU';

        document.getElementById('maximumNtu').textContent =
            maximum.toFixed(2) + ' NTU';

        document.getElementById('current').textContent =
            rows.length
                ? Number(rows[rows.length-1].value_ntu).toFixed(2) + ' NTU'
                : '-- NTU';


        document.getElementById('history').innerHTML =
            rows.slice().reverse().map(r =>

                '<p><b>' +
                Number(r.value_ntu).toFixed(2) +
                ' NTU</b> — ' +
                escapeHtml(r.created_at) +

                ' <span class="muted">(' +
                escapeHtml(r.source) +
                ')</span>' +

                (r.note
                    ? '<br><span class="muted">Izoh: ' +
                      escapeHtml(r.note) +
                      '</span>'
                    : '') +

                '</p>'

            ).join('') || 'Hozircha ma’lumot yo‘q';


        drawChart(rows);


        const state = await api('/api/status');

        document.getElementById('threshold').textContent =
            state.threshold === null
                ? 'Sozlanmagan'
                : Number(state.threshold).toFixed(2) + ' NTU';

        document.getElementById('system').textContent =
            'Platforma: ishlayapti | Sensor: ulanmagan | Sinov yozuvlari: ' +
            data.total;


        const alarm = document.getElementById('alarm');

        if (state.threshold === null) {

            alarm.className = 'ok';
            alarm.textContent =
                'Chegara sozlanmagan. Avtomatik baholash faol emas.';

        } else if (state.active_alert) {

            alarm.className = 'alert';
            alarm.textContent =
                'OGOHLANTIRISH: oxirgi qiymat belgilangan chegaradan oshgan. Mas’ul xodim tekshirishi kerak.';

        } else {

            alarm.className = 'ok';
            alarm.textContent =
                'Faol ogohlantirish yo‘q. Bu suv xavfsizligini tasdiqlamaydi.';
        }


        const alerts = await api('/api/alerts');

        document.getElementById('alerts').innerHTML =
            alerts.length
                ? alerts.map(a =>

                    '<div class="' +
                    (a.status === 'ACTIVE' ? 'alert' : 'ok') +
                    '">' +

                    '<b>' + escapeHtml(a.status) + '</b> — ' +
                    Number(a.value_ntu).toFixed(2) + ' NTU' +

                    '<br><span class="muted">Chegara: ' +
                    Number(a.threshold_ntu).toFixed(2) +
                    ' NTU | ' + escapeHtml(a.created_at) +
                    '</span>' +

                    (a.resolved_at
                        ? '<br><span class="muted">Yopilgan: ' +
                          escapeHtml(a.resolved_at) +
                          '</span>'
                        : '') +

                    '</div>'

                ).join('')
                : 'Hozircha ogohlantirish tarixi yo‘q.';


    } catch(e) {

        document.getElementById('message').textContent = e.message;

    }
}


function drawChart(rows) {

    const c = document.getElementById('chart');
    const ctx = c.getContext('2d');

    const w = c.width;
    const h = c.height;

    ctx.clearRect(0, 0, w, h);

    ctx.strokeStyle = '#dbe4ec';

    for (let i = 0; i < 5; i++) {

        let y = 20 + i * (h - 45) / 4;

        ctx.beginPath();
        ctx.moveTo(45, y);
        ctx.lineTo(w - 10, y);
        ctx.stroke();
    }

    if (!rows.length) {

        ctx.fillStyle = '#64748b';
        ctx.fillText('Hozircha ma’lumot yo‘q', 55, 130);

        return;
    }

    const vals = rows.map(r => Number(r.value_ntu));
    const max = Math.max(...vals, 1);

    ctx.strokeStyle = '#0284c7';
    ctx.lineWidth = 3;
    ctx.beginPath();

    vals.forEach((v, i) => {

        const x = 45 + (i / Math.max(vals.length - 1, 1)) * (w - 60);
        const y = h - 25 - (v / max) * (h - 55);

        if (i === 0) {
            ctx.moveTo(x, y);
        } else {
            ctx.lineTo(x, y);
        }
    });

    ctx.stroke();
}


async function filterReadings() {
    const from = document.getElementById('dateFrom').value;
    const to = document.getElementById('dateTo').value;
    const result = document.getElementById('filteredHistory');

    if (!from || !to) {
        result.textContent = 'Boshlanish va tugash sanasini tanlang.';
        return;
    }
    if (from > to) {
        result.textContent = 'Sana oralig‘i noto‘g‘ri.';
        return;
    }

    try {
        const data = await api('/api/readings/all');
        const filtered = data.readings.filter(r => {
            const date = String(r.created_at || '').slice(0, 10);
            return date >= from && date <= to;
        });

        result.innerHTML = filtered.length
            ? filtered.map(r =>
                '<p><b>' +
                Number(r.value_ntu).toFixed(2) +
                ' NTU</b> — ' +
                escapeHtml(r.created_at) +
                '<br><span class="muted">Izoh: ' +
                escapeHtml(r.note || 'Yo‘q') +
                '</span></p>'
            ).join('')
            : 'Tanlangan davrda o‘lchov topilmadi.';
    } catch (e) {
        result.textContent = e.message;
    }
}


function downloadFilteredExcel() {
    const from = document.getElementById('dateFrom').value;
    const to = document.getElementById('dateTo').value;

    if (!from || !to) {
        alert('Boshlanish va tugash sanasini tanlang.');
        return;
    }
    if (from > to) {
        alert('Sana oralig‘i noto‘g‘ri.');
        return;
    }

    window.location.href =
        '/api/reports/excel?date_from=' +
        encodeURIComponent(from) +
        '&date_to=' +
        encodeURIComponent(to);
}


async function addReading() {

    const input = document.getElementById('ntu');
    const value = Number(input.value);

    const note = document.getElementById('measurementNote').value.trim();

    if (
        input.value === '' ||
        !Number.isFinite(value) ||
        value < 0
    ) {

        document.getElementById('message').textContent =
            'Noto‘g‘ri qiymat.';

        return;
    }

    if (note.length > 500) {

        document.getElementById('message').textContent =
            'Izoh 500 belgidan oshmasligi kerak.';

        return;
    }

    try {

        await api('/api/readings', {

            method: 'POST',

            headers: {
                'Content-Type': 'application/json'
            },

            body: JSON.stringify({
                value_ntu: value,
                note: note
            })
        });

        input.value = '';
        document.getElementById('measurementNote').value = '';

        document.getElementById('message').textContent =
            'O‘lchov va izoh muvaffaqiyatli saqlandi.';

        await loadData();

    } catch(e) {

        document.getElementById('message').textContent = e.message;

    }
}


async function saveThreshold() {

    const input = document.getElementById('limit');
    const value = Number(input.value);

    if (
        input.value === '' ||
        !Number.isFinite(value) ||
        value < 0
    ) {

        document.getElementById('settingMessage').textContent =
            'Chegara qiymatini to‘g‘ri kiriting.';

        return;
    }

    try {

        await api('/api/settings/threshold', {

            method: 'POST',

            headers: {
                'Content-Type': 'application/json'
            },

            body: JSON.stringify({
                threshold: value
            })
        });

        input.value = '';

        document.getElementById('settingMessage').textContent =
            'Chegara saqlandi.';

        await loadData();

    } catch(e) {

        document.getElementById('settingMessage').textContent = e.message;

    }
}


async function clearThreshold() {

    try {

        await api('/api/settings/threshold', {
            method: 'DELETE'
        });

        document.getElementById('settingMessage').textContent =
            'Chegara bekor qilindi.';

        await loadData();

    } catch(e) {

        document.getElementById('settingMessage').textContent = e.message;

    }
}


loadData();

</script>

</body>
</html>
"""


@app.get("/api/status")
def status(request: Request):

    require_admin(request)

    with connect_db() as db:

        setting = db.execute(
            "SELECT threshold FROM settings WHERE id=1"
        ).fetchone()

        active = db.execute(
            "SELECT id FROM alerts WHERE status='ACTIVE' LIMIT 1"
        ).fetchone()

    return {
        "threshold": setting["threshold"],
        "active_alert": active is not None,
        "sensor": "not_connected"
    }


@app.get("/api/readings")
def get_readings(request: Request):

    require_admin(request)

    with connect_db() as db:

        rows = db.execute(
            "SELECT * FROM readings ORDER BY id DESC LIMIT 50"
        ).fetchall()

        total = db.execute(
            "SELECT COUNT(*) FROM readings"
        ).fetchone()[0]

    return {
        "total": total,
        "readings": [dict(r) for r in reversed(rows)]
    }


@app.get("/api/alerts")
def get_alerts(request: Request):

    require_admin(request)

    with connect_db() as db:

        rows = db.execute(
            "SELECT * FROM alerts ORDER BY id DESC LIMIT 100"
        ).fetchall()

    return [dict(r) for r in rows]


@app.post("/api/settings/threshold")
def set_threshold(data: dict, request: Request):

    require_admin(request)

    value = data.get("threshold")

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise HTTPException(400, "Chegara son bo‘lishi kerak")

    if not math.isfinite(value) or value < 0:
        raise HTTPException(400, "Chegara noto‘g‘ri")

    with connect_db() as db:

        db.execute(
            "UPDATE settings SET threshold=? WHERE id=1",
            (value,)
        )

    return {
        "saved": True,
        "threshold": value
    }


@app.delete("/api/settings/threshold")
def delete_threshold(request: Request):

    require_admin(request)

    with connect_db() as db:

        db.execute(
            "UPDATE settings SET threshold=NULL WHERE id=1"
        )

        db.execute("""
            UPDATE alerts SET status='CLOSED',
            resolved_at=?
            WHERE status='ACTIVE'
        """, (
            datetime.now().astimezone().isoformat(timespec="seconds"),
        ))

    return {
        "saved": True,
        "threshold": None
    }



@app.post("/api/readings")
def add_reading(data: dict, request: Request):
    require_admin(request)

    value = data.get("value_ntu")
    note = data.get("note", "")

    if not isinstance(note, str):
        raise HTTPException(400, "Izoh matn bo‘lishi kerak")

    note = note.strip()

    if len(note) > 500:
        raise HTTPException(
            400,
            "Izoh 500 belgidan oshmasligi kerak"
        )

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise HTTPException(400, "Qiymat son bo‘lishi kerak")

    if not math.isfinite(value) or value < 0:
        raise HTTPException(400, "Qiymat noto‘g‘ri")

    now = datetime.now().astimezone().isoformat(timespec="seconds")
    telegram_message = None

    with connect_db() as db:
        db.execute(
            """
            INSERT INTO readings
            (value_ntu, created_at, source, note)
            VALUES (?, ?, ?, ?)
            """,
            (value, now, "MANUAL", note)
        )

        setting = db.execute(
            "SELECT threshold FROM settings WHERE id=1"
        ).fetchone()

        threshold = setting["threshold"]

        active = db.execute(
            "SELECT id FROM alerts WHERE status='ACTIVE' LIMIT 1"
        ).fetchone()

        if threshold is not None and value > threshold:
            if active is None:
                db.execute(
                    """
                    INSERT INTO alerts
                    (value_ntu, threshold_ntu, created_at, status)
                    VALUES (?, ?, ?, 'ACTIVE')
                    """,
                    (value, threshold, now)
                )

                telegram_message = (
                    "🚨 AQUA WATCH OGOHLANTIRISH\n\n"
                    f"Loyqalik: {value:.2f} NTU\n"
                    f"Belgilangan chegara: {threshold:.2f} NTU\n"
                    f"Vaqt: {now}\n\n"
                    "Mas'ul xodim tekshirishi kerak."
                )

            else:
                db.execute(
                    "UPDATE alerts SET value_ntu=? WHERE id=?",
                    (value, active["id"])
                )

        elif active is not None:
            db.execute(
                """
                UPDATE alerts SET status='CLOSED',
                resolved_at=? WHERE id=?
                """,
                (now, active["id"])
            )

            telegram_message = (
                "✅ AQUA WATCH: OGOHLANTIRISH YOPILDI\n\n"
                f"Joriy loyqalik: {value:.2f} NTU\n"
                f"Belgilangan chegara: {threshold:.2f} NTU\n"
                f"Vaqt: {now}\n\n"
                "Qiymat belgilangan chegaraga qaytdi. "
                "Bu suv xavfsizligini tasdiqlamaydi."
            )

    if telegram_message:
        send_telegram_message(telegram_message)

    return {
        "saved": True,
        "value_ntu": value,
        "note": note
    }

@app.get("/api/readings/all")
def get_all_readings(request: Request):
    require_admin(request)
    with connect_db() as db:
        rows = db.execute("""
            SELECT id, value_ntu, created_at, source, note
            FROM readings
            ORDER BY id ASC
        """).fetchall()
    return {"total": len(rows), "readings": [dict(r) for r in rows]}


@app.get("/api/reports/excel")
def export_excel(
    request: Request,
    date_from: str = None,
    date_to: str = None
):
    require_admin(request)

    if (date_from is None) != (date_to is None):
        raise HTTPException(400, "Ikkala sanani ham tanlang")

    if date_from is not None:
        try:
            datetime.strptime(date_from, "%Y-%m-%d")
            datetime.strptime(date_to, "%Y-%m-%d")
        except ValueError:
            raise HTTPException(400, "Sana formati noto‘g‘ri")
        if date_from > date_to:
            raise HTTPException(400, "Sana oralig‘i noto‘g‘ri")

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Umumiy statistika"
    summary.append(["AQUA WATCH - HISOBOT"])
    summary.append(["Hisobot sanasi", datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S")])
    summary.append(["Boshlanish sanasi", date_from or "Barcha sana"])
    summary.append(["Tugash sanasi", date_to or "Barcha sana"])

    with connect_db() as db:
        if date_from is not None:
            rows = db.execute("""
                SELECT created_at, value_ntu, source, note
                FROM readings
                WHERE substr(created_at, 1, 10) BETWEEN ? AND ?
                ORDER BY id ASC
            """, (date_from, date_to)).fetchall()
        else:
            rows = db.execute("""
                SELECT created_at, value_ntu, source, note
                FROM readings
                ORDER BY id ASC
            """).fetchall()

    values = [float(row["value_ntu"]) for row in rows]
    total = len(values)
    average = sum(values) / total if total else 0
    maximum = max(values) if total else 0
    summary.append(["Jami o‘lchovlar", total])
    summary.append(["O‘rtacha loyqalik (NTU)", round(average, 2)])
    summary.append(["Eng yuqori loyqalik (NTU)", round(maximum, 2)])

    history = workbook.create_sheet("O‘lchovlar tarixi")
    history.append(["T/r", "Sana va vaqt", "Loyqalik (NTU)", "Manba", "Izoh"])
    for index, row in enumerate(rows, start=1):
        history.append([
            index,
            row["created_at"],
            row["value_ntu"],
            row["source"],
            row["note"] or ""
        ])

    for cell in history[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="075985",
            end_color="075985",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    widths = {"A": 8, "B": 25, "C": 20, "D": 15, "E": 45}
    for column, width in widths.items():
        history.column_dimensions[column].width = width
    summary.column_dimensions["A"].width = 32
    summary.column_dimensions["B"].width = 28

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    filename = "AQUA_WATCH_Hisobot.xlsx"
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"'
        }
    )

import json
import urllib.request
import urllib.error


def send_telegram_message(message: str):
    """Xabarni xodim va rahbariyatga alohida yuboradi."""

    token = os.getenv("AQUA_TELEGRAM_BOT_TOKEN")
    recipients = [
        os.getenv("AQUA_TELEGRAM_EMPLOYEE_CHAT_ID"),
        os.getenv("AQUA_TELEGRAM_MANAGEMENT_CHAT_ID"),
    ]

    if not token:
        print("Telegram xatosi: bot token topilmadi.")
        return

    for chat_id in recipients:
        if not chat_id:
            print("Telegram xatosi: chat ID topilmadi.")
            continue

        try:
            url = f"https://api.telegram.org/bot{token}/sendMessage"
            payload = json.dumps({
                "chat_id": chat_id,
                "text": message
            }).encode("utf-8")

            request = urllib.request.Request(
                url,
                data=payload,
                headers={"Content-Type": "application/json"},
                method="POST"
            )

            with urllib.request.urlopen(request, timeout=10) as response:
                result = json.loads(response.read().decode("utf-8"))
                if not result.get("ok"):
                    print("Telegram xabar yuborilmadi.")

        except Exception as error:
            print("Telegram yuborish xatosi:", str(error))
