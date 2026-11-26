
from fastapi import FastAPI, HTTPException, Request, Form
from fastapi.responses import HTMLResponse, RedirectResponse
from starlette.middleware.sessions import SessionMiddleware
from passlib.context import CryptContext
import os
from pathlib import Path
from datetime import datetime
import sqlite3
import psycopg
from psycopg.rows import dict_row
import math
import json
import urllib.request
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from fastapi.responses import StreamingResponse
from io import BytesIO
app = FastAPI(title="AQUA WATCH")
app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/sw.js")
def service_worker():
    return FileResponse(
        Path(__file__).with_name("static") / "sw.js",
        media_type="application/javascript",
        headers={"Service-Worker-Allowed": "/"}
    )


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
    max_age=None,  # Brauzer sessiyasi tugaganda cookie ham tugaydi
    same_site="strict",
    https_only=os.getenv("AQUA_HTTPS_ONLY", "false").lower() in ("1", "true", "yes")
)

DB_PATH = Path(__file__).with_name("aqua_watch.db")
DATABASE_URL = os.getenv("DATABASE_URL")


class DatabaseAdapter:
    def __init__(self, connection, is_postgres):
        self.connection = connection
        self.is_postgres = is_postgres

    def execute(self, sql, params=()):
        if self.is_postgres:
            sql = sql.replace("?", "%s")
        return self.connection.execute(sql, params)


from contextlib import contextmanager


@contextmanager
def connect_db():
    if DATABASE_URL:
        connection = psycopg.connect(
            DATABASE_URL,
            row_factory=dict_row
        )
        adapter = DatabaseAdapter(connection, True)
    else:
        connection = sqlite3.connect(DB_PATH)
        connection.row_factory = sqlite3.Row
        adapter = DatabaseAdapter(connection, False)

    try:
        yield adapter
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

def init_db():
    with connect_db() as db:
        if DATABASE_URL:
            db.execute("""
                CREATE TABLE IF NOT EXISTS readings (
                    id BIGSERIAL PRIMARY KEY,
                    value_ntu DOUBLE PRECISION NOT NULL,
                    created_at TEXT NOT NULL,
                    source TEXT NOT NULL,
                    note TEXT
                )
            """)

            db.execute("""
                CREATE TABLE IF NOT EXISTS settings (
                    id INTEGER PRIMARY KEY CHECK (id=1),
                    threshold DOUBLE PRECISION
                )
            """)

            db.execute("""
                CREATE TABLE IF NOT EXISTS alerts (
                    id BIGSERIAL PRIMARY KEY,
                    value_ntu DOUBLE PRECISION NOT NULL,
                    threshold_ntu DOUBLE PRECISION NOT NULL,
                    created_at TEXT NOT NULL,
                    resolved_at TEXT,
                    status TEXT NOT NULL,
                    level INTEGER NOT NULL DEFAULT 1
                )
            """)

            db.execute("""
                ALTER TABLE readings
                ADD COLUMN IF NOT EXISTS note TEXT
            """)

            db.execute("""
                ALTER TABLE alerts
                ADD COLUMN IF NOT EXISTS level INTEGER NOT NULL DEFAULT 1
            """)

            db.execute("""
                INSERT INTO settings (id, threshold)
                VALUES (1, NULL)
                ON CONFLICT (id) DO NOTHING
            """)

        else:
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
                    status TEXT NOT NULL,
                    level INTEGER NOT NULL DEFAULT 1
                )
            """)

            alert_columns = [
                row["name"]
                for row in db.execute(
                    "PRAGMA table_info(alerts)"
                ).fetchall()
            ]

            if "level" not in alert_columns:
                db.execute("""
                    ALTER TABLE alerts
                    ADD COLUMN level INTEGER NOT NULL DEFAULT 1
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
<meta name="theme-color" content="#123b5d">
<meta name="description" content="AQUA WATCH ? suv loyqalanishini kuzatish platformasi">
<link rel="manifest" href="/static/manifest.json">
<link rel="icon" type="image/png" sizes="192x192" href="/static/icon-192.png">
<link rel="apple-touch-icon" href="/static/icon-192.png">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="AQUA WATCH">

<title>AQUA WATCH | Industrial Monitoring</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

:root {
    --bg: #f3f6fa;
    --panel: #ffffff;
    --panel2: #f8fafc;
    --line: #e5eaf0;
    --text: #172b4d;
    --muted: #718096;
    --cyan: #1687d9;
    --cyan2: #0876c9;
    --green: #15966b;
    --red: #d9485f;
    --amber: #c58a20;
    --shadow: 0 5px 20px rgba(31, 55, 80, .055);
}

* {
    box-sizing: border-box;
}

html {
    scroll-behavior: smooth;
    scroll-padding-top: 24px;
}

body {
    margin: 0;
    background: var(--bg);
    color: var(--text);
    font-family: Inter, Segoe UI, Arial, sans-serif;
    min-height: 100vh;
}

a {
    color: inherit;
    text-decoration: none;
}

button, input {
    font: inherit;
}

.shell {
    display: grid;
    grid-template-columns: 252px minmax(0, 1fr);
    min-height: 100vh;
}

.sidebar {
    background: #fff;
    border-right: 1px solid var(--line);
    padding: 26px 18px;
    display: flex;
    flex-direction: column;
    position: sticky;
    top: 0;
    height: 100vh;
}

.brand {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 2px 10px 30px;
}

.brand-mark {
    width: 42px;
    height: 42px;
    border-radius: 12px;
    background: linear-gradient(145deg, #24a4e8, #0876c9);
    display: grid;
    place-items: center;
    color: white;
    font-size: 23px;
    font-weight: 800;
    box-shadow: 0 5px 14px #1687d933;
}

.brand-name {
    font-size: 17px;
    font-weight: 800;
    letter-spacing: 1.2px;
    color: #183b60;
}

.brand-sub {
    font-size: 10px;
    color: var(--muted);
    letter-spacing: 1.3px;
    margin-top: 3px;
}

.nav-label {
    font-size: 10px;
    color: #98a5b5;
    letter-spacing: 1.5px;
    padding: 12px 12px 9px;
    font-weight: 700;
}

.nav {
    display: grid;
    gap: 6px;
}

.nav a {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 12px;
    border: 1px solid transparent;
    border-radius: 10px;
    color: #64748b;
    font-size: 12px;
    font-weight: 700;
    transition: .2s;
}

.nav a:hover,
.nav a.active {
    background: #edf6ff;
    border-color: #d8eaff;
    color: #0876c9;
}

.nav-ico {
    width: 20px;
    text-align: center;
    color: var(--cyan);
    font-size: 16px;
}

.side-bottom {
    margin-top: auto;
    border: 1px solid var(--line);
    border-radius: 13px;
    padding: 14px;
    background: #f8fafc;
}

.side-status {
    display: flex;
    align-items: center;
    gap: 8px;
    font-size: 11px;
    font-weight: 800;
    color: #334155;
}

.dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    background: var(--green);
    box-shadow: 0 0 9px #15966b44;
}

.side-bottom p {
    font-size: 10px;
    color: var(--muted);
    line-height: 1.6;
    margin: 9px 0 0;
}

.main {
    min-width: 0;
    padding: 27px clamp(18px, 3vw, 42px) 48px;
    max-width: 1700px;
    width: 100%;
    margin: auto;
}

.topbar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    margin-bottom: 28px;
}

.eyebrow {
    font-size: 10px;
    color: var(--cyan);
    letter-spacing: 1.8px;
    font-weight: 800;
}

h1 {
    font-size: clamp(23px, 3vw, 31px);
    letter-spacing: -1px;
    margin: 7px 0 0;
    font-weight: 800;
    color: #183b60;
}

.top-actions {
    display: flex;
    align-items: center;
    gap: 12px;
}

.live-pill {
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 9px 12px;
    border: 1px solid #d6eee4;
    background: #effaf5;
    border-radius: 30px;
    color: #16835f;
    font-size: 10px;
    font-weight: 800;
}

.logout {
    border: 1px solid var(--line);
    border-radius: 9px;
    padding: 10px 14px;
    color: #64748b;
    font-size: 11px;
    font-weight: 800;
    background: white;
}

.logout:hover {
    border-color: var(--cyan);
    color: var(--cyan);
}

.hero {
    position: relative;
    overflow: hidden;
    border: 1px solid #cce5f8;
    border-radius: 17px;
    padding: 25px 28px;
    margin-bottom: 19px;
    background: linear-gradient(112deg, #eaf6ff 0%, #f4faff 58%, #edf8fc 100%);
    box-shadow: var(--shadow);
}

.hero:after {
    content: "";
    position: absolute;
    width: 290px;
    height: 290px;
    border: 1px solid #1687d922;
    border-radius: 50%;
    right: 7%;
    top: -170px;
    box-shadow: 0 0 0 25px #1687d90b, 0 0 0 55px #1687d908;
}

.hero-content {
    position: relative;
    z-index: 1;
    max-width: 720px;
}

.hero h2 {
    font-size: 20px;
    margin: 8px 0 7px;
    color: #174b75;
}

.hero p {
    color: #58748d;
    font-size: 12px;
    line-height: 1.7;
    margin: 0;
    max-width: 660px;
}

.hero-tag {
    display: inline-flex;
    gap: 7px;
    align-items: center;
    font-size: 10px;
    letter-spacing: 1.5px;
    color: #1687d9;
    font-weight: 800;
}

.metrics {
    display: grid;
    grid-template-columns: repeat(5, minmax(0, 1fr));
    gap: 13px;
    margin-bottom: 19px;
}

.metric {
    background: #fff;
    border: 1px solid var(--line);
    border-radius: 13px;
    padding: 17px;
    min-width: 0;
    box-shadow: var(--shadow);
}

.metric-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
}

.metric-label {
    font-size: 10px;
    color: var(--muted);
    font-weight: 700;
    line-height: 1.4;
}

.metric-icon {
    width: 30px;
    height: 30px;
    border-radius: 9px;
    background: #edf6ff;
    color: var(--cyan);
    display: grid;
    place-items: center;
    font-size: 15px;
}

.metric-value {
    font-size: clamp(20px, 2.2vw, 27px);
    font-weight: 800;
    margin-top: 15px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    color: #183b60;
}

.metric-foot {
    font-size: 9px;
    color: #8a9aab;
    margin-top: 7px;
}

.content-grid {
    display: grid;
    grid-template-columns: minmax(0, 1.55fr) minmax(270px, .85fr);
    gap: 16px;
    margin-bottom: 16px;
}

.panel {
    background: #fff;
    border: 1px solid var(--line);
    border-radius: 14px;
    padding: 20px;
    box-shadow: var(--shadow);
    min-width: 0;
    margin-bottom: 16px;
}

.panel-head {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 12px;
    margin-bottom: 17px;
}

.panel-title {
    font-size: 13px;
    font-weight: 800;
    color: #233e5d;
    margin: 0;
}

.panel-sub {
    font-size: 10px;
    color: var(--muted);
    margin-top: 5px;
}

.panel-tag {
    font-size: 9px;
    color: #68839b;
    border: 1px solid var(--line);
    border-radius: 20px;
    padding: 6px 9px;
    white-space: nowrap;
    background: #f8fafc;
}

.chart-wrap {
    height: 255px;
    position: relative;
}

canvas {
    width: 100%;
    height: 255px;
    display: block;
}

.status-card {
    height: 100%;
    background: #f8fafc;
    border: 1px solid var(--line);
    border-radius: 12px;
    padding: 16px;
}

.status-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
}

.status-title {
    font-size: 11px;
    font-weight: 800;
    color: #334155;
}

.status-line {
    display: flex;
    justify-content: space-between;
    gap: 10px;
    padding: 11px 0;
    border-top: 1px solid var(--line);
    font-size: 10px;
}

.status-line span:first-child {
    color: var(--muted);
}

.status-line strong {
    font-size: 10px;
    color: #2874a9;
    text-align: right;
}

.state-note {
    margin-top: 13px;
    padding: 11px;
    border-radius: 9px;
    background: #edf6ff;
    color: #39749e;
    font-size: 10px;
    line-height: 1.6;
}

.alert {
    background: #fff1f2;
    color: #b4233c;
    border: 1px solid #ffd1d8;
    padding: 13px;
    border-radius: 10px;
    margin: 8px 0;
    font-size: 11px;
    line-height: 1.6;
}

.ok {
    background: #edfaf3;
    color: #16734f;
    border: 1px solid #cceedd;
    padding: 13px;
    border-radius: 10px;
    margin: 8px 0;
    font-size: 11px;
    line-height: 1.6;
}

.form-grid {
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 14px;
}

.field {
    display: grid;
    gap: 7px;
    margin-bottom: 12px;
}

label {
    font-size: 10px;
    color: #64748b;
    font-weight: 700;
}

input {
    width: 100%;
    background: #fff;
    color: var(--text);
    border: 1px solid #dce4ec;
    border-radius: 9px;
    padding: 12px 13px;
    outline: none;
    font-size: 12px;
}

input:focus {
    border-color: var(--cyan);
    box-shadow: 0 0 0 3px #1687d91a;
}

input::placeholder {
    color: #a0adba;
}

.actions {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    margin-top: 12px;
}

button, .btn {
    background: linear-gradient(135deg, #249ce2, #0876c9);
    border: 0;
    color: #fff;
    border-radius: 9px;
    padding: 11px 15px;
    font-size: 10px;
    font-weight: 800;
    cursor: pointer;
    transition: .2s;
}

button:hover, .btn:hover {
    filter: brightness(1.06);
    transform: translateY(-1px);
}

button.secondary {
    background: #f1f5f9;
    color: #52677d;
    border: 1px solid #dce4ec;
}

button.danger {
    background: #fff1f2;
    color: #b4233c;
    border: 1px solid #ffd1d8;
}

.message {
    font-size: 10px;
    color: var(--cyan);
    margin-top: 10px;
    min-height: 15px;
}

.data-box {
    overflow: auto;
}

table {
    width: 100%;
    border-collapse: collapse;
    min-width: 520px;
}

td, th {
    text-align: left;
    padding: 12px 10px;
    border-bottom: 1px solid var(--line);
    font-size: 10px;
}

th {
    font-size: 9px;
    color: #71869a;
    letter-spacing: 1px;
    text-transform: uppercase;
}

td {
    color: #52677d;
}

tr:hover td {
    background: #f5f9fd;
}

.muted {
    color: var(--muted);
    font-size: 10px;
}

.report-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 15px;
    padding: 15px;
    border: 1px solid var(--line);
    border-radius: 12px;
    background: #f8fafc;
}

.report-row strong {
    display: block;
    font-size: 11px;
    color: #334155;
}

.report-row span {
    display: block;
    color: var(--muted);
    font-size: 10px;
    margin-top: 5px;
}

.mobile-menu {
    display: none;
}

footer {
    padding: 18px 0 0;
    color: #91a0af;
    font-size: 9px;
    letter-spacing: 1px;
    text-align: center;
}

@media(max-width:1180px) {
    .metrics {
        grid-template-columns: repeat(3, minmax(0, 1fr));
    }
}

@media(max-width:850px) {
    .shell {
        grid-template-columns: 1fr;
    }

    .sidebar {
        position: relative;
        height: auto;
        padding: 13px 16px;
        border-right: 0;
        border-bottom: 1px solid var(--line);
    }

    .brand {
        padding: 0 4px 12px;
    }

    .nav-label, .side-bottom {
        display: none;
    }

    .nav {
        display: flex;
        overflow-x: auto;
        padding-bottom: 2px;
    }

    .nav a {
        white-space: nowrap;
        padding: 9px 11px;
    }

    .main {
        padding: 20px 15px 35px;
    }

    .content-grid {
        grid-template-columns: 1fr;
    }
}

@media(max-width:560px) {
    .topbar {
        align-items: flex-start;
    }

    .top-actions {
        gap: 6px;
        flex-direction: column;
        align-items: flex-end;
    }

    .live-pill {
        font-size: 8px;
    }

    .metrics {
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 9px;
    }

    .metric {
        padding: 13px;
    }

    .metric-value {
        font-size: 20px;
    }

    .hero {
        padding: 20px;
    }

    .hero h2 {
        font-size: 17px;
    }

    .panel {
        padding: 15px;
    }

    .form-grid {
        grid-template-columns: 1fr;
    }

    .chart-wrap, canvas {
        height: 210px;
    }
}


/* AQUA WATCH - FINAL RESPONSIVE FIX */

@media (max-width: 850px) {
    .shell {
        grid-template-columns: minmax(0, 1fr);
        min-width: 0;
    }

    .sidebar, .main {
        width: 100%;
        max-width: 100%;
        min-width: 0;
        box-sizing: border-box;
    }

    .content-grid {
        grid-template-columns: minmax(0, 1fr);
        min-width: 0;
    }

    .nav {
        display: flex;
        flex-wrap: nowrap;
        overflow-x: auto;
        max-width: 100%;
        -webkit-overflow-scrolling: touch;
    }

    .nav a {
        flex: 0 0 auto;
        white-space: nowrap;
    }

    .panel, .chart-wrap, .data-box {
        min-width: 0;
        max-width: 100%;
    }

    .data-box {
        overflow-x: auto;
    }

    canvas {
        max-width: 100%;
    }
}

@media (max-width: 560px) {
    html, body {
        width: 100%;
        max-width: 100%;
        overflow-x: hidden;
    }

    .shell {
        display: block;
        width: 100%;
        overflow-x: hidden;
    }

    .sidebar {
        padding: 10px 12px;
        overflow: hidden;
    }

    .main {
        padding: 14px 10px 28px;
        overflow-x: hidden;
    }

    .topbar {
        flex-wrap: wrap;
        gap: 12px;
        min-width: 0;
    }

    .topbar > *, .top-actions {
        min-width: 0;
        max-width: 100%;
    }

    .top-actions {
        width: 100%;
        flex-direction: row;
        justify-content: space-between;
        align-items: center;
    }

    .content-grid {
        grid-template-columns: minmax(0, 1fr);
    }

    .metrics {
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 9px;
    }

    .metric, .panel, .hero {
        min-width: 0;
        max-width: 100%;
        box-sizing: border-box;
    }

    .metric {
        padding: 12px 10px;
    }

    .metric-value {
        font-size: clamp(17px, 5vw, 22px);
        overflow-wrap: anywhere;
    }

    .panel {
        padding: 13px;
    }

    .panel-head {
        flex-wrap: wrap;
        gap: 8px;
    }

    .chart-wrap {
        width: 100%;
        overflow: hidden;
    }

    .chart-wrap canvas, canvas {
        max-width: 100%;
    }

    input, select, textarea {
        max-width: 100%;
        box-sizing: border-box;
        font-size: 16px;
    }

    .actions {
        flex-wrap: wrap;
    }

    .actions button, .actions .btn {
        flex: 1 1 140px;
        max-width: 100%;
    }

    .report-row {
        flex-wrap: wrap;
        align-items: flex-start;
    }

    .report-row .btn {
        max-width: 100%;
    }

    .data-box {
        width: 100%;
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
    }

    footer {
        line-height: 1.6;
        padding-bottom: 10px;
    }
}



/* AQUA WATCH - MOBILE DESIGN B */
@media (max-width: 560px) {
    body {
        overflow-x: hidden;
        background: #f3f7fb;
    }

    .shell {
        display: block;
        width: 100%;
        min-width: 0;
        padding-bottom: 82px;
    }

    .sidebar {
        position: fixed;
        z-index: 1000;
        left: 0;
        right: 0;
        bottom: 0;
        top: auto;
        width: 100%;
        height: auto;
        padding: 8px 5px calc(8px + env(safe-area-inset-bottom));
        background: rgba(255,255,255,.97);
        border-top: 1px solid #dce6ef;
        border-right: 0;
        box-shadow: 0 -5px 22px rgba(20,45,70,.09);
        backdrop-filter: blur(14px);
    }

    .sidebar .brand,
    .sidebar .nav-label,
    .sidebar .side-bottom {
        display: none !important;
    }

    .sidebar .nav {
        display: flex;
        justify-content: space-between;
        align-items: stretch;
        gap: 2px;
        width: 100%;
        overflow-x: auto;
        padding: 0;
        scrollbar-width: none;
    }

    .sidebar .nav::-webkit-scrollbar {
        display: none;
    }

    .sidebar .nav a {
        display: flex;
        flex: 1 0 70px;
        flex-direction: column;
        justify-content: center;
        align-items: center;
        gap: 4px;
        min-width: 0;
        padding: 8px 3px;
        border-radius: 12px;
        font-size: 9px;
        line-height: 1.2;
        text-align: center;
        white-space: normal;
    }

    .sidebar .nav a.active {
        background: #e8f3fb;
        color: #0876b9;
    }

    .sidebar .nav-ico {
        font-size: 16px;
        line-height: 1;
    }

    .main {
        width: 100%;
        max-width: 100%;
        padding: 17px 12px 25px;
        box-sizing: border-box;
    }

    .topbar {
        align-items: center;
        gap: 8px;
        margin-bottom: 14px;
    }

    .topbar h1 {
        font-size: 21px;
        line-height: 1.2;
    }

    .eyebrow {
        font-size: 8px;
        letter-spacing: 1px;
    }

    .top-actions {
        width: auto;
        gap: 7px;
        flex-direction: column;
        align-items: flex-end;
    }

    .live-pill {
        padding: 6px 8px;
        font-size: 8px;
    }

    .logout {
        font-size: 10px;
    }

    .hero {
        padding: 17px;
        margin-bottom: 13px;
        border-radius: 16px;
    }

    .hero h2 {
        font-size: 19px;
        line-height: 1.25;
    }

    .hero p {
        font-size: 11px;
        line-height: 1.55;
    }

    .hero-tag {
        font-size: 8px;
    }

    .metrics {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 9px;
        margin-bottom: 13px;
    }

    .metric {
        min-width: 0;
        padding: 13px 11px;
        border-radius: 14px;
        background: #fff;
        box-shadow: 0 3px 12px rgba(20,45,70,.045);
    }

    .metric:nth-child(4) {
        order: -1;
        grid-column: 1 / -1;
        padding: 17px;
        background: linear-gradient(135deg, #e8f5ff, #ffffff);
        border: 1px solid #cfe7f8;
    }

    .metric:nth-child(4) .metric-value {
        font-size: 30px;
        color: #0876b9;
    }

    .metric-label {
        font-size: 8px;
        line-height: 1.35;
    }

    .metric-value {
        font-size: clamp(16px, 5vw, 21px);
        overflow-wrap: anywhere;
    }

    .metric-foot {
        font-size: 9px;
        line-height: 1.35;
    }

    .metric-icon {
        font-size: 14px;
    }

    .content-grid {
        display: grid;
        grid-template-columns: minmax(0, 1fr);
        gap: 11px;
    }

    .panel {
        min-width: 0;
        margin-bottom: 11px;
        padding: 14px;
        border-radius: 15px;
        box-sizing: border-box;
        background: #fff;
        box-shadow: 0 3px 12px rgba(20,45,70,.045);
    }

    .panel-head {
        align-items: flex-start;
        gap: 8px;
    }

    .panel-title {
        font-size: 14px;
        line-height: 1.3;
    }

    .panel-sub {
        font-size: 10px;
        line-height: 1.45;
    }

    .panel-tag {
        font-size: 7px;
        white-space: nowrap;
    }

    .chart-wrap {
        width: 100%;
        height: 205px;
        overflow: hidden;
    }

    .chart-wrap canvas,
    canvas {
        display: block;
        max-width: 100%;
    }

    .status-card {
        min-width: 0;
    }

    .status-line {
        gap: 8px;
        font-size: 11px;
    }

    .state-note {
        font-size: 10px;
        line-height: 1.5;
    }

    #alarm,
    #alerts {
        font-size: 11px;
        line-height: 1.5;
        overflow-wrap: anywhere;
    }

    .field {
        min-width: 0;
    }

    .field label {
        font-size: 9px;
    }

    .field input,
    .field select,
    .field textarea {
        width: 100%;
        min-height: 43px;
        font-size: 16px;
        box-sizing: border-box;
    }

    .actions {
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
    }

    .actions button,
    .actions .btn {
        flex: 1 1 130px;
        min-height: 42px;
        font-size: 11px;
    }

    .form-grid {
        grid-template-columns: minmax(0, 1fr);
        gap: 8px;
    }

    .report-row {
        gap: 12px;
    }

    .report-row > div {
        min-width: 0;
    }

    .report-row .btn {
        display: inline-flex;
        justify-content: center;
        align-items: center;
        min-height: 40px;
        font-size: 11px;
    }

    .data-box {
        max-width: 100%;
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
    }

    footer {
        padding-bottom: 8px;
        font-size: 8px;
        line-height: 1.5;
    }
}


/* AQUA-MOBILE-OVERFLOW-FIX */
@media (max-width: 560px) {
    html, body {
        width: 100% !important;
        max-width: 100% !important;
        overflow-x: hidden !important;
    }

    .shell, .main {
        width: 100% !important;
        max-width: 100% !important;
        min-width: 0 !important;
    }

    .shell {
        overflow-x: hidden !important;
    }

    .topbar, .hero, .metrics, .content-grid,
    .panel, .metric, .chart-wrap, .report-row, footer {
        min-width: 0 !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
    }

    .content-grid {
        grid-template-columns: minmax(0, 1fr) !important;
    }

    .metrics {
        grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
    }

    .chart-wrap {
        overflow: hidden !important;
    }

    .chart-wrap canvas, canvas {
        display: block;
        width: 100% !important;
        max-width: 100% !important;
    }

    .data-box {
        width: 100% !important;
        max-width: 100% !important;
        overflow-x: auto !important;
    }

    .data-box table {
        min-width: 520px !important;
    }
}

/* AQUA-MOBILE-GLOBAL-FIX */
@media (max-width: 560px) {
    *, *::before, *::after { box-sizing: border-box !important; }
    html, body { width: 100% !important; max-width: 100% !important; overflow-x: hidden !important; }
    body, .shell, .main { min-width: 0 !important; }
    .shell, .main, .sidebar, .topbar, .hero, .metrics,
    .content-grid, .panel, .metric, footer {
        max-width: 100% !important;
        min-width: 0 !important;
    }
    .content-grid { grid-template-columns: minmax(0, 1fr) !important; }
    .metrics { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }
    .chart-wrap { max-width: 100% !important; overflow: hidden !important; }
    canvas { display: block; width: 100% !important; max-width: 100% !important; }
    .data-box { width: 100% !important; max-width: 100% !important; overflow-x: auto !important; }
    .data-box table { min-width: 520px !important; }
    input, select, textarea, button { max-width: 100% !important; }
}

/* AQUA WATCH - FINAL APP NAVIGATION */
@media (max-width: 850px) {
    .shell {
        display: block !important;
        width: 100% !important;
        padding-bottom: 82px !important;
    }

    .sidebar {
        position: fixed !important;
        z-index: 9999 !important;
        left: 0 !important;
        right: 0 !important;
        bottom: 0 !important;
        top: auto !important;
        width: 100% !important;
        height: auto !important;
        padding: 7px 4px calc(7px + env(safe-area-inset-bottom)) !important;
        background: rgba(255,255,255,.98) !important;
        border-top: 1px solid #dce6ef !important;
        border-right: 0 !important;
        box-shadow: 0 -4px 18px rgba(20,45,70,.10) !important;
    }

    .sidebar .brand,
    .sidebar .nav-label,
    .sidebar .side-bottom {
        display: none !important;
    }

    .sidebar .nav {
        display: flex !important;
        flex-direction: row !important;
        justify-content: space-around !important;
        align-items: stretch !important;
        width: 100% !important;
        gap: 2px !important;
        overflow-x: auto !important;
    }

    .sidebar .nav a {
        flex: 1 1 0 !important;
        min-width: 0 !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: center !important;
        justify-content: center !important;
        gap: 4px !important;
        padding: 8px 2px !important;
        font-size: 9px !important;
        line-height: 1.2 !important;
        text-align: center !important;
        white-space: normal !important;
    }

    .sidebar .nav-ico {
        font-size: 17px !important;
        line-height: 1 !important;
    }

    .main {
        width: 100% !important;
        max-width: 100% !important;
        padding: 16px 12px 25px !important;
    }
}
/* AQUA WATCH SEPARATE SCREENS */
.app-section {
    display: none;
}
.app-section.active {
    display: block;
}
</style>
</head>
<body>
<div class="shell">
<aside class="sidebar">
  <div class="brand"><div class="brand-mark">💧</div><div><div class="brand-name">AQUA WATCH</div><div class="brand-sub">WATER INTELLIGENCE</div></div></div>
  <div class="nav-label">ASOSIY MENYU</div>
  <nav class="nav">
    <a class="active" href="#overview"><span class="nav-ico">◈</span>Umumiy panel</a>
    <a href="#measurements"><span class="nav-ico">⌁</span>O‘lchov kiritish</a>
    <a href="#alerts-panel"><span class="nav-ico">⚠</span>Ogohlantirishlar</a>
    <a href="#history-panel"><span class="nav-ico">▤</span>O‘lchovlar tarixi</a>
    <a href="#reports"><span class="nav-ico">⇩</span>Hisobotlar</a>
    <a href="#settings"><span class="nav-ico">⚙</span>Sozlamalar</a>
  </nav>
  <div class="side-bottom"><div class="side-status"><span class="dot"></span> PLATFORM ONLINE</div><p>AQUA WATCH monitoring tizimi faol. Sensor ulanmagan — hozircha sinov rejimi.</p></div>
</aside>
<main class="main" id="overview">
  <div class="topbar">
    <div><div class="eyebrow">INDUSTRIAL WATER MONITORING / 01</div><h1>Monitoring markazi</h1></div>
    <div class="top-actions"><div class="live-pill"><span class="dot"></span> SYSTEM ONLINE</div><a class="logout" href="/logout">Chiqish ↗</a></div>
  </div>
  <section class="app-section active" id="screen-overview">
  <section class="hero">
    <div class="hero-content"><div class="hero-tag">◉ AQUA WATCH CONTROL SYSTEM</div><h2>Suv loyqaligi monitoringi</h2><p>O‘lchovlarni kuzating, belgilangan chegaradan oshish holatlarini aniqlang va mas’ul xodimga tekshiruv zarurligi haqida signal bering. Tizim suv sifatiga yakuniy baho bermaydi.</p></div>
  </section>
  <section class="metrics">
    <div class="metric"><div class="metric-top"><span class="metric-label">JAMI O‘LCHOVLAR</span><span class="metric-icon">▤</span></div><div class="metric-value" id="totalReadings">0</div><div class="metric-foot">Bazadagi yozuvlar soni</div></div>
    <div class="metric"><div class="metric-top"><span class="metric-label">O‘RTACHA LOYQALIK</span><span class="metric-icon">∿</span></div><div class="metric-value" id="averageNtu">0.00</div><div class="metric-foot">NTU bo‘yicha o‘rtacha</div></div>
    <div class="metric"><div class="metric-top"><span class="metric-label">ENG YUQORI QIYMAT</span><span class="metric-icon">↗</span></div><div class="metric-value" id="maximumNtu">0.00</div><div class="metric-foot">Kuzatilgan maksimum</div></div>
    <div class="metric"><div class="metric-top"><span class="metric-label">JORIY LOYQALIK</span><span class="metric-icon">◉</span></div><div class="metric-value" id="current">-- NTU</div><div class="metric-foot">Oxirgi saqlangan o‘lchov</div></div>
    <div class="metric"><div class="metric-top"><span class="metric-label">BELGILANGAN CHEGARA</span><span class="metric-icon">⌖</span></div><div class="metric-value" id="threshold">Sozlanmagan</div><div class="metric-foot">Mutaxassis tasdiqlagan qiymat</div></div>
  </section>
  <div class="content-grid">
    <section class="panel">
      <div class="panel-head"><div><h3 class="panel-title">Loyqalik dinamikasi</h3><div class="panel-sub">Oxirgi 50 ta saqlangan o‘lchov</div></div><span class="panel-tag">LIVE DATA VIEW</span></div>
      <div class="chart-wrap"><canvas id="chart" width="900" height="260"></canvas></div>
    </section>
    <section class="panel">
      <div class="panel-head"><div><h3 class="panel-title">Tizim diagnostikasi</h3><div class="panel-sub">Platforma va sensor holati</div></div><span class="panel-tag">STATUS</span></div>
      <div class="status-card">
        <div class="status-head"><span class="status-title">Ulanish holati</span><span class="side-status"><span class="dot"></span><span style="color:#8be3bf;font-size:9px">ONLINE</span></span></div>
        <div class="status-line"><span>Platforma</span><strong>ISHLAYAPTI</strong></div>
        <div class="status-line"><span>Sensor</span><strong>ULANMAGAN</strong></div>
        <div class="status-line"><span>Ish rejimi</span><strong>TEST MODE</strong></div>
        <div class="status-line"><span>O‘lchovlar</span><strong id="system">Yuklanmoqda...</strong></div>
        <div class="state-note">Sensor ulanmaguncha qiymatlar operator tomonidan qo‘lda kiritiladi. Avtomatik o‘lchov hozircha faol emas.</div>
      </div>
    </section>
  </div>
  </section>
  <section class="app-section" id="screen-alerts">
  <section class="panel" id="alerts-panel">
    <div class="panel-head"><div><h3 class="panel-title">Ogohlantirish markazi</h3><div class="panel-sub">Chegara oshganda mas’ul xodim tekshirishi uchun signal</div></div><span class="panel-tag">ALERT MONITOR</span></div>
    <div id="alarm" class="ok">Chegara sozlanmagan. Avtomatik baholash faol emas.</div>
    <div id="alerts">Yuklanmoqda...</div>
  </section>
  </section>
  <section class="app-section" id="screen-measurements">
    <section class="panel" id="measurements">
      <div class="panel-head"><div><h3 class="panel-title">Yangi o‘lchov kiritish</h3><div class="panel-sub">Operator tomonidan qayd etiladigan NTU qiymati</div></div><span class="panel-tag">MANUAL INPUT</span></div>
      <div class="field"><label for="ntu">SUV LOYQALIGI (NTU)</label><input id="ntu" type="number" min="0" step="0.01" placeholder="Masalan: 1.25"></div>
      <div class="field"><label for="measurementNote">IZOH</label><input id="measurementNote" type="text" maxlength="500" placeholder="O‘lchov haqida izoh"></div>
      <div class="actions"><button onclick="addReading()">O‘lchovni saqlash →</button></div>
      <p class="message" id="message"></p>
    </section>
  </section>
  <section class="app-section" id="screen-settings">
    <section class="panel" id="settings">
      <div class="panel-head"><div><h3 class="panel-title">Chegara sozlamasi</h3><div class="panel-sub">Faqat tasdiqlangan NTU qiymatini kiriting</div></div><span class="panel-tag">THRESHOLD</span></div>
      <div class="field"><label for="limit">BELGILANGAN CHEGARA (NTU)</label><input id="limit" type="number" min="0" step="0.01" placeholder="Tasdiqlangan NTU chegarasi"></div>
      <div class="actions"><button onclick="saveThreshold()">Saqlash</button><button class="secondary" onclick="clearThreshold()">Bekor qilish</button></div>
      <p class="message" id="settingMessage"></p>
    </section>
  </section>
  <section class="app-section" id="screen-history">
  <section class="panel" id="history-panel">
    <div class="panel-head"><div><h3 class="panel-title">O‘lchovlar tarixi</h3><div class="panel-sub">Oxirgi qayd etilgan natijalar</div></div><span class="panel-tag">HISTORY LOG</span></div>
    <div class="data-box" id="history">Yuklanmoqda...</div>
  </section>
  </section>
  <section class="app-section" id="screen-reports">
  <section class="panel" id="reports">
    <div class="panel-head"><div><h3 class="panel-title">Hisobotlar va eksport</h3><div class="panel-sub">O‘lchov ma’lumotlarini Excel formatida olish</div></div><span class="panel-tag">DATA EXPORT</span></div>
    <div class="report-row"><div><strong>AQUA WATCH — umumiy Excel hisoboti</strong><span>Umumiy statistika va o‘lchovlar tarixi</span></div><a class="btn" href="/api/reports/excel">Excel yuklab olish ↓</a></div>
    <div style="height:18px"></div>
    <div class="form-grid">
      <div class="field"><label for="dateFrom">BOSHLANISH SANASI</label><input type="date" id="dateFrom"></div>
      <div class="field"><label for="dateTo">TUGASH SANASI</label><input type="date" id="dateTo"></div>
    </div>
    <div class="actions"><button onclick="filterReadings()">Qidirish</button><button class="secondary" onclick="loadData()">Barchasini ko‘rsatish</button><button class="secondary" onclick="downloadFilteredExcel()">Tanlangan davrni Excelga olish</button></div>
    <div id="filteredHistory" class="data-box" style="margin-top:14px"></div>
  </section>
  </section>
  <footer>AQUA WATCH В· INDUSTRIAL MONITORING PLATFORM В· TEST MODE</footer>
</main>
</div>
<script>
// AQUA WATCH: alohida ekranlar navigatsiyasi
const screenRoutes = {
    "#overview": "screen-overview",
    "#measurements": "screen-measurements",
    "#alerts-panel": "screen-alerts",
    "#history-panel": "screen-history",
    "#reports": "screen-reports",
    "#settings": "screen-settings"
};

document.querySelectorAll(".nav a").forEach(link => {
    link.addEventListener("click", event => {
        event.preventDefault();

        const targetId = screenRoutes[link.getAttribute("href")];
        if (!targetId) return;

        document.querySelectorAll(".app-section").forEach(section => {
            section.classList.remove("active");
        });

        const target = document.getElementById(targetId);
        if (target) target.classList.add("active");

        document.querySelectorAll(".nav a").forEach(item => {
            item.classList.remove("active");
        });

        link.classList.add("active");
    });
});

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
'<b>' + (Number(a.level) === 2 ? '2-DARAJA' : '1-DARAJA') + '</b> — ' +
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
<script>
if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
        navigator.serviceWorker.register("/sw.js", {scope: "/"})
            .then(() => console.log("AQUA WATCH PWA faol"))
            .catch(error => console.error("PWA xatosi:", error));
    });
}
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
            "SELECT COUNT(*) AS total FROM readings"
        ).fetchone()["total"]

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
@app.post("/api/readings")
def add_reading(data: dict, request: Request):
    require_admin(request)

    value = data.get("value_ntu")
    note = data.get("note", "")

    if not isinstance(note, str):
        raise HTTPException(400, "Izoh matn bo'lishi kerak")

    note = note.strip()

    if len(note) > 500:
        raise HTTPException(400, "Izoh 500 belgidan oshmasligi kerak")

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise HTTPException(400, "Qiymat son bo'lishi kerak")

    if not math.isfinite(value) or value < 0:
        raise HTTPException(400, "Qiymat noto'g'ri")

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
            "SELECT id, level FROM alerts WHERE status='ACTIVE' LIMIT 1"
        ).fetchone()

        if threshold is not None and value > threshold:
            desired_level = 2 if value > threshold * 2 else 1

            if active is None:
                db.execute(
                    """
                    INSERT INTO alerts
                    (value_ntu, threshold_ntu, created_at, status, level)
                    VALUES (?, ?, ?, 'ACTIVE', ?)
                    """,
                    (value, threshold, now, desired_level)
                )

                telegram_message = (
                    f"AQUA WATCH — {desired_level}-DARAJALI OGOHLANTIRISH\n\n"
                    f"Loyqalik: {value:.2f} NTU\n"
                    f"Belgilangan chegara: {threshold:.2f} NTU\n"
                    f"2-daraja chegarasi: {threshold * 2:.2f} NTU\n"
                    f"Vaqt: {now}\n\n"
                    "Mas'ul xodim vaziyatni tekshirishi kerak."
                )

            else:
                old_level = active["level"]

                db.execute(
                    "UPDATE alerts SET value_ntu=?, level=? WHERE id=?",
                    (value, desired_level, active["id"])
                )

                if desired_level > old_level:
                    telegram_message = (
                        "AQUA WATCH — 2-DARAJAGA KO'TARILDI!\n\n"
                        f"Loyqalik: {value:.2f} NTU\n"
                        f"Belgilangan chegara: {threshold:.2f} NTU\n"
                        f"2-daraja chegarasi: {threshold * 2:.2f} NTU\n"
                        f"Vaqt: {now}\n\n"
                        "Kuchaytirilgan ogohlantirish. "
                        "Mas'ul xodim vaziyatni tekshirishi kerak."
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
                "AQUA WATCH — OGOHLANTIRISH YOPILDI\n\n"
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

