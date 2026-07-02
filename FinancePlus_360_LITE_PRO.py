# -*- coding: utf-8 -*-
"""
FinancePlus 360 LITE PRO
Versione ridotta, ordinata e operativa.

Obiettivo:
- mantenere la grafica pulita del progetto FinancePlus;
- ridurre il file eliminando logo Base64 enorme, patch duplicate e moduli ridondanti;
- tenere i moduli realmente utili: clienti, documenti, mail, richieste, collaboratori,
  valutazione creditizia, report PDF e archivio locale;
- salvare configurazioni e database in locale, senza dover ripetere i settaggi.

Dipendenze opzionali:
    pip install reportlab pypdf

Avvio:
    python FinancePlus_360_LITE_PRO.py
"""

from __future__ import annotations

import csv
import email
import hashlib
import imaplib
import json
import math
import os
import re
import shutil
import sqlite3
import ssl
import subprocess
import sys
import threading
import traceback
from dataclasses import dataclass
from datetime import datetime
from email.header import decode_header
from email.utils import parseaddr, parsedate_to_datetime
from pathlib import Path
from typing import Any, Callable

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText

try:
    from pypdf import PdfReader
    PYPDF_AVAILABLE = True
except Exception:
    PdfReader = None
    PYPDF_AVAILABLE = False

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (
        SimpleDocTemplate,
        Paragraph,
        Spacer,
        Table,
        TableStyle,
        PageBreak,
    )
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False


APP_NAME = "FinancePlus 360 LITE PRO"
APP_VERSION = "2.0-lite"
BRAND = "FinancePlus.Tech"

BLUE = "#123A63"
BLUE_2 = "#1D5C93"
BLUE_3 = "#2F80C8"
COPPER = "#B87333"
COPPER_DARK = "#935322"
BG = "#F3F6FA"
CARD = "#FFFFFF"
TEXT = "#1E2A36"
MUTED = "#687386"
BORDER = "#D9E1EA"
SUCCESS = "#1F8F5F"
WARNING = "#D97706"
DANGER = "#B42318"

DEFAULT_SENDERS = [
    "elibetty731@gmail.com",
    "valentinaboratto82@gmail.com",
    "stefano.faraone@eurofintechsrl.it",
    "pratichebs@proton.me",
    "sergio.pedolazzi@katudi.it",
    "paolo.baldinelli@katudi.it",
    "pratiche@katudi.it",
    "niccolo.sovico@ener2crowd.com",
    "pratiche@financeplus.tech",
    "d.dangelo@financeplus.tech",
]

DOCUMENT_CATEGORIES = [
    "Bilancio",
    "Situazione aggiornata",
    "Centrale Rischi",
    "Estratti conto",
    "Esposizioni Mensili",
    "Bozza Bilancio",
    "Report",
    "Visura camerale",
    "Documento identita",
    "Contratti",
    "Preventivi",
    "Relazione investimento",
    "Dichiarazioni",
    "Altro",
]

REQUEST_STATUS = ["inevasa", "parziale", "evasa", "sospesa"]
TRAFFIC_LIGHTS = ["rosso", "giallo", "verde"]


# ---------------------------------------------------------------------
# Utility
# ---------------------------------------------------------------------

def app_base_dir() -> Path:
    root = Path.home() / "FinancePlus_360_LITE_PRO"
    root.mkdir(parents=True, exist_ok=True)
    return root


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def safe_filename(value: str, fallback: str = "file") -> str:
    value = (value or "").strip()
    value = re.sub(r"[^\w\s.\-()]+", "_", value, flags=re.UNICODE)
    value = re.sub(r"\s+", " ", value).strip(" ._-")
    return value[:120] or fallback


def clean_text(value: str | None) -> str:
    value = value or ""
    value = value.replace("\x00", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def decode_mime_words(value: str | None) -> str:
    if not value:
        return ""
    parts: list[str] = []
    try:
        for part, enc in decode_header(value):
            if isinstance(part, bytes):
                parts.append(part.decode(enc or "utf-8", errors="replace"))
            else:
                parts.append(str(part))
    except Exception:
        return str(value)
    return "".join(parts).strip()


def open_path(path: str | Path) -> None:
    path = str(path)
    if not path:
        return
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as exc:
        messagebox.showerror("Apertura non riuscita", str(exc))


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def parse_amount(value: Any, default: float = 0.0) -> float:
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if not s:
        return default
    s = s.replace("EUR", "").replace("€", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try:
        return float(s)
    except Exception:
        return default


def money(value: Any) -> str:
    v = parse_amount(value)
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"€ {s}"


def pct(value: float) -> str:
    return f"{value:.2f}%".replace(".", ",")


def normalized(value: str | None) -> str:
    value = (value or "").lower()
    replacements = {
        "à": "a", "è": "e", "é": "e", "ì": "i", "ò": "o", "ù": "u",
        "'": " ", ".": " ", "-": " ", "_": " ",
    }
    for a, b in replacements.items():
        value = value.replace(a, b)
    return re.sub(r"\s+", " ", value).strip()


def read_text_file(path: Path, max_chars: int = 120_000) -> str:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return read_pdf_text(path, max_chars=max_chars)
    if ext in {".txt", ".csv"}:
        for enc in ("utf-8", "latin-1", "cp1252"):
            try:
                return path.read_text(encoding=enc, errors="replace")[:max_chars]
            except Exception:
                continue
    if ext in {".docx"}:
        try:
            import zipfile
            import xml.etree.ElementTree as ET
            with zipfile.ZipFile(path) as z:
                data = z.read("word/document.xml")
            root = ET.fromstring(data)
            texts = [node.text or "" for node in root.iter() if node.tag.endswith("}t")]
            return "\n".join(texts)[:max_chars]
        except Exception:
            return ""
    return ""


def read_pdf_text(path: Path, max_chars: int = 120_000) -> str:
    if not PYPDF_AVAILABLE:
        return ""
    try:
        reader = PdfReader(str(path))
        parts: list[str] = []
        for page in reader.pages[:80]:
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                pass
            if sum(len(x) for x in parts) >= max_chars:
                break
        return "\n".join(parts)[:max_chars]
    except Exception:
        return ""


def infer_category(filename: str, text: str = "") -> str:
    blob = normalized(f"{filename} {text[:3000]}")
    rules = [
        (("centrale rischi", "banca d italia", "cr36", "cr 36"), "Centrale Rischi"),
        (("bilancio", "stato patrimoniale", "conto economico", "nota integrativa"), "Bilancio"),
        (("situazione contabile", "situazione aggiornata", "situazione economica"), "Situazione aggiornata"),
        (("visura", "registro imprese", "camera di commercio", "rea"), "Visura camerale"),
        (("estratto conto", "movimenti conto", "saldo contabile"), "Estratti conto"),
        (("esposizione", "esposizioni mensili", "affidamenti"), "Esposizioni Mensili"),
        (("report", "rating", "scoring", "analisi bancaria"), "Report"),
        (("contratto", "mandato", "accordo", "convenzione"), "Contratti"),
        (("preventivo", "offerta", "proforma"), "Preventivi"),
        (("carta identita", "patente", "passaporto", "documento identita"), "Documento identita"),
        (("dichiarazione", "unico", "redditi", "iva"), "Dichiarazioni"),
    ]
    for keys, category in rules:
        if any(k in blob for k in keys):
            return category
    return "Altro"


def extract_company_data_from_text(text: str) -> dict[str, str]:
    txt = clean_text(text)
    out: dict[str, str] = {}

    patterns = {
        "partita_iva": [
            r"partita\s+iva\s*[:\-]?\s*([0-9]{11})",
            r"p\.?\s*iva\s*[:\-]?\s*([0-9]{11})",
            r"codice\s+fiscale\s*/\s*partita\s+iva\s*[:\-]?\s*([0-9A-Z]{11,16})",
        ],
        "codice_fiscale": [
            r"codice\s+fiscale\s*[:\-]?\s*([A-Z0-9]{11,16})",
            r"c\.?\s*f\.?\s*[:\-]?\s*([A-Z0-9]{11,16})",
        ],
        "pec": [
            r"pec\s*[:\-]?\s*([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})",
            r"posta\s+elettronica\s+certificata\s*[:\-]?\s*([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})",
        ],
        "email": [
            r"e[-\s]?mail\s*[:\-]?\s*([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})",
        ],
        "amministratore": [
            r"amministratore\s+(?:unico|delegato)?\s*[:\-]?\s*([A-Z][A-Z'\s]{4,80})",
            r"legale\s+rappresentante\s*[:\-]?\s*([A-Z][A-Z'\s]{4,80})",
        ],
        "sede_legale": [
            r"sede\s+legale\s*[:\-]?\s*(.{10,160}?)(?:\s+pec\s+|\s+rea\s+|\s+codice\s+fiscale\s+|\s+partita\s+iva\s+|$)",
            r"sede\s*[:\-]?\s*(.{10,160}?)(?:\s+pec\s+|\s+rea\s+|\s+codice\s+fiscale\s+|\s+partita\s+iva\s+|$)",
        ],
    }

    for field, pats in patterns.items():
        for pat in pats:
            m = re.search(pat, txt, re.IGNORECASE)
            if m:
                out[field] = clean_text(m.group(1))[:160]
                break

    # Denominazione: prefer frasi tipiche della visura/report.
    den_pats = [
        r"denominazione\s*[:\-]?\s*([A-Z0-9&.,'\-\s]{3,90})",
        r"impresa\s*[:\-]?\s*([A-Z0-9&.,'\-\s]{3,90})",
        r"societa\s*[:\-]?\s*([A-Z0-9&.,'\-\s]{3,90})",
        r"ragione\s+sociale\s*[:\-]?\s*([A-Z0-9&.,'\-\s]{3,90})",
    ]
    for pat in den_pats:
        m = re.search(pat, txt, re.IGNORECASE)
        if m:
            den = clean_text(m.group(1))
            den = re.sub(r"\s+(codice fiscale|partita iva|sede|rea)\b.*", "", den, flags=re.IGNORECASE)
            if len(den) > 2:
                out["denominazione"] = den[:90]
                break

    if "denominazione" not in out:
        # fallback: cerca un nome societario.
        m = re.search(r"([A-Z0-9&.,'\-\s]{3,70}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|SAS|SNC))", txt, re.IGNORECASE)
        if m:
            out["denominazione"] = clean_text(m.group(1))[:90]

    return out


def extract_company_data_from_pdf(path: Path) -> dict[str, str]:
    return extract_company_data_from_text(read_pdf_text(path, max_chars=80_000))


def guess_imap_host(email_address: str) -> str:
    domain = (email_address or "").split("@")[-1].lower()
    if "gmail.com" in domain:
        return "imap.gmail.com"
    if "outlook" in domain or "hotmail" in domain or "live." in domain:
        return "outlook.office365.com"
    if "aruba" in domain or domain.endswith(".it") or domain.endswith(".tech") or domain.endswith(".com"):
        return f"imap.{domain}"
    return f"imap.{domain}" if domain else ""


# ---------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------

class Database:
    def __init__(self, db_path: Path):
        self.db_path = db_path
        ensure_dir(db_path.parent)
        self.conn = sqlite3.connect(str(db_path))
        self.conn.row_factory = sqlite3.Row
        self.migrate()

    def close(self) -> None:
        try:
            self.conn.close()
        except Exception:
            pass

    def execute(self, sql: str, params: tuple = ()) -> sqlite3.Cursor:
        cur = self.conn.execute(sql, params)
        self.conn.commit()
        return cur

    def query(self, sql: str, params: tuple = ()) -> list[sqlite3.Row]:
        return list(self.conn.execute(sql, params))

    def one(self, sql: str, params: tuple = ()) -> sqlite3.Row | None:
        return self.conn.execute(sql, params).fetchone()

    def migrate(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS settings(
                key TEXT PRIMARY KEY,
                value TEXT
            );

            CREATE TABLE IF NOT EXISTS clients(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                denominazione TEXT NOT NULL,
                partita_iva TEXT,
                codice_fiscale TEXT,
                sede_legale TEXT,
                sede_operativa TEXT,
                pec TEXT,
                email TEXT,
                telefono TEXT,
                amministratore TEXT,
                settore TEXT,
                note TEXT,
                created_at TEXT,
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS collaborators(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome TEXT,
                cognome TEXT,
                email TEXT,
                telefono TEXT,
                note TEXT,
                created_at TEXT,
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS client_collaborators(
                client_id INTEGER,
                collaborator_id INTEGER,
                role TEXT,
                PRIMARY KEY(client_id, collaborator_id)
            );

            CREATE TABLE IF NOT EXISTS documents(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                category TEXT,
                title TEXT,
                original_filename TEXT,
                stored_path TEXT,
                sha256 TEXT,
                source TEXT,
                text_preview TEXT,
                notes TEXT,
                created_at TEXT,
                UNIQUE(client_id, sha256)
            );

            CREATE TABLE IF NOT EXISTS requests(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                subject TEXT,
                detail TEXT,
                status TEXT,
                traffic_light TEXT,
                due_date TEXT,
                created_at TEXT,
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS mail_accounts(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                label TEXT,
                email TEXT,
                imap_host TEXT,
                imap_port INTEGER DEFAULT 993,
                username TEXT,
                password TEXT,
                use_ssl INTEGER DEFAULT 1,
                active INTEGER DEFAULT 1,
                allowed_senders TEXT,
                last_uid TEXT,
                created_at TEXT,
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS valuations(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                amount_requested REAL,
                revenues REAL,
                ebitda REAL,
                equity REAL,
                total_debt REAL,
                overdue REAL,
                score INTEGER,
                rating TEXT,
                max_finance REAL,
                result_json TEXT,
                created_at TEXT
            );
            """
        )
        self.conn.commit()
        if not self.get_setting("archive_dir"):
            self.set_setting("archive_dir", str(app_base_dir() / "Archivio_Clienti"))

    # settings
    def get_setting(self, key: str, default: str = "") -> str:
        row = self.one("SELECT value FROM settings WHERE key=?", (key,))
        return row["value"] if row else default

    def set_setting(self, key: str, value: str) -> None:
        self.execute(
            "INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (key, value),
        )

    @property
    def archive_dir(self) -> Path:
        p = Path(self.get_setting("archive_dir", str(app_base_dir() / "Archivio_Clienti")))
        return ensure_dir(p)

    # clients
    def list_clients(self, filter_text: str = "") -> list[sqlite3.Row]:
        if not filter_text:
            return self.query("SELECT * FROM clients ORDER BY denominazione COLLATE NOCASE")
        q = f"%{filter_text}%"
        return self.query(
            """
            SELECT * FROM clients
            WHERE denominazione LIKE ? OR partita_iva LIKE ? OR codice_fiscale LIKE ? OR amministratore LIKE ?
            ORDER BY denominazione COLLATE NOCASE
            """,
            (q, q, q, q),
        )

    def get_client(self, client_id: int) -> sqlite3.Row | None:
        return self.one("SELECT * FROM clients WHERE id=?", (client_id,))

    def find_client_by_name_or_vat(self, name: str = "", vat: str = "", cf: str = "") -> sqlite3.Row | None:
        if vat:
            row = self.one("SELECT * FROM clients WHERE partita_iva=?", (vat,))
            if row:
                return row
        if cf:
            row = self.one("SELECT * FROM clients WHERE codice_fiscale=?", (cf,))
            if row:
                return row
        if name:
            n = normalized(name)
            for row in self.list_clients():
                if normalized(row["denominazione"]) == n:
                    return row
        return None

    def save_client(self, data: dict[str, Any], client_id: int | None = None) -> int:
        fields = [
            "denominazione", "partita_iva", "codice_fiscale", "sede_legale", "sede_operativa",
            "pec", "email", "telefono", "amministratore", "settore", "note",
        ]
        clean = {k: clean_text(str(data.get(k, ""))) for k in fields}
        if not clean["denominazione"]:
            clean["denominazione"] = "Cliente senza nome"
        if client_id:
            sets = ", ".join([f"{k}=?" for k in fields] + ["updated_at=?"])
            vals = [clean[k] for k in fields] + [now_iso(), client_id]
            self.execute(f"UPDATE clients SET {sets} WHERE id=?", tuple(vals))
            return client_id
        cur = self.execute(
            f"INSERT INTO clients({','.join(fields)},created_at,updated_at) VALUES({','.join(['?']*len(fields))},?,?)",
            tuple(clean[k] for k in fields) + (now_iso(), now_iso()),
        )
        return int(cur.lastrowid)

    def delete_client(self, client_id: int) -> None:
        docs = self.list_documents(client_id)
        for d in docs:
            try:
                Path(d["stored_path"]).unlink(missing_ok=True)
            except Exception:
                pass
        self.execute("DELETE FROM documents WHERE client_id=?", (client_id,))
        self.execute("DELETE FROM requests WHERE client_id=?", (client_id,))
        self.execute("DELETE FROM valuations WHERE client_id=?", (client_id,))
        self.execute("DELETE FROM client_collaborators WHERE client_id=?", (client_id,))
        self.execute("DELETE FROM clients WHERE id=?", (client_id,))

    # collaborators
    def list_collaborators(self) -> list[sqlite3.Row]:
        return self.query("SELECT * FROM collaborators ORDER BY cognome COLLATE NOCASE, nome COLLATE NOCASE")

    def save_collaborator(self, data: dict[str, Any], collaborator_id: int | None = None) -> int:
        fields = ["nome", "cognome", "email", "telefono", "note"]
        clean = {k: clean_text(str(data.get(k, ""))) for k in fields}
        if collaborator_id:
            sets = ", ".join([f"{k}=?" for k in fields] + ["updated_at=?"])
            vals = [clean[k] for k in fields] + [now_iso(), collaborator_id]
            self.execute(f"UPDATE collaborators SET {sets} WHERE id=?", tuple(vals))
            return collaborator_id
        cur = self.execute(
            f"INSERT INTO collaborators({','.join(fields)},created_at,updated_at) VALUES({','.join(['?']*len(fields))},?,?)",
            tuple(clean[k] for k in fields) + (now_iso(), now_iso()),
        )
        return int(cur.lastrowid)

    def delete_collaborator(self, collaborator_id: int) -> None:
        self.execute("DELETE FROM client_collaborators WHERE collaborator_id=?", (collaborator_id,))
        self.execute("DELETE FROM collaborators WHERE id=?", (collaborator_id,))

    # folders
    def client_folder(self, client_id: int | None, label: str = "") -> Path:
        if client_id:
            c = self.get_client(client_id)
            name = c["denominazione"] if c else f"Cliente_{client_id}"
        else:
            name = label or "_TEMPORANEA_NON_ABBINATI"
        return ensure_dir(self.archive_dir / safe_filename(name, "cliente"))

    def add_document(
        self,
        client_id: int | None,
        source_path: Path,
        category: str | None = None,
        title: str | None = None,
        source: str = "manuale",
        notes: str = "",
        folder_label: str = "",
    ) -> tuple[bool, str, int | None]:
        if not source_path.exists():
            return False, "File non trovato.", None
        sha = file_sha256(source_path)
        category = category or infer_category(source_path.name)
        text = read_text_file(source_path, max_chars=60_000)
        category = category or infer_category(source_path.name, text)
        title = title or source_path.stem

        duplicate = self.one("SELECT * FROM documents WHERE client_id IS ? AND sha256=?", (client_id, sha))
        if duplicate:
            return False, "Documento gia' presente per questo cliente.", int(duplicate["id"])

        folder = self.client_folder(client_id, folder_label)
        cat_folder = ensure_dir(folder / safe_filename(category, "Altro"))
        dest_name = safe_filename(source_path.name, "documento")
        dest = cat_folder / dest_name
        counter = 1
        while dest.exists():
            dest = cat_folder / f"{source_path.stem}_{counter}{source_path.suffix}"
            counter += 1
        shutil.copy2(str(source_path), str(dest))

        cur = self.execute(
            """
            INSERT INTO documents(client_id,category,title,original_filename,stored_path,sha256,source,text_preview,notes,created_at)
            VALUES(?,?,?,?,?,?,?,?,?,?)
            """,
            (
                client_id,
                category,
                title,
                source_path.name,
                str(dest),
                sha,
                source,
                text[:20000],
                notes,
                now_iso(),
            ),
        )
        return True, "Documento archiviato.", int(cur.lastrowid)

    def list_documents(self, client_id: int | None = None) -> list[sqlite3.Row]:
        if client_id is None:
            return self.query(
                """
                SELECT d.*, c.denominazione AS client_name
                FROM documents d LEFT JOIN clients c ON c.id=d.client_id
                ORDER BY d.created_at DESC
                """
            )
        return self.query("SELECT * FROM documents WHERE client_id=? ORDER BY created_at DESC", (client_id,))

    def get_document(self, doc_id: int) -> sqlite3.Row | None:
        return self.one("SELECT * FROM documents WHERE id=?", (doc_id,))

    def delete_document(self, doc_id: int) -> None:
        row = self.get_document(doc_id)
        if row:
            try:
                Path(row["stored_path"]).unlink(missing_ok=True)
            except Exception:
                pass
        self.execute("DELETE FROM documents WHERE id=?", (doc_id,))

    def search_documents(self, text: str) -> list[sqlite3.Row]:
        q = f"%{text}%"
        return self.query(
            """
            SELECT d.*, c.denominazione AS client_name
            FROM documents d LEFT JOIN clients c ON c.id=d.client_id
            WHERE d.title LIKE ? OR d.original_filename LIKE ? OR d.category LIKE ? OR d.text_preview LIKE ? OR c.denominazione LIKE ?
            ORDER BY d.created_at DESC
            """,
            (q, q, q, q, q),
        )

    # requests
    def save_request(self, client_id: int, data: dict[str, str], request_id: int | None = None) -> int:
        fields = ["subject", "detail", "status", "traffic_light", "due_date"]
        vals = [clean_text(data.get(k, "")) for k in fields]
        if not vals[2]:
            vals[2] = "inevasa"
        if not vals[3]:
            vals[3] = "rosso"
        if request_id:
            self.execute(
                "UPDATE requests SET subject=?, detail=?, status=?, traffic_light=?, due_date=?, updated_at=? WHERE id=?",
                tuple(vals + [now_iso(), request_id]),
            )
            return request_id
        cur = self.execute(
            """
            INSERT INTO requests(client_id, subject, detail, status, traffic_light, due_date, created_at, updated_at)
            VALUES(?,?,?,?,?,?,?,?)
            """,
            (client_id, *vals, now_iso(), now_iso()),
        )
        return int(cur.lastrowid)

    def list_requests(self, client_id: int | None = None) -> list[sqlite3.Row]:
        if client_id:
            return self.query("SELECT * FROM requests WHERE client_id=? ORDER BY created_at DESC", (client_id,))
        return self.query(
            """
            SELECT r.*, c.denominazione AS client_name
            FROM requests r JOIN clients c ON c.id=r.client_id
            ORDER BY r.created_at DESC
            """
        )

    def delete_request(self, request_id: int) -> None:
        self.execute("DELETE FROM requests WHERE id=?", (request_id,))

    # mail accounts
    def list_mail_accounts(self) -> list[sqlite3.Row]:
        return self.query("SELECT * FROM mail_accounts ORDER BY email")

    def save_mail_account(self, data: dict[str, Any], account_id: int | None = None) -> int:
        fields = ["label", "email", "imap_host", "imap_port", "username", "password", "use_ssl", "active", "allowed_senders"]
        values = [
            clean_text(data.get("label", "")),
            clean_text(data.get("email", "")),
            clean_text(data.get("imap_host", "")),
            int(data.get("imap_port") or 993),
            clean_text(data.get("username", "")),
            str(data.get("password", "")),
            int(bool(data.get("use_ssl", True))),
            int(bool(data.get("active", True))),
            json.dumps(data.get("allowed_senders", DEFAULT_SENDERS), ensure_ascii=False),
        ]
        if account_id:
            self.execute(
                """
                UPDATE mail_accounts
                SET label=?, email=?, imap_host=?, imap_port=?, username=?, password=?, use_ssl=?, active=?, allowed_senders=?, updated_at=?
                WHERE id=?
                """,
                tuple(values + [now_iso(), account_id]),
            )
            return account_id
        cur = self.execute(
            """
            INSERT INTO mail_accounts(label,email,imap_host,imap_port,username,password,use_ssl,active,allowed_senders,created_at,updated_at)
            VALUES(?,?,?,?,?,?,?,?,?,?,?)
            """,
            tuple(values + [now_iso(), now_iso()]),
        )
        return int(cur.lastrowid)

    def delete_mail_account(self, account_id: int) -> None:
        self.execute("DELETE FROM mail_accounts WHERE id=?", (account_id,))

    def update_last_uid(self, account_id: int, uid: str) -> None:
        self.execute("UPDATE mail_accounts SET last_uid=?, updated_at=? WHERE id=?", (uid, now_iso(), account_id))

    # valuations
    def save_valuation(self, client_id: int, result: dict[str, Any]) -> int:
        cur = self.execute(
            """
            INSERT INTO valuations(client_id, amount_requested, revenues, ebitda, equity, total_debt, overdue,
                                   score, rating, max_finance, result_json, created_at)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                client_id,
                result.get("amount_requested", 0),
                result.get("revenues", 0),
                result.get("ebitda", 0),
                result.get("equity", 0),
                result.get("total_debt", 0),
                result.get("overdue", 0),
                result.get("score", 0),
                result.get("rating", ""),
                result.get("max_finance", 0),
                json.dumps(result, ensure_ascii=False),
                now_iso(),
            ),
        )
        return int(cur.lastrowid)

    def latest_valuation(self, client_id: int) -> dict[str, Any] | None:
        row = self.one("SELECT * FROM valuations WHERE client_id=? ORDER BY created_at DESC LIMIT 1", (client_id,))
        if not row:
            return None
        try:
            return json.loads(row["result_json"] or "{}")
        except Exception:
            return dict(row)


# ---------------------------------------------------------------------
# Report PDF
# ---------------------------------------------------------------------

def _pdf_styles():
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="FpTitle", parent=styles["Title"], alignment=TA_CENTER, fontSize=18, leading=22, textColor=colors.HexColor(BLUE)))
    styles.add(ParagraphStyle(name="FpH1", parent=styles["Heading1"], fontSize=13, leading=16, textColor=colors.HexColor(BLUE)))
    styles.add(ParagraphStyle(name="FpH2", parent=styles["Heading2"], fontSize=11, leading=14, textColor=colors.HexColor(COPPER_DARK)))
    styles.add(ParagraphStyle(name="FpBody", parent=styles["BodyText"], fontSize=9, leading=12))
    styles.add(ParagraphStyle(name="FpSmall", parent=styles["BodyText"], fontSize=8, leading=10, textColor=colors.HexColor(MUTED)))
    return styles


def _brand_canvas(canvas, doc, title: str = ""):
    canvas.saveState()
    w, h = A4
    canvas.setFillColor(colors.HexColor(BLUE))
    canvas.rect(0, h - 1.15 * cm, w, 1.15 * cm, fill=1, stroke=0)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawString(1.2 * cm, h - 0.72 * cm, BRAND)
    canvas.setFont("Helvetica", 8)
    canvas.drawRightString(w - 1.2 * cm, h - 0.72 * cm, title[:70])
    canvas.setStrokeColor(colors.HexColor(COPPER))
    canvas.setLineWidth(1.4)
    canvas.line(1.2 * cm, 1.35 * cm, w - 1.2 * cm, 1.35 * cm)
    canvas.setFillColor(colors.HexColor(MUTED))
    canvas.setFont("Helvetica", 7)
    canvas.drawString(1.2 * cm, 0.9 * cm, f"{APP_NAME} - generato il {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    canvas.drawRightString(w - 1.2 * cm, 0.9 * cm, f"Pag. {doc.page}")
    canvas.restoreState()


def pdf_table(rows: list[list[Any]], widths: list[float] | None = None, font_size: int = 8) -> Table:
    if not rows:
        rows = [["Dato", "Valore"]]
    data = [[str(c if c is not None else "") for c in r] for r in rows]
    table = Table(data, colWidths=widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(BLUE)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), font_size),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor(BORDER)),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FC")]),
    ]
    table.setStyle(TableStyle(style))
    return table


def export_client_pdf(db: Database, client_id: int, output_path: Path, complete: bool = True) -> None:
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError("ReportLab non installato. Installa con: pip install reportlab")
    client = db.get_client(client_id)
    if not client:
        raise RuntimeError("Cliente non trovato.")

    doc = SimpleDocTemplate(str(output_path), pagesize=A4, rightMargin=1.4 * cm, leftMargin=1.4 * cm, topMargin=1.8 * cm, bottomMargin=1.7 * cm)
    st = _pdf_styles()
    story: list[Any] = [
        Spacer(1, 0.4 * cm),
        Paragraph(f"Scheda Cliente - {client['denominazione']}", st["FpTitle"]),
        Spacer(1, 0.4 * cm),
        Paragraph("Anagrafica", st["FpH1"]),
    ]

    anag = [
        ["Campo", "Valore"],
        ["Denominazione", client["denominazione"]],
        ["Partita IVA", client["partita_iva"]],
        ["Codice fiscale", client["codice_fiscale"]],
        ["Sede legale", client["sede_legale"]],
        ["Sede operativa", client["sede_operativa"]],
        ["PEC", client["pec"]],
        ["Email", client["email"]],
        ["Telefono", client["telefono"]],
        ["Amministratore", client["amministratore"]],
        ["Settore", client["settore"]],
        ["Note", client["note"]],
    ]
    story.append(pdf_table(anag, [4.4 * cm, 13.0 * cm], font_size=8))
    story.append(Spacer(1, 0.35 * cm))

    docs = db.list_documents(client_id)
    story.append(Paragraph("Documenti archiviati", st["FpH1"]))
    doc_rows = [["Categoria", "Titolo", "File", "Data"]]
    for d in docs:
        doc_rows.append([d["category"], d["title"], d["original_filename"], d["created_at"]])
    story.append(pdf_table(doc_rows, [3.2 * cm, 5.2 * cm, 6.4 * cm, 2.6 * cm], font_size=7))
    story.append(Spacer(1, 0.35 * cm))

    reqs = db.list_requests(client_id)
    story.append(Paragraph("Richieste operative", st["FpH1"]))
    req_rows = [["Oggetto", "Stato", "Semaforo", "Scadenza"]]
    for r in reqs:
        req_rows.append([r["subject"], r["status"], r["traffic_light"], r["due_date"]])
    story.append(pdf_table(req_rows, [7.0 * cm, 3.0 * cm, 3.0 * cm, 3.5 * cm], font_size=8))

    val = db.latest_valuation(client_id)
    if val:
        story.append(Spacer(1, 0.35 * cm))
        story.append(Paragraph("Ultima valutazione creditizia", st["FpH1"]))
        rows = [
            ["Indicatore", "Valore"],
            ["Importo richiesto", money(val.get("amount_requested", 0))],
            ["Score", val.get("score", "")],
            ["Rating", val.get("rating", "")],
            ["Importo massimo stimato", money(val.get("max_finance", 0))],
            ["Margine EBITDA", pct(val.get("ebitda_margin", 0))],
            ["Debito / EBITDA", f"{val.get('debt_ebitda', 0):.2f}".replace(".", ",")],
            ["Esito", val.get("outcome", "")],
        ]
        story.append(pdf_table(rows, [6 * cm, 10.5 * cm], font_size=8))
        story.append(Spacer(1, 0.2 * cm))
        story.append(Paragraph("Suggerimenti", st["FpH2"]))
        for s in val.get("suggestions", []):
            story.append(Paragraph(f"- {s}", st["FpBody"]))

    if complete:
        story.append(PageBreak())
        story.append(Paragraph("Checklist dossier banca", st["FpTitle"]))
        story.append(Spacer(1, 0.3 * cm))
        required = ["Bilancio", "Situazione aggiornata", "Centrale Rischi", "Visura camerale", "Estratti conto"]
        checklist = [["Documento", "Presenza"]]
        existing = [normalized(d["category"]) for d in docs]
        for item in required:
            ok = any(normalized(item) in x for x in existing)
            checklist.append([item, "Presente" if ok else "Mancante"])
        story.append(pdf_table(checklist, [8 * cm, 5 * cm], font_size=9))
        story.append(Spacer(1, 0.4 * cm))
        story.append(Paragraph("Nota operativa", st["FpH1"]))
        story.append(Paragraph(
            "Il dossier e' una sintesi interna per controllo documentale, pre-valutazione finanziaria e preparazione pratica bancaria. "
            "La decisione finale resta in capo all'istituto finanziatore.",
            st["FpBody"],
        ))

    doc.build(story, onFirstPage=lambda c, d: _brand_canvas(c, d, "Scheda cliente"), onLaterPages=lambda c, d: _brand_canvas(c, d, "Scheda cliente"))


def export_valuation_pdf(client: sqlite3.Row, result: dict[str, Any], output_path: Path) -> None:
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError("ReportLab non installato. Installa con: pip install reportlab")
    doc = SimpleDocTemplate(str(output_path), pagesize=A4, rightMargin=1.4 * cm, leftMargin=1.4 * cm, topMargin=1.8 * cm, bottomMargin=1.7 * cm)
    st = _pdf_styles()
    story: list[Any] = [
        Spacer(1, 0.3 * cm),
        Paragraph(f"Valutazione Creditizia - {client['denominazione']}", st["FpTitle"]),
        Spacer(1, 0.4 * cm),
        Paragraph("Esito sintetico", st["FpH1"]),
        pdf_table([
            ["Voce", "Valore"],
            ["Score", result["score"]],
            ["Rating", result["rating"]],
            ["Esito", result["outcome"]],
            ["Importo richiesto", money(result["amount_requested"])],
            ["Massimo finanziabile stimato", money(result["max_finance"])],
        ], [6 * cm, 9.5 * cm], font_size=9),
        Spacer(1, 0.35 * cm),
        Paragraph("Indicatori", st["FpH1"]),
        pdf_table([
            ["Indicatore", "Valore"],
            ["Ricavi", money(result["revenues"])],
            ["EBITDA", money(result["ebitda"])],
            ["Margine EBITDA", pct(result["ebitda_margin"])],
            ["Patrimonio netto", money(result["equity"])],
            ["Debiti totali", money(result["total_debt"])],
            ["Debito / EBITDA", f"{result['debt_ebitda']:.2f}".replace(".", ",")],
            ["Scaduti / anomalie CR", money(result["overdue"])],
        ], [6 * cm, 9.5 * cm], font_size=9),
        Spacer(1, 0.35 * cm),
        Paragraph("Suggerimenti", st["FpH1"]),
    ]
    for s in result["suggestions"]:
        story.append(Paragraph(f"- {s}", st["FpBody"]))

    doc.build(story, onFirstPage=lambda c, d: _brand_canvas(c, d, "Valutazione creditizia"), onLaterPages=lambda c, d: _brand_canvas(c, d, "Valutazione creditizia"))


# ---------------------------------------------------------------------
# Credit scoring
# ---------------------------------------------------------------------

def compute_credit_score(
    amount_requested: float,
    revenues: float,
    ebitda: float,
    equity: float,
    total_debt: float,
    overdue: float,
) -> dict[str, Any]:
    score = 50
    suggestions: list[str] = []

    ebitda_margin = (ebitda / revenues * 100) if revenues else 0.0
    debt_ebitda = (total_debt / ebitda) if ebitda > 0 else 99.0
    amount_on_revenues = (amount_requested / revenues * 100) if revenues else 99.0

    if ebitda_margin >= 12:
        score += 18
    elif ebitda_margin >= 8:
        score += 10
    elif ebitda_margin >= 4:
        score += 2
    else:
        score -= 12
        suggestions.append("Incrementare marginalita' o ridurre costi prima della richiesta.")

    if debt_ebitda <= 2.5:
        score += 15
    elif debt_ebitda <= 4:
        score += 6
    elif debt_ebitda <= 6:
        score -= 5
        suggestions.append("Ridurre l'esposizione finanziaria o allungare le scadenze.")
    else:
        score -= 18
        suggestions.append("Debito/EBITDA elevato: valutare apporto soci, consolidamento o rimodulazione debiti.")

    if equity > 0 and revenues > 0 and (equity / revenues) >= 0.12:
        score += 10
    elif equity > 0:
        score += 3
    else:
        score -= 10
        suggestions.append("Patrimonio netto debole o negativo: rafforzare mezzi propri.")

    if overdue <= 0:
        score += 10
    elif overdue <= max(5000, revenues * 0.005):
        score += 2
        suggestions.append("Rimuovere piccoli scaduti/anomalie CR prima della presentazione.")
    else:
        score -= 18
        suggestions.append("Scaduti o anomalie CR significative: sanare prima di inviare dossier.")

    if amount_on_revenues <= 15:
        score += 8
    elif amount_on_revenues <= 30:
        score += 1
    else:
        score -= 8
        suggestions.append("Importo richiesto alto sui ricavi: motivare con piano investimenti e cash flow.")

    score = max(0, min(100, int(round(score))))

    if score >= 85:
        rating, outcome = "A", "Ottima bancabilita'"
    elif score >= 72:
        rating, outcome = "B", "Buona bancabilita'"
    elif score >= 58:
        rating, outcome = "C", "Bancabilita' media, migliorabile"
    elif score >= 45:
        rating, outcome = "D", "Operazione fragile"
    else:
        rating, outcome = "E", "Operazione critica"

    max_by_ebitda = max(0, ebitda * 3.0 - total_debt)
    max_by_revenues = revenues * 0.25
    max_by_score = amount_requested * (0.45 + score / 100)
    max_finance = max(0, min(max_by_ebitda if max_by_ebitda > 0 else max_by_revenues, max_by_revenues, max_by_score))
    if score >= 72 and max_finance < amount_requested:
        max_finance = min(amount_requested, max_by_revenues)

    if not suggestions:
        suggestions.append("Dossier coerente: allegare bilanci, CR aggiornata, visura, estratti conto e relazione investimento.")

    return {
        "amount_requested": amount_requested,
        "revenues": revenues,
        "ebitda": ebitda,
        "equity": equity,
        "total_debt": total_debt,
        "overdue": overdue,
        "ebitda_margin": ebitda_margin,
        "debt_ebitda": debt_ebitda,
        "amount_on_revenues": amount_on_revenues,
        "score": score,
        "rating": rating,
        "outcome": outcome,
        "max_finance": max_finance,
        "suggestions": suggestions,
    }


# ---------------------------------------------------------------------
# GUI helpers
# ---------------------------------------------------------------------

class ScrollableFrame(ttk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0)
        self.vbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.body = ttk.Frame(self.canvas)
        self.win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vbar.pack(side="right", fill="y")
        self.body.bind("<Configure>", self._configure)
        self.canvas.bind("<Configure>", self._canvas_configure)
        self.canvas.bind_all("<MouseWheel>", self._wheel_windows)
        self.canvas.bind_all("<Button-4>", self._wheel_linux)
        self.canvas.bind_all("<Button-5>", self._wheel_linux)

    def _configure(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _canvas_configure(self, event):
        self.canvas.itemconfigure(self.win, width=event.width)

    def _wheel_windows(self, event):
        try:
            widget = self.winfo_containing(event.x_root, event.y_root)
            if widget and str(widget).startswith(str(self)):
                self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass

    def _wheel_linux(self, event):
        try:
            widget = self.winfo_containing(event.x_root, event.y_root)
            if widget and str(widget).startswith(str(self)):
                self.canvas.yview_scroll(-1 if event.num == 4 else 1, "units")
        except Exception:
            pass


class BaseWindow(tk.Toplevel):
    def __init__(self, master, title: str, width: int = 1050, height: int = 700):
        super().__init__(master)
        self.master_app: MainApp = master if isinstance(master, MainApp) else master.master_app
        self.db = self.master_app.db
        self.title(title)
        self.geometry(f"{width}x{height}")
        self.configure(bg=BG)
        self.minsize(850, 520)
        self.transient(master)
        self.grab_set()

    def header(self, parent, title: str, subtitle: str = "") -> ttk.Frame:
        f = ttk.Frame(parent, style="Card.TFrame", padding=16)
        f.pack(fill="x", padx=14, pady=(14, 8))
        tk.Label(f, text=title, bg=CARD, fg=BLUE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(f, text=subtitle, bg=CARD, fg=MUTED, font=("Segoe UI", 10)).pack(anchor="w", pady=(4, 0))
        return f

    def refresh_main(self) -> None:
        try:
            self.master_app.refresh_dashboard()
        except Exception:
            pass


def make_button(parent, text: str, command: Callable, primary: bool = False, danger: bool = False):
    style = "Danger.TButton" if danger else ("Primary.TButton" if primary else "TButton")
    return ttk.Button(parent, text=text, command=command, style=style)


def treeview(parent, columns: list[str], headings: list[str], widths: list[int] | None = None, height: int = 12) -> tuple[ttk.Treeview, ttk.Scrollbar]:
    tree = ttk.Treeview(parent, columns=columns, show="headings", height=height)
    for i, c in enumerate(columns):
        tree.heading(c, text=headings[i] if i < len(headings) else c)
        tree.column(c, width=(widths[i] if widths and i < len(widths) else 120), anchor="w")
    sb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    return tree, sb


def selected_iid(tree: ttk.Treeview) -> int | None:
    sel = tree.selection()
    if not sel:
        return None
    try:
        return int(sel[0])
    except Exception:
        return None


class ClientCombo:
    def __init__(self, db: Database, combo: ttk.Combobox):
        self.db = db
        self.combo = combo
        self.map: dict[str, int] = {}
        self.refresh()

    def refresh(self):
        self.map.clear()
        values = []
        for c in self.db.list_clients():
            label = f"{c['denominazione']} | ID {c['id']}"
            self.map[label] = int(c["id"])
            values.append(label)
        self.combo["values"] = values
        if values and not self.combo.get():
            self.combo.set(values[0])

    def selected_id(self) -> int | None:
        return self.map.get(self.combo.get())


# ---------------------------------------------------------------------
# GUI windows
# ---------------------------------------------------------------------

class ClientFormWindow(BaseWindow):
    FIELDS = [
        ("denominazione", "Denominazione"),
        ("partita_iva", "Partita IVA"),
        ("codice_fiscale", "Codice fiscale"),
        ("sede_legale", "Sede legale"),
        ("sede_operativa", "Sede operativa"),
        ("pec", "PEC"),
        ("email", "Email"),
        ("telefono", "Telefono"),
        ("amministratore", "Amministratore"),
        ("settore", "Settore attivita"),
    ]

    def __init__(self, master, client_id: int | None = None, on_saved: Callable | None = None):
        super().__init__(master, "Nuovo cliente" if not client_id else "Modifica cliente", 900, 720)
        self.client_id = client_id
        self.on_saved = on_saved
        self.entries: dict[str, tk.Widget] = {}
        self.header(self, "Anagrafica cliente", "Inserimento manuale oppure compilazione automatica da visura/report PDF.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        grid = ttk.Frame(body, style="Card.TFrame", padding=16)
        grid.pack(fill="x")
        for idx, (key, label) in enumerate(self.FIELDS):
            r, c = divmod(idx, 2)
            ttk.Label(grid, text=label).grid(row=r * 2, column=c, sticky="w", padx=8, pady=(6, 0))
            ent = ttk.Entry(grid, width=42)
            ent.grid(row=r * 2 + 1, column=c, sticky="ew", padx=8, pady=(0, 4))
            self.entries[key] = ent
        grid.columnconfigure(0, weight=1)
        grid.columnconfigure(1, weight=1)

        ttk.Label(body, text="Note").pack(anchor="w", pady=(12, 0))
        self.note = ScrolledText(body, height=5, wrap="word")
        self.note.pack(fill="both", expand=False)

        btns = ttk.Frame(body)
        btns.pack(fill="x", pady=12)
        make_button(btns, "Importa dati da visura/report PDF", self.import_pdf, primary=True).pack(side="left", padx=4)
        make_button(btns, "Salva cliente", self.save, primary=True).pack(side="right", padx=4)
        make_button(btns, "Annulla", self.destroy).pack(side="right", padx=4)

        if client_id:
            self.load_client()

    def load_client(self):
        c = self.db.get_client(self.client_id)
        if not c:
            return
        for key, _label in self.FIELDS:
            self.entries[key].insert(0, c[key] or "")
        self.note.insert("1.0", c["note"] or "")

    def import_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf"), ("Tutti i file", "*.*")])
        if not path:
            return
        data = extract_company_data_from_pdf(Path(path))
        if not data:
            messagebox.showwarning("Nessun dato", "Non sono riuscito a leggere dati anagrafici dal PDF.")
            return
        for key, value in data.items():
            if key in self.entries and value:
                ent = self.entries[key]
                ent.delete(0, "end")
                ent.insert(0, value)
        messagebox.showinfo("Import completato", "Ho precompilato i campi trovati nel PDF.")

    def save(self):
        data = {}
        for key in self.entries:
            data[key] = self.entries[key].get()
        data["note"] = self.note.get("1.0", "end").strip()
        if not data.get("denominazione", "").strip():
            messagebox.showwarning("Dato mancante", "Inserisci almeno la denominazione.")
            return
        cid = self.db.save_client(data, self.client_id)
        self.refresh_main()
        if self.on_saved:
            self.on_saved()
        messagebox.showinfo("Salvato", f"Cliente salvato con ID {cid}.")
        self.destroy()


class ClientListWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Elenco clienti", 1100, 700)
        self.header(self, "Elenco clienti", "Apri la scheda 360, modifica, elimina o genera report.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        top = ttk.Frame(body)
        top.pack(fill="x", pady=(0, 8))
        self.search = ttk.Entry(top)
        self.search.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.search.bind("<Return>", lambda _e: self.refresh())
        make_button(top, "Cerca", self.refresh).pack(side="left", padx=4)
        make_button(top, "Nuovo", lambda: ClientFormWindow(self, on_saved=self.refresh), primary=True).pack(side="left", padx=4)

        cols = ["denominazione", "piva", "cf", "amm", "email", "updated"]
        self.tree, sb = treeview(body, cols, ["Denominazione", "P.IVA", "CF", "Amministratore", "Email", "Aggiornato"], [250, 120, 130, 180, 190, 130], 18)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda _e: self.open_360())

        btns = ttk.Frame(self, padding=14)
        btns.pack(fill="x")
        make_button(btns, "Apri scheda 360", self.open_360, primary=True).pack(side="left", padx=4)
        make_button(btns, "Modifica", self.edit).pack(side="left", padx=4)
        make_button(btns, "Report PDF", self.report).pack(side="left", padx=4)
        make_button(btns, "Elimina", self.delete, danger=True).pack(side="right", padx=4)

        self.refresh()

    def refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for c in self.db.list_clients(self.search.get().strip()):
            self.tree.insert("", "end", iid=str(c["id"]), values=[
                c["denominazione"], c["partita_iva"], c["codice_fiscale"],
                c["amministratore"], c["email"], c["updated_at"],
            ])

    def _cid(self):
        cid = selected_iid(self.tree)
        if cid is None:
            messagebox.showwarning("Selezione", "Seleziona un cliente.")
        return cid

    def open_360(self):
        cid = self._cid()
        if cid:
            Client360Window(self, cid)

    def edit(self):
        cid = self._cid()
        if cid:
            ClientFormWindow(self, cid, on_saved=self.refresh)

    def report(self):
        cid = self._cid()
        if not cid:
            return
        c = self.db.get_client(cid)
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"Scheda_{safe_filename(c['denominazione'])}.pdf")
        if not path:
            return
        try:
            export_client_pdf(self.db, cid, Path(path), complete=True)
            messagebox.showinfo("PDF creato", path)
            open_path(path)
        except Exception as exc:
            messagebox.showerror("Errore PDF", str(exc))

    def delete(self):
        cid = self._cid()
        if not cid:
            return
        c = self.db.get_client(cid)
        if messagebox.askyesno("Conferma eliminazione", f"Eliminare cliente e documenti collegati?\n\n{c['denominazione']}"):
            self.db.delete_client(cid)
            self.refresh()
            self.refresh_main()


class Client360Window(BaseWindow):
    def __init__(self, master, client_id: int):
        super().__init__(master, "Scheda 360 cliente", 1150, 760)
        self.client_id = client_id
        self.client = self.db.get_client(client_id)
        if not self.client:
            self.destroy()
            return
        self.header(self, f"Scheda 360 - {self.client['denominazione']}", "Anagrafica, documenti, richieste, valutazione e archivio.")
        self.build()

    def build(self):
        body = ttk.Notebook(self)
        body.pack(fill="both", expand=True, padx=14, pady=8)

        self.tab_info = ttk.Frame(body, padding=14)
        self.tab_docs = ttk.Frame(body, padding=14)
        self.tab_req = ttk.Frame(body, padding=14)
        body.add(self.tab_info, text="Sintesi")
        body.add(self.tab_docs, text="Documenti")
        body.add(self.tab_req, text="Richieste")

        self.build_info()
        self.build_docs()
        self.build_requests()

    def build_info(self):
        c = self.client
        cards = ttk.Frame(self.tab_info)
        cards.pack(fill="x")
        for i, (title, value) in enumerate([
            ("Partita IVA", c["partita_iva"] or "-"),
            ("Amministratore", c["amministratore"] or "-"),
            ("PEC", c["pec"] or "-"),
            ("Documenti", str(len(self.db.list_documents(self.client_id)))),
        ]):
            f = ttk.Frame(cards, style="Card.TFrame", padding=14)
            f.grid(row=0, column=i, sticky="ew", padx=6, pady=6)
            cards.columnconfigure(i, weight=1)
            tk.Label(f, text=title, bg=CARD, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w")
            tk.Label(f, text=value, bg=CARD, fg=BLUE, font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(4, 0))

        detail = ttk.Frame(self.tab_info, style="Card.TFrame", padding=14)
        detail.pack(fill="both", expand=True, pady=10)
        text = ScrolledText(detail, height=12, wrap="word")
        text.pack(fill="both", expand=True)
        text.insert("end", "\n".join([
            f"Denominazione: {c['denominazione']}",
            f"Sede legale: {c['sede_legale'] or '-'}",
            f"Sede operativa: {c['sede_operativa'] or '-'}",
            f"Email: {c['email'] or '-'}",
            f"Telefono: {c['telefono'] or '-'}",
            f"Settore: {c['settore'] or '-'}",
            "",
            "Note:",
            c["note"] or "-",
        ]))
        text.configure(state="disabled")

        btns = ttk.Frame(self.tab_info)
        btns.pack(fill="x", pady=8)
        make_button(btns, "Modifica cliente", lambda: ClientFormWindow(self, self.client_id, on_saved=self._reload)).pack(side="left", padx=4)
        make_button(btns, "Apri cartella cliente", lambda: open_path(self.db.client_folder(self.client_id))).pack(side="left", padx=4)
        make_button(btns, "Valutazione", lambda: ValuationWindow(self, self.client_id), primary=True).pack(side="left", padx=4)
        make_button(btns, "Report PDF", self.report_pdf, primary=True).pack(side="right", padx=4)

    def _reload(self):
        self.client = self.db.get_client(self.client_id)

    def build_docs(self):
        top = ttk.Frame(self.tab_docs)
        top.pack(fill="x", pady=(0, 8))
        make_button(top, "Aggiungi documento", self.add_document, primary=True).pack(side="left", padx=4)
        make_button(top, "Apri documento", self.open_doc).pack(side="left", padx=4)
        make_button(top, "Elimina documento", self.delete_doc, danger=True).pack(side="left", padx=4)

        pane = ttk.PanedWindow(self.tab_docs, orient="horizontal")
        pane.pack(fill="both", expand=True)
        left = ttk.Frame(pane)
        right = ttk.Frame(pane)
        pane.add(left, weight=3)
        pane.add(right, weight=2)

        cols = ["cat", "title", "file", "date"]
        self.doc_tree, sb = treeview(left, cols, ["Categoria", "Titolo", "File", "Data"], [150, 220, 260, 130], 16)
        self.doc_tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.doc_tree.bind("<<TreeviewSelect>>", lambda _e: self.preview_doc())

        ttk.Label(right, text="Anteprima testo").pack(anchor="w")
        self.doc_preview = ScrolledText(right, wrap="word", height=20)
        self.doc_preview.pack(fill="both", expand=True)
        self.refresh_docs()

    def refresh_docs(self):
        for i in self.doc_tree.get_children():
            self.doc_tree.delete(i)
        for d in self.db.list_documents(self.client_id):
            self.doc_tree.insert("", "end", iid=str(d["id"]), values=[d["category"], d["title"], d["original_filename"], d["created_at"]])

    def add_document(self):
        DocumentImportDialog(self, self.client_id, on_saved=self.refresh_docs)

    def selected_doc_id(self):
        did = selected_iid(self.doc_tree)
        if did is None:
            messagebox.showwarning("Selezione", "Seleziona un documento.")
        return did

    def open_doc(self):
        did = self.selected_doc_id()
        if did:
            d = self.db.get_document(did)
            if d:
                open_path(d["stored_path"])

    def delete_doc(self):
        did = self.selected_doc_id()
        if did and messagebox.askyesno("Conferma", "Eliminare il documento selezionato?"):
            self.db.delete_document(did)
            self.refresh_docs()
            self.refresh_main()

    def preview_doc(self):
        did = selected_iid(self.doc_tree)
        self.doc_preview.configure(state="normal")
        self.doc_preview.delete("1.0", "end")
        if did:
            d = self.db.get_document(did)
            if d:
                preview = d["text_preview"] or read_text_file(Path(d["stored_path"]), max_chars=20_000)
                self.doc_preview.insert("end", preview or "Anteprima non disponibile.")
        self.doc_preview.configure(state="disabled")

    def build_requests(self):
        top = ttk.Frame(self.tab_req)
        top.pack(fill="x", pady=(0, 8))
        make_button(top, "Nuova richiesta", self.add_request, primary=True).pack(side="left", padx=4)
        make_button(top, "Elimina richiesta", self.delete_request, danger=True).pack(side="left", padx=4)

        cols = ["subject", "status", "traffic", "due", "detail"]
        self.req_tree, sb = treeview(self.tab_req, cols, ["Oggetto", "Stato", "Semaforo", "Scadenza", "Dettaglio"], [240, 100, 100, 110, 400], 18)
        self.req_tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.refresh_requests()

    def refresh_requests(self):
        for i in self.req_tree.get_children():
            self.req_tree.delete(i)
        for r in self.db.list_requests(self.client_id):
            self.req_tree.insert("", "end", iid=str(r["id"]), values=[r["subject"], r["status"], r["traffic_light"], r["due_date"], r["detail"]])

    def add_request(self):
        RequestDialog(self, self.client_id, on_saved=self.refresh_requests)

    def delete_request(self):
        rid = selected_iid(self.req_tree)
        if rid and messagebox.askyesno("Conferma", "Eliminare la richiesta selezionata?"):
            self.db.delete_request(rid)
            self.refresh_requests()
            self.refresh_main()

    def report_pdf(self):
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"Dossier_{safe_filename(self.client['denominazione'])}.pdf")
        if not path:
            return
        try:
            export_client_pdf(self.db, self.client_id, Path(path), complete=True)
            messagebox.showinfo("PDF creato", path)
            open_path(path)
        except Exception as exc:
            messagebox.showerror("Errore PDF", str(exc))


class DocumentImportDialog(BaseWindow):
    def __init__(self, master, client_id: int | None = None, on_saved: Callable | None = None):
        super().__init__(master, "Importa documento", 760, 450)
        self.client_id = client_id
        self.on_saved = on_saved
        self.file_path: Path | None = None
        self.header(self, "Importa documento", "Archivia file, riconosce categoria e blocca duplicati.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        if client_id is None:
            ttk.Label(body, text="Cliente").pack(anchor="w")
            self.client_combo = ttk.Combobox(body, state="readonly")
            self.client_combo.pack(fill="x")
            self.client_map = ClientCombo(self.db, self.client_combo)
        else:
            self.client_combo = None
            self.client_map = None

        ttk.Label(body, text="Categoria").pack(anchor="w", pady=(8, 0))
        self.category = ttk.Combobox(body, values=DOCUMENT_CATEGORIES, state="readonly")
        self.category.set("Altro")
        self.category.pack(fill="x")

        ttk.Label(body, text="Titolo").pack(anchor="w", pady=(8, 0))
        self.title_entry = ttk.Entry(body)
        self.title_entry.pack(fill="x")

        file_line = ttk.Frame(body)
        file_line.pack(fill="x", pady=10)
        self.path_label = ttk.Label(file_line, text="Nessun file selezionato")
        self.path_label.pack(side="left", fill="x", expand=True)
        make_button(file_line, "Scegli file", self.choose_file, primary=True).pack(side="right")

        make_button(body, "Archivia", self.save, primary=True).pack(side="right", pady=10)

    def choose_file(self):
        path = filedialog.askopenfilename(filetypes=[("Documenti", "*.pdf *.docx *.txt *.csv *.xlsx *.xls *.png *.jpg *.jpeg"), ("Tutti i file", "*.*")])
        if not path:
            return
        self.file_path = Path(path)
        text = read_text_file(self.file_path, max_chars=12_000)
        self.category.set(infer_category(self.file_path.name, text))
        self.title_entry.delete(0, "end")
        self.title_entry.insert(0, self.file_path.stem)
        self.path_label.configure(text=str(self.file_path))

    def save(self):
        if not self.file_path:
            messagebox.showwarning("File", "Seleziona un file.")
            return
        cid = self.client_id or (self.client_map.selected_id() if self.client_map else None)
        if not cid:
            messagebox.showwarning("Cliente", "Seleziona un cliente.")
            return
        ok, msg, _doc_id = self.db.add_document(cid, self.file_path, self.category.get(), self.title_entry.get(), source="manuale")
        messagebox.showinfo("Documento", msg) if ok else messagebox.showwarning("Documento", msg)
        if ok and self.on_saved:
            self.on_saved()
            self.refresh_main()
        if ok:
            self.destroy()


class DocumentHubWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Gestione documenti", 1150, 740)
        self.header(self, "Gestione documenti", "Ricerca globale, anteprima, importazione e cancellazione.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        top = ttk.Frame(body)
        top.pack(fill="x", pady=(0, 8))
        self.search = ttk.Entry(top)
        self.search.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.search.bind("<Return>", lambda _e: self.refresh())
        make_button(top, "Cerca", self.refresh).pack(side="left", padx=4)
        make_button(top, "Importa", lambda: DocumentImportDialog(self, on_saved=self.refresh), primary=True).pack(side="left", padx=4)
        make_button(top, "Apri", self.open_doc).pack(side="left", padx=4)
        make_button(top, "Elimina", self.delete_doc, danger=True).pack(side="left", padx=4)

        pane = ttk.PanedWindow(body, orient="horizontal")
        pane.pack(fill="both", expand=True)
        left = ttk.Frame(pane)
        right = ttk.Frame(pane)
        pane.add(left, weight=3)
        pane.add(right, weight=2)
        cols = ["client", "cat", "title", "file", "date"]
        self.tree, sb = treeview(left, cols, ["Cliente", "Categoria", "Titolo", "File", "Data"], [180, 130, 210, 240, 130], 18)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self.preview())
        self.preview_box = ScrolledText(right, wrap="word")
        self.preview_box.pack(fill="both", expand=True)
        self.refresh()

    def refresh(self):
        q = self.search.get().strip()
        rows = self.db.search_documents(q) if q else self.db.list_documents()
        for i in self.tree.get_children():
            self.tree.delete(i)
        for d in rows:
            self.tree.insert("", "end", iid=str(d["id"]), values=[d["client_name"] or "-", d["category"], d["title"], d["original_filename"], d["created_at"]])

    def selected_doc(self):
        did = selected_iid(self.tree)
        return self.db.get_document(did) if did else None

    def open_doc(self):
        d = self.selected_doc()
        if d:
            open_path(d["stored_path"])

    def delete_doc(self):
        d = self.selected_doc()
        if d and messagebox.askyesno("Conferma", "Eliminare il documento selezionato?"):
            self.db.delete_document(int(d["id"]))
            self.refresh()
            self.refresh_main()

    def preview(self):
        self.preview_box.configure(state="normal")
        self.preview_box.delete("1.0", "end")
        d = self.selected_doc()
        if d:
            self.preview_box.insert("end", d["text_preview"] or read_text_file(Path(d["stored_path"]), 20000) or "Anteprima non disponibile.")
        self.preview_box.configure(state="disabled")


class RequestDialog(BaseWindow):
    def __init__(self, master, client_id: int, on_saved: Callable | None = None):
        super().__init__(master, "Nuova richiesta", 720, 500)
        self.client_id = client_id
        self.on_saved = on_saved
        self.header(self, "Nuova richiesta", "Gestione pratica, documenti mancanti e semaforo operativo.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="Oggetto").pack(anchor="w")
        self.subject = ttk.Entry(body)
        self.subject.pack(fill="x")
        ttk.Label(body, text="Dettaglio").pack(anchor="w", pady=(8, 0))
        self.detail = ScrolledText(body, height=7, wrap="word")
        self.detail.pack(fill="both", expand=True)

        line = ttk.Frame(body)
        line.pack(fill="x", pady=8)
        ttk.Label(line, text="Stato").pack(side="left")
        self.status = ttk.Combobox(line, values=REQUEST_STATUS, state="readonly", width=14)
        self.status.set("inevasa")
        self.status.pack(side="left", padx=8)
        ttk.Label(line, text="Semaforo").pack(side="left", padx=(12, 0))
        self.traffic = ttk.Combobox(line, values=TRAFFIC_LIGHTS, state="readonly", width=10)
        self.traffic.set("rosso")
        self.traffic.pack(side="left", padx=8)
        ttk.Label(line, text="Scadenza").pack(side="left", padx=(12, 0))
        self.due = ttk.Entry(line, width=14)
        self.due.insert(0, today_iso())
        self.due.pack(side="left", padx=8)

        make_button(body, "Salva richiesta", self.save, primary=True).pack(side="right", pady=10)

    def save(self):
        if not self.subject.get().strip():
            messagebox.showwarning("Oggetto", "Inserisci oggetto richiesta.")
            return
        self.db.save_request(self.client_id, {
            "subject": self.subject.get(),
            "detail": self.detail.get("1.0", "end").strip(),
            "status": self.status.get(),
            "traffic_light": self.traffic.get(),
            "due_date": self.due.get(),
        })
        if self.on_saved:
            self.on_saved()
        self.refresh_main()
        self.destroy()


class CollaboratorsWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Collaboratori", 950, 620)
        self.header(self, "Collaboratori", "Gestione collaboratori collegabili alle pratiche.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        top = ttk.Frame(body)
        top.pack(fill="x", pady=(0, 8))
        make_button(top, "Nuovo collaboratore", self.new_collab, primary=True).pack(side="left", padx=4)
        make_button(top, "Elimina", self.delete, danger=True).pack(side="left", padx=4)

        cols = ["nome", "email", "tel", "note"]
        self.tree, sb = treeview(body, cols, ["Nome", "Email", "Telefono", "Note"], [240, 220, 150, 320], 18)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.refresh()

    def refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for c in self.db.list_collaborators():
            name = f"{c['nome'] or ''} {c['cognome'] or ''}".strip()
            self.tree.insert("", "end", iid=str(c["id"]), values=[name, c["email"], c["telefono"], c["note"]])

    def new_collab(self):
        d = SimpleFormDialog(self, "Nuovo collaboratore", [
            ("nome", "Nome"), ("cognome", "Cognome"), ("email", "Email"), ("telefono", "Telefono"), ("note", "Note")
        ])
        self.wait_window(d)
        if d.result:
            self.db.save_collaborator(d.result)
            self.refresh()
            self.refresh_main()

    def delete(self):
        cid = selected_iid(self.tree)
        if cid and messagebox.askyesno("Conferma", "Eliminare collaboratore?"):
            self.db.delete_collaborator(cid)
            self.refresh()
            self.refresh_main()


class SimpleFormDialog(BaseWindow):
    def __init__(self, master, title: str, fields: list[tuple[str, str]], values: dict[str, str] | None = None):
        super().__init__(master, title, 650, 480)
        self.result: dict[str, str] | None = None
        self.inputs: dict[str, tk.Widget] = {}
        body = ttk.Frame(self, padding=18)
        body.pack(fill="both", expand=True)
        for key, label in fields:
            ttk.Label(body, text=label).pack(anchor="w", pady=(8, 0))
            if key == "note":
                w = ScrolledText(body, height=4, wrap="word")
                w.pack(fill="both", expand=True)
                w.insert("1.0", (values or {}).get(key, ""))
            else:
                w = ttk.Entry(body)
                w.pack(fill="x")
                w.insert(0, (values or {}).get(key, ""))
            self.inputs[key] = w
        make_button(body, "Salva", self.save, primary=True).pack(side="right", pady=12)

    def save(self):
        res = {}
        for k, w in self.inputs.items():
            if isinstance(w, ScrolledText):
                res[k] = w.get("1.0", "end").strip()
            else:
                res[k] = w.get().strip()
        self.result = res
        self.destroy()


class ValuationWindow(BaseWindow):
    def __init__(self, master, preselected_client_id: int | None = None):
        super().__init__(master, "Valutazione bancaria", 900, 720)
        self.preselected_client_id = preselected_client_id
        self.last_result: dict[str, Any] | None = None
        self.header(self, "Valutazione bancaria", "Score interno semplificato: bilancio, CR, debito, marginalita e massimo finanziabile.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="Cliente").pack(anchor="w")
        self.client_combo = ttk.Combobox(body, state="readonly")
        self.client_combo.pack(fill="x")
        self.client_map = ClientCombo(self.db, self.client_combo)
        if preselected_client_id:
            for label, cid in self.client_map.map.items():
                if cid == preselected_client_id:
                    self.client_combo.set(label)
                    break

        form = ttk.Frame(body, style="Card.TFrame", padding=14)
        form.pack(fill="x", pady=10)
        fields = [
            ("amount_requested", "Importo richiesto"),
            ("revenues", "Ricavi"),
            ("ebitda", "EBITDA"),
            ("equity", "Patrimonio netto"),
            ("total_debt", "Debiti finanziari/totali"),
            ("overdue", "Scaduti/anomalie CR"),
        ]
        self.inputs: dict[str, ttk.Entry] = {}
        for idx, (key, label) in enumerate(fields):
            r, c = divmod(idx, 2)
            ttk.Label(form, text=label).grid(row=r * 2, column=c, sticky="w", padx=8, pady=(6, 0))
            ent = ttk.Entry(form)
            ent.grid(row=r * 2 + 1, column=c, sticky="ew", padx=8)
            self.inputs[key] = ent
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)

        btns = ttk.Frame(body)
        btns.pack(fill="x")
        make_button(btns, "Prova auto-lettura documenti", self.auto_fill_from_docs).pack(side="left", padx=4)
        make_button(btns, "Calcola", self.calculate, primary=True).pack(side="left", padx=4)
        make_button(btns, "Esporta PDF", self.export_pdf, primary=True).pack(side="right", padx=4)

        self.output = ScrolledText(body, height=15, wrap="word")
        self.output.pack(fill="both", expand=True, pady=10)

    def selected_client(self):
        cid = self.client_map.selected_id()
        return self.db.get_client(cid) if cid else None

    def auto_fill_from_docs(self):
        cid = self.client_map.selected_id()
        if not cid:
            return
        text = "\n".join([d["text_preview"] or "" for d in self.db.list_documents(cid)])[:200000]
        # Estrazione volutamente prudente: lascia modificabile.
        patterns = {
            "revenues": [r"ricavi[^0-9\-]{0,40}([0-9\.\,]{5,})", r"valore della produzione[^0-9\-]{0,40}([0-9\.\,]{5,})"],
            "ebitda": [r"ebitda[^0-9\-]{0,40}([\-0-9\.\,]{3,})", r"margine operativo lordo[^0-9\-]{0,40}([\-0-9\.\,]{3,})"],
            "equity": [r"patrimonio netto[^0-9\-]{0,40}([\-0-9\.\,]{3,})"],
            "total_debt": [r"debiti[^0-9\-]{0,40}([0-9\.\,]{4,})", r"esposizione totale[^0-9\-]{0,40}([0-9\.\,]{4,})"],
            "overdue": [r"scadut[io][^0-9\-]{0,40}([0-9\.\,]{1,})", r"sconfinament[io][^0-9\-]{0,40}([0-9\.\,]{1,})"],
        }
        found = 0
        for key, pats in patterns.items():
            for pat in pats:
                m = re.search(pat, text, re.IGNORECASE)
                if m:
                    self.inputs[key].delete(0, "end")
                    self.inputs[key].insert(0, m.group(1))
                    found += 1
                    break
        messagebox.showinfo("Auto-lettura", f"Campi compilati: {found}. Verifica sempre i valori.")

    def calculate(self):
        client = self.selected_client()
        if not client:
            messagebox.showwarning("Cliente", "Seleziona un cliente.")
            return
        vals = {k: parse_amount(v.get()) for k, v in self.inputs.items()}
        result = compute_credit_score(**vals)
        self.db.save_valuation(int(client["id"]), result)
        self.last_result = result
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")
        self.output.insert("end", f"Cliente: {client['denominazione']}\n")
        self.output.insert("end", f"Score: {result['score']}/100\n")
        self.output.insert("end", f"Rating: {result['rating']}\n")
        self.output.insert("end", f"Esito: {result['outcome']}\n")
        self.output.insert("end", f"Importo richiesto: {money(result['amount_requested'])}\n")
        self.output.insert("end", f"Massimo finanziabile stimato: {money(result['max_finance'])}\n")
        self.output.insert("end", f"EBITDA margin: {pct(result['ebitda_margin'])}\n")
        self.output.insert("end", f"Debito/EBITDA: {result['debt_ebitda']:.2f}\n\n".replace(".", ","))
        self.output.insert("end", "Suggerimenti:\n")
        for s in result["suggestions"]:
            self.output.insert("end", f"- {s}\n")
        self.output.configure(state="disabled")
        self.refresh_main()

    def export_pdf(self):
        client = self.selected_client()
        if not client:
            return
        result = self.last_result or self.db.latest_valuation(int(client["id"]))
        if not result:
            messagebox.showwarning("Valutazione", "Calcola prima una valutazione.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"Valutazione_{safe_filename(client['denominazione'])}.pdf")
        if not path:
            return
        try:
            export_valuation_pdf(client, result, Path(path))
            messagebox.showinfo("PDF creato", path)
            open_path(path)
        except Exception as exc:
            messagebox.showerror("Errore PDF", str(exc))


class MailAccountsWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Mail e allegati", 1100, 730)
        self.header(self, "Mail e allegati", "Configura piu caselle, salva i dati e scarica allegati senza ripetere la configurazione.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        top = ttk.Frame(body)
        top.pack(fill="x", pady=(0, 8))
        make_button(top, "Nuova casella", self.new_account, primary=True).pack(side="left", padx=4)
        make_button(top, "Modifica", self.edit_account).pack(side="left", padx=4)
        make_button(top, "Elimina", self.delete_account, danger=True).pack(side="left", padx=4)
        make_button(top, "Scarica allegati", self.download_selected, primary=True).pack(side="right", padx=4)

        cols = ["email", "host", "active", "senders", "last"]
        self.tree, sb = treeview(body, cols, ["Email", "IMAP", "Attiva", "Mittenti filtrati", "Ultimo UID"], [230, 200, 70, 380, 110], 15)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.log = ScrolledText(self, height=10, wrap="word")
        self.log.pack(fill="x", padx=14, pady=(0, 14))
        self.refresh()

    def refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for a in self.db.list_mail_accounts():
            try:
                senders = ", ".join(json.loads(a["allowed_senders"] or "[]")[:4])
            except Exception:
                senders = ""
            self.tree.insert("", "end", iid=str(a["id"]), values=[a["email"], a["imap_host"], "si" if a["active"] else "no", senders, a["last_uid"] or ""])

    def selected_account_id(self):
        aid = selected_iid(self.tree)
        if aid is None:
            messagebox.showwarning("Selezione", "Seleziona una casella.")
        return aid

    def new_account(self):
        MailAccountDialog(self, on_saved=self.refresh)

    def edit_account(self):
        aid = self.selected_account_id()
        if aid:
            MailAccountDialog(self, aid, on_saved=self.refresh)

    def delete_account(self):
        aid = self.selected_account_id()
        if aid and messagebox.askyesno("Conferma", "Eliminare la configurazione mail?"):
            self.db.delete_mail_account(aid)
            self.refresh()

    def log_write(self, text: str):
        self.log.configure(state="normal")
        self.log.insert("end", f"{datetime.now().strftime('%H:%M:%S')} - {text}\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def download_selected(self):
        aid = self.selected_account_id()
        if not aid:
            return
        account = self.db.one("SELECT * FROM mail_accounts WHERE id=?", (aid,))
        if not account:
            return
        self.log_write("Avvio scarico allegati...")
        threading.Thread(target=self._download_worker, args=(account,), daemon=True).start()

    def _download_worker(self, account: sqlite3.Row):
        try:
            count, skipped = download_attachments_from_account(self.db, account, self.log_write)
            self.log_write(f"Completato: {count} allegati archiviati, {skipped} ignorati/duplicati.")
            self.after(0, self.refresh)
            self.after(0, self.refresh_main)
        except Exception as exc:
            self.log_write(f"ERRORE: {exc}")
            self.log_write(traceback.format_exc())


class MailAccountDialog(BaseWindow):
    def __init__(self, master, account_id: int | None = None, on_saved: Callable | None = None):
        super().__init__(master, "Configura casella mail", 760, 680)
        self.account_id = account_id
        self.on_saved = on_saved
        self.header(self, "Configurazione casella", "Password salvata localmente nel database dell'app. Usa password app quando richiesto dal provider.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        self.entries: dict[str, ttk.Entry] = {}
        for key, label in [
            ("label", "Etichetta"),
            ("email", "Email"),
            ("imap_host", "Host IMAP"),
            ("imap_port", "Porta IMAP"),
            ("username", "Username"),
            ("password", "Password / app password"),
        ]:
            ttk.Label(body, text=label).pack(anchor="w", pady=(6, 0))
            ent = ttk.Entry(body, show="*" if key == "password" else "")
            ent.pack(fill="x")
            self.entries[key] = ent
        self.entries["imap_port"].insert(0, "993")

        self.use_ssl = tk.BooleanVar(value=True)
        self.active = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text="Usa SSL", variable=self.use_ssl).pack(anchor="w", pady=(8, 0))
        ttk.Checkbutton(body, text="Casella attiva", variable=self.active).pack(anchor="w")

        ttk.Label(body, text="Mittenti da scaricare - uno per riga").pack(anchor="w", pady=(8, 0))
        self.senders = ScrolledText(body, height=8, wrap="word")
        self.senders.pack(fill="both", expand=True)
        self.senders.insert("1.0", "\n".join(DEFAULT_SENDERS))

        make_button(body, "Auto host", self.auto_host).pack(side="left", pady=10)
        make_button(body, "Salva", self.save, primary=True).pack(side="right", pady=10)

        if account_id:
            self.load_account()

    def load_account(self):
        a = self.db.one("SELECT * FROM mail_accounts WHERE id=?", (self.account_id,))
        if not a:
            return
        for k in self.entries:
            self.entries[k].delete(0, "end")
            self.entries[k].insert(0, str(a[k] or ""))
        self.use_ssl.set(bool(a["use_ssl"]))
        self.active.set(bool(a["active"]))
        self.senders.delete("1.0", "end")
        try:
            s = json.loads(a["allowed_senders"] or "[]")
        except Exception:
            s = DEFAULT_SENDERS
        self.senders.insert("1.0", "\n".join(s))

    def auto_host(self):
        email_addr = self.entries["email"].get().strip()
        host = guess_imap_host(email_addr)
        self.entries["imap_host"].delete(0, "end")
        self.entries["imap_host"].insert(0, host)
        if not self.entries["username"].get().strip():
            self.entries["username"].insert(0, email_addr)

    def save(self):
        data = {k: e.get().strip() for k, e in self.entries.items()}
        if not data["email"] or not data["imap_host"] or not data["username"]:
            messagebox.showwarning("Dati mancanti", "Inserisci email, host IMAP e username.")
            return
        senders = [x.strip().lower() for x in self.senders.get("1.0", "end").splitlines() if x.strip()]
        data["allowed_senders"] = senders
        data["use_ssl"] = self.use_ssl.get()
        data["active"] = self.active.get()
        self.db.save_mail_account(data, self.account_id)
        if self.on_saved:
            self.on_saved()
        self.destroy()


def download_attachments_from_account(db: Database, account: sqlite3.Row, log: Callable[[str], None]) -> tuple[int, int]:
    allowed = []
    try:
        allowed = [x.lower().strip() for x in json.loads(account["allowed_senders"] or "[]") if x.strip()]
    except Exception:
        allowed = DEFAULT_SENDERS

    host = account["imap_host"]
    port = int(account["imap_port"] or 993)
    username = account["username"]
    password = account["password"]
    use_ssl = bool(account["use_ssl"])

    if use_ssl:
        imap = imaplib.IMAP4_SSL(host, port, ssl_context=ssl.create_default_context())
    else:
        imap = imaplib.IMAP4(host, port)
    try:
        imap.login(username, password)
        imap.select("INBOX")
        typ, data = imap.uid("search", None, "ALL")
        if typ != "OK":
            raise RuntimeError("Ricerca IMAP non riuscita.")
        uids = data[0].split()[-300:]
        count = 0
        skipped = 0
        max_uid = account["last_uid"] or ""
        for uid_b in uids:
            uid = uid_b.decode("ascii", errors="ignore")
            if max_uid and uid.isdigit() and max_uid.isdigit() and int(uid) <= int(max_uid):
                continue
            typ, msg_data = imap.uid("fetch", uid_b, "(RFC822)")
            if typ != "OK" or not msg_data:
                skipped += 1
                continue
            raw = None
            for part in msg_data:
                if isinstance(part, tuple):
                    raw = part[1]
                    break
            if not raw:
                skipped += 1
                continue
            msg = email.message_from_bytes(raw)
            sender_name, sender_email = parseaddr(decode_mime_words(msg.get("From")))
            sender_email = sender_email.lower()
            subject = decode_mime_words(msg.get("Subject"))
            if allowed and sender_email not in allowed:
                skipped += 1
                continue

            body_text = ""
            attachments: list[tuple[str, bytes]] = []
            for part in msg.walk():
                disp = str(part.get("Content-Disposition") or "").lower()
                filename = decode_mime_words(part.get_filename())
                content_type = part.get_content_type()
                if filename or "attachment" in disp:
                    payload = part.get_payload(decode=True)
                    if payload:
                        attachments.append((filename or "allegato", payload))
                elif content_type == "text/plain" and not body_text:
                    payload = part.get_payload(decode=True)
                    if payload:
                        try:
                            body_text = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
                        except Exception:
                            body_text = payload.decode("utf-8", errors="replace")

            if not attachments:
                skipped += 1
                continue

            client = match_or_create_client_from_mail(db, sender_name, sender_email, subject, body_text)
            for filename, payload in attachments:
                tmp_dir = ensure_dir(app_base_dir() / "_tmp_mail")
                tmp = tmp_dir / safe_filename(filename, "allegato")
                tmp.write_bytes(payload)
                text = read_text_file(tmp, max_chars=4000)
                category = infer_category(filename, text)
                ok, msg_text, _ = db.add_document(
                    int(client["id"]) if client else None,
                    tmp,
                    category=category,
                    title=Path(filename).stem,
                    source=f"mail:{account['email']}:{sender_email}",
                    notes=f"Oggetto: {subject}",
                    folder_label=f"DA_ABBINARE_{sender_email}",
                )
                if ok:
                    count += 1
                    log(f"Archiviato: {filename} -> {client['denominazione'] if client else 'TEMP'}")
                else:
                    skipped += 1
                    log(f"Ignorato: {filename} ({msg_text})")
                try:
                    tmp.unlink(missing_ok=True)
                except Exception:
                    pass
            db.update_last_uid(int(account["id"]), uid)
        return count, skipped
    finally:
        try:
            imap.logout()
        except Exception:
            pass


def match_or_create_client_from_mail(db: Database, sender_name: str, sender_email: str, subject: str, body: str) -> sqlite3.Row | None:
    blob = normalized(f"{sender_name} {sender_email} {subject} {body[:1000]}")
    for c in db.list_clients():
        name = normalized(c["denominazione"])
        vat = normalized(c["partita_iva"])
        if name and name in blob:
            return c
        if vat and vat in blob:
            return c

    # Se il testo contiene dati aziendali, crea/aggiorna cliente.
    data = extract_company_data_from_text(f"{subject}\n{body}")
    if data.get("denominazione") or data.get("partita_iva"):
        existing = db.find_client_by_name_or_vat(data.get("denominazione", ""), data.get("partita_iva", ""), data.get("codice_fiscale", ""))
        if existing:
            return existing
        cid = db.save_client(data)
        return db.get_client(cid)

    # Fallback controllato: crea contenitore "DA ABBINARE" per mittente.
    label = sender_name or sender_email.split("@")[0] or "Mittente sconosciuto"
    den = f"DA ABBINARE - {label}"
    existing = db.find_client_by_name_or_vat(den)
    if existing:
        return existing
    cid = db.save_client({
        "denominazione": den,
        "email": sender_email,
        "note": f"Creato automaticamente da scarico mail. Oggetto iniziale: {subject}",
    })
    return db.get_client(cid)


class SettingsWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Impostazioni", 760, 420)
        self.header(self, "Impostazioni", "Archivio locale, backup e cartelle.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Cartella archivio clienti").pack(anchor="w")
        line = ttk.Frame(body)
        line.pack(fill="x")
        self.archive = ttk.Entry(line)
        self.archive.pack(side="left", fill="x", expand=True)
        self.archive.insert(0, str(self.db.archive_dir))
        make_button(line, "Scegli", self.choose_archive).pack(side="right", padx=4)
        btns = ttk.Frame(body)
        btns.pack(fill="x", pady=18)
        make_button(btns, "Salva impostazioni", self.save, primary=True).pack(side="left", padx=4)
        make_button(btns, "Apri archivio", lambda: open_path(self.db.archive_dir)).pack(side="left", padx=4)
        make_button(btns, "Backup database", self.backup_db).pack(side="left", padx=4)

        info = ScrolledText(body, height=8, wrap="word")
        info.pack(fill="both", expand=True)
        info.insert("end", f"Database: {self.db.db_path}\nArchivio: {self.db.archive_dir}\n\nNota: la configurazione mail e' salvata localmente. Per massima sicurezza usa password app del provider.")
        info.configure(state="disabled")

    def choose_archive(self):
        p = filedialog.askdirectory(initialdir=str(self.db.archive_dir))
        if p:
            self.archive.delete(0, "end")
            self.archive.insert(0, p)

    def save(self):
        p = Path(self.archive.get().strip())
        ensure_dir(p)
        self.db.set_setting("archive_dir", str(p))
        messagebox.showinfo("Salvato", "Impostazioni salvate.")
        self.refresh_main()

    def backup_db(self):
        dest = filedialog.asksaveasfilename(defaultextension=".sqlite", initialfile=f"backup_financeplus_{datetime.now().strftime('%Y%m%d_%H%M')}.sqlite")
        if not dest:
            return
        shutil.copy2(str(self.db.db_path), dest)
        messagebox.showinfo("Backup", dest)


class ReportHubWindow(BaseWindow):
    def __init__(self, master):
        super().__init__(master, "Report PDF", 780, 450)
        self.header(self, "Report PDF", "Genera scheda cliente o dossier banca completo.")
        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Cliente").pack(anchor="w")
        self.combo = ttk.Combobox(body, state="readonly")
        self.combo.pack(fill="x")
        self.client_map = ClientCombo(self.db, self.combo)
        btns = ttk.Frame(body)
        btns.pack(fill="x", pady=18)
        make_button(btns, "Scheda cliente PDF", lambda: self.export(False), primary=True).pack(side="left", padx=4)
        make_button(btns, "Dossier banca PDF", lambda: self.export(True), primary=True).pack(side="left", padx=4)

    def export(self, complete: bool):
        cid = self.client_map.selected_id()
        if not cid:
            return
        c = self.db.get_client(cid)
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"{'Dossier' if complete else 'Scheda'}_{safe_filename(c['denominazione'])}.pdf")
        if not path:
            return
        try:
            export_client_pdf(self.db, cid, Path(path), complete=complete)
            messagebox.showinfo("PDF creato", path)
            open_path(path)
        except Exception as exc:
            messagebox.showerror("Errore PDF", str(exc))


# ---------------------------------------------------------------------
# Main Application
# ---------------------------------------------------------------------

class MainApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION}")
        self.geometry("1280x780")
        self.minsize(1050, 680)
        self.configure(bg=BG)
        self.db = Database(app_base_dir() / "financeplus_360_lite.sqlite")
        self.setup_style()
        self.build_ui()
        self.refresh_dashboard()

    def setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD, relief="flat")
        style.configure("TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 10))
        style.configure("TButton", font=("Segoe UI", 10), padding=8)
        style.configure("Primary.TButton", background=BLUE_2, foreground="white", font=("Segoe UI", 10, "bold"), padding=8)
        style.map("Primary.TButton", background=[("active", BLUE_3)])
        style.configure("Danger.TButton", background=DANGER, foreground="white", font=("Segoe UI", 10, "bold"), padding=8)
        style.map("Danger.TButton", background=[("active", "#8E1C13")])
        style.configure("Treeview", rowheight=28, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def build_ui(self):
        self.sidebar = tk.Frame(self, bg=BLUE, width=245)
        self.sidebar.pack(side="left", fill="y")
        self.main = ScrollableFrame(self)
        self.main.pack(side="right", fill="both", expand=True)

        logo = tk.Frame(self.sidebar, bg=BLUE)
        logo.pack(fill="x", padx=16, pady=18)
        tk.Label(logo, text="FinancePlus", bg=BLUE, fg="white", font=("Segoe UI", 20, "bold")).pack(anchor="w")
        tk.Label(logo, text="360 LITE PRO", bg=BLUE, fg=COPPER, font=("Segoe UI", 11, "bold")).pack(anchor="w")
        tk.Label(logo, text="clienti | documenti | banca", bg=BLUE, fg="#DCE7F3", font=("Segoe UI", 8)).pack(anchor="w", pady=(4, 0))

        buttons = [
            ("Dashboard", self.refresh_dashboard),
            ("Nuovo Cliente", lambda: ClientFormWindow(self, on_saved=self.refresh_dashboard)),
            ("Elenco Clienti", lambda: ClientListWindow(self)),
            ("Documenti", lambda: DocumentHubWindow(self)),
            ("Mail e Allegati", lambda: MailAccountsWindow(self)),
            ("Valutazione", lambda: ValuationWindow(self)),
            ("Report PDF", lambda: ReportHubWindow(self)),
            ("Collaboratori", lambda: CollaboratorsWindow(self)),
            ("Impostazioni", lambda: SettingsWindow(self)),
        ]
        for text, cmd in buttons:
            self.sidebar_button(text, cmd)

        tk.Label(self.sidebar, text=f"{APP_VERSION}\nArchivio locale", bg=BLUE, fg="#AFC2D7", font=("Segoe UI", 8), justify="left").pack(side="bottom", anchor="w", padx=18, pady=16)

    def sidebar_button(self, text: str, command: Callable):
        b = tk.Button(
            self.sidebar,
            text=text,
            command=command,
            anchor="w",
            relief="flat",
            bd=0,
            bg=BLUE,
            fg="white",
            activebackground=BLUE_2,
            activeforeground="white",
            font=("Segoe UI", 10, "bold"),
            padx=18,
            pady=10,
        )
        b.pack(fill="x", padx=8, pady=2)

    def clear_main(self):
        for child in self.main.body.winfo_children():
            child.destroy()

    def refresh_dashboard(self):
        self.clear_main()
        root = self.main.body
        header = ttk.Frame(root, style="Card.TFrame", padding=20)
        header.pack(fill="x", padx=18, pady=(18, 10))
        tk.Label(header, text=APP_NAME, bg=CARD, fg=BLUE, font=("Segoe UI", 24, "bold")).pack(anchor="w")
        tk.Label(header, text="Versione ridotta: meno peso, meno doppioni, piu operativita sui moduli centrali.", bg=CARD, fg=MUTED, font=("Segoe UI", 11)).pack(anchor="w", pady=(5, 0))

        stats = ttk.Frame(root)
        stats.pack(fill="x", padx=12, pady=6)
        data = [
            ("Clienti", len(self.db.list_clients()), BLUE_2),
            ("Documenti", len(self.db.list_documents()), COPPER),
            ("Richieste aperte", len([r for r in self.db.list_requests() if r["status"] != "evasa"]), WARNING),
            ("Caselle mail", len(self.db.list_mail_accounts()), SUCCESS),
        ]
        for i, (title, value, color) in enumerate(data):
            card = ttk.Frame(stats, style="Card.TFrame", padding=16)
            card.grid(row=0, column=i, sticky="ew", padx=6, pady=6)
            stats.columnconfigure(i, weight=1)
            tk.Label(card, text=title, bg=CARD, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w")
            tk.Label(card, text=str(value), bg=CARD, fg=color, font=("Segoe UI", 22, "bold")).pack(anchor="w", pady=(4, 0))

        actions = ttk.Frame(root)
        actions.pack(fill="both", expand=True, padx=12, pady=8)
        cards = [
            ("Nuovo Cliente", "Anagrafica, import dati da visura/report PDF.", lambda: ClientFormWindow(self, on_saved=self.refresh_dashboard), BLUE_2),
            ("Clienti 360", "Scheda cliente, documenti, richieste e report.", lambda: ClientListWindow(self), BLUE_3),
            ("Documenti", "Archivio, anteprima, ricerca e anti-duplicati.", lambda: DocumentHubWindow(self), COPPER),
            ("Mail", "Piu caselle salvate e scarico allegati filtrato.", lambda: MailAccountsWindow(self), SUCCESS),
            ("Valutazione", "Score, rating, massimo finanziabile e PDF.", lambda: ValuationWindow(self), WARNING),
            ("Report PDF", "Scheda cliente e dossier banca.", lambda: ReportHubWindow(self), BLUE),
            ("Collaboratori", "Elenco collaboratori e gestione base.", lambda: CollaboratorsWindow(self), "#6B46C1"),
            ("Impostazioni", "Archivio locale e backup database.", lambda: SettingsWindow(self), MUTED),
        ]
        for idx, (title, subtitle, cmd, color) in enumerate(cards):
            self.action_card(actions, title, subtitle, cmd, idx // 2, idx % 2, color)

        footer = ttk.Frame(root, style="Card.TFrame", padding=14)
        footer.pack(fill="x", padx=18, pady=(8, 18))
        tk.Label(
            footer,
            text=f"Archivio: {self.db.archive_dir}   |   Database: {self.db.db_path}",
            bg=CARD,
            fg=MUTED,
            font=("Segoe UI", 8),
        ).pack(anchor="w")

    def action_card(self, parent, title: str, subtitle: str, command: Callable, row: int, col: int, color: str):
        card = tk.Frame(parent, bg=CARD, bd=0, highlightthickness=1, highlightbackground=BORDER)
        card.grid(row=row, column=col, sticky="nsew", padx=8, pady=8)
        parent.columnconfigure(col, weight=1)
        tk.Label(card, text=title, bg=CARD, fg=color, font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=18, pady=(18, 4))
        tk.Label(card, text=subtitle, bg=CARD, fg=MUTED, font=("Segoe UI", 10), wraplength=420, justify="left").pack(anchor="w", padx=18, pady=(0, 14))
        ttk.Button(card, text="Apri", command=command, style="Primary.TButton").pack(anchor="w", padx=18, pady=(0, 18))

    def on_close(self):
        self.db.close()
        self.destroy()


def main():
    app = MainApp()
    app.protocol("WM_DELETE_WINDOW", app.on_close)
    app.mainloop()


if __name__ == "__main__":
    main()
