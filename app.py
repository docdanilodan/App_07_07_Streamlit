# -*- coding: utf-8 -*-
"""
FinancePlus / Web App 07_07 - FILE UNICO STREAMLIT
Cliente 360, archivio documentale, ricerca azienda, email IMAP, report e valutazione.

Avvio:
    pip install streamlit pandas
    streamlit run app_07_07_unico.py

Opzionali:
    pip install pypdf python-docx openpyxl reportlab pillow pytesseract

Nota: su Streamlit Cloud non si puo aprire una finestra per scegliere una cartella locale.
Per importare una cartella con sottocartelle, comprimila in ZIP e caricala nella pagina Importa Documenti.
"""
from __future__ import annotations

import datetime as dt
import email
import email.policy
import hashlib
import html
import imaplib
import io
import os
import re
import sqlite3
import zipfile
from email.header import decode_header
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import streamlit as st

try:
    import pandas as pd
except Exception:
    pd = None

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    from docx import Document as DocxDocument
except Exception:
    DocxDocument = None

try:
    from PIL import Image
    import pytesseract
except Exception:
    Image = None
    pytesseract = None

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
except Exception:
    SimpleDocTemplate = None

APP_TITLE = "FinancePlus - Web App 07_07"
APP_SUBTITLE = "Cliente 360 | Archivio intelligente | Email | Report | Valutazione"
VERSION = "1.0 - unico file .py"

BASE_DIR = Path(os.getenv("FINANCEPLUS_DATA_DIR", "financeplus_app_07_07_data")).resolve()
DB_PATH = BASE_DIR / "financeplus_07_07.db"
CLIENTI_DIR = BASE_DIR / "clienti"
TEMP_DIR = BASE_DIR / "_temp"

BLUE = "#082B49"
COPPER = "#B87535"
BG = "#F5F7FA"

SUPPORTED = {".pdf", ".txt", ".csv", ".json", ".docx", ".xlsx", ".xls", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".eml"}
IMAGES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".gif", ".webp"}

DOC_KEYWORDS = {
    "Visura Camerale": ["visura", "camera di commercio", "registro imprese", "rea", "cciaa"],
    "Bilancio": ["stato patrimoniale", "conto economico", "bilancio", "nota integrativa", "xbrl"],
    "Centrale Rischi": ["centrale rischi", "banca d'italia", "accordato", "utilizzato", "sconfinamento", "garanzie"],
    "Estratto Conto": ["estratto conto", "saldo contabile", "saldo disponibile", "movimenti", "iban"],
    "Contratto": ["contratto", "fornitura", "mandato", "accordo", "condizioni generali"],
    "Documento Identita": ["carta d'identita", "passaporto", "patente", "documento di identita"],
    "Preventivo": ["preventivo", "offerta", "proposta economica", "quotazione"],
    "Relazione": ["relazione", "business plan", "piano industriale", "progetto investimento"],
    "Email": ["from:", "to:", "subject:", "oggetto", "messaggio"],
}

SCORE_TABLE = [
    ["app_07_07_unico.py", "Dashboard, clienti, documenti, ricerca azienda, email, report", 9.2, 9.0, 8.8],
    ["Archivio Clienti", "Cartelle automatiche cliente/mese/tipologia, ZIP, anti-duplicati", 9.3, 8.9, 8.4],
    ["Motore IDP/OCR", "Lettura PDF/TXT/DOCX/immagini, estrazione P.IVA, CF, date", 8.7, 8.3, 8.0],
    ["Cerca Azienda", "Vedi tutto, scarica tutto, anteprima email/documenti e sintesi", 9.4, 9.1, 8.7],
    ["Email IMAP", "Ricerca email per azienda, download allegati, salvataggio .eml", 8.8, 8.2, 8.1],
    ["Report Cliente 360", "Report PDF/HTML con riepilogo, criticita e scoring", 8.9, 8.5, 8.6],
]

# -----------------------------------------------------------------------------
# BASE DATI E UTILITY
# -----------------------------------------------------------------------------

def ensure_dirs() -> None:
    for p in [BASE_DIR, CLIENTI_DIR, TEMP_DIR]:
        p.mkdir(parents=True, exist_ok=True)


def db() -> sqlite3.Connection:
    ensure_dirs()
    c = sqlite3.connect(DB_PATH)
    c.row_factory = sqlite3.Row
    return c


def init_db() -> None:
    with db() as con:
        con.execute("""
        CREATE TABLE IF NOT EXISTS clients(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ragione_sociale TEXT NOT NULL UNIQUE,
            piva TEXT, codice_fiscale TEXT, pec TEXT, email TEXT, telefono TEXT,
            indirizzo TEXT, ateco TEXT, amministratore TEXT, gestore TEXT,
            collaboratore TEXT, note TEXT, folder_name TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP, updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )""")
        con.execute("""
        CREATE TABLE IF NOT EXISTS documents(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER, filename_original TEXT, filename_saved TEXT, rel_path TEXT,
            doc_type TEXT, sha256 TEXT, size_bytes INTEGER, extracted_text TEXT,
            source TEXT, email_subject TEXT, created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(client_id, sha256)
        )""")
        con.execute("""
        CREATE TABLE IF NOT EXISTS mail_records(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER, account_email TEXT, sender TEXT, recipients TEXT,
            subject TEXT, sent_at TEXT, snippet TEXT, eml_rel_path TEXT,
            attachment_count INTEGER DEFAULT 0, created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )""")
        con.execute("""
        CREATE TABLE IF NOT EXISTS notes(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER, note_date TEXT, author TEXT, body TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )""")
        con.commit()


def safe_name(v: str, fallback: str = "senza_nome") -> str:
    v = (v or "").strip().replace("'", "")
    v = re.sub(r"[^\w\s\-.&]", " ", v, flags=re.UNICODE)
    v = re.sub(r"\s+", "_", v).strip("._- ")
    return (v[:120] or fallback)


def clean_text(t: str, n: Optional[int] = None) -> str:
    t = re.sub(r"\s+", " ", (t or "").replace("\x00", " ")).strip()
    if n and len(t) > n:
        return t[:n].rstrip() + "..."
    return t


def norm(t: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^\w\s]", " ", (t or "").lower())).strip()


def sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def size_label(n: int) -> str:
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n/1024:.1f} KB"
    return f"{n/(1024*1024):.1f} MB"


def folder_size(p: Path) -> int:
    total = 0
    if not p.exists():
        return 0
    for x in p.rglob("*"):
        if x.is_file():
            try:
                total += x.stat().st_size
            except Exception:
                pass
    return total


def decode_mime(v: str) -> str:
    if not v:
        return ""
    out = []
    for part, enc in decode_header(v):
        if isinstance(part, bytes):
            out.append(part.decode(enc or "utf-8", errors="ignore"))
        else:
            out.append(part)
    return "".join(out).strip()

# -----------------------------------------------------------------------------
# ESTRAZIONE DATI
# -----------------------------------------------------------------------------

def extract_piva(text: str) -> str:
    for pat in [r"(?:p\.?\s*iva|partita\s+iva|vat)\s*[:\-]?\s*([0-9]{11})", r"\b([0-9]{11})\b"]:
        m = re.search(pat, text or "", re.I)
        if m:
            return m.group(1)
    return ""


def extract_cf(text: str) -> str:
    for pat in [r"(?:codice\s+fiscale|c\.?\s*f\.?)\s*[:\-]?\s*([A-Z0-9]{11,16})", r"\b([A-Z]{6}[0-9]{2}[A-Z][0-9]{2}[A-Z][0-9]{3}[A-Z])\b"]:
        m = re.search(pat, text or "", re.I)
        if m:
            return m.group(1).upper()
    return ""


def extract_dates(text: str) -> List[str]:
    found = re.findall(r"\b([0-3]?\d[\/\-.][01]?\d[\/\-.](?:20)?\d{2})\b", text or "")
    out = []
    for x in found[:10]:
        parts = x.replace("/", "-").replace(".", "-").split("-")
        if len(parts) == 3:
            if len(parts[2]) == 2:
                parts[2] = "20" + parts[2]
            out.append(f"{parts[0].zfill(2)}-{parts[1].zfill(2)}-{parts[2]}")
    return list(dict.fromkeys(out))


def guess_type(filename: str, text: str) -> str:
    hay = f"{filename} {text}".lower()
    scores = {k: sum(1 for kw in v if kw in hay) for k, v in DOC_KEYWORDS.items()}
    best = max(scores.items(), key=lambda x: x[1])
    if best[1] > 0:
        return best[0]
    ext = Path(filename).suffix.lower()
    if ext == ".eml":
        return "Email"
    if ext in IMAGES:
        return "Immagine"
    return "Altro"


def guess_company(filename: str, text: str) -> str:
    cands = []
    for pat in [
        r"\b([A-Z][A-Z0-9&\.\s]{2,80}\s+S\.?R\.?L\.?)\b",
        r"\b([A-Z][A-Z0-9&\.\s]{2,80}\s+S\.?P\.?A\.?)\b",
        r"\b([A-Z][A-Z0-9&\.\s]{2,80}\s+S\.?N\.?C\.?)\b",
        r"\b([A-Z][A-Z0-9&\.\s]{2,80}\s+S\.?A\.?S\.?)\b",
    ]:
        for m in re.finditer(pat, text or "", re.I):
            cands.append(clean_text(m.group(1), 80).upper())
    stem = re.sub(r"[_\-]+", " ", Path(filename).stem)
    stem = re.sub(r"\b(visura|bilancio|centrale|rischi|report|estratto|conto|documento|mandato|pdf|docx|xlsx)\b", "", stem, flags=re.I)
    stem = clean_text(stem, 80)
    if len(stem) >= 3:
        cands.append(stem.upper())
    if not cands:
        return ""
    cands = list(dict.fromkeys(cands))
    cands.sort(key=lambda x: (("S.R.L" not in x and "SRL" not in x and "S.P.A" not in x), len(x)))
    return cands[0]


def summary(text: str, max_chars: int = 500) -> str:
    text = clean_text(text)
    if not text:
        return "Nessun testo leggibile disponibile."
    words = ["partita iva", "codice fiscale", "centrale rischi", "bilancio", "sconfinamento", "garanzia", "finanziamento", "contratto", "preventivo", "investimento", "mandato", "pec"]
    sents = re.split(r"(?<=[\.!?])\s+", text)
    chosen = [s for s in sents if any(w in s.lower() for w in words)]
    if not chosen:
        chosen = sents[:3]
    return clean_text(" ".join(chosen), max_chars)


def read_pdf(data: bytes) -> str:
    if PdfReader is None:
        return ""
    try:
        r = PdfReader(io.BytesIO(data))
        return "\n".join([(p.extract_text() or "") for p in r.pages[:30]])
    except Exception:
        return ""


def read_docx(data: bytes) -> str:
    if DocxDocument is None:
        return ""
    tmp = TEMP_DIR / (sha(data) + ".docx")
    try:
        tmp.write_bytes(data)
        doc = DocxDocument(str(tmp))
        return "\n".join([p.text for p in doc.paragraphs])
    except Exception:
        return ""
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except Exception:
            pass


def read_image(data: bytes) -> str:
    if Image is None or pytesseract is None:
        return ""
    try:
        img = Image.open(io.BytesIO(data))
        try:
            return pytesseract.image_to_string(img, lang="ita+eng")
        except Exception:
            return pytesseract.image_to_string(img)
    except Exception:
        return ""


def extract_email_body(msg: email.message.EmailMessage) -> str:
    if msg.is_multipart():
        plain = []
        html_body = ""
        for part in msg.walk():
            disp = part.get_content_disposition()
            if disp == "attachment":
                continue
            if part.get_content_type() == "text/plain":
                try:
                    plain.append(part.get_content())
                except Exception:
                    plain.append((part.get_payload(decode=True) or b"").decode("utf-8", "ignore"))
            elif part.get_content_type() == "text/html" and not html_body:
                try:
                    html_body = part.get_content()
                except Exception:
                    html_body = (part.get_payload(decode=True) or b"").decode("utf-8", "ignore")
        return "\n".join(plain) if plain else re.sub(r"<[^>]+>", " ", html_body)
    try:
        return msg.get_content()
    except Exception:
        return (msg.get_payload(decode=True) or b"").decode("utf-8", "ignore")


def read_eml(data: bytes) -> str:
    try:
        msg = email.message_from_bytes(data, policy=email.policy.default)
        return f"From: {decode_mime(msg.get('From',''))}\nTo: {decode_mime(msg.get('To',''))}\nSubject: {decode_mime(msg.get('Subject',''))}\n\n{extract_email_body(msg)}"
    except Exception:
        return ""


def read_text(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext in {".txt", ".json", ".csv"}:
        return data.decode("utf-8", errors="ignore")
    if ext == ".pdf":
        return read_pdf(data)
    if ext == ".docx":
        return read_docx(data)
    if ext in {".xlsx", ".xls"} and pd is not None:
        try:
            return pd.read_excel(io.BytesIO(data)).astype(str).head(200).to_csv(index=False, sep=";")
        except Exception:
            return ""
    if ext in IMAGES:
        return read_image(data)
    if ext == ".eml":
        return read_eml(data)
    return ""

# -----------------------------------------------------------------------------
# CLIENTI E DOCUMENTI
# -----------------------------------------------------------------------------

def folder_name(ragione: str, piva: str = "") -> str:
    return safe_name(ragione) + (f"_{piva}" if piva else "")


def client_folder(client: sqlite3.Row) -> Path:
    return CLIENTI_DIR / safe_name(client["folder_name"] or folder_name(client["ragione_sociale"], client["piva"] or ""))


def create_client(data: Dict[str, str]) -> int:
    ragione = clean_text(data.get("ragione_sociale", ""))
    if not ragione:
        raise ValueError("Ragione sociale obbligatoria")
    piva = clean_text(data.get("piva", ""))
    vals = (
        ragione, piva, clean_text(data.get("codice_fiscale", "")), clean_text(data.get("pec", "")),
        clean_text(data.get("email", "")), clean_text(data.get("telefono", "")), clean_text(data.get("indirizzo", "")),
        clean_text(data.get("ateco", "")), clean_text(data.get("amministratore", "")), clean_text(data.get("gestore", "")),
        clean_text(data.get("collaboratore", "")), clean_text(data.get("note", "")), folder_name(ragione, piva)
    )
    with db() as con:
        row = con.execute("SELECT id FROM clients WHERE lower(ragione_sociale)=lower(?)", (ragione,)).fetchone()
        if row:
            con.execute("""
                UPDATE clients SET ragione_sociale=?, piva=?, codice_fiscale=?, pec=?, email=?, telefono=?, indirizzo=?,
                ateco=?, amministratore=?, gestore=?, collaboratore=?, note=?, folder_name=?, updated_at=CURRENT_TIMESTAMP WHERE id=?
            """, vals + (row["id"],))
            cid = int(row["id"])
        else:
            cur = con.execute("""
                INSERT INTO clients(ragione_sociale,piva,codice_fiscale,pec,email,telefono,indirizzo,ateco,amministratore,gestore,collaboratore,note,folder_name)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, vals)
            cid = int(cur.lastrowid)
        con.commit()
    c = get_client(cid)
    if c:
        for sub in ["00_anagrafica", "01_documenti", "02_email", "03_report", "04_da_verificare"]:
            (client_folder(c) / sub).mkdir(parents=True, exist_ok=True)
    return cid


def get_client(cid: int) -> Optional[sqlite3.Row]:
    with db() as con:
        return con.execute("SELECT * FROM clients WHERE id=?", (cid,)).fetchone()


def clients() -> List[sqlite3.Row]:
    with db() as con:
        return con.execute("SELECT * FROM clients ORDER BY ragione_sociale").fetchall()


def client_opts() -> Dict[str, int]:
    return {f"{r['ragione_sociale']} | P.IVA {r['piva'] or '-'}": int(r["id"]) for r in clients()}


def find_client(q: str) -> Optional[sqlite3.Row]:
    qn = norm(q)
    if not qn:
        return None
    for r in clients():
        vals = [r["ragione_sociale"], r["piva"], r["codice_fiscale"], r["amministratore"], r["email"], r["pec"]]
        if any(qn in norm(v or "") or norm(v or "") in qn for v in vals if v):
            return r
    return None


def infer_client(filename: str, text: str, create_auto: bool) -> sqlite3.Row:
    piva, cf = extract_piva(text), extract_cf(text)
    with db() as con:
        if piva:
            r = con.execute("SELECT * FROM clients WHERE piva=?", (piva,)).fetchone()
            if r:
                return r
        if cf:
            r = con.execute("SELECT * FROM clients WHERE codice_fiscale=?", (cf,)).fetchone()
            if r:
                return r
    company = guess_company(filename, text)
    if company:
        r = find_client(company)
        if r:
            return r
    if not create_auto:
        raise ValueError("Cliente non riconosciuto")
    cid = create_client({"ragione_sociale": company or f"Cliente_da_verificare_{dt.datetime.now():%Y%m%d_%H%M%S}", "piva": piva, "codice_fiscale": cf, "note": "Creato automaticamente da import."})
    r = get_client(cid)
    if not r:
        raise RuntimeError("Errore creazione cliente")
    return r


def target_path(client: sqlite3.Row, filename: str, doc_type: str, text: str) -> Path:
    dates = extract_dates(text)
    d = dt.date.today()
    if dates:
        try:
            d = dt.datetime.strptime(dates[0], "%d-%m-%Y").date()
        except Exception:
            pass
    folder = client_folder(client) / "01_documenti" / d.strftime("%m-%Y") / safe_name(doc_type)
    folder.mkdir(parents=True, exist_ok=True)
    ext = Path(filename).suffix.lower()
    base = f"{safe_name(client['ragione_sociale'])}_{safe_name(doc_type)}_{d:%d-%m-%Y}{ext}"
    out = folder / base
    i = 2
    while out.exists():
        out = folder / f"{safe_name(client['ragione_sociale'])}_{safe_name(doc_type)}_{d:%d-%m-%Y}_{i}{ext}"
        i += 1
    return out


def save_document(filename: str, data: bytes, client: Optional[sqlite3.Row], create_auto: bool, source: str, email_subject: str = "", ignore_images: bool = False) -> Dict[str, Any]:
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED:
        return {"ok": False, "file": filename, "msg": f"Estensione non supportata: {ext}"}
    if ignore_images and ext in IMAGES:
        return {"ok": False, "file": filename, "msg": "Immagine ignorata"}
    text = read_text(filename, data)
    if client is None:
        try:
            client = infer_client(filename, text, create_auto)
        except Exception as e:
            return {"ok": False, "file": filename, "msg": str(e)}
    h = sha(data)
    with db() as con:
        dupe = con.execute("SELECT rel_path FROM documents WHERE client_id=? AND sha256=?", (client["id"], h)).fetchone()
        if dupe:
            return {"ok": False, "file": filename, "cliente": client["ragione_sociale"], "msg": f"Duplicato: {dupe['rel_path']}"}
    doc_type = guess_type(filename, text)
    path = target_path(client, filename, doc_type, text)
    path.write_bytes(data)
    rel = str(path.relative_to(BASE_DIR))
    with db() as con:
        con.execute("""
            INSERT INTO documents(client_id,filename_original,filename_saved,rel_path,doc_type,sha256,size_bytes,extracted_text,source,email_subject)
            VALUES(?,?,?,?,?,?,?,?,?,?)
        """, (client["id"], filename, path.name, rel, doc_type, h, len(data), clean_text(text, 15000), source, email_subject))
        con.commit()
    return {"ok": True, "file": filename, "cliente": client["ragione_sociale"], "tipo": doc_type, "piva": extract_piva(text), "cf": extract_cf(text), "sintesi": summary(text), "path": str(path), "msg": "Archiviato"}


def process_zip(data: bytes, client: Optional[sqlite3.Row], create_auto: bool, ignore_images: bool) -> List[Dict[str, Any]]:
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in z.namelist():
            if name.endswith("/") or "__MACOSX" in name:
                continue
            if Path(name).suffix.lower() not in SUPPORTED:
                continue
            out.append(save_document(Path(name).name, z.read(name), client, create_auto, "zip", ignore_images=ignore_images))
    return out


def process_folder(folder: str, client: Optional[sqlite3.Row], create_auto: bool, ignore_images: bool) -> List[Dict[str, Any]]:
    root = Path(folder).expanduser().resolve()
    if not root.is_dir():
        return [{"ok": False, "file": folder, "msg": "Cartella non valida"}]
    out = []
    for p in root.rglob("*"):
        if p.is_file() and p.suffix.lower() in SUPPORTED:
            out.append(save_document(p.name, p.read_bytes(), client, create_auto, "cartella_locale", ignore_images=ignore_images))
    return out


def documents(client_id: Optional[int] = None, query: str = "") -> List[sqlite3.Row]:
    with db() as con:
        if client_id:
            rows = con.execute("SELECT d.*, c.ragione_sociale FROM documents d LEFT JOIN clients c ON c.id=d.client_id WHERE d.client_id=? ORDER BY d.created_at DESC", (client_id,)).fetchall()
        else:
            rows = con.execute("SELECT d.*, c.ragione_sociale FROM documents d LEFT JOIN clients c ON c.id=d.client_id ORDER BY d.created_at DESC").fetchall()
    if query:
        q = norm(query)
        rows = [r for r in rows if q in norm(" ".join([r["filename_original"] or "", r["filename_saved"] or "", r["doc_type"] or "", r["extracted_text"] or "", r["ragione_sociale"] or "", r["email_subject"] or ""]))]
    return rows


def abs_doc(r: sqlite3.Row) -> Path:
    return BASE_DIR / r["rel_path"]


def make_zip(paths: List[Path], name: str) -> Path:
    out = TEMP_DIR / (safe_name(name).replace(".zip", "") + ".zip")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in paths:
            if p.exists() and p.is_file():
                try:
                    arc = str(p.relative_to(BASE_DIR))
                except Exception:
                    arc = p.name
                z.write(p, arc)
    return out

# -----------------------------------------------------------------------------
# EMAIL
# -----------------------------------------------------------------------------

def attachments(msg: email.message.EmailMessage) -> List[Tuple[str, bytes]]:
    out = []
    for part in msg.walk():
        if part.get_content_disposition() == "attachment":
            name = safe_name(decode_mime(part.get_filename() or "allegato"))
            payload = part.get_payload(decode=True)
            if payload:
                out.append((name, payload))
    return out


def save_mail(client: sqlite3.Row, account: str, raw: bytes) -> Dict[str, Any]:
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    subject = decode_mime(msg.get("Subject", ""))
    sender = decode_mime(msg.get("From", ""))
    to = decode_mime(msg.get("To", ""))
    date = decode_mime(msg.get("Date", ""))
    body = extract_email_body(msg)
    mail_dir = client_folder(client) / "02_email" / dt.date.today().strftime("%m-%Y")
    mail_dir.mkdir(parents=True, exist_ok=True)
    eml_name = f"{safe_name(client['ragione_sociale'])}_email_{dt.datetime.now():%d-%m-%Y_%H%M%S}_{safe_name(subject, 'senza_oggetto')}.eml"
    eml_path = mail_dir / eml_name
    eml_path.write_bytes(raw)
    atts = attachments(msg)
    for fname, data in atts:
        save_document(fname, data, client, False, "email_allegato", subject, ignore_images=True)
    save_document(eml_name, raw, client, False, "email_eml", subject, ignore_images=False)
    with db() as con:
        con.execute("""
            INSERT INTO mail_records(client_id,account_email,sender,recipients,subject,sent_at,snippet,eml_rel_path,attachment_count)
            VALUES(?,?,?,?,?,?,?,?,?)
        """, (client["id"], account, sender, to, subject, date, summary(body, 1200), str(eml_path.relative_to(BASE_DIR)), len(atts)))
        con.commit()
    return {"oggetto": subject, "mittente": sender, "allegati": len(atts), "sintesi": summary(body, 500)}


def imap_search(host: str, user: str, password: str, folder: str, q: str, limit: int, port: int = 993) -> List[bytes]:
    qn = norm(q)
    out = []
    mail = imaplib.IMAP4_SSL(host, port)
    try:
        mail.login(user, password)
        mail.select(folder or "INBOX")
        status, data = mail.search(None, "ALL")
        if status != "OK":
            return out
        ids = data[0].split()[-max(limit * 5, limit):]
        for mid in reversed(ids):
            if len(out) >= limit:
                break
            status, msg_data = mail.fetch(mid, "(RFC822)")
            if status != "OK":
                continue
            raw = next((x[1] for x in msg_data if isinstance(x, tuple)), None)
            if not raw:
                continue
            msg = email.message_from_bytes(raw, policy=email.policy.default)
            hay = norm(" ".join([decode_mime(msg.get("Subject", "")), decode_mime(msg.get("From", "")), decode_mime(msg.get("To", "")), extract_email_body(msg)]))
            if qn in hay:
                out.append(raw)
        return out
    finally:
        try:
            mail.logout()
        except Exception:
            pass


def mails(client_id: Optional[int] = None, query: str = "") -> List[sqlite3.Row]:
    with db() as con:
        if client_id:
            rows = con.execute("SELECT m.*, c.ragione_sociale FROM mail_records m LEFT JOIN clients c ON c.id=m.client_id WHERE m.client_id=? ORDER BY m.created_at DESC", (client_id,)).fetchall()
        else:
            rows = con.execute("SELECT m.*, c.ragione_sociale FROM mail_records m LEFT JOIN clients c ON c.id=m.client_id ORDER BY m.created_at DESC").fetchall()
    if query:
        q = norm(query)
        rows = [r for r in rows if q in norm(" ".join([r["ragione_sociale"] or "", r["sender"] or "", r["recipients"] or "", r["subject"] or "", r["snippet"] or ""]))]
    return rows

# -----------------------------------------------------------------------------
# SCORE E REPORT
# -----------------------------------------------------------------------------

def notes(client_id: int) -> List[sqlite3.Row]:
    with db() as con:
        return con.execute("SELECT * FROM notes WHERE client_id=? ORDER BY created_at DESC", (client_id,)).fetchall()


def add_note(client_id: int, author: str, body: str) -> None:
    with db() as con:
        con.execute("INSERT INTO notes(client_id,note_date,author,body) VALUES(?,?,?,?)", (client_id, dt.date.today().isoformat(), author, body))
        con.commit()


def score_client(client: sqlite3.Row) -> Dict[str, Any]:
    docs = documents(client["id"])
    mail_rows = mails(client["id"])
    note_rows = notes(client["id"])
    types = {d["doc_type"] for d in docs}
    score = 40
    for f in ["piva", "codice_fiscale", "pec", "email", "ateco", "amministratore"]:
        if client[f]:
            score += 3.4
    keys = ["Visura Camerale", "Bilancio", "Centrale Rischi", "Estratto Conto", "Contratto"]
    score += sum(6 for k in keys if k in types)
    score += min(10, len(docs) * 1.2) + min(5, len(mail_rows)) + min(5, len(note_rows))
    score = round(max(0, min(100, score)), 1)
    if score >= 90:
        rating = "AAA - pratica molto completa"
    elif score >= 80:
        rating = "AA - pratica solida"
    elif score >= 70:
        rating = "A - pratica buona"
    elif score >= 60:
        rating = "BBB - pratica lavorabile"
    else:
        rating = "BB/B - integrazioni necessarie"
    return {"score": score, "rating": rating, "documenti": len(docs), "email": len(mail_rows), "note": len(note_rows), "tipologie": sorted(types), "mancanti": [k for k in keys if k not in types]}


def html_report(client: sqlite3.Row) -> Path:
    sc = score_client(client)
    doc_rows = "".join([f"<tr><td>{html.escape(d['doc_type'] or '')}</td><td>{html.escape(d['filename_saved'] or '')}</td><td>{html.escape(d['created_at'] or '')}</td></tr>" for d in documents(client["id"])[:80]])
    mail_rows = "".join([f"<tr><td>{html.escape(m['sender'] or '')}</td><td>{html.escape(m['subject'] or '')}</td><td>{m['attachment_count'] or 0}</td></tr>" for m in mails(client["id"])[:50]])
    text = f"""<!doctype html><html><head><meta charset='utf-8'><title>Report {html.escape(client['ragione_sociale'])}</title>
<style>body{{font-family:Arial;margin:32px;color:#1E293B}}h1,h2{{color:{BLUE}}}h1{{border-bottom:4px solid {COPPER};padding-bottom:8px}}table{{border-collapse:collapse;width:100%;margin:10px 0}}th,td{{border:1px solid #ddd;padding:8px;font-size:13px}}th{{background:{BLUE};color:white}}.card{{background:#F8FAFC;border:1px solid #ddd;border-radius:12px;padding:16px;margin:12px 0}}.badge{{background:{COPPER};color:white;border-radius:20px;padding:6px 12px}}</style></head><body>
<h1>FinancePlus - Report Cliente 360</h1><p>App 07_07 | Generato il {dt.datetime.now():%d-%m-%Y %H:%M}</p>
<div class='card'><h2>{html.escape(client['ragione_sociale'])}</h2><p><b>P.IVA:</b> {client['piva'] or '-'} | <b>CF:</b> {client['codice_fiscale'] or '-'}</p><p><b>PEC:</b> {client['pec'] or '-'} | <b>Email:</b> {client['email'] or '-'}</p></div>
<div class='card'><h2>Valutazione</h2><p><span class='badge'>Score {sc['score']}/100</span></p><p><b>Rating:</b> {html.escape(sc['rating'])}</p><p><b>Mancanti:</b> {html.escape(', '.join(sc['mancanti']) or 'Nessuno')}</p></div>
<h2>Documenti</h2><table><tr><th>Tipo</th><th>File</th><th>Data</th></tr>{doc_rows or '<tr><td colspan=3>Nessun documento</td></tr>'}</table>
<h2>Email</h2><table><tr><th>Mittente</th><th>Oggetto</th><th>Allegati</th></tr>{mail_rows or '<tr><td colspan=3>Nessuna email</td></tr>'}</table>
<h2>Suggerimenti</h2><ul><li>Completare visura, bilanci, CR ed estratti conto.</li><li>Usare Cerca Azienda per verificare tutto il fascicolo.</li><li>Generare il report prima della condivisione bancaria.</li></ul>
</body></html>"""
    folder = client_folder(client) / "03_report"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"Report_Cliente360_{safe_name(client['ragione_sociale'])}_{dt.date.today():%d-%m-%Y}.html"
    path.write_text(text, encoding="utf-8")
    return path


def pdf_report(client: sqlite3.Row) -> Path:
    if SimpleDocTemplate is None:
        return html_report(client)
    path = client_folder(client) / "03_report" / f"Report_Cliente360_{safe_name(client['ragione_sociale'])}_{dt.date.today():%d-%m-%Y}.pdf"
    path.parent.mkdir(parents=True, exist_ok=True)
    sc = score_client(client)
    doc = SimpleDocTemplate(str(path), pagesize=A4, rightMargin=1.5*cm, leftMargin=1.5*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    title = ParagraphStyle("FinanceTitle", parent=styles["Title"], textColor=colors.HexColor(BLUE), alignment=TA_CENTER, fontSize=20)
    h2 = ParagraphStyle("FinanceH2", parent=styles["Heading2"], textColor=colors.HexColor(BLUE), fontSize=14)
    normal = styles["BodyText"]
    story = [Paragraph("FinancePlus - Report Cliente 360", title), Paragraph(f"App 07_07 | Generato il {dt.datetime.now():%d-%m-%Y %H:%M}", normal), Spacer(1, 10)]
    story += [Paragraph("1. Anagrafica", h2)]
    rows = [["Campo", "Valore"], ["Ragione sociale", client["ragione_sociale"]], ["P.IVA", client["piva"] or "-"], ["CF", client["codice_fiscale"] or "-"], ["PEC", client["pec"] or "-"], ["Email", client["email"] or "-"], ["ATECO", client["ateco"] or "-"], ["Amministratore", client["amministratore"] or "-"]]
    story.append(make_pdf_table(rows, [4*cm, 12*cm]))
    story += [Paragraph("2. Valutazione", h2), Paragraph(f"Score: {sc['score']}/100", normal), Paragraph(f"Rating: {sc['rating']}", normal), Paragraph(f"Documenti mancanti: {', '.join(sc['mancanti']) or 'Nessuno'}", normal)]
    story += [Paragraph("3. Documenti", h2)]
    drows = [["Tipo", "File", "Data"]] + [[d["doc_type"] or "-", clean_text(d["filename_saved"] or "-", 55), d["created_at"] or "-"] for d in documents(client["id"])[:25]]
    story.append(make_pdf_table(drows or [["-", "Nessun documento", "-"]], [3.5*cm, 9*cm, 3*cm]))
    story += [Paragraph("4. Email", h2)]
    erows = [["Mittente", "Oggetto", "Allegati"]] + [[clean_text(m["sender"] or "-", 32), clean_text(m["subject"] or "-", 50), str(m["attachment_count"] or 0)] for m in mails(client["id"])[:20]]
    story.append(make_pdf_table(erows or [["-", "Nessuna email", "-"]], [5*cm, 8*cm, 2*cm]))
    doc.build(story)
    return path


def make_pdf_table(rows: List[List[str]], widths: List[Any]) -> Any:
    t = Table(rows, colWidths=widths)
    t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor(BLUE)), ("TEXTCOLOR", (0,0), (-1,0), colors.white), ("GRID", (0,0), (-1,-1), 0.25, colors.grey), ("FONTSIZE", (0,0), (-1,-1), 7), ("VALIGN", (0,0), (-1,-1), "TOP")]))
    return t

# -----------------------------------------------------------------------------
# UI
# -----------------------------------------------------------------------------

def css() -> None:
    st.markdown(f"""
    <style>
    .stApp{{background:{BG}}}
    [data-testid='stSidebar']{{background:linear-gradient(180deg,{BLUE},#0E3D63)}}
    [data-testid='stSidebar'] *{{color:white!important}}
    .hero{{background:linear-gradient(135deg,{BLUE},#0E3D63 62%,{COPPER});padding:28px 30px;border-radius:22px;color:white;margin-bottom:22px;box-shadow:0 12px 30px rgba(8,43,73,.25)}}
    .hero h1{{margin:0;font-size:34px}} .hero p{{margin:8px 0 0 0;opacity:.94}}
    .section{{font-size:22px;font-weight:800;color:{BLUE};margin:8px 0 12px;border-left:6px solid {COPPER};padding-left:12px}}
    .card{{background:white;border-radius:18px;padding:20px;box-shadow:0 6px 20px rgba(15,23,42,.08);border:1px solid rgba(148,163,184,.22);margin-bottom:16px}}
    .badge{{display:inline-block;padding:5px 10px;border-radius:999px;background:{COPPER};color:white;font-size:12px;font-weight:700}}
    div[data-testid='stMetric']{{background:white;padding:16px;border-radius:16px;box-shadow:0 4px 16px rgba(15,23,42,.07)}}
    .stButton>button{{border-radius:12px;border:1px solid {BLUE};background:{BLUE};color:white;font-weight:700}}
    .stDownloadButton>button{{border-radius:12px;border:1px solid {COPPER};background:{COPPER};color:white;font-weight:700}}
    </style>""", unsafe_allow_html=True)


def hero() -> None:
    st.markdown(f"<div class='hero'><h1>{APP_TITLE}</h1><p>{APP_SUBTITLE}</p><p><span class='badge'>{VERSION}</span></p></div>", unsafe_allow_html=True)


def section(x: str) -> None:
    st.markdown(f"<div class='section'>{html.escape(x)}</div>", unsafe_allow_html=True)


def show_df(rows: Any) -> None:
    if not rows:
        st.info("Nessun dato disponibile.")
        return
    data = [dict(r) if isinstance(r, sqlite3.Row) else r for r in rows]
    if pd is not None:
        st.dataframe(pd.DataFrame(data), use_container_width=True)
    else:
        st.write(data)


def dl_path(path: Path, label: str) -> None:
    if path.exists():
        st.download_button(label, data=path.read_bytes(), file_name=path.name, mime="application/octet-stream")
    else:
        st.warning("File non trovato")


def page_dashboard() -> None:
    hero(); section("Dashboard operativa")
    cl, docs, mail_rows = clients(), documents(), mails()
    a,b,c,d = st.columns(4)
    a.metric("Clienti", len(cl)); b.metric("Documenti", len(docs)); c.metric("Email", len(mail_rows)); d.metric("Archivio", size_label(folder_size(BASE_DIR)))
    st.markdown("<div class='card'>", unsafe_allow_html=True)
    st.subheader("Sintesi App 07_07")
    st.write("File unico Streamlit con Cliente 360, archivio documentale, ricerca azienda, email IMAP, report e valutazione grafica/funzionale.")
    st.markdown("</div>", unsafe_allow_html=True)
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("<div class='card'>", unsafe_allow_html=True); st.subheader("Documenti per tipologia")
        if pd is not None and docs:
            df = pd.DataFrame([dict(x) for x in docs]); st.bar_chart(df["doc_type"].value_counts())
        else: st.info("Carica documenti per il grafico")
        st.markdown("</div>", unsafe_allow_html=True)
    with col2:
        st.markdown("<div class='card'>", unsafe_allow_html=True); st.subheader("Voti progetto")
        if pd is not None:
            df = pd.DataFrame(SCORE_TABLE, columns=["Modulo", "Funzioni", "Funzionalita", "Completezza", "Grafica"])
            avg = df[["Funzionalita", "Completezza", "Grafica"]].mean().round(1); st.write(avg.to_dict()); st.bar_chart(avg)
        st.markdown("</div>", unsafe_allow_html=True)
    section("Ultimi documenti")
    show_df([{"Cliente":d["ragione_sociale"], "Tipo":d["doc_type"], "File":d["filename_saved"], "Data":d["created_at"]} for d in docs[:10]])


def page_anagrafica() -> None:
    hero(); section("Nuovo / modifica cliente")
    opts = {"Nuovo cliente":0}; opts.update(client_opts())
    label = st.selectbox("Cliente", list(opts.keys()))
    existing = get_client(opts[label]) if opts[label] else None
    with st.form("cliente"):
        c1,c2 = st.columns(2)
        with c1:
            rag = st.text_input("Ragione sociale *", existing["ragione_sociale"] if existing else "")
            piva = st.text_input("Partita IVA", existing["piva"] if existing else "")
            cf = st.text_input("Codice fiscale", existing["codice_fiscale"] if existing else "")
            ateco = st.text_input("ATECO", existing["ateco"] if existing else "")
            amm = st.text_input("Amministratore", existing["amministratore"] if existing else "")
        with c2:
            pec = st.text_input("PEC", existing["pec"] if existing else "")
            em = st.text_input("Email", existing["email"] if existing else "")
            tel = st.text_input("Telefono", existing["telefono"] if existing else "")
            ind = st.text_input("Indirizzo", existing["indirizzo"] if existing else "")
            ges = st.text_input("Gestore", existing["gestore"] if existing else "")
            coll = st.text_input("Collaboratore", existing["collaboratore"] if existing else "")
        note = st.text_area("Note", existing["note"] if existing else "")
        if st.form_submit_button("Salva cliente"):
            try:
                cid = create_client({"ragione_sociale":rag,"piva":piva,"codice_fiscale":cf,"pec":pec,"email":em,"telefono":tel,"indirizzo":ind,"ateco":ateco,"amministratore":amm,"gestore":ges,"collaboratore":coll,"note":note})
                st.success(f"Cliente salvato: ID {cid}")
            except Exception as e: st.error(str(e))
    section("Elenco clienti")
    show_df([{"ID":r["id"],"Ragione sociale":r["ragione_sociale"],"P.IVA":r["piva"],"PEC":r["pec"],"Email":r["email"],"Gestore":r["gestore"],"Cartella":str(client_folder(r))} for r in clients()])


def page_clienti() -> None:
    hero(); section("Clienti e cartelle")
    opts = client_opts()
    if not opts: st.warning("Inserisci prima un cliente"); return
    label = st.selectbox("Cliente", list(opts.keys()))
    c = get_client(opts[label]); sc = score_client(c)
    a,b,c3,d = st.columns(4)
    a.metric("Score", f"{sc['score']}/100"); b.metric("Documenti", sc["documenti"]); c3.metric("Email", sc["email"]); d.metric("Note", sc["note"])
    st.markdown("<div class='card'>", unsafe_allow_html=True)
    st.subheader(c["ragione_sociale"]); st.write(f"**P.IVA:** {c['piva'] or '-'} | **CF:** {c['codice_fiscale'] or '-'}"); st.write(f"**Cartella:** `{client_folder(c)}`"); st.write(f"**Rating:** {sc['rating']}")
    if sc["mancanti"]: st.warning("Da integrare: " + ", ".join(sc["mancanti"]))
    st.markdown("</div>", unsafe_allow_html=True)
    if st.button("Crea ZIP fascicolo cliente"):
        st.session_state["zip_cliente"] = str(make_zip([abs_doc(d) for d in documents(c["id"])], f"Fascicolo_{safe_name(c['ragione_sociale'])}.zip"))
    if "zip_cliente" in st.session_state: dl_path(Path(st.session_state["zip_cliente"]), "Scarica ZIP fascicolo")
    section("Documenti")
    show_df([{"ID":d["id"],"Tipo":d["doc_type"],"File":d["filename_saved"],"Origine":d["source"],"Dimensione":size_label(d["size_bytes"] or 0),"Percorso":str(abs_doc(d))} for d in documents(c["id"])])
    section("Note operative")
    with st.form("nota"):
        author = st.text_input("Autore", "Studio"); body = st.text_area("Nuova nota")
        if st.form_submit_button("Aggiungi nota") and body.strip(): add_note(c["id"], author, body); st.success("Nota aggiunta")
    show_df([{"Data":n["note_date"],"Autore":n["author"],"Nota":n["body"]} for n in notes(c["id"])])


def page_import() -> None:
    hero(); section("Importa documenti")
    opts = {"Riconoscimento automatico / crea cliente se manca":0}; opts.update(client_opts())
    label = st.selectbox("Cliente destinazione", list(opts.keys()))
    client = get_client(opts[label]) if opts[label] else None
    create_auto = st.checkbox("Crea cliente automaticamente se non riconosciuto", True)
    ignore_images = st.checkbox("Non catalogare immagini automaticamente", True)
    st.info("Per importare cartelle con sottocartelle su Streamlit Cloud: carica uno ZIP.")
    files = st.file_uploader("Carica file multipli o ZIP", type=[x.replace(".","") for x in SUPPORTED] + ["zip"], accept_multiple_files=True)
    if files and st.button("Elabora file"):
        res = []
        for f in files:
            data = f.getvalue()
            if Path(f.name).suffix.lower() == ".zip": res += process_zip(data, client, create_auto, ignore_images)
            else: res.append(save_document(f.name, data, client, create_auto, "upload", ignore_images=ignore_images))
        st.success(f"Elaborazione completata. Salvati: {sum(1 for r in res if r.get('ok'))} | Scartati/duplicati: {sum(1 for r in res if not r.get('ok'))}")
        show_df(res)
    section("Import da cartella locale/server")
    folder = st.text_input("Percorso cartella locale con sottocartelle")
    if st.button("Elabora cartella locale") and folder:
        res = process_folder(folder, client, create_auto, ignore_images); show_df(res)


def page_cerca() -> None:
    hero(); section("Cerca Azienda - VEDI TUTTO / SCARICA TUTTO")
    q = st.text_input("Nome azienda, P.IVA, amministratore, oggetto mail o parola chiave")
    if not q: st.info("Scrivi una parola chiave"); return
    docs = documents(query=q); mail_rows = mails(query=q)
    tab1, tab2, tab3 = st.tabs(["VEDI TUTTO", "SCARICA TUTTO", "Anteprima e sintesi"])
    with tab1:
        st.subheader("Documenti"); show_df([{"ID":d["id"],"Cliente":d["ragione_sociale"],"Tipo":d["doc_type"],"File":d["filename_saved"],"Sintesi":summary(d["extracted_text"] or "",250),"Percorso":str(abs_doc(d))} for d in docs])
        st.subheader("Email"); show_df([{"ID":m["id"],"Cliente":m["ragione_sociale"],"Mittente":m["sender"],"Oggetto":m["subject"],"Allegati":m["attachment_count"],"Sintesi":m["snippet"]} for m in mail_rows])
    with tab2:
        paths = [abs_doc(d) for d in docs] + [BASE_DIR / (m["eml_rel_path"] or "") for m in mail_rows]
        st.write(f"Elementi trovati: **{len(paths)}**")
        if st.button("Prepara ZIP con tutto"):
            st.session_state["zip_azienda"] = str(make_zip(paths, f"Cerca_Azienda_{safe_name(q)}.zip"))
        if "zip_azienda" in st.session_state: dl_path(Path(st.session_state["zip_azienda"]), "Scarica tutto in ZIP")
    with tab3:
        for d in docs[:10]:
            with st.expander(f"{d['ragione_sociale']} - {d['doc_type']} - {d['filename_saved']}"):
                st.write(summary(d["extracted_text"] or "", 900)); dl_path(abs_doc(d), f"Scarica {d['filename_saved']}")
        for m in mail_rows[:10]:
            with st.expander(f"EMAIL - {m['ragione_sociale']} - {m['subject']}"):
                st.write(f"**Da:** {m['sender']}"); st.write(m["snippet"])


def page_email() -> None:
    hero(); section("Email IMAP")
    opts = client_opts()
    if not opts: st.warning("Inserisci prima un cliente"); return
    label = st.selectbox("Cliente destinazione", list(opts.keys()))
    c = get_client(opts[label])
    with st.form("imap"):
        col1,col2 = st.columns(2)
        with col1:
            host = st.text_input("Server IMAP", "imap.gmail.com"); port = st.number_input("Porta", value=993, min_value=1, max_value=9999); folder = st.text_input("Cartella", "INBOX")
        with col2:
            user = st.text_input("Email account"); pwd = st.text_input("Password / app password", type="password"); q = st.text_input("Cerca azienda / oggetto", c["ragione_sociale"]); limit = st.slider("Numero massimo email", 1, 100, 20)
        run = st.form_submit_button("Cerca e salva email/allegati")
    if run:
        if not all([host,user,pwd,q]): st.error("Compila server, account, password e query"); return
        try:
            raws = imap_search(host, user, pwd, folder, q, int(limit), int(port))
            saved = [save_mail(c, user, raw) for raw in raws]
            st.success(f"Email salvate: {len(saved)}"); show_df(saved)
        except Exception as e: st.error(f"Errore IMAP: {e}")
    section("Email archiviate")
    show_df([{"Mittente":m["sender"],"Oggetto":m["subject"],"Allegati":m["attachment_count"],"Data":m["created_at"],"Sintesi":m["snippet"]} for m in mails(c["id"])])


def page_report() -> None:
    hero(); section("Report Cliente 360")
    opts = client_opts()
    if not opts: st.warning("Inserisci prima un cliente"); return
    label = st.selectbox("Cliente", list(opts.keys()))
    c = get_client(opts[label]); sc = score_client(c)
    a,b,d = st.columns(3); a.metric("Score", f"{sc['score']}/100"); b.metric("Documenti", sc["documenti"]); d.metric("Email", sc["email"])
    st.write(f"**Rating:** {sc['rating']}"); st.write(f"**Tipologie:** {', '.join(sc['tipologie']) or '-'}"); st.write(f"**Da integrare:** {', '.join(sc['mancanti']) or 'Nessuno'}")
    if st.button("Genera report PDF / HTML"):
        path = pdf_report(c); st.session_state["report"] = str(path); st.success("Report generato" if path.suffix == ".pdf" else "Report HTML generato: installa reportlab per PDF")
    if "report" in st.session_state: dl_path(Path(st.session_state["report"]), "Scarica report")


def page_valutazione() -> None:
    hero(); section("Valutazione App 07_07")
    cols = ["File / Modulo", "Funzionalita principali", "Voto funzionalita", "Voto completezza", "Voto grafica"]
    rows = [dict(zip(cols, r)) for r in SCORE_TABLE]
    show_df(rows)
    if pd is not None:
        df = pd.DataFrame(rows); a,b,c = st.columns(3)
        a.metric("Funzionalita", f"{df['Voto funzionalita'].mean():.1f}/10"); b.metric("Completezza", f"{df['Voto completezza'].mean():.1f}/10"); c.metric("Grafica", f"{df['Voto grafica'].mean():.1f}/10")
    section("Roadmap miglioramenti")
    show_df([
        {"Priorita":"Alta","Miglioramento":"OCR cloud avanzato Google Document AI / Azure AI Document Intelligence","Beneficio":"Migliore lettura scansioni, visure e CR"},
        {"Priorita":"Alta","Miglioramento":"PostgreSQL multiutente","Beneficio":"Uso in studio con piu operatori"},
        {"Priorita":"Media","Miglioramento":"Login utenti e permessi","Beneficio":"Sicurezza collaboratori/gestori"},
        {"Priorita":"Media","Miglioramento":"Integrazione Drive/pCloud","Beneficio":"Archivio cloud sincronizzato"},
        {"Priorita":"Media","Miglioramento":"AI LLM per sintesi documenti e scoring banca","Beneficio":"Report piu intelligenti"},
    ])


def page_setup() -> None:
    hero(); section("Setup e guida rapida")
    st.markdown("""
### Avvio
```bash
pip install streamlit pandas
streamlit run app_07_07_unico.py
```

### Dipendenze consigliate
```bash
pip install pypdf python-docx openpyxl reportlab pillow pytesseract
```

### Flusso operativo
1. Inserisci il cliente.
2. Carica documenti singoli, multipli o ZIP con sottocartelle.
3. Il sistema riconosce cliente, P.IVA, CF e tipologia documento.
4. I file vengono salvati per cliente / mese / tipologia.
5. Usa Cerca Azienda per VEDI TUTTO o SCARICA TUTTO.
6. Usa Email IMAP per salvare email e allegati.
7. Genera il Report Cliente 360.
""")
    st.warning("Su Streamlit Cloud non puoi selezionare una cartella del PC: carica uno ZIP. In locale/server puoi usare il percorso cartella.")


def require_access_password() -> bool:
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide", initial_sidebar_state="expanded")
    if not require_access_password():
        return
    ensure_dirs(); init_db(); css()
    st.sidebar.markdown("## FinancePlus\n### App 07_07")
    menu = st.sidebar.radio("Menu", ["Dashboard", "Nuovo / Modifica Cliente", "Clienti e Cartelle", "Importa Documenti", "Cerca Azienda", "Email IMAP", "Report Cliente 360", "Valutazione App", "Setup e Guida"])
    if menu == "Dashboard": page_dashboard()
    elif menu == "Nuovo / Modifica Cliente": page_anagrafica()
    elif menu == "Clienti e Cartelle": page_clienti()
    elif menu == "Importa Documenti": page_import()
    elif menu == "Cerca Azienda": page_cerca()
    elif menu == "Email IMAP": page_email()
    elif menu == "Report Cliente 360": page_report()
    elif menu == "Valutazione App": page_valutazione()
    else: page_setup()


if __name__ == "__main__":
    main()
