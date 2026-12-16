import base64
import csv
import email
from email import policy
import hashlib
import io
import os
import re
import sqlite3
import subprocess
import sys
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser
import xml.etree.ElementTree as ET

try:
    from asn1crypto import cms
    HAS_ASN1 = True
except ImportError:
    HAS_ASN1 = False


def get_base_dir() -> str:
    """Restituisce la cartella in cui si trova l'EXE (o lo script .py)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = get_base_dir()
DB_PATH = os.path.join(BASE_DIR, "fatture.db")
ARCHIVE_ROOT = os.path.join(BASE_DIR, "Archivio_Fatture")

MESI_IT = {
    "01": "01_Gennaio",
    "02": "02_Febbraio",
    "03": "03_Marzo",
    "04": "04_Aprile",
    "05": "05_Maggio",
    "06": "06_Giugno",
    "07": "07_Luglio",
    "08": "08_Agosto",
    "09": "09_Settembre",
    "10": "10_Ottobre",
    "11": "11_Novembre",
    "12": "12_Dicembre",
}

MESI_FILTRO = [
    ("Tutti", "Tutti"),
    ("01", "01 - Gennaio"),
    ("02", "02 - Febbraio"),
    ("03", "03 - Marzo"),
    ("04", "04 - Aprile"),
    ("05", "05 - Maggio"),
    ("06", "06 - Giugno"),
    ("07", "07 - Luglio"),
    ("08", "08 - Agosto"),
    ("09", "09 - Settembre"),
    ("10", "10 - Ottobre"),
    ("11", "11 - Novembre"),
    ("12", "12 - Dicembre"),
]


def sanitize_filename(name: str, max_len: int = 60) -> str:
    if not name:
        return "Sconosciuto"
    cleaned = re.sub(r'[\\/*?:"<>|\r\n\t]+', "_", name).strip(" .")
    return cleaned[:max_len] or "Sconosciuto"


def format_eur(value: float) -> str:
    try:
        s = f"{float(value):,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".") + " €"
    except (ValueError, TypeError):
        return "0,00 €"


def extract_xml_bytes_from_p7m(raw_bytes: bytes) -> bytes:
    """Estrae l'XML da una busta firmata .p7m (CAdES-BES)."""
    if HAS_ASN1:
        try:
            content_info = cms.ContentInfo.load(raw_bytes)
            if content_info["content_type"].native == "signed_data":
                encap = content_info["content"]["encap_content_info"]["content"].native
                if isinstance(encap, bytes) and b"<" in encap:
                    return encap
        except Exception:
            pass

    start_markers = [
        b"<?xml",
        b"<p:FatturaElettronica",
        b"<FatturaElettronica",
        b"<ns2:FatturaElettronica",
        b"<ns3:FatturaElettronica",
    ]
    start_idx = -1
    for m in start_markers:
        idx = raw_bytes.find(m)
        if idx != -1 and (start_idx == -1 or idx < start_idx):
            start_idx = idx

    end_markers = [
        b"</p:FatturaElettronica>",
        b"</FatturaElettronica>",
        b"</ns2:FatturaElettronica>",
        b"</ns3:FatturaElettronica>",
    ]
    end_idx = -1
    for m in end_markers:
        idx = raw_bytes.rfind(m)
        if idx != -1:
            candidate = idx + len(m)
            if candidate > end_idx:
                end_idx = candidate

    if start_idx != -1 and end_idx != -1 and end_idx > start_idx:
        slice_bytes = raw_bytes[start_idx:end_idx]
        slice_bytes = re.sub(b"\x04\x82..", b"", slice_bytes)
        slice_bytes = re.sub(b"\x04\x81.", b"", slice_bytes)
        return slice_bytes

    raise ValueError("Impossibile estrarre un documento XML valido dal file .p7m.")


def strip_namespaces(xml_bytes: bytes) -> ET.Element:
    """Rimuove i prefissi namespace per leggere facilmente qualsiasi variante FatturaPA."""
    text = None
    for enc in ("utf-8", "utf-8-sig", "iso-8859-1", "cp1252"):
        try:
            text = xml_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = xml_bytes.decode("utf-8", errors="replace")

    first_lt = text.find("<")
    if first_lt > 0:
        text = text[first_lt:]

    it = ET.iterparse(io.StringIO(text))
    for _, el in it:
        if "}" in el.tag:
            el.tag = el.tag.split("}", 1)[1]
        for k in list(el.attrib.keys()):
            if "}" in k:
                el.attrib[k.split("}", 1)[1]] = el.attrib.pop(k)
    return it.root


def parse_fatturapa(xml_bytes: bytes, source_filename: str) -> dict:
    root = strip_namespaces(xml_bytes)

    def find_text(node, path, default=""):
        if node is None:
            return default
        el = node.find(path)
        return el.text.strip() if (el is not None and el.text) else default

    header = root.find("FatturaElettronicaHeader")
    body = root.find("FatturaElettronicaBody")
    if body is None:
        raise ValueError("Il file non contiene il nodo FatturaElettronicaBody.")

    cedente = header.find("CedentePrestatore/DatiAnagrafici") if header is not None else None
    denominazione = find_text(cedente, "Anagrafica/Denominazione")
    if not denominazione:
        nome = find_text(cedente, "Anagrafica/Nome")
        cognome = find_text(cedente, "Anagrafica/Cognome")
        denominazione = f"{nome} {cognome}".strip() or "Fornitore Sconosciuto"

    piva = find_text(cedente, "IdFiscaleIVA/IdCodice") or find_text(cedente, "CodiceFiscale")
    paese = find_text(cedente, "IdFiscaleIVA/IdPaese", "IT")
    piva_completa = f"{paese}{piva}" if piva else ""

    dati_doc = body.find("DatiGenerali/DatiGeneraliDocumento")
    tipo_doc = find_text(dati_doc, "TipoDocumento", "TD01")
    numero = find_text(dati_doc, "Numero", "SenzaNumero")
    data_doc = find_text(dati_doc, "Data", "1970-01-01")
    divisa = find_text(dati_doc, "Divisa", "EUR")
    importo_totale_doc = find_text(dati_doc, "ImportoTotaleDocumento")
    causali = [c.text.strip() for c in dati_doc.findall("Causale") if c.text] if dati_doc is not None else []

    righe = []
    for linea in body.findall("DatiBeniServizi/DettaglioLinee"):
        num_linea = find_text(linea, "NumeroLinea")
        descr = find_text(linea, "Descrizione")
        qta = find_text(linea, "Quantita", "1")
        prezzo_un = find_text(linea, "PrezzoUnitario", "0")
        prezzo_tot = find_text(linea, "PrezzoTotale", "0")
        aliquota = find_text(linea, "AliquotaIVA", "0")
        righe.append({
            "num": num_linea,
            "descrizione": descr,
            "quantita": qta,
            "prezzo_unitario": prezzo_un,
            "prezzo_totale": prezzo_tot,
            "aliquota_iva": aliquota,
        })

    imponibile_tot = 0.0
    imposta_tot = 0.0
    for riep in body.findall("DatiBeniServizi/DatiRiepilogo"):
        try:
            imponibile_tot += float(find_text(riep, "ImponibileImporto", "0"))
            imposta_tot += float(find_text(riep, "Imposta", "0"))
        except ValueError:
            pass

    if importo_totale_doc:
        try:
            totale_finale = float(importo_totale_doc)
        except ValueError:
            totale_finale = round(imponibile_tot + imposta_tot, 2)
    else:
        totale_finale = round(imponibile_tot + imposta_tot, 2)

    allegati = []
    for all_el in body.findall("Allegati"):
        nome_all = find_text(all_el, "NomeAttachment", "allegato.pdf")
        formato_all = find_text(all_el, "FormatoAttachment", "")
        b64_data = find_text(all_el, "Attachment", "")
        if b64_data:
            allegati.append({
                "nome": nome_all,
                "formato": formato_all,
                "base64": b64_data,
            })

    formato_file = "XML.P7M" if source_filename.lower().endswith(".p7m") else "XML"

    return {
        "tipo_doc": tipo_doc,
        "numero": numero,
        "data": data_doc,
        "divisa": divisa,
        "fornitore": denominazione,
        "piva": piva_completa,
        "imponibile": round(imponibile_tot, 2),
        "iva": round(imposta_tot, 2),
        "totale": round(totale_finale, 2),
        "causale": " | ".join(causali),
        "formato": formato_file,
        "righe": righe,
        "allegati": allegati,
    }


def build_invoice_html(parsed: dict, compact: bool = False) -> str:
    """Genera l'HTML leggibile/stampabile della fattura (completo o compatto per anteprima)."""
    rows_html = ""
    for r in parsed["righe"]:
        rows_html += f"""
        <tr>
            <td style="text-align:center">{r['num']}</td>
            <td>{r['descrizione']}</td>
            <td style="text-align:right">{r['quantita']}</td>
            <td style="text-align:right">{format_eur(r['prezzo_unitario'])}</td>
            <td style="text-align:right">{r['aliquota_iva']}%</td>
            <td style="text-align:right"><b>{format_eur(r['prezzo_totale'])}</b></td>
        </tr>
        """

    if not rows_html:
        rows_html = '<tr><td colspan="6" style="text-align:center;color:#666;">Nessuna riga di dettaglio presente</td></tr>'

    pad = "12px" if compact else "28px"
    title_sz = "16px" if compact else "20px"
    tbl_sz = "11.5px" if compact else "13px"
    print_btn = "" if compact else '<button class="no-print" onclick="window.print()" style="padding:8px 14px;margin-bottom:14px;cursor:pointer;">🖨️ Stampa / Salva come PDF</button>'

    return f"""<!DOCTYPE html>
<html lang="it">
<head>
<meta charset="utf-8">
<title>Fattura {parsed['numero']} - {parsed['fornitore']}</title>
<style>
  body {{ font-family: "Segoe UI", Arial, sans-serif; margin: {pad}; color: #1E293B; background: #FFFFFF; }}
  .box {{ border: 1px solid #CBD5E1; padding: 12px 14px; border-radius: 8px; margin-bottom: 12px; background: #F8FAFC; }}
  h1 {{ margin: 0 0 6px 0; font-size: {title_sz}; color: #0F172A; }}
  .meta {{ font-size: {tbl_sz}; line-height: 1.45; color: #334155; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 8px; font-size: {tbl_sz}; }}
  th, td {{ border: 1px solid #CBD5E1; padding: 6px 8px; }}
  th {{ background: #E2E8F0; color: #0F172A; text-align: left; }}
  .totals {{ margin-top: 12px; margin-left: auto; width: 280px; }}
  .totals td {{ background: #F8FAFC; }}
  .grand td {{ background: #ECFDF5; color: #065F46; font-size: 13px; }}
  @media print {{ .no-print {{ display: none; }} }}
</style>
</head>
<body>
  {print_btn}
  <div class="box">
    <h1>{parsed['fornitore']}</h1>
    <div class="meta"><b>P.IVA / CF:</b> {parsed['piva'] or '-'} &nbsp;|&nbsp; <b>Formato:</b> {parsed['formato']}</div>
    <div class="meta"><b>Documento:</b> {parsed['tipo_doc']} N° {parsed['numero']} del <b>{parsed['data']}</b></div>
    <div class="meta"><b>Causale:</b> {parsed['causale'] or '-'}</div>
  </div>
  <table>
    <thead>
      <tr>
        <th style="text-align:center;width:36px;">#</th>
        <th>Descrizione</th>
        <th style="text-align:right;width:54px;">Q.tà</th>
        <th style="text-align:right;width:86px;">Prezzo</th>
        <th style="text-align:right;width:54px;">IVA</th>
        <th style="text-align:right;width:90px;">Totale</th>
      </tr>
    </thead>
    <tbody>{rows_html}</tbody>
  </table>
  <table class="totals">
    <tr><td><b>Imponibile</b></td><td style="text-align:right">{format_eur(parsed['imponibile'])}</td></tr>
    <tr><td><b>Imposta IVA</b></td><td style="text-align:right">{format_eur(parsed['iva'])}</td></tr>
    <tr class="grand"><td><b>TOTALE</b></td><td style="text-align:right"><b>{format_eur(parsed['totale'])}</b></td></tr>
  </table>
</body>
</html>"""


class DatabaseManager:
    def __init__(self, db_path: str):
        self.db_path = db_path
        self._init_db()

    def _connect(self):
        return sqlite3.connect(self.db_path)

    def _init_db(self):
        with self._connect() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS fatture (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    file_hash TEXT UNIQUE,
                    numero TEXT,
                    data TEXT,
                    tipo_doc TEXT,
                    fornitore TEXT,
                    piva TEXT,
                    imponibile REAL,
                    iva REAL,
                    totale REAL,
                    divisa TEXT,
                    causale TEXT,
                    formato TEXT,
                    nome_file_originale TEXT,
                    percorso_archivio TEXT,
                    data_importazione TEXT DEFAULT CURRENT_TIMESTAMP
                )
            """)
            conn.commit()

    def exists_hash(self, file_hash: str) -> bool:
        with self._connect() as conn:
            cur = conn.execute("SELECT 1 FROM fatture WHERE file_hash = ?", (file_hash,))
            return cur.fetchone() is not None

    def insert_fattura(self, meta: dict, file_hash: str, orig_name: str, archive_path: str):
        with self._connect() as conn:
            conn.execute("""
                INSERT INTO fatture (
                    file_hash, numero, data, tipo_doc, fornitore, piva,
                    imponibile, iva, totale, divisa, causale, formato,
                    nome_file_originale, percorso_archivio
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                file_hash,
                meta["numero"],
                meta["data"],
                meta["tipo_doc"],
                meta["fornitore"],
                meta["piva"],
                meta["imponibile"],
                meta["iva"],
                meta["totale"],
                meta["divisa"],
                meta["causale"],
                meta["formato"],
                orig_name,
                archive_path,
            ))
            conn.commit()

    def query_fatture(self, search_text: str = "", year_filter: str = "Tutti", month_filter: str = "Tutti", supplier_filter: str = "Tutti"):
        sql = """
            SELECT id, data, numero, fornitore, piva, formato, imponibile, iva, totale, percorso_archivio, causale
            FROM fatture
            WHERE 1=1
        """
        params = []
        if search_text.strip():
            like = f"%{search_text.strip()}%"
            sql += " AND (fornitore LIKE ? OR numero LIKE ? OR piva LIKE ? OR causale LIKE ?)"
            params.extend([like, like, like, like])
        if year_filter and year_filter != "Tutti":
            sql += " AND substr(data, 1, 4) = ?"
            params.append(year_filter)
        if month_filter and month_filter != "Tutti":
            sql += " AND substr(data, 6, 2) = ?"
            params.append(month_filter)
        if supplier_filter and supplier_filter != "Tutti":
            sql += " AND fornitore = ?"
            params.append(supplier_filter)

        sql += " ORDER BY data DESC, id DESC"
        with self._connect() as conn:
            return conn.execute(sql, params).fetchall()

    def get_years(self):
        with self._connect() as conn:
            rows = conn.execute("SELECT DISTINCT substr(data, 1, 4) FROM fatture ORDER BY 1 DESC").fetchall()
            return [r[0] for r in rows if r[0] and len(r[0]) == 4]

    def get_suppliers(self):
        with self._connect() as conn:
            rows = conn.execute("SELECT DISTINCT fornitore FROM fatture WHERE fornitore IS NOT NULL AND trim(fornitore) != '' ORDER BY fornitore COLLATE NOCASE ASC").fetchall()
            return [r[0] for r in rows]

    def get_by_id(self, fid: int):
        with self._connect() as conn:
            return conn.execute("SELECT * FROM fatture WHERE id = ?", (fid,)).fetchone()

    def delete_by_id(self, fid: int):
        with self._connect() as conn:
            conn.execute("DELETE FROM fatture WHERE id = ?", (fid,))
            conn.commit()


class FattureApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Gestore & Archivio Fatture Elettroniche PEC")
        self.geometry("1280x760")
        self.minsize(1060, 640)

        os.makedirs(ARCHIVE_ROOT, exist_ok=True)
        self.db = DatabaseManager(DB_PATH)
        self.current_parsed = None
        self.current_archive_path = None
        self._preview_tmp_path = None

        self.sort_col = "data"
        self.sort_desc = True
        self._setup_styles()
        self._build_ui()
        self.refresh_years()
        self.refresh_suppliers()
        self.refresh_list()

    def _setup_styles(self):
        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("Header.TLabel", font=("Segoe UI", 11, "bold"))
        style.configure("Total.TLabel", font=("Segoe UI", 10, "bold"), foreground="#0F5132")

    def _build_ui(self):
        toolbar = ttk.Frame(self, padding=(10, 8))
        toolbar.pack(fill=tk.X)

        ttk.Button(toolbar, text="📥 Importa File (XML / P7M / EML)", command=self.import_files).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar, text="📁 Importa Cartella", command=self.import_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar, text="📊 Esporta Elenco CSV", command=self.export_csv).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar, text="🗂️ Apri Cartella Archivio", command=self.open_archive_root).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(toolbar, text="Anno:").pack(side=tk.LEFT, padx=(2, 4))
        self.year_var = tk.StringVar(value="Tutti")
        self.year_combo = ttk.Combobox(toolbar, textvariable=self.year_var, state="readonly", width=8)
        self.year_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.year_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(toolbar, text="Mese:").pack(side=tk.LEFT, padx=(2, 4))
        self.month_label_to_code = {label: code for code, label in MESI_FILTRO}
        self.month_var = tk.StringVar(value="Tutti")
        self.month_combo = ttk.Combobox(
            toolbar,
            textvariable=self.month_var,
            values=[label for _, label in MESI_FILTRO],
            state="readonly",
            width=15,
        )
        self.month_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.month_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(toolbar, text="Fornitore:").pack(side=tk.LEFT, padx=(2, 4))
        self.supplier_var = tk.StringVar(value="Tutti")
        self.supplier_combo = ttk.Combobox(toolbar, textvariable=self.supplier_var, state="readonly", width=24)
        self.supplier_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.supplier_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(toolbar, text="Cerca:").pack(side=tk.LEFT, padx=(0, 4))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self.refresh_list())
        search_entry = ttk.Entry(toolbar, textvariable=self.search_var, width=18)
        search_entry.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(toolbar, text="Pulisci", command=self.clear_filters).pack(side=tk.LEFT)

        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        left_frame = ttk.Frame(paned)
        paned.add(left_frame, weight=3)

        cols = ("id", "data", "numero", "fornitore", "formato", "imponibile", "iva", "totale")
        self.tree = ttk.Treeview(left_frame, columns=cols, show="headings", selectmode="browse")

        headings = {
            "id": ("ID", 40, tk.CENTER),
            "data": ("Data", 88, tk.CENTER),
            "numero": ("Numero", 110, tk.W),
            "fornitore": ("Fornitore", 220, tk.W),
            "formato": ("Tipo", 70, tk.CENTER),
            "imponibile": ("Imponibile", 95, tk.E),
            "iva": ("IVA", 80, tk.E),
            "totale": ("Totale", 100, tk.E),
        }
        for col, (text, width, anchor) in headings.items():
            self.tree.heading(col, text=text, command=lambda c=col: self.sort_by_column(c))
            self.tree.column(col, width=width, anchor=anchor)
        self._update_heading_arrows()

        y_scroll = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=y_scroll.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self.on_select_invoice)

        # --- PANNELLO DESTRO: Righe Beni / Servizi + Anteprima Stampabile Integrata ---
        right_frame = ttk.LabelFrame(paned, text=" Righe Beni / Servizi & Anteprima Stampabile ", padding=10)
        paned.add(right_frame, weight=2)

        self.info_text = tk.Text(right_frame, height=6, wrap=tk.WORD, font=("Segoe UI", 9), bg="#F8F9FA", relief=tk.FLAT, padx=8, pady=5)
        self.info_text.pack(fill=tk.X, pady=(0, 6))
        self.info_text.configure(state=tk.DISABLED)

        right_notebook = ttk.Notebook(right_frame)
        right_notebook.pack(fill=tk.BOTH, expand=True)

        # Tab 1: Righe Beni / Servizi (aperta in primo piano al click su una fattura)
        lines_tab = ttk.Frame(right_notebook, padding=(4, 6))
        right_notebook.add(lines_tab, text=" Righe Beni / Servizi ")

        line_cols = ("num", "descrizione", "qta", "prezzo", "iva", "totale")
        self.lines_tree = ttk.Treeview(lines_tab, columns=line_cols, show="headings", height=9)
        line_headings = {
            "num": ("#", 35, tk.CENTER),
            "descrizione": ("Descrizione", 220, tk.W),
            "qta": ("Q.tà", 55, tk.E),
            "prezzo": ("Prezzo Un.", 80, tk.E),
            "iva": ("IVA %", 55, tk.E),
            "totale": ("Totale", 85, tk.E),
        }
        self._line_headings_base = line_headings
        self._line_sort_col = None
        self._line_sort_desc = False
        for col, (text, width, anchor) in line_headings.items():
            self.lines_tree.heading(col, text=text, command=lambda c=col: self.sort_lines_by_column(c))
            self.lines_tree.column(col, width=width, anchor=anchor)

        lines_scroll = ttk.Scrollbar(lines_tab, orient=tk.VERTICAL, command=self.lines_tree.yview)
        self.lines_tree.configure(yscrollcommand=lines_scroll.set)
        self.lines_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lines_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # Tab 2: Anteprima Stampabile diretta nel pannello destro
        preview_tab = ttk.Frame(right_notebook, padding=(4, 6))
        right_notebook.add(preview_tab, text=" Anteprima Stampabile ")

        prev_bar = ttk.Frame(preview_tab)
        prev_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(prev_bar, text="🌐 Apri nel Browser / Stampa PDF", command=self.open_printable_html).pack(side=tk.LEFT)

        self.preview_text = tk.Text(preview_tab, wrap=tk.WORD, font=("Consolas", 9), bg="#FFFFFF", fg="#0F172A", relief=tk.SOLID, borderwidth=1, padx=10, pady=8)
        prev_scroll = ttk.Scrollbar(preview_tab, orient=tk.VERTICAL, command=self.preview_text.yview)
        self.preview_text.configure(yscrollcommand=prev_scroll.set)
        self.preview_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        prev_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.preview_text.configure(state=tk.DISABLED)

        action_bar = ttk.Frame(right_frame)
        action_bar.pack(fill=tk.X, pady=(8, 0))

        ttk.Button(action_bar, text="🖨️ Apri Vista Stampabile", command=self.open_printable_html).pack(side=tk.LEFT, padx=(0, 6))
        self.btn_attachment = ttk.Button(action_bar, text="📎 Estrai Allegato PDF", command=self.extract_embedded_attachment, state=tk.DISABLED)
        self.btn_attachment.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_bar, text="📂 Mostra File", command=self.reveal_archived_file).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_bar, text="🗑️ Elimina", command=self.delete_selected).pack(side=tk.RIGHT)
        ttk.Button(action_bar, text="🔄 Esci per Aggiornare", command=self.exit_for_update).pack(side=tk.RIGHT, padx=(0, 6))

        status_bar = ttk.Frame(self, padding=(10, 4))
        status_bar.pack(fill=tk.X)

        self.status_lbl = ttk.Label(status_bar, text="Pronto.")
        self.status_lbl.pack(side=tk.LEFT)

        self.totals_lbl = ttk.Label(status_bar, text="Fatture: 0 | Imponibile: 0,00 € | IVA: 0,00 € | Totale: 0,00 €", style="Total.TLabel")
        self.totals_lbl.pack(side=tk.RIGHT)

    def _selected_month_code(self) -> str:
        return self.month_label_to_code.get(self.month_var.get(), "Tutti")

    def _parse_sort_key(self, col: str, val):
        if col == "id":
            try:
                return (0, float(val))
            except (ValueError, TypeError):
                return (1, str(val or "").lower())
        if col in ("imponibile", "iva", "totale", "prezzo"):
            if isinstance(val, (int, float)):
                return (0, float(val))
            cleaned = str(val or "").replace("€", "").replace(" ", "").replace(".", "").replace(",", ".").replace("%", "").strip()
            try:
                return (0, float(cleaned))
            except ValueError:
                return (1, str(val or "").lower())
        if col in ("num", "qta", "iva"):
            cleaned = str(val or "").replace("%", "").replace(",", ".").strip()
            try:
                return (0, float(cleaned))
            except ValueError:
                return (1, str(val or "").lower())
        return str(val or "").lower()

    def _update_heading_arrows(self):
        base_labels = {
            "id": "ID",
            "data": "Data",
            "numero": "Numero",
            "fornitore": "Fornitore",
            "formato": "Tipo",
            "imponibile": "Imponibile",
            "iva": "IVA",
            "totale": "Totale",
        }
        for col, label in base_labels.items():
            if col == self.sort_col:
                arrow = " ▼" if self.sort_desc else " ▲"
            else:
                arrow = ""
            self.tree.heading(col, text=label + arrow)

    def sort_by_column(self, col: str):
        if self.sort_col == col:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col
            self.sort_desc = False
        self._update_heading_arrows()
        self.refresh_list()

    def sort_lines_by_column(self, col: str):
        if self._line_sort_col == col:
            self._line_sort_desc = not self._line_sort_desc
        else:
            self._line_sort_col = col
            self._line_sort_desc = False

        items = []
        for iid in self.lines_tree.get_children(""):
            vals = self.lines_tree.item(iid, "values")
            col_idx = ("num", "descrizione", "qta", "prezzo", "iva", "totale").index(col)
            items.append((self._parse_sort_key(col, vals[col_idx]), iid))

        items.sort(key=lambda pair: pair[0], reverse=self._line_sort_desc)
        for idx, (_, iid) in enumerate(items):
            self.lines_tree.move(iid, "", idx)

        for c, (label, _, _) in self._line_headings_base.items():
            if c == self._line_sort_col:
                arrow = " ▼" if self._line_sort_desc else " ▲"
            else:
                arrow = ""
            self.lines_tree.heading(c, text=label + arrow)

    def clear_filters(self):
        self.year_var.set("Tutti")
        self.month_var.set("Tutti")
        self.supplier_var.set("Tutti")
        self.search_var.set("")
        self.refresh_list()

    def refresh_years(self):
        years = ["Tutti"] + self.db.get_years()
        self.year_combo["values"] = years
        if self.year_var.get() not in years:
            self.year_var.set("Tutti")

    def refresh_suppliers(self):
        suppliers = ["Tutti"] + self.db.get_suppliers()
        self.supplier_combo["values"] = suppliers
        if self.supplier_var.get() not in suppliers:
            self.supplier_var.set("Tutti")

    def refresh_list(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        supplier_val = self.supplier_var.get() if hasattr(self, "supplier_var") else "Tutti"
        rows = list(self.db.query_fatture(
            self.search_var.get(),
            self.year_var.get(),
            self._selected_month_code(),
            supplier_val,
        ))

        col_to_row_idx = {
            "id": 0,
            "data": 1,
            "numero": 2,
            "fornitore": 3,
            "formato": 5,
            "imponibile": 6,
            "iva": 7,
            "totale": 8,
        }
        sort_idx = col_to_row_idx.get(self.sort_col, 1)
        rows.sort(
            key=lambda r: self._parse_sort_key(self.sort_col, r[sort_idx]),
            reverse=self.sort_desc,
        )

        tot_imp = 0.0
        tot_iva = 0.0
        tot_gen = 0.0

        for r in rows:
            fid, data_doc, num, forn, piva, fmt, imp, iva, tot, _, _ = r
            tot_imp += imp or 0.0
            tot_iva += iva or 0.0
            tot_gen += tot or 0.0
            self.tree.insert("", tk.END, values=(
                fid,
                data_doc,
                num,
                forn,
                fmt,
                format_eur(imp),
                format_eur(iva),
                format_eur(tot),
            ))

        self.totals_lbl.config(
            text=f"Fatture: {len(rows)} | Imponibile: {format_eur(tot_imp)} | IVA: {format_eur(tot_iva)} | Totale: {format_eur(tot_gen)}"
        )

    def _archive_single_payload(self, raw_bytes: bytes, orig_filename: str) -> str:
        lower = orig_filename.lower()
        if not (lower.endswith(".xml") or lower.endswith(".p7m")):
            return "skip"

        file_hash = hashlib.sha256(raw_bytes).hexdigest()
        if self.db.exists_hash(file_hash):
            return "dup"

        xml_bytes = extract_xml_bytes_from_p7m(raw_bytes) if lower.endswith(".p7m") else raw_bytes
        meta = parse_fatturapa(xml_bytes, orig_filename)

        date_parts = meta["data"].split("-")
        anno = date_parts[0] if len(date_parts) >= 1 and len(date_parts[0]) == 4 else "Anno_Sconosciuto"
        mese_num = date_parts[1] if len(date_parts) >= 2 else "00"
        mese_dir = MESI_IT.get(mese_num, f"{mese_num}_Mese")
        fornitore_dir = sanitize_filename(meta["fornitore"], 50)

        dest_dir = os.path.join(ARCHIVE_ROOT, anno, mese_dir, fornitore_dir)
        os.makedirs(dest_dir, exist_ok=True)

        ext = ".xml.p7m" if lower.endswith(".xml.p7m") else (".p7m" if lower.endswith(".p7m") else ".xml")
        safe_num = sanitize_filename(meta["numero"], 30)
        dest_name = f"{meta['data']}_FT-{safe_num}_{fornitore_dir[:25]}{ext}"
        dest_path = os.path.join(dest_dir, dest_name)

        counter = 1
        while os.path.exists(dest_path):
            dest_name = f"{meta['data']}_FT-{safe_num}_{fornitore_dir[:25]}_{counter}{ext}"
            dest_path = os.path.join(dest_dir, dest_name)
            counter += 1

        with open(dest_path, "wb") as f:
            f.write(raw_bytes)

        rel_path = os.path.relpath(dest_path, BASE_DIR)
        self.db.insert_fattura(meta, file_hash, orig_filename, rel_path)
        return "ok"

    def _process_file_path(self, filepath: str) -> tuple[int, int, int]:
        imported = dup = errors = 0
        lower = filepath.lower()

        if lower.endswith(".eml"):
            try:
                with open(filepath, "rb") as f:
                    msg = email.message_from_binary_file(f, policy=policy.default)
                for part in msg.walk():
                    att_name = part.get_filename()
                    if att_name and (att_name.lower().endswith(".xml") or att_name.lower().endswith(".p7m")):
                        payload = part.get_payload(decode=True)
                        if payload:
                            try:
                                res = self._archive_single_payload(payload, att_name)
                                if res == "ok":
                                    imported += 1
                                elif res == "dup":
                                    dup += 1
                            except Exception:
                                errors += 1
            except Exception:
                errors += 1
        elif lower.endswith(".xml") or lower.endswith(".p7m"):
            try:
                with open(filepath, "rb") as f:
                    raw = f.read()
                res = self._archive_single_payload(raw, os.path.basename(filepath))
                if res == "ok":
                    imported += 1
                elif res == "dup":
                    dup += 1
            except Exception:
                errors += 1

        return imported, dup, errors

    def import_files(self):
        paths = filedialog.askopenfilenames(
            title="Seleziona fatture elettroniche o email PEC",
            filetypes=[
                ("Fatture ed Email PEC", "*.xml *.p7m *.eml"),
                ("Fatture XML / P7M", "*.xml *.p7m"),
                ("Email PEC (.eml)", "*.eml"),
                ("Tutti i file", "*.*"),
            ],
        )
        if not paths:
            return

        tot_ok = tot_dup = tot_err = 0
        for p in paths:
            ok, dup, err = self._process_file_path(p)
            tot_ok += ok
            tot_dup += dup
            tot_err += err

        self.refresh_years()
        self.refresh_suppliers()
        self.refresh_list()
        self.status_lbl.config(text=f"Importazione completata: {tot_ok} nuove, {tot_dup} già presenti, {tot_err} errori.")
        messagebox.showinfo(
            "Importazione completata",
            f"Nuove fatture archiviate: {tot_ok}\nGià presenti (ignorate): {tot_dup}\nFile non validi/errori: {tot_err}",
        )

    def import_folder(self):
        folder = filedialog.askdirectory(title="Seleziona la cartella contenente le fatture XML / P7M / EML")
        if not folder:
            return

        tot_ok = tot_dup = tot_err = 0
        for root_dir, _, files in os.walk(folder):
            for fname in files:
                if fname.lower().endswith((".xml", ".p7m", ".eml")):
                    ok, dup, err = self._process_file_path(os.path.join(root_dir, fname))
                    tot_ok += ok
                    tot_dup += dup
                    tot_err += err

        self.refresh_years()
        self.refresh_suppliers()
        self.refresh_list()
        self.status_lbl.config(text=f"Scansione cartella: {tot_ok} nuove, {tot_dup} duplicate, {tot_err} errori.")
        messagebox.showinfo(
            "Scansione cartella completata",
            f"Nuove fatture archiviate: {tot_ok}\nGià presenti (ignorate): {tot_dup}\nFile non validi/errori: {tot_err}",
        )

    def _update_right_preview_text(self, parsed: dict):
        lines = [
            "==========================================================",
            f"FATTURA {parsed['tipo_doc']} N° {parsed['numero']} DEL {parsed['data']}",
            f"FORNITORE: {parsed['fornitore']} (P.IVA/CF: {parsed['piva'] or '-'})",
            f"CAUSALE:   {parsed['causale'] or '-'}",
            "==========================================================",
            f"{'#':<3} {'DESCRIZIONE':<28} {'Q.TA':>5} {'TOTALE':>11}",
            "----------------------------------------------------------",
        ]
        for r in parsed["righe"]:
            desc = (r["descrizione"] or "").replace("\n", " ")[:28]
            lines.append(
                f"{str(r['num']):<3} {desc:<28} {str(r['quantita']):>5} {format_eur(r['prezzo_totale']):>11}"
            )
        lines.extend([
            "----------------------------------------------------------",
            f"Imponibile:  {format_eur(parsed['imponibile'])}",
            f"IVA:         {format_eur(parsed['iva'])}",
            f"TOTALE:      {format_eur(parsed['totale'])}",
            "==========================================================",
        ])
        self.preview_text.configure(state=tk.NORMAL)
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.insert("1.0", "\n".join(lines))
        self.preview_text.configure(state=tk.DISABLED)

    def _write_temp_preview_html(self, parsed: dict) -> str:
        if self._preview_tmp_path and os.path.exists(self._preview_tmp_path):
            try:
                os.remove(self._preview_tmp_path)
            except OSError:
                pass
        tmp = tempfile.NamedTemporaryFile("w", delete=False, suffix=".html", encoding="utf-8")
        tmp.write(build_invoice_html(parsed, compact=True))
        tmp.close()
        self._preview_tmp_path = tmp.name
        return tmp.name

    def on_select_invoice(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        fid = int(self.tree.item(sel[0], "values")[0])
        row = self.db.get_by_id(fid)
        if not row:
            return

        rel_path = row[14]
        full_path = os.path.join(BASE_DIR, rel_path)
        self.current_archive_path = full_path

        for item in self.lines_tree.get_children():
            self.lines_tree.delete(item)

        if not os.path.exists(full_path):
            self._set_info_text(f"ATTENZIONE: File archiviato non trovato su disco:\n{full_path}")
            self.current_parsed = None
            self.btn_attachment.config(state=tk.DISABLED)
            return

        try:
            with open(full_path, "rb") as f:
                raw = f.read()
            xml_bytes = extract_xml_bytes_from_p7m(raw) if full_path.lower().endswith(".p7m") else raw
            parsed = parse_fatturapa(xml_bytes, os.path.basename(full_path))
            self.current_parsed = parsed

            info = (
                f"FORNITORE: {parsed['fornitore']}   (P.IVA / CF: {parsed['piva']})\n"
                f"DOCUMENTO: {parsed['tipo_doc']} N° {parsed['numero']} del {parsed['data']}   [{parsed['formato']}]\n"
                f"IMPORTI:   Imponibile {format_eur(parsed['imponibile'])}  |  IVA {format_eur(parsed['iva'])}  |  TOTALE {format_eur(parsed['totale'])}\n"
                f"CAUSALE:   {parsed['causale'] or '-'}   |   ARCHIVIO: {rel_path}"
            )
            self._set_info_text(info)

            for line in parsed["righe"]:
                self.lines_tree.insert("", tk.END, values=(
                    line["num"],
                    line["descrizione"],
                    line["quantita"],
                    format_eur(line["prezzo_unitario"]),
                    f"{line['aliquota_iva']}%",
                    format_eur(line["prezzo_totale"]),
                ))

            self._update_right_preview_text(parsed)
            self._write_temp_preview_html(parsed)

            if parsed["allegati"]:
                self.btn_attachment.config(state=tk.NORMAL, text=f"📎 Estrai Allegato ({len(parsed['allegati'])})")
            else:
                self.btn_attachment.config(state=tk.DISABLED, text="📎 Nessun Allegato")

        except Exception as exc:
            self._set_info_text(f"Errore durante la lettura della fattura:\n{exc}")
            self.current_parsed = None
            self.btn_attachment.config(state=tk.DISABLED)

    def _set_info_text(self, text: str):
        self.info_text.configure(state=tk.NORMAL)
        self.info_text.delete("1.0", tk.END)
        self.info_text.insert("1.0", text)
        self.info_text.configure(state=tk.DISABLED)

    def open_printable_html(self):
        if not self.current_parsed:
            messagebox.showwarning("Nessuna selezione", "Seleziona prima una fattura dall'elenco.")
            return

        tmp = tempfile.NamedTemporaryFile("w", delete=False, suffix=".html", encoding="utf-8")
        tmp.write(build_invoice_html(self.current_parsed, compact=False))
        tmp.close()
        webbrowser.open(f"file:///{tmp.name}")

    def extract_embedded_attachment(self):
        if not self.current_parsed or not self.current_parsed["allegati"]:
            return
        for att in self.current_parsed["allegati"]:
            raw_att = base64.b64decode(att["base64"])
            save_path = filedialog.asksaveasfilename(
                title="Salva allegato contenuto nella fattura",
                initialfile=att["nome"],
            )
            if save_path:
                with open(save_path, "wb") as f:
                    f.write(raw_att)
                messagebox.showinfo("Allegato salvato", f"File salvato in:\n{save_path}")

    def reveal_archived_file(self):
        if not self.current_archive_path or not os.path.exists(self.current_archive_path):
            messagebox.showwarning("File non trovato", "Seleziona una fattura valida dall'elenco.")
            return
        if sys.platform == "win32":
            subprocess.run(["explorer", "/select,", os.path.normpath(self.current_archive_path)])
        else:
            webbrowser.open(os.path.dirname(self.current_archive_path))

    def open_archive_root(self):
        os.makedirs(ARCHIVE_ROOT, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(ARCHIVE_ROOT)
        else:
            webbrowser.open(ARCHIVE_ROOT)

    def delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        fid = int(self.tree.item(sel[0], "values")[0])
        if not messagebox.askyesno("Conferma eliminazione", "Vuoi rimuovere questa fattura dal database e dall'archivio su disco?"):
            return

        if self.current_archive_path and os.path.exists(self.current_archive_path):
            try:
                os.remove(self.current_archive_path)
            except OSError:
                pass

        self.db.delete_by_id(fid)
        self.current_parsed = None
        self.current_archive_path = None
        self._set_info_text("")
        for item in self.lines_tree.get_children():
            self.lines_tree.delete(item)
        self.preview_text.configure(state=tk.NORMAL)
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.configure(state=tk.DISABLED)
        self.refresh_years()
        self.refresh_suppliers()
        self.refresh_list()
        self.status_lbl.config(text="Fattura eliminata.")

    def exit_for_update(self):
        """Chiude eventuali file temporanei e l'app così il .exe si sblocca per l'aggiornamento."""
        if self._preview_tmp_path and os.path.exists(self._preview_tmp_path):
            try:
                os.remove(self._preview_tmp_path)
            except OSError:
                pass
        try:
            if sys.platform == "win32":
                os.startfile(BASE_DIR)
        except OSError:
            pass
        self.destroy()

    def export_csv(self):
        rows = self.db.query_fatture(self.search_var.get(), self.year_var.get(), self._selected_month_code(), self.supplier_var.get())
        if not rows:
            messagebox.showwarning("Nessun dato", "Non ci sono fatture da esportare con i filtri attuali.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Esporta elenco fatture in CSV (compatibile Excel)",
            defaultextension=".csv",
            initialfile="Riepilogo_Fatture_PEC.csv",
            filetypes=[("File CSV (Excel)", "*.csv")],
        )
        if not save_path:
            return

        with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["ID", "Data", "Numero", "Fornitore", "Partita IVA", "Formato", "Imponibile", "IVA", "Totale", "Percorso Archivio", "Causale"])
            for r in rows:
                writer.writerow([
                    r[0],
                    r[1],
                    r[2],
                    r[3],
                    r[4],
                    r[5],
                    f"{r[6]:.2f}".replace(".", ","),
                    f"{r[7]:.2f}".replace(".", ","),
                    f"{r[8]:.2f}".replace(".", ","),
                    r[9],
                    r[10],
                ])

        messagebox.showinfo("Esportazione completata", f"File CSV salvato correttamente in:\n{save_path}")


if __name__ == "__main__":
    app = FattureApp()
    app.mainloop()
