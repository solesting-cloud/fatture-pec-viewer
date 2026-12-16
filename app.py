import base64
import csv
import email
from email import policy
import hashlib
import html as html_lib
import io
from datetime import datetime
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

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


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

TIPI_DOC_IT = {
    "TD01": "Fattura",
    "TD02": "Acconto / Anticipo su fattura",
    "TD03": "Acconto / Anticipo su parcella",
    "TD04": "Nota di Credito",
    "TD05": "Nota di Debito",
    "TD06": "Parcella",
    "TD16": "Integrazione fattura reverse charge interno",
    "TD17": "Integrazione / autofattura acquisto servizi estero",
    "TD18": "Integrazione acquisto beni intracomunitari",
    "TD19": "Integrazione / autofattura acquisto beni art.17",
    "TD20": "Autofattura regolarizzazione",
    "TD24": "Fattura differita",
    "TD25": "Fattura differita triangolare",
    "TD27": "Fattura autoconsumo / cessioni gratuite",
}

MODALITA_PAG_IT = {
    "MP01": "Contanti",
    "MP02": "Assegno",
    "MP03": "Assegno circolare",
    "MP04": "Contanti presso Tesoreria",
    "MP05": "Bonifico",
    "MP06": "Vaglia cambiario",
    "MP07": "Bollettino bancario",
    "MP08": "Carta di pagamento",
    "MP09": "RID",
    "MP10": "RID utenze",
    "MP11": "RID veloce",
    "MP12": "RIBA",
    "MP13": "MAV",
    "MP14": "Quietanza erario",
    "MP15": "Giroconto su conti di contabilità speciale",
    "MP16": "Domiciliazione bancaria",
    "MP17": "Domiciliazione postale",
    "MP18": "Bollettino di c/c postale",
    "MP19": "SEPA Direct Debit",
    "MP20": "SEPA Direct Debit CORE",
    "MP21": "SEPA Direct Debit B2B",
    "MP22": "Trattenuta su somme già riscosse",
    "MP23": "PagoPA",
}


def sanitize_filename(name: str, max_len: int = 60) -> str:
    if not name:
        return "Sconosciuto"
    cleaned = re.sub(r'[\\/*?:"<>|\r\n\t]+', "_", name).strip(" .")
    return cleaned[:max_len] or "Sconosciuto"


def _to_float_safe(val, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        try:
            return float(val)
        except (ValueError, TypeError):
            return default
    s = str(val).strip().replace("€", "").replace("%", "").replace(" ", "")
    if not s:
        return default
    # Handle Italian (1.234,56) vs dot-decimal (1234.56 or 8.5)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return default


def format_eur(value) -> str:
    try:
        num = _to_float_safe(value, 0.0)
        s = f"{num:,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".") + " €"
    except Exception:
        return "0,00 €"


def format_date_it(iso_date: str) -> str:
    if not iso_date:
        return "-"
    parts = iso_date.split("-")
    if len(parts) == 3 and len(parts[0]) == 4:
        return f"{parts[2]}/{parts[1]}/{parts[0]}"
    return iso_date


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

    def parse_party(party_node, fallback_name="Sconosciuto") -> dict:
        if party_node is None:
            return {
                "nome": fallback_name, "piva": "", "cf": "",
                "indirizzo": "", "citta": "", "regime": "", "pec": "", "email": "", "tel": ""
            }
        dati_anag = party_node.find("DatiAnagrafici")
        nome = find_text(dati_anag, "Anagrafica/Denominazione")
        if not nome:
            n = find_text(dati_anag, "Anagrafica/Nome")
            c = find_text(dati_anag, "Anagrafica/Cognome")
            nome = f"{n} {c}".strip() or fallback_name
        piva_num = find_text(dati_anag, "IdFiscaleIVA/IdCodice")
        paese = find_text(dati_anag, "IdFiscaleIVA/IdPaese", "IT")
        piva_full = f"{paese}{piva_num}" if piva_num else ""
        cf = find_text(dati_anag, "CodiceFiscale")
        regime = find_text(dati_anag, "RegimeFiscale")

        sede = party_node.find("Sede")
        via = find_text(sede, "Indirizzo")
        civico = find_text(sede, "NumeroCivico")
        cap = find_text(sede, "CAP")
        comune = find_text(sede, "Comune")
        prov = find_text(sede, "Provincia")
        indirizzo_riga = f"{via} {civico}".strip()
        citta_riga = " ".join(p for p in [cap, comune, f"({prov})" if prov else ""] if p).strip()

        contatti = party_node.find("Contatti")
        tel = find_text(contatti, "Telefono")
        email_txt = find_text(contatti, "Email")
        pec_txt = find_text(contatti, "PEC")
        if not pec_txt and email_txt and "pec" in email_txt.lower():
            pec_txt = email_txt

        return {
            "nome": nome,
            "piva": piva_full,
            "cf": cf,
            "indirizzo": indirizzo_riga,
            "citta": citta_riga,
            "regime": regime,
            "pec": pec_txt,
            "email": email_txt,
            "tel": tel,
        }

    header = root.find("FatturaElettronicaHeader")
    body = root.find("FatturaElettronicaBody")
    if body is None:
        raise ValueError("Il file non contiene il nodo FatturaElettronicaBody.")

    trasm = header.find("DatiTrasmissione") if header is not None else None
    id_trasm_paese = find_text(trasm, "IdTrasmittente/IdPaese", "IT")
    id_trasm_cod = find_text(trasm, "IdTrasmittente/IdCodice", "")
    prog_invio = find_text(trasm, "ProgressivoInvio", "")
    fmt_trasm = find_text(trasm, "FormatoTrasmissione", "")
    cod_dest = find_text(trasm, "CodiceDestinatario", "")
    pec_dest = find_text(trasm, "PECDestinatario", "")
    trasm_info = {
        "trasmittente": f"{id_trasm_paese}{id_trasm_cod}" if id_trasm_cod else "",
        "progressivo": prog_invio,
        "formato_sdi": fmt_trasm,
        "codice_destinatario": cod_dest,
        "pec_destinatario": pec_dest,
    }

    cedente_info = parse_party(header.find("CedentePrestatore") if header is not None else None, "Fornitore Sconosciuto")
    cessionario_info = parse_party(header.find("CessionarioCommittente") if header is not None else None, "Cliente / Destinatario")

    dati_doc = body.find("DatiGenerali/DatiGeneraliDocumento")
    tipo_doc = find_text(dati_doc, "TipoDocumento", "TD01")
    tipo_doc_desc = TIPI_DOC_IT.get(tipo_doc, tipo_doc)
    numero = find_text(dati_doc, "Numero", "SenzaNumero")
    data_doc = find_text(dati_doc, "Data", "1970-01-01")
    divisa = find_text(dati_doc, "Divisa", "EUR")
    importo_totale_doc = find_text(dati_doc, "ImportoTotaleDocumento")
    causali = [c.text.strip() for c in dati_doc.findall("Causale") if c.text] if dati_doc is not None else []

    righe = []
    for idx_l, linea in enumerate(body.findall("DatiBeniServizi/DettaglioLinee"), start=1):
        num_linea = find_text(linea, "NumeroLinea") or str(idx_l)
        descr = find_text(linea, "Descrizione")
        qta_raw = find_text(linea, "Quantita", "1")
        qta_val = _to_float_safe(qta_raw, 1.0)
        qta_str = f"{qta_val:g}" if qta_val else str(qta_raw)
        unita = find_text(linea, "UnitaMisura", "")
        prezzo_un = _to_float_safe(find_text(linea, "PrezzoUnitario", "0"), 0.0)
        prezzo_tot = _to_float_safe(find_text(linea, "PrezzoTotale", "0"), 0.0)
        aliquota_val = _to_float_safe(find_text(linea, "AliquotaIVA", "0"), 0.0)
        aliquota_str = f"{aliquota_val:g}" if aliquota_val else str(find_text(linea, "AliquotaIVA", "0"))
        righe.append({
            "num": num_linea,
            "descrizione": descr,
            "quantita": qta_str,
            "unita": unita,
            "prezzo_unitario": prezzo_un,
            "prezzo_totale": prezzo_tot,
            "aliquota_iva": aliquota_str,
        })

    riepiloghi_iva = []
    imponibile_tot = 0.0
    imposta_tot = 0.0
    for riep in body.findall("DatiBeniServizi/DatiRiepilogo"):
        try:
            imp_val = float(find_text(riep, "ImponibileImporto", "0"))
            iva_val = float(find_text(riep, "Imposta", "0"))
            aliq_val = find_text(riep, "AliquotaIVA", "0")
            natura = find_text(riep, "Natura", "")
            imponibile_tot += imp_val
            imposta_tot += iva_val
            riepiloghi_iva.append({
                "aliquota": aliq_val,
                "natura": natura,
                "imponibile": round(imp_val, 2),
                "imposta": round(iva_val, 2),
            })
        except ValueError:
            pass

    if importo_totale_doc:
        try:
            totale_finale = float(importo_totale_doc)
        except ValueError:
            totale_finale = round(imponibile_tot + imposta_tot, 2)
    else:
        totale_finale = round(imponibile_tot + imposta_tot, 2)

    pagamenti = []
    for dp in body.findall("DatiPagamento/DettaglioPagamento"):
        mod_cod = find_text(dp, "ModalitaPagamento", "")
        mod_desc = MODALITA_PAG_IT.get(mod_cod, mod_cod)
        scadenza = find_text(dp, "DataScadenzaPagamento", "")
        imp_pag = find_text(dp, "ImportoPagamento", "")
        iban = find_text(dp, "IBAN", "")
        istituto = find_text(dp, "IstitutoFinanziario", "")
        pagamenti.append({
            "modalita": f"{mod_desc} ({mod_cod})" if mod_cod and mod_desc != mod_cod else mod_desc,
            "scadenza": scadenza,
            "importo": imp_pag,
            "iban": iban,
            "istituto": istituto,
        })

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

    has_attachment = 1 if len(allegati) > 0 else 0

    return {
        "has_attachment": has_attachment,
        "file_originale": source_filename,
        "tipo_doc": tipo_doc,
        "tipo_doc_desc": tipo_doc_desc,
        "numero": numero,
        "data": data_doc,
        "divisa": divisa,
        "fornitore": cedente_info["nome"],
        "piva": cedente_info["piva"] or cedente_info["cf"],
        "trasmissione": trasm_info,
        "cedente": cedente_info,
        "cessionario": cessionario_info,
        "imponibile": round(imponibile_tot, 2),
        "iva": round(imposta_tot, 2),
        "totale": round(totale_finale, 2),
        "causale": " | ".join(causali),
        "formato": formato_file,
        "righe": righe,
        "riepiloghi_iva": riepiloghi_iva,
        "pagamenti": pagamenti,
        "allegati": allegati,
    }


def build_invoice_html(parsed: dict) -> str:
    """Genera l'HTML su pagina unica con intestazione PEC/SdI e tutti i dati della fattura."""
    esc = html_lib.escape
    ced = parsed.get("cedente", {})
    ces = parsed.get("cessionario", {})
    tr = parsed.get("trasmissione", {})

    rows_html = ""
    for idx, r in enumerate(parsed["righe"]):
        bg = "#FFFFFF" if idx % 2 == 0 else "#F8FAFC"
        qta_txt = f"{r['quantita']} {r.get('unita', '')}".strip()
        rows_html += f"""
        <tr style="background:{bg};">
            <td style="text-align:center;color:#64748B;">{esc(str(r['num']))}</td>
            <td>{esc(r['descrizione'])}</td>
            <td style="text-align:right;white-space:nowrap;">{esc(qta_txt)}</td>
            <td style="text-align:right;white-space:nowrap;">{format_eur(r['prezzo_unitario'])}</td>
            <td style="text-align:right;white-space:nowrap;">{esc(str(r['aliquota_iva']))}%</td>
            <td style="text-align:right;white-space:nowrap;"><b>{format_eur(r['prezzo_totale'])}</b></td>
        </tr>
        """

    if not rows_html:
        rows_html = '<tr><td colspan="6" style="text-align:center;color:#64748B;padding:12px;">Nessuna riga di dettaglio presente</td></tr>'

    pec_items = []
    if tr.get("pec_destinatario"):
        pec_items.append(f"<b>PEC Destinatario:</b> {esc(tr['pec_destinatario'])}")
    if tr.get("codice_destinatario"):
        pec_items.append(f"<b>Cod. Destinatario SdI:</b> {esc(tr['codice_destinatario'])}")
    if ced.get("pec"):
        pec_items.append(f"<b>PEC Cedente:</b> {esc(ced['pec'])}")
    if ced.get("email") and ced.get("email") != ced.get("pec"):
        pec_items.append(f"<b>Email Cedente:</b> {esc(ced['email'])}")
    if tr.get("trasmittente"):
        pec_items.append(f"<b>Trasmittente:</b> {esc(tr['trasmittente'])}")
    if tr.get("progressivo"):
        pec_items.append(f"<b>Prog. Invio:</b> {esc(tr['progressivo'])}")
    if tr.get("formato_sdi"):
        pec_items.append(f"<b>Formato SdI:</b> {esc(tr['formato_sdi'])}")
    pec_bar_html = " &nbsp;·&nbsp; ".join(pec_items) if pec_items else "Canale PEC / SdI"

    default_pay_html = '<div class="pay-box"><div class="section-lbl">DATI PAGAMENTO</div>Nessun dettaglio di pagamento specificato nell\'XML.</div>'
    if parsed.get("pagamenti"):
        items = []
        for pg in parsed["pagamenti"]:
            scad = f" · Scadenza: <b>{format_date_it(pg['scadenza'])}</b>" if pg.get("scadenza") else ""
            imp = f" · Importo: <b>{format_eur(pg['importo'])}</b>" if pg.get("importo") else ""
            iban = f"<br><span style='color:#475569;font-family:Consolas,monospace;'>IBAN: {esc(pg['iban'])}</span>" if pg.get("iban") else ""
            items.append(f"<div>Modalità: <b>{esc(pg['modalita'] or '-')}</b>{scad}{imp}{iban}</div>")
        pag_section_html = f"""
        <div class="pay-box">
          <div class="section-lbl">DATI PAGAMENTO & SCADENZE</div>
          {''.join(items)}
        </div>
        """
    else:
        pag_section_html = default_pay_html

    iva_rows_html = ""
    for riep in parsed.get("riepiloghi_iva", []):
        nat = f" ({esc(riep['natura'])})" if riep.get("natura") else ""
        iva_rows_html += f"""
        <tr>
          <td style="color:#475569;">Aliquota {esc(str(riep['aliquota']))}%{nat}</td>
          <td style="text-align:right;">Imp. {format_eur(riep['imponibile'])}</td>
          <td style="text-align:right;">IVA {format_eur(riep['imposta'])}</td>
        </tr>
        """

    ced_lines = []
    if ced.get("piva"):
        ced_lines.append(f"P.IVA: <b>{esc(ced['piva'])}</b>")
    if ced.get("cf"):
        ced_lines.append(f"Cod. Fiscale: {esc(ced['cf'])}")
    if ced.get("regime"):
        ced_lines.append(f"Regime Fiscale: {esc(ced['regime'])}")
    if ced.get("indirizzo"):
        ced_lines.append(esc(ced["indirizzo"]))
    if ced.get("citta"):
        ced_lines.append(esc(ced["citta"]))
    if ced.get("tel"):
        ced_lines.append(f"Tel: {esc(ced['tel'])}")
    ced_detail_html = "<br>".join(ced_lines)

    ces_lines = []
    if ces.get("piva"):
        ces_lines.append(f"P.IVA: <b>{esc(ces['piva'])}</b>")
    if ces.get("cf"):
        ces_lines.append(f"Cod. Fiscale: {esc(ces['cf'])}")
    if ces.get("indirizzo"):
        ces_lines.append(esc(ces["indirizzo"]))
    if ces.get("citta"):
        ces_lines.append(esc(ces["citta"]))
    ces_detail_html = "<br>".join(ces_lines)

    return f"""<!DOCTYPE html>
<html lang="it">
<head>
<meta charset="utf-8">
<title>{esc(parsed['tipo_doc_desc'])} {esc(parsed['numero'])} - {esc(parsed['fornitore'])}</title>
<style>
  @page {{ size: A4 portrait; margin: 12mm; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Segoe UI", Arial, sans-serif; margin: 0; padding: 16px; background: #E2E8F0; color: #0F172A; }}
  .sheet {{ max-width: 900px; margin: 0 auto; background: #FFFFFF; border-radius: 8px; box-shadow: 0 6px 20px rgba(15,23,42,0.12); overflow: hidden; border: 1px solid #CBD5E1; }}
  .top-banner {{ background: linear-gradient(135deg, #0F172A, #1E3A5F); color: #FFFFFF; padding: 16px 22px; display: flex; justify-content: space-between; align-items: center; }}
  .doc-title {{ font-size: 18px; font-weight: 700; }}
  .doc-sub {{ font-size: 11.5px; color: #CBD5E1; margin-top: 3px; }}
  .badge {{ background: #0284C7; color: #FFFFFF; padding: 4px 11px; border-radius: 16px; font-size: 11.5px; font-weight: 700; }}
  .pec-banner {{ background: #F0F9FF; border-bottom: 1px solid #BAE6FD; color: #0C4A6E; padding: 9px 22px; font-size: 11.5px; line-height: 1.45; }}
  .content {{ padding: 18px 22px; }}
  .parties {{ display: flex; gap: 14px; margin-bottom: 14px; }}
  .party-card {{ flex: 1; border: 1px solid #CBD5E1; border-radius: 7px; padding: 10px 12px; background: #F8FAFC; }}
  .section-lbl {{ font-size: 9.5px; font-weight: 700; letter-spacing: 0.7px; color: #0284C7; margin-bottom: 4px; text-transform: uppercase; }}
  .party-name {{ font-size: 14px; font-weight: 700; color: #0F172A; margin-bottom: 3px; }}
  .party-detail {{ font-size: 11.5px; color: #334155; line-height: 1.4; }}
  .meta-strip {{ background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 7px; padding: 8px 12px; margin-bottom: 14px; font-size: 12px; }}
  table.lines {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
  table.lines th {{ background: #1E293B; color: #FFFFFF; padding: 7px 9px; font-weight: 600; text-align: left; }}
  table.lines td {{ border-bottom: 1px solid #E2E8F0; padding: 6px 9px; }}
  .footer-grid {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; margin-top: 16px; }}
  .pay-box {{ flex: 1; border: 1px solid #CBD5E1; border-radius: 7px; padding: 10px 12px; background: #F8FAFC; font-size: 11.5px; line-height: 1.45; }}
  .totals-box {{ width: 310px; border: 1px solid #CBD5E1; border-radius: 7px; overflow: hidden; }}
  .totals-box table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
  .totals-box td {{ padding: 6px 10px; border-bottom: 1px solid #E2E8F0; }}
  .grand-row {{ background: #0F172A; color: #FFFFFF; font-size: 14px; font-weight: 700; }}
  .toolbar {{ max-width: 900px; margin: 0 auto 10px auto; display: flex; justify-content: flex-end; }}
  .btn-print {{ background: #0284C7; color: #FFFFFF; border: none; border-radius: 6px; padding: 8px 14px; font-weight: 700; cursor: pointer; font-size: 12.5px; }}
  @media print {{ body {{ background: #FFFFFF; padding: 0; }} .sheet {{ box-shadow: none; border: none; max-width: 100%; }} .no-print {{ display: none; }} }}
</style>
</head>
<body>
  <div class="toolbar no-print">
    <button class="btn-print" onclick="window.print()">🖨️ Stampa Fattura / Salva come PDF</button>
  </div>
  <div class="sheet">
    <div class="top-banner">
      <div>
        <div class="doc-title">{esc(parsed['tipo_doc_desc']).upper()} N° {esc(parsed['numero'])}</div>
        <div class="doc-sub">Data emissione: <b>{format_date_it(parsed['data'])}</b> &nbsp;·&nbsp; Codice Tipo: {esc(parsed['tipo_doc'])} &nbsp;·&nbsp; Valuta: {esc(parsed['divisa'])} &nbsp;·&nbsp; File: {esc(parsed.get('file_originale', ''))}</div>
      </div>
      <div class="badge">{esc(parsed['formato'])}</div>
    </div>
    <div class="pec-banner">
      <b>INTESTAZIONE PEC &amp; TRASMISSIONE SDI:</b> &nbsp; {pec_bar_html}
    </div>
    <div class="content">
      <div class="parties">
        <div class="party-card">
          <div class="section-lbl">Fornitore (Cedente / Prestatore)</div>
          <div class="party-name">{esc(ced.get('nome', parsed['fornitore']))}</div>
          <div class="party-detail">{ced_detail_html}</div>
        </div>
        <div class="party-card">
          <div class="section-lbl">Cliente (Cessionario / Committente)</div>
          <div class="party-name">{esc(ces.get('nome', '-'))}</div>
          <div class="party-detail">{ces_detail_html}</div>
        </div>
      </div>

      <div class="meta-strip">
        <b>Causale:</b> {esc(parsed['causale'] or 'Nessuna causale indicata')}
      </div>

      <table class="lines">
        <thead>
          <tr>
            <th style="text-align:center;width:36px;">#</th>
            <th>Descrizione Bene / Servizio</th>
            <th style="text-align:right;width:72px;">Q.tà</th>
            <th style="text-align:right;width:96px;">Prezzo Un.</th>
            <th style="text-align:right;width:62px;">IVA</th>
            <th style="text-align:right;width:104px;">Importo</th>
          </tr>
        </thead>
        <tbody>{rows_html}</tbody>
      </table>

      <div class="footer-grid">
        {pag_section_html}
        <div class="totals-box">
          <table>
            {iva_rows_html}
            <tr><td><b>Totale Imponibile</b></td><td colspan="2" style="text-align:right;">{format_eur(parsed['imponibile'])}</td></tr>
            <tr><td><b>Totale Imposta IVA</b></td><td colspan="2" style="text-align:right;">{format_eur(parsed['iva'])}</td></tr>
            <tr class="grand-row"><td>TOTALE DOCUMENTO</td><td colspan="2" style="text-align:right;">{format_eur(parsed['totale'])}</td></tr>
          </table>
        </div>
      </div>
    </div>
  </div>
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
            cols_info = [r[1] for r in conn.execute("PRAGMA table_info(fatture)").fetchall()]
            if "has_attachment" not in cols_info:
                conn.execute("ALTER TABLE fatture ADD COLUMN has_attachment INTEGER DEFAULT 0")
            if "is_seen" not in cols_info:
                conn.execute("ALTER TABLE fatture ADD COLUMN is_seen INTEGER DEFAULT 0")
            conn.commit()

    def set_has_attachment(self, fid: int, has_att: int):
        with self._connect() as conn:
            conn.execute("UPDATE fatture SET has_attachment = ? WHERE id = ?", (1 if has_att else 0, fid))
            conn.commit()

    def set_seen_status(self, fid: int, seen: int):
        with self._connect() as conn:
            conn.execute("UPDATE fatture SET is_seen = ? WHERE id = ?", (1 if seen else 0, fid))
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
                    nome_file_originale, percorso_archivio, has_attachment
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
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
                1 if meta.get("has_attachment") else 0,
            ))
            conn.commit()

    def query_fatture(
        self,
        search_text: str = "",
        year_filter: str = "Tutti",
        month_filter: str = "Tutti",
        supplier_filter: str = "Tutti",
        format_filter: str = "Tutti",
        min_amount: float | None = None,
        max_amount: float | None = None,
        seen_filter: str = "Tutti",
    ):
        sql = """
            SELECT id, data, numero, fornitore, piva, formato, imponibile, iva, totale, percorso_archivio, causale, COALESCE(has_attachment, 0), COALESCE(is_seen, 0)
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
        if format_filter and format_filter != "Tutti":
            sql += " AND formato = ?"
            params.append(format_filter)
        if min_amount is not None:
            sql += " AND totale >= ?"
            params.append(min_amount)
        if max_amount is not None:
            sql += " AND totale <= ?"
            params.append(max_amount)
        if seen_filter == "Nuove":
            sql += " AND COALESCE(is_seen, 0) = 0"
        elif seen_filter == "Viste":
            sql += " AND COALESCE(is_seen, 0) = 1"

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


class InvoiceSheetCanvas(tk.Frame):
    """Anteprima su pagina unica con titolo sobrio, info PEC/SdI piccole e ragione sociale in evidenza."""

    def __init__(self, parent):
        super().__init__(parent, bg="#E5E7EB")
        outer = tk.Frame(self, bg="#E5E7EB")
        outer.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        self.text = tk.Text(
            outer,
            wrap=tk.WORD,
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#111827",
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground="#CBD5E1",
            padx=22,
            pady=18,
            cursor="arrow",
            spacing1=2,
            spacing2=2,
            spacing3=2,
        )
        self.v_scroll = ttk.Scrollbar(outer, orient=tk.VERTICAL, command=self.text.yview)
        self.text.configure(yscrollcommand=self.v_scroll.set)

        self.text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self._configure_tags()
        self.render_invoice(None)

    def _configure_tags(self):
        # Titolo e numero documento con dimensione normale e pulita
        self.text.tag_configure("doc_header", foreground="#111827", font=("Segoe UI", 11, "bold"), spacing1=0, spacing3=2)
        self.text.tag_configure("doc_sub", foreground="#4B5563", font=("Segoe UI", 9), spacing1=0, spacing3=4)
        # Riga PEC / SdI molto piccola e discreta (senza "INTESTAZIONE PEC..." ingombrante)
        self.text.tag_configure("pec_tiny", foreground="#6B7280", font=("Segoe UI", 7), spacing1=1, spacing3=6)
        # Etichette Fornitore / Destinatario senza sfondo nero
        self.text.tag_configure("party_tag", foreground="#374151", font=("Segoe UI", 9, "bold"), spacing1=8, spacing3=2)
        # Ragione sociale / Denominazione ben in evidenza
        self.text.tag_configure("rag_soc", foreground="#0F172A", font=("Segoe UI", 12, "bold"), spacing1=1, spacing3=3)
        self.text.tag_configure("lbl", foreground="#4B5563", font=("Segoe UI", 9, "bold"))
        self.text.tag_configure("val", foreground="#111827", font=("Segoe UI", 9))
        self.text.tag_configure("mono", foreground="#1F2937", font=("Consolas", 9))
        # Intestazione tabella righe pulita senza barra nera
        self.text.tag_configure("lines_hdr_title", foreground="#111827", font=("Segoe UI", 10, "bold"), spacing1=10, spacing3=4)
        self.text.tag_configure("tbl_hdr", background="#F3F4F6", foreground="#111827", font=("Consolas", 9, "bold"), spacing1=4, spacing3=4)
        self.text.tag_configure("row_even", background="#FFFFFF", foreground="#111827", font=("Consolas", 9), spacing1=2, spacing3=2)
        self.text.tag_configure("row_odd", background="#F9FAFB", foreground="#111827", font=("Consolas", 9), spacing1=2, spacing3=2)
        self.text.tag_configure("divider", foreground="#D1D5DB", font=("Consolas", 8))
        self.text.tag_configure("tot_row", foreground="#111827", font=("Segoe UI", 9, "bold"), spacing1=2, spacing3=2)
        self.text.tag_configure("tot_grand", foreground="#0F172A", font=("Segoe UI", 11, "bold"), spacing1=4, spacing3=6)

    def render_invoice(self, parsed: dict | None):
        self.text.configure(state=tk.NORMAL)
        self.text.delete("1.0", tk.END)

        if not parsed:
            self.text.insert(tk.END, "\n\nSeleziona una fattura dall'elenco a sinistra per visualizzare il documento.\n", "lbl")
            self.text.configure(state=tk.DISABLED)
            return

        p = parsed
        ced = p.get("cedente", {})
        ces = p.get("cessionario", {})
        tr = p.get("trasmissione", {})

        # 1. Titolo e numero documento con dimensione normale
        doc_title = f"{p.get('tipo_doc_desc', 'Fattura')} N° {p['numero']}   ·   Data: {format_date_it(p['data'])}"
        self.text.insert(tk.END, doc_title + "\n", "doc_header")
        self.text.insert(
            tk.END,
            f"Tipo: {p['tipo_doc']}   ·   Formato: {p['formato']}   ·   Valuta: {p.get('divisa', 'EUR')}\n",
            "doc_sub",
        )

        # 2. Dettagli PEC / SdI in carattere molto piccolo
        pec_parts = []
        if tr.get("pec_destinatario"):
            pec_parts.append(f"PEC Dest.: {tr['pec_destinatario']}")
        if tr.get("codice_destinatario"):
            pec_parts.append(f"Cod. SdI: {tr['codice_destinatario']}")
        if ced.get("pec"):
            pec_parts.append(f"PEC Mitt.: {ced['pec']}")
        if ced.get("email") and ced.get("email") != ced.get("pec"):
            pec_parts.append(f"Email: {ced['email']}")
        if tr.get("trasmittente"):
            pec_parts.append(f"Trasm.: {tr['trasmittente']}")
        if p.get("file_originale"):
            pec_parts.append(f"File: {p['file_originale']}")
        self.text.insert(tk.END, "  ·  ".join(pec_parts) + "\n", "pec_tiny")

        # 3. Fornitore: etichetta normale + Ragione Sociale in evidenza
        self.text.insert(tk.END, "Fornitore\n", "party_tag")
        self.text.insert(tk.END, f"{ced.get('nome', p['fornitore'])}\n", "rag_soc")

        fisc_ced = "  ·  ".join(
            x for x in [
                f"P.IVA: {ced['piva']}" if ced.get("piva") else "",
                f"CF: {ced['cf']}" if ced.get("cf") else "",
                f"Regime: {ced['regime']}" if ced.get("regime") else "",
            ] if x
        )
        if fisc_ced:
            self.text.insert(tk.END, fisc_ced + "\n", "mono")

        addr_ced = ", ".join(x for x in [ced.get("indirizzo", ""), ced.get("citta", "")] if x)
        if ced.get("tel"):
            addr_ced = f"{addr_ced}  ·  Tel: {ced['tel']}" if addr_ced else f"Tel: {ced['tel']}"
        if addr_ced:
            self.text.insert(tk.END, addr_ced + "\n", "val")

        # 4. Destinatario: etichetta normale + Ragione Sociale / Denominazione in evidenza
        self.text.insert(tk.END, "Destinatario\n", "party_tag")
        self.text.insert(tk.END, f"{ces.get('nome', '-')}\n", "rag_soc")

        fisc_ces = "  ·  ".join(
            x for x in [
                f"P.IVA: {ces['piva']}" if ces.get("piva") else "",
                f"CF: {ces['cf']}" if ces.get("cf") else "",
            ] if x
        )
        if fisc_ces:
            self.text.insert(tk.END, fisc_ces + "\n", "mono")

        addr_ces = ", ".join(x for x in [ces.get("indirizzo", ""), ces.get("citta", "")] if x)
        if addr_ces:
            self.text.insert(tk.END, addr_ces + "\n", "val")

        if p.get("causale"):
            self.text.insert(tk.END, "Causale: ", "lbl")
            self.text.insert(tk.END, p["causale"] + "\n", "val")

        # 5. Tabella Beni / Servizi
        self.text.insert(tk.END, "Dettaglio Beni / Servizi\n", "lines_hdr_title")
        self.text.insert(
            tk.END,
            f"{'#':<3} {'DESCRIZIONE':<42} {'Q.TA':>7} {'PRZ.UN.':>11} {'IVA':>6} {'IMPORTO':>12}\n",
            "tbl_hdr",
        )

        if not p["righe"]:
            self.text.insert(tk.END, "Nessuna riga di dettaglio presente nel documento.\n", "val")
        else:
            for idx_r, r in enumerate(p["righe"]):
                tag_r = "row_even" if idx_r % 2 == 0 else "row_odd"
                desc_clean = (r["descrizione"] or "-").replace("\r", " ").replace("\n", " ").strip()
                qta_full = f"{r['quantita']} {r.get('unita', '')}".strip()
                row_s = (
                    f"{str(r['num']):<3} "
                    f"{desc_clean[:42]:<42} "
                    f"{qta_full[:7]:>7} "
                    f"{format_eur(r['prezzo_unitario']):>11} "
                    f"{(str(r['aliquota_iva']) + '%')[:6]:>6} "
                    f"{format_eur(r['prezzo_totale']):>12}\n"
                )
                self.text.insert(tk.END, row_s, tag_r)
                if len(desc_clean) > 42:
                    self.text.insert(tk.END, f"    {desc_clean[42:126]}\n", tag_r)

        self.text.insert(tk.END, "-" * 84 + "\n", "divider")

        # 6. Pagamenti, IVA e Totali
        if p.get("pagamenti"):
            for pg in p["pagamenti"]:
                pay_bits = []
                if pg.get("modalita"):
                    pay_bits.append(f"Pagamento: {pg['modalita']}")
                if pg.get("scadenza"):
                    pay_bits.append(f"Scadenza: {format_date_it(pg['scadenza'])}")
                if pg.get("importo"):
                    pay_bits.append(f"Importo: {format_eur(pg['importo'])}")
                if pg.get("iban"):
                    pay_bits.append(f"IBAN: {pg['iban']}")
                if pay_bits:
                    self.text.insert(tk.END, "  ·  ".join(pay_bits) + "\n", "mono")

        if p.get("riepiloghi_iva"):
            iva_bits = [
                f"IVA {riep['aliquota']}%{(' (' + riep['natura'] + ')') if riep.get('natura') else ''}: "
                f"Imp. {format_eur(riep['imponibile'])} / Imposta {format_eur(riep['imposta'])}"
                for riep in p["riepiloghi_iva"]
            ]
            self.text.insert(tk.END, "Riepilogo IVA: " + "  |  ".join(iva_bits) + "\n", "val")

        self.text.insert(
            tk.END,
            f"\nImponibile: {format_eur(p['imponibile'])}     ·     Imposta IVA: {format_eur(p['iva'])}\n",
            "tot_row",
        )
        self.text.insert(
            tk.END,
            f"TOTALE DOCUMENTO:  {format_eur(p['totale'])}\n",
            "tot_grand",
        )

        self.text.yview_moveto(0.0)
        self.text.configure(state=tk.DISABLED)


class FattureApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Gestore & Archivio Fatture Elettroniche PEC — v4.5")
        self.geometry("1340x790")
        self.minsize(1100, 660)

        os.makedirs(ARCHIVE_ROOT, exist_ok=True)
        self.db = DatabaseManager(DB_PATH)
        self.current_parsed = None
        self.current_archive_path = None

        self.sort_col = "data"
        self.sort_desc = True
        self._setup_styles()
        self._build_ui()
        self.refresh_years()
        self.refresh_suppliers()
        self._apply_current_year_month_defaults()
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
        toolbar_top = ttk.Frame(self, padding=(10, 8, 10, 4))
        toolbar_top.pack(fill=tk.X)

        ttk.Button(toolbar_top, text="📥 Importa File (XML / P7M / EML)", command=self.import_files).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar_top, text="📁 Importa Cartella", command=self.import_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar_top, text="📗 Esporta Excel (.xlsx)", command=self.export_excel).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar_top, text="📊 Esporta CSV", command=self.export_csv).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar_top, text="🗂️ Apri Cartella Archivio", command=self.open_archive_root).pack(side=tk.LEFT, padx=(0, 6))

        filter_bar = ttk.Frame(self, padding=(10, 2, 10, 8))
        filter_bar.pack(fill=tk.X)

        ttk.Label(filter_bar, text="Anno:").pack(side=tk.LEFT, padx=(0, 3))
        self.year_var = tk.StringVar(value="Tutti")
        self.year_combo = ttk.Combobox(filter_bar, textvariable=self.year_var, state="readonly", width=7)
        self.year_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.year_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(filter_bar, text="Mese:").pack(side=tk.LEFT, padx=(0, 3))
        self.month_label_to_code = {label: code for code, label in MESI_FILTRO}
        self.month_var = tk.StringVar(value="Tutti")
        self.month_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.month_var,
            values=[label for _, label in MESI_FILTRO],
            state="readonly",
            width=14,
        )
        self.month_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.month_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(filter_bar, text="Fornitore:").pack(side=tk.LEFT, padx=(0, 3))
        self.supplier_var = tk.StringVar(value="Tutti")
        self.supplier_combo = ttk.Combobox(filter_bar, textvariable=self.supplier_var, state="readonly", width=22)
        self.supplier_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.supplier_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(filter_bar, text="Formato:").pack(side=tk.LEFT, padx=(0, 3))
        self.format_var = tk.StringVar(value="Tutti")
        self.format_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.format_var,
            values=["Tutti", "XML", "XML.P7M"],
            state="readonly",
            width=9,
        )
        self.format_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.format_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(filter_bar, text="Stato:").pack(side=tk.LEFT, padx=(0, 3))
        self.seen_var = tk.StringVar(value="Tutti")
        self.seen_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.seen_var,
            values=["Tutti", "Nuove", "Viste"],
            state="readonly",
            width=9,
        )
        self.seen_combo.pack(side=tk.LEFT, padx=(0, 8))
        self.seen_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(filter_bar, text="Totale € da:").pack(side=tk.LEFT, padx=(0, 3))
        self.min_amt_var = tk.StringVar()
        self.min_amt_var.trace_add("write", lambda *args: self.refresh_list())
        ttk.Entry(filter_bar, textvariable=self.min_amt_var, width=8).pack(side=tk.LEFT, padx=(0, 4))

        ttk.Label(filter_bar, text="a:").pack(side=tk.LEFT, padx=(0, 3))
        self.max_amt_var = tk.StringVar()
        self.max_amt_var.trace_add("write", lambda *args: self.refresh_list())
        ttk.Entry(filter_bar, textvariable=self.max_amt_var, width=8).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(filter_bar, text="Cerca:").pack(side=tk.LEFT, padx=(0, 3))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self.refresh_list())
        ttk.Entry(filter_bar, textvariable=self.search_var, width=18).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(filter_bar, text="Pulisci", command=self.clear_filters).pack(side=tk.LEFT)

        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        left_frame = ttk.Frame(paned)
        paned.add(left_frame, weight=3)

        cols = ("id", "stato", "data", "numero", "fornitore", "formato", "allegato", "imponibile", "iva", "totale")
        self.tree = ttk.Treeview(left_frame, columns=cols, show="headings", selectmode="browse")
        self.tree.tag_configure("new_invoice", font=("Segoe UI", 9, "bold"), foreground="#0F172A", background="#EFF6FF")
        self.tree.tag_configure("seen_invoice", font=("Segoe UI", 9, "normal"), foreground="#475569", background="#FFFFFF")

        headings = {
            "id": ("ID", 40, tk.CENTER),
            "stato": ("Stato", 66, tk.CENTER),
            "data": ("Data", 86, tk.CENTER),
            "numero": ("Numero", 102, tk.W),
            "fornitore": ("Fornitore", 190, tk.W),
            "formato": ("Tipo", 64, tk.CENTER),
            "allegato": ("All.", 42, tk.CENTER),
            "imponibile": ("Imponibile", 90, tk.E),
            "iva": ("IVA", 76, tk.E),
            "totale": ("Totale", 96, tk.E),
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
        self.tree.bind("<space>", self._on_space_mark_seen)

        # --- PANNELLO DESTRO: Anteprima Fattura (in primo piano) + Dettaglio Righe ---
        right_frame = ttk.LabelFrame(paned, text=" Anteprima Fattura & Dettaglio Righe ", padding=8)
        paned.add(right_frame, weight=3)

        right_notebook = ttk.Notebook(right_frame)
        right_notebook.pack(fill=tk.BOTH, expand=True)

        invoice_tab = ttk.Frame(right_notebook)
        right_notebook.add(invoice_tab, text=" 📄 Anteprima Fattura ")

        self.invoice_sheet = InvoiceSheetCanvas(invoice_tab)
        self.invoice_sheet.pack(fill=tk.BOTH, expand=True)

        lines_tab = ttk.Frame(right_notebook, padding=(4, 6))
        right_notebook.add(lines_tab, text=" 📋 Righe Beni / Servizi ")

        line_cols = ("num", "descrizione", "qta", "prezzo", "iva", "totale")
        self.lines_tree = ttk.Treeview(lines_tab, columns=line_cols, show="headings", height=12)
        line_headings = {
            "num": ("#", 35, tk.CENTER),
            "descrizione": ("Descrizione", 240, tk.W),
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

        action_bar = ttk.Frame(right_frame)
        action_bar.pack(fill=tk.X, pady=(8, 0))

        ttk.Button(action_bar, text="🖨️ Stampa / Salva PDF", command=self.open_printable_html).pack(side=tk.LEFT, padx=(0, 6))
        self.btn_attachment = ttk.Button(action_bar, text="📎 Estrai Allegato", command=self.extract_embedded_attachment, state=tk.DISABLED)
        self.btn_attachment.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_bar, text="📂 Mostra File", command=self.reveal_archived_file).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_bar, text="🗑️ Elimina", command=self.delete_selected).pack(side=tk.RIGHT)
        self.btn_toggle_seen = ttk.Button(action_bar, text="✅ Segna Vista", command=self.toggle_seen_selected, state=tk.DISABLED)
        self.btn_toggle_seen.pack(side=tk.RIGHT, padx=(0, 6))
        ttk.Button(action_bar, text="🔄 Aggiorna Ora", command=self.launch_external_updater).pack(side=tk.RIGHT, padx=(0, 6))

        status_bar = ttk.Frame(self, padding=(10, 4))
        status_bar.pack(fill=tk.X)

        self.status_lbl = ttk.Label(status_bar, text="Pronto.")
        self.status_lbl.pack(side=tk.LEFT)

        self.totals_lbl = ttk.Label(status_bar, text="Fatture: 0 | Imponibile: 0,00 € | IVA: 0,00 € | Totale: 0,00 €", style="Total.TLabel")
        self.totals_lbl.pack(side=tk.RIGHT)

    def _apply_current_year_month_defaults(self):
        """Imposta all'avvio anno e mese correnti (se presenti), lasciando libertà di cambiarli."""
        now = datetime.now()
        cur_year = f"{now.year:04d}"
        cur_month_code = f"{now.month:02d}"

        available_years = list(self.year_combo["values"])
        if cur_year in available_years:
            self.year_var.set(cur_year)
        else:
            self.year_var.set("Tutti")

        month_label = next((lbl for code, lbl in MESI_FILTRO if code == cur_month_code), "Tutti")
        self.month_var.set(month_label)

    def _selected_month_code(self) -> str:
        return self.month_label_to_code.get(self.month_var.get(), "Tutti")

    def _parse_amount_input(self, raw_str: str) -> float | None:
        cleaned = raw_str.strip().replace("€", "").replace(" ", "").replace(",", ".")
        if not cleaned:
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None

    def _get_filtered_rows(self):
        supplier_val = self.supplier_var.get() if hasattr(self, "supplier_var") else "Tutti"
        format_val = self.format_var.get() if hasattr(self, "format_var") else "Tutti"
        min_amt = self._parse_amount_input(self.min_amt_var.get()) if hasattr(self, "min_amt_var") else None
        max_amt = self._parse_amount_input(self.max_amt_var.get()) if hasattr(self, "max_amt_var") else None

        seen_val = self.seen_var.get() if hasattr(self, "seen_var") else "Tutti"
        rows = list(self.db.query_fatture(
            self.search_var.get(),
            self.year_var.get(),
            self._selected_month_code(),
            supplier_val,
            format_val,
            min_amt,
            max_amt,
            seen_val,
        ))
        col_to_row_idx = {
            "id": 0,
            "stato": 12,
            "data": 1,
            "numero": 2,
            "fornitore": 3,
            "formato": 5,
            "allegato": 11,
            "imponibile": 6,
            "iva": 7,
            "totale": 8,
        }
        sort_idx = col_to_row_idx.get(self.sort_col, 1)
        rows.sort(
            key=lambda r: self._parse_sort_key(self.sort_col, r[sort_idx]),
            reverse=self.sort_desc,
        )
        return rows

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
            "stato": "Stato",
            "data": "Data",
            "numero": "Numero",
            "fornitore": "Fornitore",
            "formato": "Tipo",
            "allegato": "All.",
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
        self.format_var.set("Tutti")
        self.seen_var.set("Tutti")
        self.min_amt_var.set("")
        self.max_amt_var.set("")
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

    def _on_space_mark_seen(self, event=None):
        """Premendo la barra spaziatrice sulla fattura selezionata la segna come vista."""
        sel = self.tree.selection()
        if not sel:
            return "break"
        fid = int(self.tree.item(sel[0], "values")[0])
        row = self.db.get_by_id(fid)
        if not row:
            return "break"
        curr_seen = bool(row[17]) if len(row) > 17 else False
        if not curr_seen:
            self.db.set_seen_status(fid, 1)
            self._sync_seen_button_label(fid)
            self.refresh_list(preserve_fid=fid)
            self.status_lbl.config(text="Fattura segnata come vista (barra spaziatrice).")
        else:
            # Se era già vista e si ripreme spazio, la riapre come nuova da visionare
            self.db.set_seen_status(fid, 0)
            self._sync_seen_button_label(fid)
            self.refresh_list(preserve_fid=fid)
            self.status_lbl.config(text="Fattura reimpostata come nuova da visionare (barra spaziatrice).")
        return "break"

    def refresh_list(self, preserve_fid: int | None = None):
        if preserve_fid is None:
            sel = self.tree.selection()
            if sel:
                try:
                    preserve_fid = int(self.tree.item(sel[0], "values")[0])
                except Exception:
                    preserve_fid = None
        for item in self.tree.get_children():
            self.tree.delete(item)

        rows = self._get_filtered_rows()

        tot_imp = 0.0
        tot_iva = 0.0
        tot_gen = 0.0

        for r in rows:
            fid, data_doc, num, forn, piva, fmt, imp, iva, tot, _, _ = r[:11]
            has_att = bool(r[11]) if len(r) > 11 else False
            tot_imp += imp or 0.0
            tot_iva += iva or 0.0
            tot_gen += tot or 0.0
            is_seen = bool(r[12]) if len(r) > 12 else False
            row_tags = ("seen_invoice",) if is_seen else ("new_invoice",)
            self.tree.insert("", tk.END, values=(
                fid,
                "✔ Vista" if is_seen else "● NUOVA",
                data_doc,
                num,
                forn,
                fmt,
                "✔" if has_att else "",
                format_eur(imp),
                format_eur(iva),
                format_eur(tot),
            ), tags=row_tags)

        if preserve_fid is not None:
            for iid in self.tree.get_children(""):
                try:
                    if int(self.tree.item(iid, "values")[0]) == preserve_fid:
                        self.tree.selection_set(iid)
                        self.tree.focus(iid)
                        self.tree.see(iid)
                        break
                except Exception:
                    pass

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
            self.current_parsed = None
            self.invoice_sheet.render_invoice(None)
            self.btn_attachment.config(state=tk.DISABLED)
            messagebox.showwarning("File mancante", f"File archiviato non trovato su disco:\n{full_path}")
            return

        try:
            with open(full_path, "rb") as f:
                raw = f.read()
            xml_bytes = extract_xml_bytes_from_p7m(raw) if full_path.lower().endswith(".p7m") else raw
            parsed = parse_fatturapa(xml_bytes, os.path.basename(full_path))
            self.current_parsed = parsed

            for idx_line, line in enumerate(parsed["righe"], start=1):
                num_str = str(line["num"] or idx_line)
                qta_str = str(line["quantita"] or "1")
                iva_str = f"{str(line['aliquota_iva'] or '0').replace(',', '.')}%"
                self.lines_tree.insert("", tk.END, values=(
                    num_str,
                    str(line["descrizione"] or ""),
                    qta_str,
                    format_eur(line["prezzo_unitario"]),
                    iva_str,
                    format_eur(line["prezzo_totale"]),
                ))

            self.status_lbl.config(text=f"Fattura N° {parsed['numero']} del {format_date_it(parsed['data'])} — {parsed['fornitore']} ({rel_path})")
            try:
                self.invoice_sheet.render_invoice(parsed)
            except Exception:
                pass

            has_att_now = 1 if parsed["allegati"] else 0
            self.db.set_has_attachment(fid, has_att_now)
            cur_vals = list(self.tree.item(sel[0], "values"))
            if len(cur_vals) >= 10:
                cur_vals[6] = "✔" if has_att_now else ""
                self.tree.item(sel[0], values=tuple(cur_vals))
            self._sync_seen_button_label(fid)

            if parsed["allegati"]:
                self.btn_attachment.config(state=tk.NORMAL, text=f"📎 Estrai Allegato ({len(parsed['allegati'])})")
            else:
                self.btn_attachment.config(state=tk.DISABLED, text="📎 Nessun Allegato")

        except Exception as exc:
            self.current_parsed = None
            self.invoice_sheet.render_invoice(None)
            self.btn_attachment.config(state=tk.DISABLED)
            messagebox.showerror("Errore lettura", f"Errore durante la lettura della fattura:\n{exc}")

    def open_printable_html(self):
        if not self.current_parsed:
            messagebox.showwarning("Nessuna selezione", "Seleziona prima una fattura dall'elenco.")
            return

        tmp = tempfile.NamedTemporaryFile("w", delete=False, suffix=".html", encoding="utf-8")
        tmp.write(build_invoice_html(self.current_parsed))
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

    def _sync_seen_button_label(self, fid: int):
        row = self.db.get_by_id(fid)
        if not row or not hasattr(self, "btn_toggle_seen"):
            return
        is_seen = bool(row[17]) if len(row) > 17 else False
        self.btn_toggle_seen.config(
            state=tk.NORMAL,
            text="↩ Segna Nuova" if is_seen else "✅ Segna Vista",
        )

    def toggle_seen_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Nessuna selezione", "Seleziona prima una fattura dall'elenco.")
            return
        fid = int(self.tree.item(sel[0], "values")[0])
        row = self.db.get_by_id(fid)
        if not row:
            return
        curr_seen = bool(row[17]) if len(row) > 17 else False
        new_seen = 0 if curr_seen else 1
        self.db.set_seen_status(fid, new_seen)
        self._sync_seen_button_label(fid)
        self.refresh_list(preserve_fid=fid)
        self.status_lbl.config(text="Fattura segnata come già vista." if new_seen else "Fattura segnata come nuova da visionare.")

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
        self.invoice_sheet.render_invoice(None)
        for item in self.lines_tree.get_children():
            self.lines_tree.delete(item)
        self.refresh_years()
        self.refresh_suppliers()
        self.refresh_list()
        self.status_lbl.config(text="Fattura eliminata.")

    def exit_for_update(self):
        """Chiude eventuali file temporanei e l'app così il .exe si sblocca per l'aggiornamento."""
        try:
            if sys.platform == "win32":
                os.startfile(BASE_DIR)
        except OSError:
            pass
        self.destroy()

    def launch_external_updater(self):
        """Avvia FattureUpdater.exe esterno, chiude l'app per sbloccare il .exe e lo riavvia aggiornato."""
        if not getattr(sys, "frozen", False):
            messagebox.showinfo("Modalità script", "L'aggiornamento automatico tramite FattureUpdater.exe è disponibile nell'eseguibile .exe compilato.")
            return

        target_exe = os.path.abspath(sys.executable)
        candidates = [
            os.path.join(BASE_DIR, "NuovaVersione", "FatturePECViewer.exe"),
            os.path.join(BASE_DIR, "FatturePECViewer_nuovo.exe"),
        ]
        found_source = None
        for cand in candidates:
            if os.path.exists(cand) and os.path.abspath(cand) != target_exe:
                found_source = cand
                break

        if not found_source:
            chosen = filedialog.askopenfilename(
                title="Seleziona il nuovo file FatturePECViewer.exe da installare",
                initialdir=BASE_DIR,
                filetypes=[("Eseguibile Windows (*.exe)", "*.exe")],
            )
            if not chosen:
                return
            found_source = os.path.abspath(chosen)

        if found_source == target_exe:
            messagebox.showwarning("Stesso file", "Seleziona un file .exe nuovo (ad esempio dentro 'NuovaVersione') diverso dall'eseguibile in esecuzione.")
            return

        updater_exe = os.path.join(BASE_DIR, "FattureUpdater.exe")
        if not os.path.exists(updater_exe):
            messagebox.showwarning(
                "FattureUpdater.exe non trovato",
                f"Non ho trovato FattureUpdater.exe in:\n{BASE_DIR}\n\nAssicurati di aver estratto anche FattureUpdater.exe dallo ZIP di GitHub.",
            )
            return

        try:
            subprocess.Popen(
                [updater_exe, str(os.getpid()), target_exe, found_source],
                cwd=BASE_DIR,
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS,
            )
        except Exception as exc:
            messagebox.showerror("Errore aggiornamento", f"Impossibile avviare l'aggiornatore esterno:\n{exc}")
            return

        self.destroy()

    def export_csv(self):
        rows = self._get_filtered_rows()
        if not rows:
            messagebox.showwarning("Nessun dato", "Non ci sono fatture da esportare con i filtri attuali.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Esporta elenco fatture in CSV",
            defaultextension=".csv",
            initialfile="Riepilogo_Fatture_PEC.csv",
            filetypes=[("File CSV", "*.csv")],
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

    def export_excel(self):
        rows = self._get_filtered_rows()
        if not rows:
            messagebox.showwarning("Nessun dato", "Non ci sono fatture da esportare con i filtri attuali.")
            return

        if not HAS_OPENPYXL:
            messagebox.showwarning("Libreria mancante", "Modulo openpyxl non presente: uso esportazione CSV.")
            self.export_csv()
            return

        save_path = filedialog.asksaveasfilename(
            title="Esporta in Excel (.xlsx) con Riepilogo Fornitori",
            defaultextension=".xlsx",
            initialfile="Contabilita_Fatture_PEC.xlsx",
            filetypes=[("Cartella di lavoro Excel (*.xlsx)", "*.xlsx")],
        )
        if not save_path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Elenco Fatture"

        header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=10)
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        thin_side = Side(style="thin", color="CBD5E1")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        headers = ["ID", "Data", "Numero", "Fornitore", "Partita IVA", "Formato", "Imponibile (€)", "IVA (€)", "Totale (€)", "Causale", "Percorso Archivio"]
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center" if col_idx in (1, 2, 6) else "left", vertical="center")
            c.border = cell_border
        ws.freeze_panes = "A2"

        supplier_agg: dict[str, dict] = {}
        for idx, r in enumerate(rows, start=2):
            fid, data_doc, num, forn, piva, fmt, imp, iva, tot, rel_path, causale = r
            imp_v = float(imp or 0.0)
            iva_v = float(iva or 0.0)
            tot_v = float(tot or 0.0)

            ws.append([fid, data_doc, num, forn, piva, fmt, imp_v, iva_v, tot_v, causale, rel_path])
            for col_idx in range(1, 12):
                cell = ws.cell(row=idx, column=col_idx)
                cell.border = cell_border
                if idx % 2 == 1:
                    cell.fill = zebra_fill
                if col_idx in (7, 8, 9):
                    cell.number_format = "#,##0.00 €"
                    cell.alignment = Alignment(horizontal="right")
                elif col_idx in (1, 2, 6):
                    cell.alignment = Alignment(horizontal="center")

            key = forn or "Sconosciuto"
            if key not in supplier_agg:
                supplier_agg[key] = {"piva": piva or "", "count": 0, "imp": 0.0, "iva": 0.0, "tot": 0.0}
            supplier_agg[key]["count"] += 1
            supplier_agg[key]["imp"] += imp_v
            supplier_agg[key]["iva"] += iva_v
            supplier_agg[key]["tot"] += tot_v

        last_row = len(rows) + 1
        tot_row = last_row + 1
        ws.cell(row=tot_row, column=4, value="TOTALE GENERALE").font = Font(bold=True)
        for col_idx, col_let in ((7, "G"), (8, "H"), (9, "I")):
            c = ws.cell(row=tot_row, column=col_idx, value=f"=SUM({col_let}2:{col_let}{last_row})")
            c.font = Font(bold=True)
            c.number_format = "#,##0.00 €"
            c.fill = total_fill
            c.border = cell_border

        col_widths = [7, 13, 18, 34, 18, 11, 16, 15, 17, 36, 40]
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

        ws_sup = wb.create_sheet(title="Riepilogo per Fornitore")
        sup_headers = ["Fornitore", "Partita IVA", "N° Fatture", "Imponibile (€)", "IVA (€)", "Totale (€)"]
        ws_sup.append(sup_headers)
        for col_idx in range(1, len(sup_headers) + 1):
            c = ws_sup.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.border = cell_border
        ws_sup.freeze_panes = "A2"

        sorted_sups = sorted(supplier_agg.items(), key=lambda item: item[1]["tot"], reverse=True)
        for s_idx, (sup_name, info) in enumerate(sorted_sups, start=2):
            ws_sup.append([sup_name, info["piva"], info["count"], round(info["imp"], 2), round(info["iva"], 2), round(info["tot"], 2)])
            for col_idx in range(1, 7):
                cell = ws_sup.cell(row=s_idx, column=col_idx)
                cell.border = cell_border
                if col_idx in (4, 5, 6):
                    cell.number_format = "#,##0.00 €"
                    cell.alignment = Alignment(horizontal="right")
                elif col_idx == 3:
                    cell.alignment = Alignment(horizontal="center")

        sup_widths = [38, 18, 13, 17, 16, 18]
        for i, w in enumerate(sup_widths, start=1):
            ws_sup.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

        wb.save(save_path)
        messagebox.showinfo(
            "Esportazione Excel completata",
            f"File Excel salvato in:\n{save_path}\n\nInclude i fogli:\n• Elenco Fatture\n• Riepilogo per Fornitore",
        )


if __name__ == "__main__":
    app = FattureApp()
    app.mainloop()
