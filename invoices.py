"""Lectura de la Commercial Invoice (CI): estado del Ship To, BOL (Air Waybill) y carrier.

La pestana Inbonds ya no existe: los PDF de BOL y de Commercial Invoice se suben juntos en "Contactos y DATE".
Una CI no trae contacto (nombre, correo, telefono), solo BOL, estado, carrier y Consignee Number.
"""
from __future__ import annotations

import re

import fitz  # PyMuPDF
import pytesseract
from PIL import Image

import bol_generator as bg
import contact_extractor as ce
import contact_review as cr
import destinations
import service_levels as sl


def pdf_kind(content: bytes) -> str:
    """'ci' si las primeras paginas tienen texto de Commercial Invoice, si no 'bol'."""
    doc = fitz.open(stream=content, filetype="pdf")
    try:
        for index in range(min(3, len(doc))):
            text = doc[index].get_text("text").lower()
            if "commercial invoice" in text or "air waybill" in text or "iec technologies" in text:
                return "ci"
    finally:
        doc.close()
    return "bol"


def state_from_lines(lines: tuple[str, ...] | list[str]) -> tuple[str, str, str]:
    """(estado, zip, como) a partir de las lineas del Ship To de una Commercial Invoice.

    Entiende "DALLAS, TX 75201" y las provincias de Canada ("Mississauga, ON L5N 8E9").
    ``como`` es "code" (escrito), "fixed" (corregido por una confusion de OCR, p. ej. 0/O),
    "zip" (deducido del codigo postal) o "name" (nombre completo, p. ej. Puerto Rico).
    """
    rows = [re.sub(r"\s+", " ", line).strip() for line in lines if line and line.strip()]
    for row in reversed(rows):
        for regex in (ce.STATE_RE, ce.CA_POSTAL_RE):
            match = regex.search(row.upper() if regex is ce.CA_POSTAL_RE else row)
            if not match:
                continue
            code, fixed = ce._fix_state_token(match.group(1))
            if code:
                return code, (match.group(2) if regex is ce.STATE_RE else ""), "fixed" if fixed else "code"
    for row in reversed(rows):
        match = ce.ZIP_RE.search(row)
        if match:
            code = sl.state_from_zip(match.group(1))
            if code:
                return code, match.group(1), "zip"
    state = sl.state_from_name("\n".join(rows))
    return (state, "", "name") if state else ("", "", "")


def ship_to_box(words: list[tuple[str, float, float, float, float]], width: float, height: float):
    """Caja (x0, y0, x1, y1) del bloque SHIP TO de una Commercial Invoice, o None si no se ve.

    ``words`` = (texto, x0, y0, x1, y1). El bloque va desde la etiqueta "SHIP TO" hasta la fila
    "HEART ORDER NO" y, a la derecha, hasta la columna "SOLD TO" / "SHIP VIA".
    """
    def tok(text: str) -> str:
        return re.sub(r"[^a-z]", "", text.lower())

    ordered = sorted(words, key=lambda w: (round(w[2] / 6), w[1]))
    label = None
    for index, word in enumerate(ordered[:-1]):
        nxt = ordered[index + 1]
        same_line = abs(nxt[2] - word[2]) < max(8.0, 0.8 * (word[4] - word[2]))
        if tok(word[0]) == "ship" and tok(nxt[0]) == "to" and same_line and word[1] < 0.5 * width:
            label = word  # si hubiera varios, vale el de mas abajo
    if label is None:
        return None
    sold = [w[1] for w in words if tok(w[0]) in ("sold", "via") and w[1] > label[1] + 0.15 * width]
    right = (min(sold) - 6) if sold else 0.55 * width
    heart = [w[2] for w in words if tok(w[0]) == "heart" and w[2] > label[4]]
    bottom = (min(heart) - 4) if heart else label[2] + 0.30 * height
    return (max(0.0, label[1] - 24), max(0.0, label[2] - 14), min(width, right), min(height, bottom))


def ci_ship_to_capture(content: bytes, page_number: int, dpi: int = 150) -> bytes:
    """JPEG con solo el Ship To de la pagina de la Commercial Invoice (si no lo ubica, la parte de arriba)."""
    import io

    doc = fitz.open(stream=content, filetype="pdf")
    try:
        page = doc[page_number - 1]
        top = fitz.Rect(0, 0, page.rect.width, page.rect.height * 0.55)
        pix = page.get_pixmap(clip=top, dpi=dpi, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        scale = dpi / 72
        native = [w for w in page.get_text("words") if w[1] < top.y1]
        if len(native) >= 15:
            words = [(w[4], w[0] * scale, w[1] * scale, w[2] * scale, w[3] * scale) for w in native]
        else:  # pagina escaneada: se lee con OCR solo la parte de arriba
            data = pytesseract.image_to_data(img, config="--psm 6", output_type=pytesseract.Output.DICT)
            words = []
            for text, left, upper, width, height, conf in zip(
                data["text"], data["left"], data["top"], data["width"], data["height"], data["conf"]
            ):
                try:
                    keep = text.strip() and float(conf) >= 25
                except (TypeError, ValueError):
                    keep = False
                if keep:
                    words.append((text, float(left), float(upper), float(left + width), float(upper + height)))
        box = ship_to_box(words, img.width, img.height)
        if box:
            img = img.crop(tuple(int(v) for v in box))
        if img.width > 900:
            img = img.resize((900, int(img.height * 900 / img.width)), Image.LANCZOS)
        buffer = io.BytesIO()
        img.save(buffer, format="JPEG", quality=85)
        return buffer.getvalue()
    except Exception:
        return b""
    finally:
        doc.close()


def contacts_from_invoice(name: str, content: bytes) -> list[cr.Contact]:
    """Un Contact (solo BOL, estado y carrier) por cada Air Waybill de la Commercial Invoice."""
    contacts: list[cr.Contact] = []
    for record in bg.extract_basic_records(content):
        rule, state = destinations.destination_state(record.ship_to_lines)
        if rule:
            zip_code, how = "", ""  # Mexico / Latinoamerica: Laredo (TX) o Miami (FL), como en la pestana 1
        else:
            state, zip_code, how = state_from_lines(record.ship_to_lines)
        contact = cr.Contact(
            key=record.air_waybill, bol=record.air_waybill, source_file=name, pages=[record.source_page],
            carrier_sources={k: v for k, v in (("pdf", record.source_format), ("file", cr.carrier_from_filename(name))) if v},
            state=state, zip_code=zip_code,
            consignee=destinations.consignee_number(record.ship_to_lines),
            agreement={"state": 1.0, "bol": 1.0},
        )
        if rule:
            contact.reasons.append(f"destination_{rule}")
        elif how == "zip":
            contact.reasons.append("state_from_zip")
        elif how == "name":
            contact.reasons.append("state_from_name")
        elif how == "fixed":
            contact.reasons.append("state_fixed")
        cr.set_carrier(contact)
        contact.ocr = {"state": state, "bol": contact.bol}
        contacts.append(contact)
    return contacts


def read_invoices(files: list[tuple[str, bytes]]) -> tuple[list[cr.Contact], list[tuple[str, bytes]]]:
    """Separa los PDF: devuelve (contactos de las Commercial Invoice, PDF que son BOL para el lector de contactos).

    Una CI nunca lleva nombre, correo ni telefono, asi que se clasifica solo por BOL y estado. Si un PDF no se puede
    abrir se deja entre los BOL para que el lector de BOL reporte el error como siempre.
    """
    contacts: list[cr.Contact] = []
    bols: list[tuple[str, bytes]] = []
    for name, content in files:
        try:
            kind = pdf_kind(content)
        except Exception:
            kind = "bol"
        if kind == "ci":
            found = contacts_from_invoice(name, content)
            if found:
                for contact in found:
                    cr.classify(contact, None, need_contact=False)
                contacts.extend(found)
                continue
        bols.append((name, content))
    return contacts, bols
