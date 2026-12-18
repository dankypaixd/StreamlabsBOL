"""Pestana "Contactos y DATE": lee Ship To Attention de los BOL (y el estado de las Commercial Invoice), se revisa en una
tabla editable y se exporta DATE."""
from __future__ import annotations

import hashlib
import inspect
import re
import shutil
from dataclasses import dataclass
from typing import Callable

import pandas as pd
import streamlit as st

import contact_extractor as ce
import contact_memory
import contact_review as cr
import date_export as de
import dims_compare
import invoices
import service_levels as sl
import ui_style

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PAGE_SIZE = 8  # tarjetas por pagina en Dudosos e Incompletos

TEXT: dict[str, dict[str, str]] = {
    "es": {
        "tab_contacts": "Leer contactos de BOL",
        "ct_heading": "Contacto y service level desde el BOL",
        "ct_intro": (
            "Lee el bloque “Ship To Attention” (nombre, correo y teléfono) y el estado del Ship To de cada "
            "Bill of Lading, calcula el service level y prepara el Excel para importar."
        ),
        "ct_upload_pdfs": "Sube los PDF de los BOL (puedes subir varios)",
        "ct_ready": "READY DATE (opcional, MM/DD/YY HHMM)",
        "ct_ready_help": (
            "Ejemplo: 11/19/26 1356. Va al Excel (Pickup Date, Time y Close Time), se usa para calcular la entrega "
            "que ves en pantalla (cut-off 0800–1700) y para el mensaje LEFT PLANT. Si lo dejas vacío, esos campos quedan en blanco."
        ),
        "ct_ready_invalid": "El READY DATE no es válido. Usa el formato 11/19/26 1356.",
        "ct_push_warn": (
            "⚠️ El READY DATE es a las {time}, después de las 17:00 (fuera del cut-off): "
            "la entrega se está corriendo (push) un día."
        ),
        "ct_pod": "POD DATE TIME (opcional)",
        "ct_pod_help": "Ejemplo: 11/20/26 0800. Solo sirve para armar el mensaje ARRIVED AT que copias; no va al Excel de importar.",
        "ct_weekday": "Con día de la semana",
        "ct_weekday_help": "Agrega el día al mensaje, ej. SATURDAY 11/07/26 10:44.",
        "ct_filename": "Nombre del archivo (opcional)",
        "ct_filename_help": "Si lo dejas vacío, el archivo se guarda con el READY DATE.",
        "ct_download_name": "Se guardará como: {name}",
        "ct_carrier": "Carrier",
        "ct_read": "Leer BOL",
        "ct_reading": "Leyendo {name}...",
        "ct_no_tesseract": (
            "Falta Tesseract OCR en el servidor. Agrega un archivo packages.txt con tesseract-ocr y "
            "tesseract-ocr-eng en la raíz del repositorio y vuelve a desplegar."
        ),
        "ct_files_changed": "Los archivos cambiaron. Presiona “Leer BOL” para procesarlos.",
        "ct_done": "Se leyeron {contacts} BOL en {pages} páginas.",
        "ct_skipped": "Páginas omitidas porque no son un BOL: {items}",
        "ct_metric_ok": "🟢 Sin error",
        "ct_metric_doubt": "🟡 Dudosos",
        "ct_metric_fail": "🔴 Incompletos",
        "ct_metric_confirmed": "✔ Confirmados",
        "ct_legend": "Cajas en la captura: azul = nombre, verde = correo, naranja = teléfono, morado = estado, rojo = BOL.",
        "ct_sec_fail": "🔴 Incompletos: faltan datos o el formato no es válido",
        "ct_sec_doubt": "🟡 Dudosos: revisa contra la captura",
        "ct_sec_ok": "🟢 Sin error: las lecturas coinciden y el formato es válido",
        "ct_sec_confirmed": "✔ Confirmados",
        "ct_none": "Ninguno.",
        "ct_page": "Página",
        "ct_name": "Nombre",
        "ct_email": "Correo",
        "ct_phone": "Teléfono (dígitos y +)",
        "ct_state": "Estado",
        "ct_bol": "BOL",
        "ct_read_by_ocr": "Lo que leyó: {name} · {email} · {phone} · {state}",
        "ct_before_memory": "Antes de aplicar lo conocido decía: {items}",
        "ct_service": "Service level: {service}",
        "ct_service_ready": "Service level: {service} · READY DATE: {date} · {time}",
        "ct_service_none": "Elige el estado para calcular el service level.",
        "ct_confirm": "Confirmar",
        "ct_undo": "Deshacer",
        "ct_confirmed_badge": "✔ Confirmado",
        "ct_need_state_bol": "Para confirmar hace falta el BOL y un estado válido.",
        "ct_confirm_all_ok": "Confirmar todos los verdes",
        "ct_view_one": "Ver captura y editar uno",
        "ct_pick": "Elige un BOL",
        "ct_col_bol": "BOL",
        "ct_col_name": "Nombre",
        "ct_col_email": "Correo",
        "ct_col_phone": "Teléfono",
        "ct_col_state": "Estado",
        "ct_col_service": "Service",
        "ct_col_ready_date": "Fecha ready",
        "ct_col_ready_time": "Hora ready",
        "ct_col_status": "Estado de lectura",
        "ct_export_heading": "Excel para importar",
        "ct_include_attention": "Incluir el Ship To Attention (nombre, correo y teléfono) en la hoja DATE",
        "ct_include_attention_help": "Si lo desmarcas, Consignee Contact, Consignee Phone y Consignee Email salen vacíos.",
        "ct_include_delivery": "Incluir la fecha de entrega en la hoja DATE",
        "ct_include_delivery_help": (
            "Scheduled Delivery Date y Time. La fecha se calcula con el READY DATE y el service level de cada BOL "
            "(días hábiles, cut-off 0800–1700) y la hora sale 1600. Puedes cambiarla abajo, en la tabla."
        ),
        "ct_delivery_all": "Fecha de entrega para todos los BOL (opcional, MM/DD/YY)",
        "ct_delivery_all_help": "Si la escribes, todos los BOL llevan esa fecha en vez de la calculada. Después puedes cambiar alguno en la tabla.",
        "ct_delivery_all_invalid": "La fecha de entrega para todos no es válida. Usa el formato 11/27/26.",
        "ct_delivery_need_ready": "Escribe el READY DATE arriba para que la fecha de entrega se calcule sola (o escríbela a mano).",
        "ct_delivery_hint": "Toca una fecha de la columna «{col}» para cambiarla. Las que cambies se conservan aunque cambies el READY DATE.",
        "ct_delivery_changed": "{count} fecha(s) de entrega cambiadas a mano: {items}",
        "ct_delivery_reset": "Volver a calcular todas las fechas de entrega",
        "ct_delivery_invalid": "Fecha de entrega no válida en: {items}. Usa el formato 11/27/26 (o déjala en blanco).",
        "ct_col_delivery": "Fecha de entrega",
        "ct_col_delivery_help": "MM/DD/YY. Si la dejas en blanco, ese BOL sale sin fecha de entrega.",
        "ct_include_service": "Incluir el service level en la hoja DATE",
        "ct_include_service_help": "Si lo desmarcas, la columna Service sale vacía.",
        "ct_deduped": "BOL repetidos: ya estaban en la lista y se dejó un solo registro de cada uno ({items}).",
        "ct_only_verified": "Solo incluir nombre, correo y teléfono de los verdes y confirmados",
        "ct_only_verified_help": (
            "Los dudosos e incompletos sin confirmar salen con esos tres campos vacíos para que no se "
            "importe un dato sin revisar. Desmárcalo para exportar también lo leído en los dudosos."
        ),
        "ct_pending_warn": "Sin confirmar: {doubt} dudosos y {fail} incompletos.",
        "ct_no_service_warn": "Sin service level por falta de estado: {items}",
        "ct_no_carrier_warn": "Sin carrier (BEX/VRP), no se puede poner el Shipper Number: {items}",
        "ct_download_date": "Descargar la hoja DATE",
        "ct_need_ready": "Corrige el READY DATE (o déjalo vacío) para poder descargar.",
        "ct_files_changed_dims": "Cambiaste los archivos o el DIMS. Presiona “Leer BOL” para procesarlos de nuevo.",
        "ct_memory_error": "No se pudo guardar el aprendizaje ahora; se reintentará la próxima vez.",
        "ct_row_count": "{count} filas en DATE.",
        "r_empty_block": "El bloque Ship To Attention está vacío en el PDF: nombre, correo y teléfono salen en blanco.",
        "r_missing:bol": "No se pudo leer el número de BOL.",
        "r_missing:name": "Falta el nombre.",
        "r_missing:email": "Falta el correo.",
        "r_missing:phone": "Falta el teléfono (no aparece en el PDF o no se leyó).",
        "r_missing:state": "No se encontró el estado del Ship To.",
        "r_invalid:name": "El nombre no parece válido.",
        "r_invalid:email": "El correo no tiene un formato válido.",
        "r_invalid:phone": "El teléfono no tiene un largo razonable.",
        "r_invalid:state": "El estado no está en la lista de service levels.",
        "r_email_by_name": "El correo se eligió entre lecturas parecidas porque coincide con el nombre.",
        "r_email_near_edge": "El correo llega al borde del recuadro: pudo cortarse.",
        "r_ambiguous_glyph": "El correo tiene una I/l que el OCR puede confundir (p. ej. Imco / lmco): compáralo con la captura.",
        "r_name_odd": "El nombre trae números o “/” (tal como está impreso): decide si lo dejas así.",
        "r_state_fixed": "El código de estado se corrigió por una confusión típica del OCR (p. ej. 0/O).",
        "r_state_from_zip": "El estado no estaba escrito: se dedujo del código postal.",
        "r_state_from_name": "El estado no estaba como código: se tomó del nombre escrito.",
        "r_state_zip_mismatch": "El estado no coincide con el código postal.",
        "r_destination_mexico": "Destino en México: se entrega en Laredo, TX (como en la pestaña 1).",
        "r_destination_latam": "Destino en Latinoamérica: se entrega en Miami, FL (como en la pestaña 1).",
        "r_destination_unsure": "Las lecturas no se pusieron de acuerdo sobre si el destino es México/Latinoamérica: revisa la captura.",
        "r_tracking_mismatch": "El BOL del encabezado no coincide con el de la fila Tracking No.",
        "r_tracking_mismatch_values": "El BOL del encabezado no coincide con la fila Tracking No, que dice {tracking}: puede ser una mala lectura de un dígito en uno de los dos.",
        "r_tracking_other": "La fila Tracking No dice {tracking}, otro número que no se parece al BOL (no cuenta como error).",
        "r_bol_snapped": "El BOL se ajustó al más parecido que está en el DIMS.",
        "r_bol_similar": "Este BOL se parece al {bol}, que ya está en la lista: puede ser una mala lectura de un dígito.",
        "r_bol_alt": "El OCR dudó entre este BOL y el {bol}: revisa el dígito que cambia.",
        "ct_use_bol": "Usar {bol}",
        "r_bol_not_in_data": "Este BOL no está en el DIMS.",
        "r_carrier_mismatch": "El carrier no coincide entre el PDF, el DIMS y el nombre del archivo: revisa cuál es.",
        "r_carrier_unknown": "No se pudo saber si es BEX o VRP: elige el carrier para poner el Shipper Number.",
        "r_memory_fix:email": "El correo se corrigió con uno ya confirmado antes.",
        "r_memory_fix:domain": "El dominio del correo se corrigió con uno ya confirmado antes.",
        "r_memory_fix:name": "El nombre se corrigió con el ya confirmado para ese correo.",
        "r_memory_fix:phone": "El teléfono se corrigió con el ya confirmado para ese correo.",
        "r_memory_fix:state": "El estado se corrigió con el ya confirmado para ese código postal.",
        "r_memory_exact": "Coincide exactamente con un contacto confirmado antes.",
        "r_pages_disagree": "Las dos páginas del BOL no coinciden en: {field}.",
        "r_lowagree": "Las lecturas del OCR no coinciden entre sí en: {field}.",
        "f_name": "nombre", "f_email": "correo", "f_phone": "teléfono", "f_state": "estado",
        "f_bol": "BOL", "f_phone_prefix": "prefijo del teléfono",
    },
    "en": {
        "tab_contacts": "Read BOL contacts",
        "ct_heading": "Contact and service level from the BOL",
        "ct_intro": (
            "Reads the “Ship To Attention” block (name, email and phone) and the Ship To state of each "
            "Bill of Lading, calculates the service level and prepares the import Excel."
        ),
        "ct_upload_pdfs": "Upload the BOL PDFs (you can upload several)",
        "ct_ready": "READY DATE (optional, MM/DD/YY HHMM)",
        "ct_ready_help": (
            "Example: 11/19/26 1356. Goes to the Excel (Pickup Date, Time and Close Time), is used to compute the delivery "
            "shown on screen (0800–1700 cut-off) and for the LEFT PLANT message. If you leave it empty, those fields stay blank."
        ),
        "ct_ready_invalid": "The READY DATE is not valid. Use the format 11/19/26 1356.",
        "ct_push_warn": (
            "⚠️ The READY DATE is at {time}, after 17:00 (outside the cut-off): "
            "the delivery is being pushed one day."
        ),
        "ct_pod": "POD DATE TIME (optional)",
        "ct_pod_help": "Example: 11/20/26 0800. Only used to build the ARRIVED AT message you copy; it does not go to the import Excel.",
        "ct_weekday": "With weekday",
        "ct_weekday_help": "Adds the day to the message, e.g. SATURDAY 11/07/26 10:44.",
        "ct_filename": "File name (optional)",
        "ct_filename_help": "If you leave it empty, the file is saved with the READY DATE.",
        "ct_download_name": "It will be saved as: {name}",
        "ct_carrier": "Carrier",
        "ct_read": "Read BOLs",
        "ct_reading": "Reading {name}...",
        "ct_no_tesseract": (
            "Tesseract OCR is missing on the server. Add a packages.txt file with tesseract-ocr and "
            "tesseract-ocr-eng at the repository root and redeploy."
        ),
        "ct_files_changed": "The files changed. Press “Read BOLs” to process them.",
        "ct_done": "Read {contacts} BOLs from {pages} pages.",
        "ct_skipped": "Pages skipped because they are not a BOL: {items}",
        "ct_metric_ok": "🟢 No error",
        "ct_metric_doubt": "🟡 Doubtful",
        "ct_metric_fail": "🔴 Incomplete",
        "ct_metric_confirmed": "✔ Confirmed",
        "ct_legend": "Boxes in the capture: blue = name, green = email, orange = phone, purple = state, red = BOL.",
        "ct_sec_fail": "🔴 Incomplete: data missing or invalid format",
        "ct_sec_doubt": "🟡 Doubtful: check against the capture",
        "ct_sec_ok": "🟢 No error: reads agree and the format is valid",
        "ct_sec_confirmed": "✔ Confirmed",
        "ct_none": "None.",
        "ct_page": "Page",
        "ct_name": "Name",
        "ct_email": "Email",
        "ct_phone": "Phone (digits and +)",
        "ct_state": "State",
        "ct_bol": "BOL",
        "ct_read_by_ocr": "OCR read: {name} · {email} · {phone} · {state}",
        "ct_before_memory": "Before applying known data it said: {items}",
        "ct_service": "Service level: {service}",
        "ct_service_ready": "Service level: {service} · READY DATE: {date} · {time}",
        "ct_service_none": "Pick the state to calculate the service level.",
        "ct_confirm": "Confirm",
        "ct_undo": "Undo",
        "ct_confirmed_badge": "✔ Confirmed",
        "ct_need_state_bol": "To confirm, the BOL and a valid state are required.",
        "ct_confirm_all_ok": "Confirm all green",
        "ct_view_one": "View capture and edit one",
        "ct_pick": "Pick a BOL",
        "ct_col_bol": "BOL",
        "ct_col_name": "Name",
        "ct_col_email": "Email",
        "ct_col_phone": "Phone",
        "ct_col_state": "State",
        "ct_col_service": "Service",
        "ct_col_ready_date": "Ready date",
        "ct_col_ready_time": "Ready time",
        "ct_col_status": "Read status",
        "ct_export_heading": "Excel to import",
        "ct_include_attention": "Include the Ship To Attention (name, email and phone) in the DATE sheet",
        "ct_include_attention_help": "If unchecked, Consignee Contact, Consignee Phone and Consignee Email are left empty.",
        "ct_include_delivery": "Include the delivery date in the DATE sheet",
        "ct_include_delivery_help": (
            "Scheduled Delivery Date and Time. The date is computed from the READY DATE and each BOL's service level "
            "(business days, cut-off 0800–1700) and the time is 1600. You can change it below, in the table."
        ),
        "ct_delivery_all": "Delivery date for all BOLs (optional, MM/DD/YY)",
        "ct_delivery_all_help": "If you type one, every BOL gets that date instead of the computed one. You can still change individual rows in the table.",
        "ct_delivery_all_invalid": "The delivery date for all is not valid. Use the format 11/27/26.",
        "ct_delivery_need_ready": "Type the READY DATE above so the delivery date is computed automatically (or type it by hand).",
        "ct_delivery_hint": "Tap a date in the \"{col}\" column to change it. Your changes are kept even if you change the READY DATE.",
        "ct_delivery_changed": "{count} delivery date(s) changed by hand: {items}",
        "ct_delivery_reset": "Recalculate all delivery dates",
        "ct_delivery_invalid": "Invalid delivery date in: {items}. Use the format 11/27/26 (or leave it empty).",
        "ct_col_delivery": "Delivery date",
        "ct_col_delivery_help": "MM/DD/YY. If left empty, that BOL goes without a delivery date.",
        "ct_include_service": "Include the service level in the DATE sheet",
        "ct_include_service_help": "If unchecked, the Service column is left empty.",
        "ct_deduped": "Repeated BOLs: they were already in the list, so only one record of each was kept ({items}).",
        "ct_only_verified": "Only include name, email and phone for green and confirmed rows",
        "ct_only_verified_help": (
            "Unconfirmed doubtful and incomplete rows leave those three fields empty so that nothing "
            "unreviewed gets imported. Uncheck to also export what was read for doubtful rows."
        ),
        "ct_pending_warn": "Unconfirmed: {doubt} doubtful and {fail} incomplete.",
        "ct_no_service_warn": "No service level because the state is missing: {items}",
        "ct_no_carrier_warn": "No carrier (BEX/VRP), the Shipper Number cannot be set: {items}",
        "ct_download_date": "Download the DATE sheet",
        "ct_need_ready": "Fix the READY DATE (or leave it empty) to enable the download.",
        "ct_files_changed_dims": "The files or the DIMS changed. Press “Read BOLs” to process them again.",
        "ct_memory_error": "Could not save what was learned right now; it will be retried next time.",
        "ct_row_count": "{count} rows in DATE.",
        "r_empty_block": "The Ship To Attention block is empty in the PDF: name, email and phone are left blank.",
        "r_missing:bol": "The BOL number could not be read.",
        "r_missing:name": "Name is missing.",
        "r_missing:email": "Email is missing.",
        "r_missing:phone": "Phone is missing (not in the PDF or not read).",
        "r_missing:state": "The Ship To state was not found.",
        "r_invalid:name": "The name does not look valid.",
        "r_invalid:email": "The email format is not valid.",
        "r_invalid:phone": "The phone length is not reasonable.",
        "r_invalid:state": "The state is not in the service level list.",
        "r_email_by_name": "The email was picked among similar reads because it matches the name.",
        "r_email_near_edge": "The email reaches the edge of the box: it may be cut off.",
        "r_ambiguous_glyph": "The email has an I/l that OCR can confuse (e.g. Imco / lmco): compare it with the capture.",
        "r_name_odd": "The name has digits or “/” (as printed): decide whether to keep it that way.",
        "r_state_fixed": "The state code was fixed for a typical OCR confusion (e.g. 0/O).",
        "r_state_from_zip": "The state was not written: it was deduced from the ZIP code.",
        "r_state_from_name": "The state was not a code: it was taken from the written name.",
        "r_state_zip_mismatch": "The state does not match the ZIP code.",
        "r_destination_mexico": "Destination in Mexico: delivered in Laredo, TX (same as tab 1).",
        "r_destination_latam": "Destination in Latin America: delivered in Miami, FL (same as tab 1).",
        "r_destination_unsure": "The reads disagree on whether the destination is Mexico/Latin America: check the capture.",
        "r_tracking_mismatch": "The header BOL does not match the Tracking No row.",
        "r_tracking_mismatch_values": "The header BOL does not match the Tracking No row, which says {tracking}: one of the two may have a misread digit.",
        "r_tracking_other": "The Tracking No row says {tracking}, a different number that does not look like the BOL (not counted as an error).",
        "r_bol_snapped": "The BOL was adjusted to the closest one in the DIMS.",
        "r_bol_similar": "This BOL looks like {bol}, which is already in the list: it may be a one-digit misread.",
        "r_bol_alt": "The OCR hesitated between this BOL and {bol}: check the digit that differs.",
        "ct_use_bol": "Use {bol}",
        "r_bol_not_in_data": "This BOL is not in the DIMS.",
        "r_carrier_mismatch": "The carrier differs between the PDF, the DIMS and the file name: check which one it is.",
        "r_carrier_unknown": "Could not tell whether it is BEX or VRP: choose the carrier to set the Shipper Number.",
        "r_memory_fix:email": "The email was corrected with one confirmed before.",
        "r_memory_fix:domain": "The email domain was corrected with one confirmed before.",
        "r_memory_fix:name": "The name was corrected with the one confirmed for that email.",
        "r_memory_fix:phone": "The phone was corrected with the one confirmed for that email.",
        "r_memory_fix:state": "The state was corrected with the one confirmed for that ZIP.",
        "r_memory_exact": "Exactly matches a contact confirmed before.",
        "r_pages_disagree": "The two pages of the BOL disagree on: {field}.",
        "r_lowagree": "The OCR reads do not agree with each other on: {field}.",
        "f_name": "name", "f_email": "email", "f_phone": "phone", "f_state": "state",
        "f_bol": "BOL", "f_phone_prefix": "phone prefix",
    },
}


# ---------------------------------------------------------------- textos V10
# Lo nuevo (y lo que cambia) se suma a TEXT: las claves repetidas toman el valor de aqui.
_V10: dict[str, dict[str, str]] = {
    "es": {
        "tab_contacts": "Contactos y DATE",
        "ct_heading": "Contactos y Excel DATE",
        "ct_intro": (
            "Sube los BOL o las Commercial Invoice, revisa los contactos y descarga el Excel para importar. "
            "Todo se aplica al escribir: no hace falta dar Enter."
        ),
        "ct_s1": "1 · Archivos",
        "ct_s2": "2 · Fechas",
        "ct_s3": "3 · Qué lleva el Excel",
        "ct_s4": "4 · Revisa los contactos",
        "ct_s5": "5 · Descarga",
        "ct_upload_pdfs": "Sube los PDF: BOL o Commercial Invoice (puedes subir varios)",
        "ct_read": "Leer PDF",
        "ct_files_changed": "Los archivos cambiaron. Presiona “Leer PDF” para procesarlos.",
        "ct_files_changed_dims": "Los archivos o el DIMS cambiaron. Presiona “Leer PDF” para procesarlos.",
        "ct_done": "Se leyeron {contacts} BOL en {pages} páginas.",
        "ct_pod_help": (
            "Ejemplo: 11/20/26 0800. Arma el mensaje ARRIVED AT. Si lo escribes y es después de las 17:00, "
            "la entrega también se corre (push) un día. No va al Excel de importar."
        ),
        "ct_ready_help": (
            "Ejemplo: 11/19/26 1356. Va al Excel (Pickup Date, Time y Close Time) y calcula la entrega "
            "(cut-off 0800–1700) y el mensaje LEFT PLANT. Si lo dejas vacío, esos campos quedan en blanco."
        ),
        "ct_push_pod": (
            "⚠️ El POD es a las {time}, después de las 17:00 (fuera del cut-off): "
            "la entrega se está corriendo (push) un día."
        ),
        "ct_sw_help": "Cada interruptor agrega o quita esa columna en el Excel (el resto se queda igual).",
        "ct_include_inbd": "Inbonds: poner INBD en Priority Code",
        "ct_include_inbd_help": "Si está activo, la columna Priority Code (FK) lleva INBD en cada línea que va al Excel.",
        "ct_include_consignee": "Consignee No.",
        "ct_include_consignee_help": "Si está apagado, la columna Consignee Number (T) queda vacía en cada línea.",
        "ct_include_attention": "Ship To Attention (nombre, correo, teléfono)",
        "ct_include_attention_help": "Si está apagado, Consignee Contact, Consignee Phone y Consignee Email quedan vacíos.",
        "ct_only_verified": "Solo contactos revisados (verdes y confirmados)",
        "ct_include_service": "Service level",
        "ct_include_delivery": "Fecha de entrega",
        "ct_mark_all": "Marcar todas",
        "ct_unmark_all": "Quitar todas",
        "ct_invert_all": "Invertir",
        "ct_recalc": "Recalcular service y entrega",
        "ct_include_card": "Incluir en el Excel",
        "ct_col_include": "Incluir",
        "ct_col_carrier": "Carrier",
        "ct_col_priority": "Priority Code",
        "ct_col_consignee": "Consignee No.",
        "ct_col_service": "Service",
        "ct_col_delivery": "Fecha de entrega",
        "ct_grid_hint": (
            "Las tablas se pueden editar (cambia una celda o pega desde otro Excel) y se aplica solo. "
            "Lo que escribes a mano no se guarda como aprendizaje hasta que lo confirmes."
        ),
        "ct_summary": "{rows} filas en el Excel · {skipped} sin marcar · INBD: {inbd} · Consignee No.: {consignee}",
        "ct_yes": "sí",
        "ct_no": "no",
        "ct_no_rows": "No hay filas marcadas: marca al menos una para descargar.",
        "ct_no_capture": "Sin captura (se leyó el texto del PDF).",
        "ct_kind_ci": "Commercial Invoice: solo trae BOL, estado y carrier (no trae contacto).",
    },
    "en": {
        "tab_contacts": "Contacts and DATE",
        "ct_heading": "Contacts and DATE Excel",
        "ct_intro": (
            "Upload the BOLs or Commercial Invoices, review the contacts and download the Excel to import. "
            "Everything applies as you type: no need to press Enter."
        ),
        "ct_s1": "1 · Files",
        "ct_s2": "2 · Dates",
        "ct_s3": "3 · What goes in the Excel",
        "ct_s4": "4 · Review the contacts",
        "ct_s5": "5 · Download",
        "ct_upload_pdfs": "Upload the PDFs: BOL or Commercial Invoice (you can upload several)",
        "ct_read": "Read PDFs",
        "ct_files_changed": "The files changed. Press “Read PDFs” to process them.",
        "ct_files_changed_dims": "The files or the DIMS changed. Press “Read PDFs” to process them.",
        "ct_done": "Read {contacts} BOLs from {pages} pages.",
        "ct_pod_help": (
            "Example: 11/20/26 0800. Builds the ARRIVED AT message. If you type it and it is after 17:00, "
            "the delivery is also pushed one day. It does not go to the import Excel."
        ),
        "ct_ready_help": (
            "Example: 11/19/26 1356. It goes to the Excel (Pickup Date, Time and Close Time) and sets the delivery "
            "(cut-off 0800–1700) and the LEFT PLANT message. If left empty, those fields stay blank."
        ),
        "ct_push_pod": (
            "⚠️ The POD is at {time}, after 17:00 (outside the cut-off): "
            "the delivery is being pushed one day."
        ),
        "ct_sw_help": "Each switch adds or removes that column in the Excel (everything else stays the same).",
        "ct_include_inbd": "Inbonds: put INBD in Priority Code",
        "ct_include_inbd_help": "When on, the Priority Code column (FK) carries INBD on every line that goes to the Excel.",
        "ct_include_consignee": "Consignee No.",
        "ct_include_consignee_help": "When off, the Consignee Number column (T) is left empty on every line.",
        "ct_include_attention": "Ship To Attention (name, email, phone)",
        "ct_include_attention_help": "When off, Consignee Contact, Consignee Phone and Consignee Email are left empty.",
        "ct_only_verified": "Only reviewed contacts (green and confirmed)",
        "ct_include_service": "Service level",
        "ct_include_delivery": "Delivery date",
        "ct_mark_all": "Tick all",
        "ct_unmark_all": "Untick all",
        "ct_invert_all": "Invert",
        "ct_recalc": "Recalculate service and delivery",
        "ct_include_card": "Include in the Excel",
        "ct_col_include": "Include",
        "ct_col_carrier": "Carrier",
        "ct_col_priority": "Priority Code",
        "ct_col_consignee": "Consignee No.",
        "ct_col_service": "Service",
        "ct_col_delivery": "Delivery date",
        "ct_grid_hint": (
            "The tables can be edited (change a cell or paste from another Excel) and it applies by itself. "
            "What you type by hand is not learned until you confirm it."
        ),
        "ct_summary": "{rows} rows in the Excel · {skipped} unticked · INBD: {inbd} · Consignee No.: {consignee}",
        "ct_yes": "yes",
        "ct_no": "no",
        "ct_no_rows": "No rows are ticked: tick at least one to download.",
        "ct_no_capture": "No capture (the PDF text was read).",
        "ct_kind_ci": "Commercial Invoice: it only has BOL, state and carrier (no contact).",
    },
}
for _lang, _texts in _V10.items():
    TEXT[_lang].update(_texts)


# ------------------------------------------------------------------ utilidades


@st.cache_resource(show_spinner=False)
def get_memory() -> contact_memory.ContactMemory:
    try:
        secrets = dict(st.secrets)
    except Exception:  # sin secrets.toml
        secrets = {}
    return contact_memory.from_secrets(secrets)


def _wk(key: str) -> str:
    """Clave segura para widgets."""
    return re.sub(r"\W+", "_", key)


def _numeric(value: str) -> tuple[int, str]:
    digits = re.sub(r"\D", "", value)
    return (int(digits) if digits else 10**18, value)


def _reason_text(t: Callable[..., str], reason: str) -> str:
    if reason.startswith("bol_similar:"):
        return t("r_bol_similar", bol=reason.split(":", 1)[1])
    if reason.startswith("bol_alt:"):
        return t("r_bol_alt", bol=reason.split(":", 1)[1])
    if reason.startswith("tracking_mismatch:"):
        return t("r_tracking_mismatch_values", tracking=reason.split(":", 1)[1])
    if reason.startswith("tracking_other:"):
        return t("r_tracking_other", tracking=reason.split(":", 1)[1])
    if ":" in reason and reason.split(":", 1)[0] in ("pages_disagree", "lowagree"):
        kind, field = reason.split(":", 1)
        return t(f"r_{kind}", field=t(f"f_{field}"))
    key = f"r_{reason}"
    try:
        return t(key)
    except KeyError:
        return reason


def _state_options() -> list[str]:
    return [""] + sorted(sl.load_table())


def _state_label(code: str) -> str:
    if not code:
        return "—"
    days = sl.service_days(code)
    return f"{code} ({days}D)" if days is not None else code


def ready_parts(ready: str) -> tuple[str, str]:
    """'11/19/26 1356' -> ('11/19/26', '1356'); ('', '') si no hay READY DATE."""
    parts = (ready or "").split()
    return (parts[0], parts[1]) if len(parts) == 2 else ("", "")


def ready_columns(t: Callable[..., str], ready: str) -> dict[str, str]:
    """Las dos columnas de las tablas con la fecha y la hora del READY DATE (ninguna si no hay READY DATE)."""
    date, hour = ready_parts(ready)
    return {t("ct_col_ready_date"): date, t("ct_col_ready_time"): hour} if date else {}


def _service_text(t: Callable[..., str], state: str, ready: str) -> str:
    service = sl.service_label(state)
    if not service:
        return t("ct_service_none")
    date, hour = ready_parts(ready)
    if date:
        return t("ct_service_ready", service=service, date=date, time=hour)
    return t("ct_service", service=service)


def _current_status(contact: cr.Contact) -> str:
    return "confirmed" if contact.confirmed else contact.status


def _is_trusted(contact: cr.Contact) -> bool:
    return contact.confirmed or contact.status == "ok"


def _learn(contacts: list[cr.Contact]) -> None:
    memory = get_memory()
    rows = []
    for contact in contacts:
        if contact.learned or not _is_trusted(contact):
            continue
        if not (ce.valid_name(contact.name) and ce.valid_email(contact.email) and ce.valid_phone(contact.phone)):
            continue
        rows.append({"name": contact.name, "email": contact.email, "phone": contact.phone,
                     "state": contact.state, "zip_code": contact.zip_code})
        contact.learned = True
    if rows and memory.learn(rows):
        memory.save_async()


# ----------------------------------------------------------------- entrada en vivo

# Con Streamlit >= 1.64 lo que se escribe se aplica tras una pausa corta (sin Enter ni salir del campo).
# En una version mas vieja el campo se comporta como siempre.
LIVE: dict[str, str] = {"live": "400ms"} if "live" in inspect.signature(st.text_input).parameters else {}


def _job() -> dict | None:
    return st.session_state.get("ct_job")


def _bump_grid() -> None:
    """Tabla nueva en la siguiente corrida: lo hecho fuera de ella (botones, tarjeta) no debe pelear con sus ediciones."""
    st.session_state["ct_grid_gen"] = st.session_state.get("ct_grid_gen", 0) + 1


def _is_invoice(job: dict, key: str) -> bool:
    return key in job.get("invoice", ())


def _clean(value: object) -> str:
    """Texto de una celda de la tabla ('' si esta vacia)."""
    if value is None or (not isinstance(value, (str, bool)) and pd.isna(value)):
        return ""
    return str(value).strip()


# ------------------------------------------------------------------- acciones


def _confirm(key: str) -> None:
    job = _job()
    if not job or key not in job["contacts"]:
        return
    contact: cr.Contact = job["contacts"][key]
    invoice = _is_invoice(job, key)  # una Commercial Invoice no trae contacto: solo BOL, estado y carrier
    k, ss = _wk(key), st.session_state
    if not invoice:
        contact.name = re.sub(r"\s+", " ", ss.get(f"ct_name_{k}", contact.name) or "").strip()
        contact.email = (ss.get(f"ct_email_{k}", contact.email) or "").strip()
        contact.phone = ce.normalize_phone(ss.get(f"ct_phone_{k}", contact.phone) or "")
    contact.state = ss.get(f"ct_state_{k}", contact.state) or ""
    contact.bol = (ss.get(f"ct_bol_{k}", contact.bol) or "").strip()
    if not contact.bol or not sl.normalize_state(contact.state):
        contact.error = "ct_need_state_bol"
        return
    contact.error = ""
    chosen = ss.get(f"ct_carrier_{k}", contact.carrier) or ""
    if chosen in de.SHIPPER_NUMBER:  # lo eligio una persona: ya no hay duda de carrier
        contact.carrier = chosen
        contact.reasons = [r for r in contact.reasons if not r.startswith("carrier_")]
    cr.reclassify(contact, None if invoice else get_memory(), need_contact=not invoice)
    contact.confirmed = True
    if not invoice:
        ss[f"ct_phone_{k}"] = contact.phone
        contact.learned = False
        _learn([contact])
    removed = cr.merge_duplicate_bol(job["contacts"], contact)  # un BOL corregido a uno que ya estaba: queda uno solo
    if removed:
        job.setdefault("deduped", []).extend(removed)
    _bump_grid()


def use_bol(widget_key: str, bol: str) -> None:
    """Pone en el campo BOL de la tarjeta el que se sugiere (el usuario sigue teniendo que confirmar)."""
    st.session_state[widget_key] = bol


def similar_bol_buttons(t: Callable[..., str], contact: cr.Contact, *, prefix: str, key_k: str, k: str) -> None:
    """Un boton "Usar {BOL}" por cada BOL sugerido (el otro valor que dudo el OCR o uno parecido de la lista)."""
    shown: set[str] = set()
    for reason in contact.reasons:
        if reason.startswith(("bol_similar:", "bol_alt:")):
            bol = reason.split(":", 1)[1]
            if bol in shown:
                continue
            shown.add(bol)
            st.button(
                t("ct_use_bol", bol=bol), key=f"{k}_use_{bol}", on_click=use_bol, args=(f"{prefix}_bol_{key_k}", bol),
            )


def _undo(key: str) -> None:
    job = _job()
    if job and key in job["contacts"]:
        job["contacts"][key].confirmed = False
        _bump_grid()


def _confirm_all_ok() -> None:
    job = _job()
    if not job:
        return
    greens = [c for c in job["contacts"].values() if not c.confirmed and c.status == "ok"]
    for contact in greens:
        contact.confirmed = True
    _learn([c for c in greens if not _is_invoice(job, c.key)])
    _bump_grid()


def _set_include(keys: list[str], mode: str) -> None:
    """Marca, quita o invierte el check de varias filas a la vez (`mode`: all | none | invert)."""
    job = _job()
    if not job:
        return
    include: dict[str, bool] = job["include"]
    for key in keys:
        include[key] = True if mode == "all" else False if mode == "none" else not include.get(key, True)
    _bump_grid()


def _set_card_include(key: str, widget_key: str) -> None:
    """El check "Incluir en el Excel" de una tarjeta (la tabla lo lee de la misma lista)."""
    job = _job()
    if job and key in job["contacts"]:
        job["include"][key] = bool(st.session_state.get(widget_key, True))
        _bump_grid()


def _paged(t: Callable[..., str], items: list[cr.Contact], group: str) -> list[cr.Contact]:
    if len(items) <= PAGE_SIZE:
        return items
    pages = (len(items) + PAGE_SIZE - 1) // PAGE_SIZE
    page = st.number_input(t("ct_page"), 1, pages, 1, key=f"ct_page_{group}")
    start = (int(page) - 1) * PAGE_SIZE
    return items[start:start + PAGE_SIZE]


def _pick_labels(items: list[cr.Contact]) -> dict[str, str]:
    """Llave del contacto -> "BOL · archivo" (si se repite, se le agrega la llave)."""
    labels: dict[str, str] = {}
    for contact in items:
        label = f"{contact.bol or contact.key} · {contact.source_file}"
        labels[contact.key] = label if label not in labels.values() else f"{label} ({contact.key})"
    return labels


def _recalc(prefix: str) -> None:
    """Vuelve a calcular el service level y la fecha de entrega de todas las filas (borra lo escrito a mano)."""
    job = _job()
    if job:
        job["service_over"] = {}
    _reset_delivery(prefix)
    _bump_grid()


# --------------------------------------------------------------------- tarjeta


def _forget_card(key: str) -> None:
    """Olvida lo escrito en la tarjeta de un contacto (cambio en la tabla): al abrirla muestra los valores actuales."""
    k = _wk(key)
    for field in ("name", "email", "phone", "state", "bol", "carrier"):
        st.session_state.pop(f"ct_{field}_{k}", None)


def _card(t: Callable[..., str], contact: cr.Contact, ready: str, *, ns: str, job: dict) -> None:
    """Captura, razones y campos para corregir un BOL: confirmar, deshacer, usar un BOL sugerido."""
    k = f"{ns}_{_wk(contact.key)}"
    key_k = _wk(contact.key)  # claves que leen los callbacks
    invoice = _is_invoice(job, contact.key)
    with st.container(border=True):
        head = f"**{contact.bol or contact.key}** · {contact.source_file} · p. {', '.join(map(str, contact.pages))}"
        top, include_box = st.columns([3, 1.3], vertical_alignment="center")
        top.markdown(head)
        include_key = f"ct_inc_{k}"
        st.session_state[include_key] = bool(job["include"].get(contact.key, True))  # la tabla y la tarjeta comparten el check
        include_box.checkbox(t("ct_include_card"), key=include_key, on_change=_set_card_include, args=(contact.key, include_key))
        left, right = st.columns([1.15, 1])
        with left:
            if invoice and not contact.capture and contact.source_file in job.get("files", {}):
                # solo el Ship To; se genera al mostrar la tarjeta (no para los 70+ verdes)
                try:
                    contact.capture = invoices.ci_ship_to_capture(job["files"][contact.source_file], contact.pages[0])
                except Exception:
                    contact.capture = b""
            if contact.capture:
                st.image(contact.capture, width="stretch")
            elif invoice:
                st.caption(t("ct_no_capture"))
            if invoice:
                st.caption(t("ct_kind_ci"))
            else:
                st.caption(
                    t("ct_read_by_ocr",
                      name=contact.ocr.get("name") or "—", email=contact.ocr.get("email") or "—",
                      phone=contact.ocr.get("phone") or "—", state=contact.ocr.get("state") or "—")
                )
            if contact.fixes:
                st.caption(t("ct_before_memory", items=", ".join(f"{f}: {v}" for f, v in contact.fixes.items())))
            for reason in contact.reasons:
                if reason == "memory_exact":
                    st.caption("✅ " + _reason_text(t, reason))
                else:
                    st.caption("• " + _reason_text(t, reason))
        with right:
            if not invoice:
                for field, label, initial in (
                    ("name", "ct_name", contact.name), ("email", "ct_email", contact.email),
                    ("phone", "ct_phone", contact.phone),
                ):
                    st.session_state.setdefault(f"ct_{field}_{key_k}", initial)
                    st.text_input(t(label), key=f"ct_{field}_{key_k}", **LIVE)
            options = _state_options()
            current = sl.normalize_state(contact.state)
            st.session_state.setdefault(f"ct_state_{key_k}", current if current in options else "")
            state = st.selectbox(t("ct_state"), options, format_func=_state_label, key=f"ct_state_{key_k}")
            st.session_state.setdefault(f"ct_bol_{key_k}", contact.bol)
            st.text_input(t("ct_bol"), key=f"ct_bol_{key_k}", **LIVE)
            similar_bol_buttons(t, contact, prefix="ct", key_k=key_k, k=k)
            carriers = ["", *de.SHIPPER_NUMBER]
            st.session_state.setdefault(f"ct_carrier_{key_k}", contact.carrier if contact.carrier in carriers else "")
            st.selectbox(
                t("ct_carrier"), carriers, format_func=lambda c: f"{c} ({de.SHIPPER_NUMBER[c]})" if c else "—",
                key=f"ct_carrier_{key_k}",
            )
            st.caption(_service_text(t, state, ready))
            if contact.error:
                st.error(t(contact.error))
            if contact.confirmed:
                st.success(t("ct_confirmed_badge"))
                st.button(t("ct_undo"), key=f"{k}_undo", on_click=_undo, args=(contact.key,))
            else:
                st.button(t("ct_confirm"), key=f"{k}_ok", type="primary", on_click=_confirm, args=(contact.key,))


# ------------------------------------------------------------------ la tabla


@dataclass(frozen=True)
class Options:
    """Los interruptores de "Qué lleva el Excel"."""
    inbd: bool = False
    consignee: bool = True
    attention: bool = True
    only_verified: bool = True
    service: bool = True
    delivery: bool = False


def _cols(t: Callable[..., str]) -> dict[str, str]:
    return {
        "include": t("ct_col_include"), "bol": t("ct_col_bol"), "name": t("ct_col_name"),
        "email": t("ct_col_email"), "phone": t("ct_col_phone"), "state": t("ct_col_state"),
        "carrier": t("ct_col_carrier"), "service": t("ct_col_service"), "priority": t("ct_col_priority"),
        "consignee": t("ct_col_consignee"), "delivery": t("ct_col_delivery"),
    }


def _table(t: Callable[..., str], contacts: list[cr.Contact], ready: str = "") -> pd.DataFrame:
    """Tabla simple de solo lectura (BOL, contacto, estado, service); se usa en pruebas y para mostrar listas."""
    return pd.DataFrame([{
        t("ct_col_bol"): c.bol, t("ct_col_name"): c.name, t("ct_col_email"): c.email,
        t("ct_col_phone"): c.phone, t("ct_col_state"): c.state, t("ct_col_service"): sl.service_label(c.state),
    } for c in contacts])


def _grid_frame(
    t: Callable[..., str], items: list[cr.Contact], job: dict, opts: Options, delivery_by_bol: dict[str, str],
) -> pd.DataFrame:
    """Una fila por contacto de un grupo (el indice es la llave del contacto). Lo que un interruptor apaga sale en blanco."""
    cols = _cols(t)
    service_over: dict[str, str] = job.get("service_over", {})
    rows = []
    for c in items:
        row = {
            cols["include"]: bool(job["include"].get(c.key, True)),
            cols["bol"]: c.bol,
            cols["name"]: c.name if opts.attention else "",
            cols["email"]: c.email if opts.attention else "",
            cols["phone"]: c.phone if opts.attention else "",
            cols["state"]: sl.normalize_state(c.state) or c.state,
            cols["carrier"]: c.carrier if c.carrier in de.SHIPPER_NUMBER else None,
            cols["service"]: (service_over.get(c.key, sl.service_label(c.state)) if opts.service else ""),
            cols["priority"]: de.PRIORITY_INBOND if opts.inbd else "",
            cols["consignee"]: c.consignee if opts.consignee else "",
        }
        if opts.delivery:
            row[cols["delivery"]] = delivery_by_bol.get(c.bol, "")
        rows.append(row)
    return pd.DataFrame(rows, index=[c.key for c in items])


def _grid_config(t: Callable[..., str], opts: Options) -> tuple[dict, list[str]]:
    """Configuracion de columnas y columnas bloqueadas (las calculadas y las que un interruptor apago)."""
    cols = _cols(t)
    # anchos en pixeles para que entren las 10 columnas de siempre sin barra lateral (con mas interruptores se desliza)
    config = {
        cols["include"]: st.column_config.CheckboxColumn(cols["include"], width=68),
        cols["bol"]: st.column_config.TextColumn(cols["bol"], width=84),
        cols["name"]: st.column_config.TextColumn(cols["name"], width=128),
        cols["email"]: st.column_config.TextColumn(cols["email"], width=186),
        cols["phone"]: st.column_config.TextColumn(cols["phone"], width=124),
        cols["state"]: st.column_config.TextColumn(cols["state"], width=78, max_chars=3),
        cols["carrier"]: st.column_config.SelectboxColumn(cols["carrier"], options=list(de.SHIPPER_NUMBER), width=80),
        cols["service"]: st.column_config.TextColumn(cols["service"], width=78, max_chars=3),
        cols["priority"]: st.column_config.TextColumn(cols["priority"], width=108),
        cols["consignee"]: st.column_config.TextColumn(cols["consignee"], width=118),
    }
    if opts.delivery:
        config[cols["delivery"]] = st.column_config.TextColumn(
            cols["delivery"], help=t("ct_col_delivery_help"), max_chars=10, width=120,
        )
    locked = [cols["priority"]]  # el Priority Code sale del interruptor de Inbonds
    for on, field in ((opts.attention, "name"), (opts.attention, "email"), (opts.attention, "phone"),
                      (opts.service, "service"), (opts.consignee, "consignee")):
        if not on:
            locked.append(cols[field])
    return config, locked


def _grid_order(t: Callable[..., str], opts: Options) -> list[str]:
    """Columnas que se ven: las que un interruptor apaga se esconden (siguen en la tabla, solo no estorban)."""
    cols = _cols(t)
    order = ["include", "bol"]
    if opts.attention:
        order += ["name", "email", "phone"]
    order += ["state", "carrier"]
    if opts.service:
        order.append("service")
    if opts.inbd:
        order.append("priority")
    if opts.consignee:
        order.append("consignee")
    if opts.delivery:
        order.append("delivery")
    return [cols[field] for field in order]


def _normalizer(field: str) -> Callable[[str], str]:
    if field == "name":
        return lambda v: re.sub(r"\s+", " ", v).strip()
    if field == "phone":
        return lambda v: ce.normalize_phone(v) if v else ""
    if field == "state":
        return lambda v: sl.normalize_state(v) or v.upper()
    return lambda v: v.strip()


def _apply_edits(
    t: Callable[..., str], job: dict, shown: pd.DataFrame, edited: pd.DataFrame, opts: Options, *,
    ready: str, delivery_base: dict[str, str],
) -> tuple[bool, list[str]]:
    """Pasa a los contactos lo que se cambio en la tabla. Devuelve (cambio algo que mueve el estado, fechas no validas).

    Solo se toca lo que la persona cambio en esa celda; una columna apagada por un interruptor nunca se escribe.
    Un dato escrito a mano se reclasifica, pero no se manda a la memoria hasta que se confirme en la revision.
    """
    cols = _cols(t)
    contacts: dict[str, cr.Contact] = job["contacts"]
    include: dict[str, bool] = job["include"]
    service_over: dict[str, str] = job.setdefault("service_over", {})
    delivery_over: dict[str, str] = st.session_state.setdefault("ct_delivery_over", {})
    identity = [("bol", True), ("name", opts.attention), ("email", opts.attention), ("phone", opts.attention), ("state", True)]
    dirty: dict[str, cr.Contact] = {}
    bol_changed: list[cr.Contact] = []
    invalid: list[str] = []
    service_before = dict(service_over)

    for key in shown.index:
        contact = contacts.get(key)
        if contact is None or key not in edited.index:
            continue
        before, after = shown.loc[key], edited.loc[key]

        if bool(after[cols["include"]]) != bool(before[cols["include"]]):
            include[key] = bool(after[cols["include"]])

        for field, enabled in identity:
            col = cols[field]
            if not enabled or _clean(after[col]) == _clean(before[col]):
                continue
            new = _normalizer(field)(_clean(after[col]))
            if new != getattr(contact, field):
                setattr(contact, field, new)
                dirty[key] = contact
                if field == "bol":
                    bol_changed.append(contact)

        col = cols["carrier"]
        if _clean(after[col]) != _clean(before[col]):
            new = _clean(after[col]).upper()
            new = new if new in de.SHIPPER_NUMBER else ""
            if new != contact.carrier:
                contact.carrier = new
                contact.reasons = [r for r in contact.reasons if not r.startswith("carrier_")]

        col = cols["consignee"]
        if opts.consignee and _clean(after[col]) != _clean(before[col]):
            contact.consignee = _clean(after[col])

        col = cols["service"]
        if opts.service and _clean(after[col]) != _clean(before[col]):
            typed = _clean(after[col]).upper()
            if typed == sl.service_label(contact.state):
                service_over.pop(key, None)  # igual a la calculada: deja de ser un cambio a mano
            else:
                service_over[key] = typed

        col = cols["delivery"]
        if opts.delivery and col in edited.columns and _clean(after[col]) != _clean(before[col]):
            text = _clean(after[col])
            fixed = de.format_delivery(text, ready)
            if text and not fixed:
                invalid.append(contact.bol)
            final = fixed if fixed or not text else text
            if final != delivery_base.get(contact.bol, ""):
                delivery_over[contact.bol] = final
            else:
                delivery_over.pop(contact.bol, None)

    memory = get_memory()
    for key, contact in dirty.items():
        invoice = _is_invoice(job, key)
        contact.error = ""
        cr.reclassify(contact, None if invoice else memory, need_contact=not invoice)
        contact.learned = True  # escrito a mano en la tabla: no se aprende hasta que lo confirmen en la revision
        _forget_card(key)
    for contact in bol_changed:
        removed = cr.merge_duplicate_bol(contacts, contact)
        if removed:
            job.setdefault("deduped", []).extend(removed)
    # Un dato de identidad cambia el estado de lectura y un service level cambia la fecha calculada: hay que
    # volver a dibujar lo de arriba (contadores, fechas) con lo nuevo.
    return bool(dirty) or service_over != service_before, invalid


def _table_block(
    t: Callable[..., str], job: dict, items: list[cr.Contact], group: str, *,
    opts: Options, ready: str, push: bool, delivery_base: dict[str, str], delivery_map: dict[str, str],
) -> tuple[bool, list[str]]:
    """Tabla editable de un grupo (Sin error o Confirmados) con su check "Incluir" y los botones para varias filas.

    Devuelve (algo cambio el estado de un contacto, fechas de entrega no validas). Su llave solo cambia cuando
    algo se mueve por fuera de ella (botones, tarjetas, interruptores), para no perder lo que se esta editando.
    """
    ss = st.session_state
    keys = [c.key for c in items]
    shown = _grid_frame(t, items, job, opts, delivery_map)
    config, locked = _grid_config(t, opts)
    basis = "|".join([
        group, ready, str(push), str(ss.get("ct_grid_gen", 0)), str(ss.get("ct_delivery_gen", 0)),
        "".join("1" if flag else "0" for flag in (
            opts.inbd, opts.consignee, opts.attention, opts.only_verified, opts.service, opts.delivery,
        )),
        *keys, *(f"{b}={v}" for b, v in sorted(delivery_base.items())),
    ])
    grid_key = f"ct_grid_{group}_{hashlib.sha1(basis.encode()).hexdigest()[:10]}"
    ss[f"ct_grid_key_{group}"] = grid_key
    edited = st.data_editor(
        shown, key=grid_key, hide_index=True, width="stretch", num_rows="fixed",
        column_config=config, column_order=_grid_order(t, opts), disabled=locked,
    )
    moved, bad_dates = _apply_edits(t, job, shown, edited, opts, ready=ready, delivery_base=delivery_base)
    if bad_dates:
        st.warning(t("ct_delivery_invalid", items=", ".join(bad_dates[:20])))
    buttons = st.columns(4 if group == "ok" else 3)
    buttons[0].button(t("ct_mark_all"), key=f"ct_mark_{group}", on_click=_set_include, args=(keys, "all"), width="stretch")
    buttons[1].button(t("ct_unmark_all"), key=f"ct_unmark_{group}", on_click=_set_include, args=(keys, "none"), width="stretch")
    buttons[2].button(t("ct_invert_all"), key=f"ct_invert_{group}", on_click=_set_include, args=(keys, "invert"), width="stretch")
    if group == "ok":
        buttons[3].button(t("ct_confirm_all_ok"), key="ct_confirm_all", on_click=_confirm_all_ok, width="stretch")
    return moved, bad_dates


def _pick_one(
    t: Callable[..., str], job: dict, items: list[cr.Contact], ready: str, *, ns: str, pick_key: str,
) -> None:
    """"Ver captura y editar uno": elige un BOL de la tabla de arriba y abre su tarjeta."""
    labels = _pick_labels(items)
    ss = st.session_state
    if pick_key in ss and ss[pick_key] not in labels.values():
        del ss[pick_key]  # el BOL elegido ya cambio de grupo: vuelve al primero de la lista
    with st.expander(t("ct_view_one")):
        chosen = st.selectbox(t("ct_pick"), list(labels.values()), key=pick_key)
        picked = next(key for key, text in labels.items() if text == chosen)
        _card(t, job["contacts"][picked], ready, ns=ns, job=job)


# ------------------------------------------------------------------- exportar


def _shipments(
    job: dict, only_verified: bool, *, included_only: bool = True,
) -> tuple[list[de.ShipmentRow], dict[str, list[str]]]:
    """Una fila por BOL de los PDF (el DIMS ya no decide que filas lleva el Excel).

    Con `included_only` solo cuentan las filas con el check puesto en la tabla.
    """
    by_bol: dict[str, cr.Contact] = {}
    for contact in job["contacts"].values():
        if included_only and not job["include"].get(contact.key, True):
            continue
        current = by_bol.get(contact.bol)
        if current is None or (contact.confirmed and not current.confirmed):
            by_bol[contact.bol] = contact
    notes: dict[str, list[str]] = {"no_state": [], "no_carrier": []}
    rows: list[de.ShipmentRow] = []
    service_over: dict[str, str] = job.get("service_over", {})
    for bol in sorted(by_bol, key=_numeric):
        if not bol:
            continue  # un PDF sin BOL legible no tiene fila (sale en rojo para corregirlo)
        contact = by_bol[bol]
        carrier = contact.carrier if contact.carrier in de.SHIPPER_NUMBER else ""
        use = _is_trusted(contact) or not only_verified
        rows.append(de.ShipmentRow(
            bol=bol,
            name=contact.name if use else "", email=contact.email if use else "", phone=contact.phone if use else "",
            state=contact.state, carrier=carrier, consignee=contact.consignee,
            service=service_over.get(contact.key),
        ))
        if not sl.normalize_state(contact.state):
            notes["no_state"].append(bol)
    notes["no_carrier"] = [r.bol for r in rows if not r.carrier]
    return rows, notes


def push_warning(t: Callable[..., str], ready: str, pod: str = "") -> None:
    """Aviso cuando el READY DATE (o el POD, si se escribio) cae despues de las 17:00: la entrega se corre un dia habil."""
    if sl.is_after_cutoff(ready):
        st.warning(t("ct_push_warn", time=f"{sl.parse_ready(ready):%H:%M}"))
    elif sl.is_pod_after_cutoff(pod):
        at = sl.pod_time(pod)
        st.warning(t("ct_push_pod", time=f"{at:%H:%M}"))


def ready_block(
    t: Callable[..., str], container, *, prefix: str, ready_key: str, default: str = "",
) -> tuple[str, bool, dict[str, str]]:
    """READY DATE y POD DATE TIME en una fila y, debajo, los mensajes para copiar.

    Los mensajes cambian con lo que se escribe (sin Enter). Sin READY DATE (y sin POD) no se ve ninguno. El POD arma
    el mensaje ARRIVED AT y, si se escribio y es despues de las 17:00, tambien corre la entrega un dia (push).
    Devuelve (READY normalizado, si esta mal escrito, extras: el POD y los mensajes).
    """
    with container:
        c_ready, c_pod, c_day = st.columns([3, 3, 2])
        ready_input = c_ready.text_input(
            t("ct_ready"), value=default, key=ready_key, help=t("ct_ready_help"), placeholder="11/19/26 1356", **LIVE,
        )
        pod = c_pod.text_input(
            t("ct_pod"), key=f"{prefix}_pod", help=t("ct_pod_help"), placeholder="11/20/26 0800", **LIVE,
        )
        weekday = c_day.toggle(t("ct_weekday"), key=f"{prefix}_weekday", help=t("ct_weekday_help"))
        ready = de.format_ready(ready_input) if ready_input.strip() else ""
        invalid = bool(ready_input.strip()) and not ready
        if invalid:
            st.warning(t("ct_ready_invalid"))
        pod_clean = re.sub(r"\s+", " ", pod or "").strip()
        push_warning(t, ready, pod_clean)
        messages = de.cutoff_messages(ready, pod, weekday)
        shown = [messages[key] for key in ("both", "left", "arrived") if messages[key]]
        if shown:  # uno al lado del otro para que ocupen poco; el icono de copiar viene incluido en cada uno
            for column, text in zip(st.columns(len(shown)), shown):
                column.code(text, language=None, wrap_lines=True)
    return ready, invalid, {"pod": pod_clean, **messages}


# ---------------------------------------------------------- fecha de entrega


def _reset_delivery(prefix: str) -> None:
    st.session_state[f"{prefix}_delivery_over"] = {}
    st.session_state[f"{prefix}_delivery_all"] = ""
    st.session_state[f"{prefix}_delivery_gen"] = st.session_state.get(f"{prefix}_delivery_gen", 0) + 1


def delivery_inputs(
    t: Callable[..., str], *, prefix: str, ready: str, shipments: list[de.ShipmentRow], push: bool = False,
) -> tuple[dict[str, str], bool]:
    """Fecha de entrega para todos y boton de recalcular. Deja en cada fila `delivery` (calculada o la cambiada).

    Devuelve (fecha base de cada BOL, hay error). La base es la fecha para todos, si se escribio, o la calculada
    (READY DATE + service level, con el push del POD); lo que la persona cambia en la tabla se guarda aparte y gana.
    """
    over: dict[str, str] = st.session_state.setdefault(f"{prefix}_delivery_over", {})
    all_text = st.text_input(
        t("ct_delivery_all"), key=f"{prefix}_delivery_all", help=t("ct_delivery_all_help"), placeholder="Ej. 11/27/26",
        **LIVE,
    )
    all_date = de.format_delivery(all_text, ready) if all_text.strip() else ""
    error = bool(all_text.strip()) and not all_date
    if error:
        st.warning(t("ct_delivery_all_invalid"))
    if not ready and not all_date:
        st.caption(t("ct_delivery_need_ready"))
    base = {row.bol: (all_date or de.auto_delivery(row, ready, push)) for row in shipments}
    apply_delivery(shipments, base, over)
    return base, error


def apply_delivery(rows: list[de.ShipmentRow], base: dict[str, str], over: dict[str, str]) -> None:
    for row in rows:
        row.delivery = over.get(row.bol, base.get(row.bol, ""))


def _on_download(job: dict) -> None:
    _learn([c for c in job["contacts"].values() if not _is_invoice(job, c.key)])


# ---------------------------------------------------------------------- lectura


def _read_files(
    t: Callable[..., str], files: list[tuple[str, bytes]], barcodes: set[str] | None, files_hash: str,
) -> dict:
    """Lee los PDF: las Commercial Invoice por su lector y los BOL con el OCR de contactos."""
    memory = get_memory()
    invoice_contacts, bol_files = invoices.read_invoices(files)
    invoice_files = {c.source_file for c in invoice_contacts}
    bar = st.progress(0.0)
    pdfs: list[ce.PdfRead] = []
    for index, (name, content) in enumerate(bol_files):
        def progress(done: int, total: int, index: int = index, name: str = name) -> None:
            bar.progress(min(1.0, (index + done / max(1, total)) / max(1, len(bol_files))), text=t("ct_reading", name=name))

        pdf = ce.read_pdf(content, name, workers=2, progress=progress)
        if not any(p.kind == "bol" for p in pdf.pages):  # puede ser una Commercial Invoice escaneada
            found = invoices.contacts_from_invoice(name, content)
            if found:
                for contact in found:
                    cr.classify(contact, None, need_contact=False)
                invoice_contacts.extend(found)
                invoice_files.add(name)
                continue
        pdfs.append(pdf)
    bar.empty()
    contacts = cr.build_contacts(pdfs, memory, barcodes) if pdfs else []
    by_key: dict[str, cr.Contact] = {c.key: c for c in contacts}
    invoice_keys: set[str] = set()
    for contact in invoice_contacts:
        if contact.key in by_key:  # el mismo BOL en un BOL y en una factura: se quedan los dos registros
            contact.key = f"CI-{contact.key}-{len(by_key)}"
        by_key[contact.key] = contact
        invoice_keys.add(contact.key)
    ordered = sorted(by_key.values(), key=lambda c: (_numeric(c.bol), c.source_file))
    return {
        "hash": files_hash,
        "contacts": {c.key: c for c in ordered},
        "invoice": invoice_keys,
        "files": {name: content for name, content in files if name in invoice_files},
        "include": {},  # llave del contacto -> va al Excel (todos, al inicio)
        "service_over": {},  # llave del contacto -> service level escrito a mano
        "skipped": {p.filename: p.skipped for p in pdfs if p.skipped},
        "pages": sum(p.total_pages for p in pdfs) + sum(len(c.pages) for c in invoice_contacts),
    }


# ---------------------------------------------------------------------- render


def _step(text: str) -> None:
    ui_style.step(text)


def render(t: Callable[..., str]) -> None:
    st.subheader(t("ct_heading"))
    st.caption(t("ct_intro"))

    if shutil.which("tesseract") is None:
        st.error(t("ct_no_tesseract"))
        return

    ss = st.session_state
    # ------------------------------------------------------------ 1 · archivos
    with st.container(border=True):
        _step(t("ct_s1"))
        pdf_files = st.file_uploader(t("ct_upload_pdfs"), type=["pdf"], accept_multiple_files=True, key="ct_pdfs")
        dims, data_hash = dims_compare.uploader(t, key="ct_data")  # opcional: solo compara los BOL
        read_clicked = False
        if pdf_files:
            read_clicked = st.button(t("ct_read"), type="primary", width="stretch", key="ct_read_btn")
        files = [(f.name, f.getvalue()) for f in pdf_files or []]
        files_hash = hashlib.sha256(
            b"".join(hashlib.sha256(c).digest() + n.encode() for n, c in files) + data_hash.encode()
        ).hexdigest()[:16]
        barcodes = set(dims.barcodes) if dims else None
        if read_clicked:
            ss.ct_job = _read_files(t, files, barcodes, files_hash)
            _bump_grid()
        job = ss.get("ct_job") if pdf_files else None
        current = bool(job) and job["hash"] == files_hash
        compared = True
        if job and not current:
            st.info(t("ct_files_changed_dims"))
        elif job:
            st.success(t("ct_done", contacts=len(job["contacts"]), pages=job["pages"]))
            if job.get("deduped"):
                st.info(t("ct_deduped", items=", ".join(dict.fromkeys(job["deduped"]))))
            if job["skipped"]:
                st.caption(t("ct_skipped", items="; ".join(f"{n}: {', '.join(map(str, p))}" for n, p in job["skipped"].items())))
            compared = dims_compare.render_comparison(
                t, prefix="ct", pdf_bols=[c.bol for c in job["contacts"].values()], dims=dims,
            )
            if get_memory().last_error:
                st.caption("⚠️ " + t("ct_memory_error"))

    # ------------------------------------------------------------ 2 · fechas
    dates_box = st.container(border=True)
    with dates_box:
        _step(t("ct_s2"))
    ready, ready_invalid, extras = ready_block(t, dates_box, prefix="ct", ready_key="ct_ready")
    push = sl.needs_push(ready, extras["pod"])

    # ------------------------------------------------------------ 3 · que lleva el Excel
    with st.container(border=True):
        _step(t("ct_s3"))
        st.caption(t("ct_sw_help"))
        c1, c2 = st.columns(2)
        inbd = c1.toggle(t("ct_include_inbd"), value=False, key="ct_include_inbd", help=t("ct_include_inbd_help"))
        consignee = c2.toggle(
            t("ct_include_consignee"), value=True, key="ct_include_consignee", help=t("ct_include_consignee_help"),
        )
        attention = c1.toggle(
            t("ct_include_attention"), value=True, key="ct_include_attention", help=t("ct_include_attention_help"),
        )
        service = c2.toggle(t("ct_include_service"), value=True, key="ct_include_service", help=t("ct_include_service_help"))
        delivery = c1.toggle(t("ct_include_delivery"), value=False, key="ct_include_delivery", help=t("ct_include_delivery_help"))
        only_verified = c2.toggle(
            t("ct_only_verified"), value=True, key="ct_only_verified", help=t("ct_only_verified_help"),
            disabled=not attention,
        )
        opts = Options(inbd, consignee, attention, only_verified, service, delivery)

        delivery_base: dict[str, str] = {}
        delivery_error = False
        if delivery:
            rows_all, _ = _shipments(job, only_verified, included_only=False) if job and current else ([], {})
            delivery_base, delivery_error = delivery_inputs(t, prefix="ct", ready=ready, shipments=rows_all, push=push)

    if not job or not current:
        return

    contacts = sorted(job["contacts"].values(), key=lambda c: (_numeric(c.bol), c.source_file))

    # ------------------------------------------------------------ 4 · revisar
    with st.container(border=True):
        _step(t("ct_s4"))
        groups = {key: [c for c in contacts if _current_status(c) == key] for key in ("fail", "doubt", "ok", "confirmed")}
        for column, (label, key) in zip(
            st.columns(4),
            (("ct_metric_ok", "ok"), ("ct_metric_doubt", "doubt"), ("ct_metric_fail", "fail"), ("ct_metric_confirmed", "confirmed")),
        ):
            column.metric(t(label), len(groups[key]))
        st.caption(t("ct_legend"))
        st.caption(t("ct_grid_hint"))

        over = ss.get("ct_delivery_over", {})
        if delivery and not delivery_base:
            rows_all, _ = _shipments(job, only_verified, included_only=False)
            delivery_map = {r.bol: r.delivery or "" for r in rows_all}
        else:
            delivery_map = {bol: over.get(bol, text) for bol, text in delivery_base.items()}
        grid = dict(opts=opts, ready=ready, push=push, delivery_base=delivery_base, delivery_map=delivery_map)
        moved_any = False

        # Incompletos y dudosos: una tarjeta por BOL, con su captura y sus razones
        for key, title in (("fail", "ct_sec_fail"), ("doubt", "ct_sec_doubt")):
            st.markdown(f"##### {t(title)} ({len(groups[key])})")
            if not groups[key]:
                st.caption(t("ct_none"))
            for contact in _paged(t, groups[key], key):
                _card(t, contact, ready, ns=key, job=job)

        # Sin error y confirmados: una tabla editable con su check de Incluir; se puede abrir uno para ver su captura
        st.markdown(f"##### {t('ct_sec_ok')} ({len(groups['ok'])})")
        if groups["ok"]:
            moved, bad_dates = _table_block(t, job, groups["ok"], "ok", **grid)
            moved_any, delivery_error = moved_any or moved, delivery_error or bool(bad_dates)
            _pick_one(t, job, groups["ok"], ready, ns="ok", pick_key="ct_pick_ok")
        else:
            st.caption(t("ct_none"))

        if groups["confirmed"]:
            st.markdown(f"##### {t('ct_sec_confirmed')} ({len(groups['confirmed'])})")
            moved, bad_dates = _table_block(t, job, groups["confirmed"], "confirmed", **grid)
            moved_any, delivery_error = moved_any or moved, delivery_error or bool(bad_dates)
            _pick_one(t, job, groups["confirmed"], ready, ns="conf", pick_key="ct_pick_conf")

        manual = list(over)
        if delivery and manual:
            st.caption(t("ct_delivery_changed", count=len(manual), items=", ".join(manual[:20])))
        if manual or job.get("service_over"):
            st.button(t("ct_recalc"), key="ct_recalc", on_click=_recalc, args=("ct",))
        if moved_any:
            st.rerun()  # los contadores y los estados de arriba se recalculan

    # ------------------------------------------------------------ 5 · descarga
    with st.container(border=True):
        _step(t("ct_s5"))
        if ready_invalid:
            st.info(t("ct_need_ready"))  # un READY mal escrito no se exporta en blanco por error
            return
        shipments, notes = _shipments(job, only_verified)
        skipped = len(job["contacts"]) - sum(1 for c in job["contacts"].values() if job["include"].get(c.key, True))
        if delivery:
            apply_delivery(shipments, delivery_base, ss.get("ct_delivery_over", {}))
        if notes["no_state"] and service:  # sin service level no hace falta el estado
            st.warning(t("ct_no_service_warn", items=", ".join(notes["no_state"][:20])))
        if notes["no_carrier"]:
            st.warning(t("ct_no_carrier_warn", items=", ".join(notes["no_carrier"][:20])))
        pending_doubt, pending_fail = len(groups["doubt"]), len(groups["fail"])
        if pending_doubt or pending_fail:
            st.warning(t("ct_pending_warn", doubt=pending_doubt, fail=pending_fail))

        date_bytes, results = de.build_workbook(
            shipments, ready, priority=de.PRIORITY_INBOND if inbd else "", include_attention=attention,
            include_service=service, include_delivery=delivery, include_consignee=consignee, push=push,
        )
        st.caption(t(
            "ct_summary", rows=len(results), skipped=skipped, inbd=t("ct_yes") if inbd else t("ct_no"),
            consignee=t("ct_yes") if consignee else t("ct_no"),
        ))
        if not results:
            st.warning(t("ct_no_rows"))
        name_input = st.text_input(
            t("ct_filename"), key="ct_filename", help=t("ct_filename_help"), placeholder=ready or "DATE_IMPORT", **LIVE,
        )
        file_name = de.safe_filename(name_input, ready)
        st.caption(t("ct_download_name", name=file_name))
        if not compared:
            st.info(t("dc_pending_download"))
        st.download_button(
            t("ct_download_date"), data=date_bytes, file_name=file_name, mime=XLSX_MIME,
            width="stretch", key="ct_dl_date", type="primary", on_click=_on_download, args=(job,),
            disabled=not compared or delivery_error or not results,
        )
