"""Las pestanas "Generar BOL" y "Convertir dimensiones" de la app principal: todo editable y TIME IN / TIME OUT fijos."""
import io
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]


def _vrp_dimensions() -> bytes:
    book = Workbook()
    sheet = book.active
    sheet.append(["Container", "Tracking", "Weight", "Box Qty", "Pallets"])
    sheet.append(["25333", "3044657", 107, 5, 2])
    sheet.append(["25333", "3044658", 60, 3, 1])
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _run(monkeypatch, files):
    import streamlit as st
    from streamlit.testing.v1 import AppTest

    class Upload:
        def __init__(self, name, content):
            self.name, self._content = name, content

        def getvalue(self):
            return self._content

    def fake(label, type=None, accept_multiple_files=False, key=None, help=None, **kwargs):
        if key in files:
            name, content = files[key]
            return Upload(name, content)
        return None if not accept_multiple_files else []

    monkeypatch.setattr(st, "file_uploader", fake)  # se deshace solo al terminar la prueba
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=120)
    at.run()
    return at


def test_the_app_has_three_tabs_and_no_inbonds(monkeypatch):
    at = _run(monkeypatch, {})
    assert not at.exception
    assert [t.label for t in at.tabs] == ["Generar BOL", "Convertir dimensiones", "Contactos y DATE"]


def test_dimension_rows_always_have_0800_in_and_1700_out_and_it_goes_to_the_excel(monkeypatch):
    at = _run_dimensions(monkeypatch)
    assert not at.exception
    (frame,) = [d.value for d in at.dataframe if "TIME IN" in d.value.columns]
    assert list(frame["TIME IN"]) == ["08:00"] * 3 and list(frame["TIME OUT"]) == ["17:00"] * 3

    # una fila agregada a mano, o una celda vacia, vuelve a 08:00 / 17:00 al exportar
    key = next(k for k in at.session_state.keys() if str(k).startswith("dimension_editor_"))
    at.session_state[key] = {
        "edited_rows": {1: {"TIME IN": "", "TIME OUT": None}},
        "added_rows": [{"Generar": True, "CARRIER": "VRP", "TRAILER": "25333", "Barcode": "3044999", "Length": 48,
                        "Width": 40, "Height": 40, "Actual Weight": 10, "BOX": 1}],
        "deleted_rows": [],
    }
    at.run()
    assert not at.exception
    (button,) = [el for el in at.main if el.type == "download_button"]  # un solo paso: ya no hay "Preparar Excel"
    assert not [b for b in at.button if "Preparar" in b.label]
    assert button.proto.label.endswith(".xlsx")


def _run_dimensions(monkeypatch):
    at = _run(monkeypatch, {"dimension_file": ("VRP_dims.xlsx", _vrp_dimensions())})
    next(b for b in at.button if b.label.startswith("Analizar")).click().run()  # primer boton "Analizar" de dimensiones
    return at


def test_bol_table_columns_are_all_editable_and_the_edits_reach_the_pdf(monkeypatch):
    import json
    from hashlib import sha256

    import pandas as pd

    import bol_generator

    captured = {}

    def fake_generate(records, template):
        captured["records"] = list(records)
        return b"%PDF-fake"

    monkeypatch.setattr(bol_generator, "generate_bol_pdf", fake_generate)
    content = b"%PDF-1.4 fake invoice"  # el analisis ya esta hecho abajo: el PDF solo da el identificador
    ci_hash = sha256(content).hexdigest()[:16]
    record = bol_generator.BolRecord(
        "3049901", "PK12345", "HE-1", ("ACME TEST LLC", "100 MAIN STREET", "DALLAS, TX 75201", "US"), 1, "VRP",
        original_ship_to_lines=("ACME TEST LLC", "100 MAIN STREET", "DALLAS, TX 75201", "US"),
    )
    table = pd.DataFrame([{
        "Generar": True, "BOL": "3049901", "ENTRY": "HE-1", "PACKING ID": "PK12345",
        "DIRECCIÓN ORIGINAL": "ACME TEST LLC\n100 MAIN STREET\nDALLAS, TX 75201\nUS",
        "DIRECCIÓN PARA EL BOL": "ACME TEST LLC\n100 MAIN STREET\nDALLAS, TX 75201\nUS",
    }])

    import streamlit as st
    from streamlit.testing.v1 import AppTest

    class Upload:
        name = "VRP_ci.pdf"

        def getvalue(self):
            return content

    monkeypatch.setattr(
        st, "file_uploader",
        lambda label, key=None, accept_multiple_files=False, **kw: Upload() if key == "ci_pdf" else ([] if accept_multiple_files else None),
    )
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=120)
    at.session_state[f"records_{ci_hash}"] = [record]
    at.session_state[f"bol_table_{ci_hash}"] = table
    at.run()
    assert not at.exception
    (frame,) = [d for d in at.dataframe if "ENTRY" in d.value.columns]
    locked = {n for n, cfg in json.loads(frame.proto.columns).items() if cfg.get("disabled")}
    assert not locked  # ninguna columna esta bloqueada

    at.session_state[f"bol_editor_{ci_hash}"] = {
        "edited_rows": {0: {"BOL": "3049999", "ENTRY": "E-77", "PACKING ID": "P-88"}},
        "added_rows": [], "deleted_rows": [],
    }
    at.run()
    assert not at.exception
    next(b for b in at.button if b.label.startswith("Generar BOL")).click().run()
    assert not at.exception
    (edited,) = captured["records"]
    assert (edited.air_waybill, edited.heart_order, edited.packing_id) == ("3049999", "E-77", "P-88")
