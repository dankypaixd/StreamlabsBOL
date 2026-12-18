import shutil
import time

import pytest

from tests.synthetic import SAMPLE, make_bol_pdf

pytestmark = pytest.mark.skipif(shutil.which("tesseract") is None, reason="Tesseract no instalado")

PDF = make_bol_pdf(SAMPLE)


def _app():
    import streamlit as st

    import contacts_tab
    import dims_compare
    from tests.test_contacts_ui import PDF

    class Upload:
        def __init__(self, name, content):
            self.name, self._content = name, content

        def getvalue(self):
            return self._content

    def fake_uploader(label, type=None, accept_multiple_files=False, key=None, help=None):
        if key == "ct_pdfs":
            return [Upload("VRP_test.pdf", PDF), *(Upload(n, c) for n, c in st.session_state.get("_extra", []))]
        if key == "ct_data" and st.session_state.get("_dims"):
            return Upload("dims.xlsx", st.session_state["_dims"])
        return None

    st.file_uploader = fake_uploader
    if "language" not in st.session_state:
        st.session_state.language = "es"

    import date_export as de

    real = de.build_workbook
    if not getattr(real, "_spy", False):  # guarda el ultimo libro y sus filas para revisarlos desde la prueba
        def spy(*args, **kwargs):
            blob, results = real(*args, **kwargs)
            st.session_state["_blob"] = blob
            st.session_state["_rows"] = [(r.bol, r.values["AF"], r.values["AG"]) for r in results]
            return blob, results

        spy._spy = True
        de.build_workbook = spy

    def t(key, **values):
        texts = {**contacts_tab.TEXT[st.session_state.language], **dims_compare.TEXT[st.session_state.language]}
        return texts[key].format(**values) if values else texts[key]

    contacts_tab.render(t)


def _chips(at):
    """Los contadores de arriba: {nombre: cantidad}; "Todos" es la suma de los cuatro."""
    counts = {m.label.split(" ", 1)[1]: int(m.value) for m in at.metric}
    return {"Todos": sum(counts.values()), **counts}


def _grid(at, group="ok"):
    """La tabla de un grupo ("ok" = Sin error, "confirmed" = Confirmados), buscada por el estado de sus BOL."""
    import contacts_tab

    job = at.session_state["ct_job"]
    for frame in (d.value for d in at.dataframe if "Incluir" in d.value.columns):
        bols = set(frame["BOL"])
        if {contacts_tab._current_status(c) for c in job["contacts"].values() if c.bol in bols} == {group}:
            return frame
    raise AssertionError(f"no hay tabla de {group}")


def _sheet(at):
    import io

    from openpyxl import load_workbook

    return load_workbook(io.BytesIO(at.session_state["_blob"]))["DATE"]


def _edit(at, edits, group="ok"):
    """Cambia celdas de la tabla ({posicion de la fila: {columna: valor}}). AppTest no edita tablas: se escribe su estado,
    como en el navegador, acumulando los cambios en el mismo editor."""
    key = at.session_state[f"ct_grid_key_{group}"]
    current = at.session_state[key]["edited_rows"] if key in at.session_state.keys() else {}
    rows = {int(i): dict(cells) for i, cells in current.items()}
    for index, cells in edits.items():
        rows.setdefault(index, {}).update(cells)
    at.session_state[key] = {"edited_rows": rows, "added_rows": [], "deleted_rows": []}
    at.run()
    assert not at.exception


def _pick(at, bol, group="ok"):
    """Abre un BOL de la tabla en "Ver captura y editar uno" (la lista muestra "BOL · archivo")."""
    box = at.selectbox(key="ct_pick_ok" if group == "ok" else "ct_pick_conf")
    box.select(next(o for o in box.options if o.startswith(f"{bol} "))).run()
    assert not at.exception


def test_read_confirm_and_export(monkeypatch, tmp_path):
    from streamlit.testing.v1 import AppTest

    import contacts_tab

    monkeypatch.chdir(tmp_path)  # la memoria local se guarda aqui
    contacts_tab.get_memory.clear()
    at = AppTest.from_function(_app, default_timeout=120)
    at.run()
    assert not at.exception

    at.text_input(key="ct_ready").set_value("11/19/26 1356").run()
    at.button(key="ct_read_btn").click().run()
    assert not at.exception
    # El bloque Ship To Attention vacio (BOL 3049903) ya no sale en rojo; solo queda en amarillo porque su
    # estado se dedujo del ZIP
    assert _chips(at) == {"Todos": 3, "Sin error": 2, "Confirmados": 0, "Dudosos": 1, "Incompletos": 0}

    # El de bloque vacio se confirma a mano en su tarjeta: el estado sale del ZIP y se calcula el service level
    at.button(key="doubt_3049903_ok").click().run()
    assert not at.exception
    assert _chips(at)["Confirmados"] == 1

    at.button(key="ct_confirm_all").click().run()
    assert _chips(at) == {"Todos": 3, "Sin error": 0, "Confirmados": 3, "Dudosos": 0, "Incompletos": 0}
    saved = tmp_path / ".bol_memory" / "contacts.bin"
    for _ in range(50):  # el guardado corre en un hilo aparte
        if saved.exists():
            break
        time.sleep(0.1)
    assert saved.exists()  # aprendio en segundo plano


def _dims_bytes(codes=("3049901", "3049902", "3049999")):
    import io

    from openpyxl import Workbook

    book = Workbook()
    ws = book.active
    ws.append(["CARRIER", "TRAILER", "Barcode", "Length", "Width", "Height", "TRACKER", "Actual Weight", "BOX", "HAZMAT"])
    for code in codes:
        ws.append(["VRP ", 53458, int(code), 48, 40, 40, "j123", 100, 1, None])
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _download_buttons(at):
    return [el for el in at.main if el.type == "download_button"]


def _read_with_dims(monkeypatch, tmp_path, dims=None):
    from streamlit.testing.v1 import AppTest

    import contacts_tab

    monkeypatch.chdir(tmp_path)
    contacts_tab.get_memory.clear()
    at = AppTest.from_function(_app, default_timeout=120)
    if dims is not None:
        at.session_state["_dims"] = dims
    at.run()
    assert not at.exception
    ready = next(w for w in at.text_input if w.label.startswith("READY DATE"))
    ready.set_value("11/19/26 1356").run()
    at.button(key="ct_read_btn").click().run()
    assert not at.exception
    return at


def test_dims_is_optional_and_without_it_the_date_downloads(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    (button,) = _download_buttons(at)
    assert not button.proto.disabled and button.proto.label == "Descargar la hoja DATE"  # solo la hoja DATE
    assert not any("DIMS" in w.value for w in at.warning)  # sin DIMS no hay nada que comparar ni que avisar


def test_dims_that_matches_shows_ok_and_does_not_block(monkeypatch, tmp_path):
    same = _dims_bytes(("3049901", "3049902", "3049903"))
    at = _read_with_dims(monkeypatch, tmp_path, same)
    assert any("Los 3 BOL de los PDF son los mismos que los del DIMS" in s.value for s in at.success)
    assert not at.multiselect and not [c for c in at.checkbox if c.label == "Ignorar la comparación"]
    assert not _download_buttons(at)[0].proto.disabled


def test_dims_differences_block_the_download_until_accepted_or_ignored(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path, _dims_bytes())  # el DIMS trae 3049999 y no trae 3049903
    warnings = " | ".join(w.value for w in at.warning)
    assert "PDF 3" in warnings and "DIMS 3" in warnings
    markdown = " | ".join(m.value for m in at.markdown)
    assert "3049903" in markdown and "3049999" in markdown  # cada diferencia, en su lista
    name = next(w for w in at.text_input if w.label.startswith("Nombre del archivo"))
    assert name.placeholder == "11/19/26 1356"  # sin nombre se guarda con el READY DATE
    assert any("11-19-26 1356.xlsx" in c.value for c in at.caption)

    # Sin resolver: la descarga queda deshabilitada y se dice por que
    assert _download_buttons(at)[0].proto.disabled
    assert any("acepta los BOL que no coinciden" in i.value for i in at.info)

    # Aceptar uno solo no alcanza
    picker = at.multiselect[0]
    assert picker.options == ["3049903 · solo en PDF", "3049999 · solo en DIMS"]  # dice de que lado esta cada uno
    picker.select("3049903 · solo en PDF").run()
    assert _download_buttons(at)[0].proto.disabled
    assert any("Faltan 1 BOL" in i.value for i in at.info)

    # Aceptar las dos diferencias habilita la descarga
    at.multiselect[0].select("3049999 · solo en DIMS").run()
    assert not _download_buttons(at)[0].proto.disabled
    assert any("Todas las diferencias están aceptadas" in c.value for c in at.caption)


def test_ignoring_the_comparison_enables_the_download(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path, _dims_bytes())
    assert _download_buttons(at)[0].proto.disabled
    next(c for c in at.checkbox if c.label == "Ignorar la comparación").check().run()
    assert not _download_buttons(at)[0].proto.disabled
    assert any("Comparación ignorada" in c.value for c in at.caption)
    assert at.multiselect[0].proto.disabled  # ya no hace falta elegir BOL


def test_a_dims_without_barcode_is_reported_and_does_not_block(monkeypatch, tmp_path):
    import io

    from openpyxl import Workbook

    book = Workbook()
    book.active.append(["CARRIER", "Length"])
    book.active.append(["BEX", 1])
    buffer = io.BytesIO()
    book.save(buffer)
    at = _read_with_dims(monkeypatch, tmp_path, buffer.getvalue())
    assert any("no encontré una columna llamada Barcode" in e.value for e in at.error)
    assert not _download_buttons(at)[0].proto.disabled


def test_ready_is_optional_and_messages_follow_what_is_typed(monkeypatch, tmp_path):
    from streamlit.testing.v1 import AppTest

    import contacts_tab

    monkeypatch.chdir(tmp_path)
    contacts_tab.get_memory.clear()
    at = AppTest.from_function(_app, default_timeout=120)
    at.run()
    at.button(key="ct_read_btn").click().run()  # sin READY DATE
    assert not at.exception
    assert len(_download_buttons(at)) >= 1  # se puede descargar con los campos en blanco
    assert not at.warning or not any("push" in w.value for w in at.warning)
    assert list(at.code) == []  # sin READY DATE ni POD no se ve ningun mensaje

    # POD solo: sale ARRIVED AT con lo que se escribio
    next(w for w in at.text_input if w.label.startswith("POD DATE TIME")).set_value("11/20/26 0800").run()
    assert [c.value for c in at.code] == ["ARRIVED AT 11/20/26 0800"]

    # READY antes de las 17:00: LEFT PLANT sin aviso; despues de las 17:00: aviso de push
    ready = next(w for w in at.text_input if w.label.startswith("READY DATE"))
    ready.set_value("11/20/26 1456").run()
    assert "LEFT PLANT 11/20/26 1456" in [c.value for c in at.code]
    assert not any("push" in w.value for w in at.warning)
    ready.set_value("11/20/26 1701").run()
    assert any("17:01" in w.value and "push" in w.value for w in at.warning)
    ready.set_value("11/20/26 1700").run()  # justo a las 17:00 todavia esta dentro del cut-off
    assert not any("push" in w.value for w in at.warning)

    # Un READY mal escrito no se exporta en blanco por error
    ready.set_value("mañana").run()
    assert any("Corrige el READY DATE" in i.value for i in at.info)
    assert _download_buttons(at) == []


def test_the_table_has_every_column_and_the_calculated_ones_are_locked(monkeypatch, tmp_path):
    import json

    at = _read_with_dims(monkeypatch, tmp_path)
    grid = _grid(at)  # Sin error: el 3049903 es dudoso y va como tarjeta
    assert list(grid.columns) == [
        "Incluir", "BOL", "Nombre", "Correo", "Teléfono", "Estado", "Carrier", "Service", "Priority Code", "Consignee No.",
    ]
    assert list(grid["BOL"]) == ["3049901", "3049902"] and list(grid["Incluir"]) == [True] * 2
    assert list(grid["Service"]) == ["3D", "3D"] and list(grid["Carrier"]) == ["VRP"] * 2
    (frame,) = [d for d in at.dataframe if "Incluir" in d.value.columns]
    locked = {name for name, cfg in json.loads(frame.proto.columns).items() if cfg.get("disabled")}
    assert {"Priority Code"} <= locked and "Nombre" not in locked and "BOL" not in locked


def test_inbonds_is_a_switch_that_starts_off_and_puts_inbd_in_every_line(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert at.toggle(key="ct_include_inbd").value is False  # apagado al inicio
    assert not [t for t in at.tabs if t.label == "Inbonds"]
    assert [_sheet(at)[f"FK{n}"].value for n in (2, 3, 4)] == [None, None, None]
    assert list(_grid(at)["Priority Code"]) == ["", ""]

    at.toggle(key="ct_include_inbd").set_value(True).run()
    assert [_sheet(at)[f"FK{n}"].value for n in (2, 3, 4)] == ["INBD"] * 3
    assert list(_grid(at)["Priority Code"]) == ["INBD"] * 2
    assert _sheet(at)["FK1"].value == "Priority Code"

    at.toggle(key="ct_include_inbd").set_value(False).run()  # quitarlo vuelve a dejar la columna vacia
    assert [_sheet(at)[f"FK{n}"].value for n in (2, 3, 4)] == [None, None, None]


def test_consignee_number_is_a_switch_and_can_be_typed_in_the_table(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert at.toggle(key="ct_include_consignee").value is True
    _edit(at, {0: {"Consignee No.": "147229"}, 1: {"Consignee No.": "210475"}})
    assert [_sheet(at)[f"T{n}"].value for n in (2, 3, 4)] == ["147229", "210475", None]
    at.run()  # en el navegador la celda ya se ve cambiada; la tabla base se actualiza en la siguiente corrida
    assert list(_grid(at)["Consignee No."]) == ["147229", "210475"]

    at.toggle(key="ct_include_consignee").set_value(False).run()
    assert [_sheet(at)[f"T{n}"].value for n in (2, 3, 4)] == [None, None, None]
    assert list(_grid(at)["Consignee No."]) == ["", ""]  # la columna sale en blanco y bloqueada

    at.toggle(key="ct_include_consignee").set_value(True).run()  # al volver a prenderlo no se perdio nada
    assert [_sheet(at)[f"T{n}"].value for n in (2, 3, 4)] == ["147229", "210475", None]


def test_rows_are_ticked_in_and_out_one_by_one_or_several_at_once(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert [_sheet(at)[f"B{n}"].value for n in (2, 3, 4)] == [3049901, 3049902, 3049903]

    _edit(at, {1: {"Incluir": False}})  # una fila de la tabla (el 3049902)
    assert [_sheet(at)[f"B{n}"].value for n in (2, 3)] == [3049901, 3049903] and _sheet(at)["B4"].value is None
    assert any("2 filas en el Excel · 1 sin marcar" in c.value for c in at.caption)

    assert at.checkbox(key="ct_inc_doubt_3049903").value is True  # el dudoso tiene su check en la tarjeta
    at.checkbox(key="ct_inc_doubt_3049903").uncheck().run()
    assert _sheet(at)["B2"].value == 3049901 and _sheet(at)["B3"].value is None
    assert any("1 filas en el Excel · 2 sin marcar" in c.value for c in at.caption)
    at.checkbox(key="ct_inc_doubt_3049903").check().run()

    at.button(key="ct_mark_ok").click().run()  # varias a la vez: todas las de la tabla
    assert list(_grid(at)["Incluir"]) == [True, True]
    at.button(key="ct_unmark_ok").click().run()
    assert list(_grid(at)["Incluir"]) == [False, False]
    assert [_sheet(at)[f"B{n}"].value for n in (2, 3)] == [3049903, None]  # solo queda el de la tarjeta
    at.button(key="ct_invert_ok").click().run()
    assert list(_grid(at)["Incluir"]) == [True, True]

    at.checkbox(key="ct_inc_ok_3049901").uncheck().run()  # el check de la tarjeta y el de la tabla son el mismo
    assert list(_grid(at)["Incluir"]) == [False, True]

    at.button(key="ct_unmark_ok").click().run()
    at.checkbox(key="ct_inc_doubt_3049903").uncheck().run()
    assert any("No hay filas marcadas" in w.value for w in at.warning)
    assert _download_buttons(at)[0].proto.disabled  # sin filas no hay nada que descargar

    _edit(at, {0: {"Incluir": True}})
    assert not _download_buttons(at)[0].proto.disabled and _sheet(at)["B2"].value == 3049901


def test_each_table_has_its_own_buttons_for_several_rows(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert {b.key for b in at.button if b.key and b.key.startswith(("ct_mark", "ct_unmark", "ct_invert"))} == {
        "ct_mark_ok", "ct_unmark_ok", "ct_invert_ok",
    }
    at.button(key="ct_confirm_all").click().run()  # los verdes pasan a Confirmados, que tiene su tabla y sus botones
    assert _chips(at)["Sin error"] == 0 and _chips(at)["Confirmados"] == 2
    assert list(_grid(at, "confirmed")["BOL"]) == ["3049901", "3049902"]
    at.button(key="ct_unmark_confirmed").click().run()
    assert list(_grid(at, "confirmed")["Incluir"]) == [False, False]
    _edit(at, {0: {"Incluir": True}}, group="confirmed")
    at.run()  # en el navegador la casilla ya se ve marcada; la tabla base se actualiza en la siguiente corrida
    assert list(_grid(at, "confirmed")["Incluir"]) == [True, False]
    at.button(key="ct_invert_confirmed").click().run()
    assert list(_grid(at, "confirmed")["Incluir"]) == [False, True]
    at.button(key="ct_mark_confirmed").click().run()
    assert list(_grid(at, "confirmed")["Incluir"]) == [True, True]


def test_a_cell_changed_in_the_table_updates_the_row_and_its_status(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    _edit(at, {0: {"Nombre": "Ann Test", "Correo": "ann.test@example.com", "Teléfono": "5551234567"}})
    contact = at.session_state["ct_job"]["contacts"]["3049901"]
    assert (contact.name, contact.email) == ("Ann Test", "ann.test@example.com") and contact.phone.endswith("5551234567")
    assert contact.learned  # escrito a mano: no se manda a la memoria hasta confirmarlo
    assert _chips(at)["Sin error"] == 2  # sigue sin error: los datos nuevos son validos
    assert list(_grid(at)["Nombre"])[0] == "Ann Test"
    sheet = _sheet(at)
    assert sheet["AB2"].value == "Ann Test" and sheet["DU2"].value == "ann.test@example.com"

    _edit(at, {0: {"Estado": "pa", "BOL": "3049900"}})  # el estado se normaliza y el service level sigue al estado
    contact = at.session_state["ct_job"]["contacts"]["3049901"]
    assert (contact.state, contact.bol) == ("PA", "3049900")


def test_service_level_can_be_typed_by_hand_and_moves_the_calculated_delivery(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    at.toggle(key="ct_include_delivery").set_value(True).run()
    _edit(at, {0: {"Service": "5d"}})
    assert _sheet(at)["AK2"].value == "5D" and _sheet(at)["AK3"].value == "3D"
    assert at.session_state["_rows"][0] == ("3049901", "11/26/26", "1600")  # 11/19/26 + 5 dias habiles
    at.button(key="ct_recalc").click().run()  # "Recalcular" borra lo escrito a mano
    assert _sheet(at)["AK2"].value == "3D"


def test_a_pod_after_17_pushes_the_delivery_one_day_only_when_typed(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)  # READY 11/19/26 1356
    at.toggle(key="ct_include_delivery").set_value(True).run()
    assert [r[1] for r in at.session_state["_rows"]] == ["11/24/26"] * 3  # sin POD no hay push
    assert not any("push" in w.value for w in at.warning)

    pod = next(w for w in at.text_input if w.label.startswith("POD DATE TIME"))
    pod.set_value("11/20/26 0800").run()  # POD antes de las 17:00: no hay push
    assert [r[1] for r in at.session_state["_rows"]] == ["11/24/26"] * 3

    pod.set_value("11/20/26 1830").run()  # POD ingresado despues de las 17:00: push de un dia
    assert [r[1] for r in at.session_state["_rows"]] == ["11/25/26"] * 3
    assert any("POD" in w.value and "18:30" in w.value and "push" in w.value for w in at.warning)

    pod.set_value("").run()  # POD vacio: ya no cuenta
    assert [r[1] for r in at.session_state["_rows"]] == ["11/24/26"] * 3

    # READY y POD despues de las 17:00 siguen siendo un solo dia de push
    next(w for w in at.text_input if w.label.startswith("READY DATE")).set_value("11/19/26 1800").run()
    pod.set_value("11/20/26 1900").run()
    assert [r[1] for r in at.session_state["_rows"]] == ["11/25/26"] * 3
    assert len([w for w in at.warning if "push" in w.value]) == 1


def test_doubtful_ones_are_cards_and_the_green_ones_are_an_editable_table(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert [m.label for m in at.metric] == ["🟢 Sin error", "🟡 Dudosos", "🔴 Incompletos", "✔ Confirmados"]
    assert [m.value for m in at.metric] == ["2", "1", "0", "0"]
    assert at.text_input(key="ct_bol_3049903").value == "3049903"  # la tarjeta del dudoso ya esta a la vista
    assert list(_grid(at)["BOL"]) == ["3049901", "3049902"]

    # se corrige y se confirma en su tarjeta: pasa a Confirmados
    at.text_input(key="ct_name_3049903").set_value("Ann Test").run()
    at.text_input(key="ct_email_3049903").set_value("ann.test@example.com").run()
    at.text_input(key="ct_phone_3049903").set_value("5551234567").run()
    at.button(key="doubt_3049903_ok").click().run()
    assert not at.exception
    assert [m.value for m in at.metric] == ["2", "0", "0", "1"]
    contact = at.session_state["ct_job"]["contacts"]["3049903"]
    assert contact.name == "Ann Test" and contact.confirmed
    assert list(_grid(at, "confirmed")["BOL"]) == ["3049903"] and list(_grid(at, "confirmed")["Nombre"]) == ["Ann Test"]

    # un verde tambien se puede abrir y editar (captura, razones y campos)
    assert at.selectbox(key="ct_pick_ok").value == "3049901 · VRP_test.pdf"
    assert at.text_input(key="ct_name_3049901").value == "Jane Testwell"
    _pick(at, "3049902")
    assert at.text_input(key="ct_name_3049902").value == "Omar Fictional"
    _pick(at, "3049903", group="confirmed")  # y uno confirmado, para deshacerlo
    assert any("Confirmado" in s.value for s in at.success)
    at.button(key="conf_3049903_undo").click().run()
    assert [m.value for m in at.metric] == ["3", "0", "0", "0"]  # ya tiene todos sus datos: vuelve como sin error


def test_the_table_only_shows_the_columns_that_go_in_the_excel(monkeypatch, tmp_path):
    import contacts_tab

    t = lambda key, **kw: contacts_tab.TEXT["es"][key]  # noqa: E731
    on = contacts_tab.Options()  # lo que viene encendido de fabrica
    assert contacts_tab._grid_order(t, on) == [
        "Incluir", "BOL", "Nombre", "Correo", "Teléfono", "Estado", "Carrier", "Service", "Consignee No.",
    ]
    assert "Priority Code" in contacts_tab._grid_order(t, contacts_tab.Options(inbd=True))
    assert "Fecha de entrega" in contacts_tab._grid_order(t, contacts_tab.Options(delivery=True))
    off = contacts_tab._grid_order(t, contacts_tab.Options(attention=False, service=False, consignee=False))
    assert off == ["Incluir", "BOL", "Estado", "Carrier"]

    def shown_columns(at):
        (grid,) = [d for d in at.dataframe if "Incluir" in d.value.columns]
        return list(grid.proto.column_order)

    at = _read_with_dims(monkeypatch, tmp_path)
    assert shown_columns(at) == contacts_tab._grid_order(t, on)
    at.toggle(key="ct_include_inbd").set_value(True).run()
    assert "Priority Code" in shown_columns(at)
    at.toggle(key="ct_include_consignee").set_value(False).run()
    assert "Consignee No." not in shown_columns(at)
    assert "Consignee No." in _grid(at).columns  # esconder la columna no borra el dato


def test_a_commercial_invoice_is_read_with_the_bols_and_has_no_contact_fields(monkeypatch, tmp_path):
    from tests.synthetic import make_ci_pdf

    from streamlit.testing.v1 import AppTest

    import contacts_tab

    monkeypatch.chdir(tmp_path)
    contacts_tab.get_memory.clear()
    at = AppTest.from_function(_app, default_timeout=120)
    at.session_state["_extra"] = [("VRP_ci.pdf", make_ci_pdf("3049251", ["ACME TEST LLC", "100 MAIN STREET", "DALLAS, TX 75201", "US"]))]
    at.run()
    at.text_input(key="ct_ready").set_value("11/19/26 1356").run()
    at.button(key="ct_read_btn").click().run()
    assert not at.exception
    grid = _grid(at)  # la factura y los dos BOL sin error; el 3049903 es dudoso y va como tarjeta
    assert list(grid["BOL"]) == ["3049251", "3049901", "3049902"]
    assert list(grid["Estado"])[0] == "TX" and list(grid["Nombre"])[0] == ""
    assert _chips(at)["Todos"] == 4 and _chips(at)["Sin error"] == 3

    _pick(at, "3049251")
    assert not [w for w in at.text_input if w.key == "ct_name_3049251"]  # una factura no trae contacto
    at.button(key="ok_3049251_ok").click().run()
    assert not at.exception and _chips(at)["Confirmados"] == 1
    sheet = _sheet(at)
    assert sheet["B2"].value == 3049251 and sheet["AK2"].value == "3D" and sheet["AB2"].value is None


def test_text_boxes_apply_while_typing_without_enter():
    import inspect

    import streamlit as st

    import contacts_tab

    if "live" in inspect.signature(st.text_input).parameters:
        assert contacts_tab.LIVE == {"live": "400ms"}
    else:  # Streamlit viejo: sigue funcionando como antes
        assert contacts_tab.LIVE == {}


def test_fixing_a_bol_to_one_already_in_the_list_keeps_only_one(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    assert any("Se leyeron 3 BOL" in s.value for s in at.success)

    # el 3049903 "se leyo mal": al corregirlo a 3049901 (que ya estaba) no debe quedar como un BOL mas
    at.text_input(key="ct_bol_3049903").set_value("3049901").run()
    at.button(key="doubt_3049903_ok").click().run()
    assert not at.exception
    assert any("Se leyeron 2 BOL" in s.value for s in at.success)
    assert any("BOL repetidos" in i.value and "3049901" in i.value for i in at.info)
    assert _chips(at)["Confirmados"] == 1 and _chips(at)["Sin error"] == 1  # queda el corregido y el 3049902
    assert list(_grid(at, "confirmed")["BOL"]) == ["3049901"] and list(_grid(at)["BOL"]) == ["3049902"]  # una fila por BOL


def test_attention_and_service_level_switches_blank_their_columns_and_the_date(monkeypatch, tmp_path):
    at = _read_with_dims(monkeypatch, tmp_path)
    sheet = _sheet(at)
    assert sheet["AB2"].value == "Jane Testwell" and sheet["AK2"].value == "3D"

    at.toggle(key="ct_include_attention").set_value(False).run()
    grid = _grid(at)
    assert list(grid["Nombre"]) == ["", ""] and list(grid["Service"]) == ["3D"] * 2
    assert at.toggle(key="ct_only_verified").proto.disabled  # sin Attention no hay nada que filtrar
    sheet = _sheet(at)
    assert sheet["AB2"].value is None and sheet["AC2"].value is None and sheet["DU2"].value is None
    assert sheet["AK2"].value == "3D"

    at.toggle(key="ct_include_service").set_value(False).run()
    assert list(_grid(at)["Service"]) == ["", ""]
    assert _sheet(at)["AK2"].value is None
    assert not _download_buttons(at)[0].proto.disabled  # solo con el BOL y el READY tambien se descarga

    at.toggle(key="ct_include_attention").set_value(True).run()  # volver a prenderlo trae todo de vuelta
    assert _sheet(at)["AB2"].value == "Jane Testwell"
