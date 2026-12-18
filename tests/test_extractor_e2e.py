import shutil

import pytest

from tests.synthetic import SAMPLE, make_bol_pdf, scan_noise

pytestmark = pytest.mark.skipif(shutil.which("tesseract") is None, reason="Tesseract no instalado")


def test_reads_synthetic_bols_end_to_end():
    import contact_extractor as ce
    import contact_review as cr

    pdf = ce.read_pdf(make_bol_pdf(SAMPLE), "VRP_test.pdf", workers=1)
    assert pdf.skipped == []
    contacts = {c.bol: c for c in cr.build_contacts([pdf])}

    jane = contacts["3049901"]
    assert (jane.name, jane.email, jane.state) == ("Jane Testwell", "jane.testwell@example.com", "TX")
    assert jane.phone.endswith("15551230147")
    assert jane.status == "ok"

    omar = contacts["3049902"]
    assert omar.email == "omar.f@sample.org" and omar.state == "FL"

    # Bloque vacio: ya no es rojo, pero con el estado deducido del ZIP (no estaba escrito) nunca queda en verde
    empty = contacts["3049903"]
    assert empty.status == "doubt" and "empty_block" in empty.reasons
    assert (empty.name, empty.email, empty.phone) == ("", "", "")
    assert empty.state == "PA" and "state_from_zip" in empty.reasons


def test_carrier_is_read_from_the_ship_from_block():
    import contact_extractor as ce

    bex = [{**SAMPLE[0], "ship_from": ["IEC TECHNOLOGIES S. DE R.L. DE C.V.", "3000 HANOVER ST"]}]
    vrp = [{**SAMPLE[1], "ship_from": ["Hewlett Packard Enterprise c/o Foxconn", "Houston TX"]}]
    nada = [SAMPLE[2]]
    assert [p.carrier for p in ce.read_pdf(make_bol_pdf(bex), "x.pdf", workers=1).pages] == ["BEX"]
    assert [p.carrier for p in ce.read_pdf(make_bol_pdf(vrp), "x.pdf", workers=1).pages] == ["VRP"]
    assert [p.carrier for p in ce.read_pdf(make_bol_pdf(nada), "x.pdf", workers=1).pages] == [""]


def test_light_mode_skips_the_contact_block():
    import contact_extractor as ce

    page = ce.read_pdf(make_bol_pdf(SAMPLE[:1]), "x.pdf", workers=1, contact=False).pages[0]
    assert page.bol.value == "3049901" and page.state.value == "TX"
    assert page.name.value == page.email.value == page.phone.value == ""


def test_email_cut_by_the_line_width_is_put_back_together():
    """BEX parte la cadena nombre/correo/telefono por ancho: el .COM sale como ".CO" + "M" y un dominio, a media palabra."""
    import contact_extractor as ce

    pdf = make_bol_pdf([
        {"bol": "98100001", "name": "", "email": "", "phone": "", "city_line": "MADISON, WI 53703",
         "lines": ["JANE TESTWELL /", "R0123/JTESTWELL@SAMPLEMMC.CO", "M/1-+15551230147"]},
        {"bol": "98100002", "name": "", "email": "", "phone": "", "city_line": "COLUMBUS, OH 43004",
         "lines": ["OMAR FICTIONAL", "PO#AB-LL-006-1/omar.fictional@sam", "plegroup.com/1-+15559876543"]},
    ])
    first, second = ce.read_pdf(pdf, "BEX_x.pdf", workers=1).pages
    assert first.email.value == "JTESTWELL@SAMPLEMMC.COM" and first.phone.value == "1+15551230147"
    assert second.email.value == "omar.fictional@samplegroup.com"  # sin un punto inventado entre "sam" y "plegroup"
    assert second.phone.value == "1+15559876543"


BLANK = {"bol": "3050555", "name": "", "email": "", "phone": "", "city_line": "WHITELAND, IN 46184", "empty": True}


@pytest.mark.parametrize("seed, noise", [
    (1, dict(sigma=10, specks=0.004)),
    (2, dict(sigma=10, specks=0.004)),
    (3, dict(sigma=18, specks=0.01, blotches=6, jpeg=40)),
])
def test_a_blank_block_with_scan_noise_is_not_read_as_text(seed, noise):
    """Un escaneo con grano deja tinta suelta en el bloque en blanco; el OCR la convertia en texto basura."""
    import contact_extractor as ce
    import contact_review as cr

    pdf = ce.read_pdf(scan_noise(make_bol_pdf([BLANK]), seed=seed, **noise), "VRP_scan.pdf", workers=1)
    assert pdf.pages[0].empty_block
    contact = cr.build_contacts([pdf])[0]
    assert (contact.name, contact.email, contact.phone) == ("", "", "")
    assert contact.status != "fail" and "missing:name" not in contact.reasons


def test_text_that_belongs_to_the_form_does_not_become_a_name():
    """"Date:" y "Shipper Signature:" (la fila de abajo) pueden caer dentro del recorte del bloque."""
    import contact_extractor as ce

    def labels(page):
        page.insert_text((440, 196), "Date:", fontname="helv", fontsize=8)
        page.insert_text((14, 196), "Shipper Signature:", fontname="hebo", fontsize=8)

    import fitz

    doc = fitz.open(stream=make_bol_pdf([BLANK]), filetype="pdf")
    labels(doc[0])
    page = ce.read_pdf(scan_noise(doc.tobytes(), seed=1, sigma=12, specks=0.006, blotches=3), "x.pdf", workers=1).pages[0]
    assert page.empty_block and page.name.value == ""


def test_real_text_is_still_read_through_scan_noise():
    import contact_extractor as ce
    import contact_review as cr

    pdf = ce.read_pdf(scan_noise(make_bol_pdf(SAMPLE[:2]), seed=3, sigma=10, specks=0.004), "VRP_scan.pdf", workers=1)
    contacts = {c.bol: c for c in cr.build_contacts([pdf])}
    assert not any(p.empty_block for p in pdf.pages)
    assert contacts["3049901"].email.lower() == "jane.testwell@example.com"
    assert contacts["3049902"].name == "Omar Fictional" and contacts["3049902"].email.lstrip("-") == "omar.f@sample.org"
