import hashlib
import io
import json
import re
from datetime import datetime, timedelta, timezone
import subprocess
import sys
import tempfile
import time
import types
import unicodedata
import zipfile
from pathlib import Path
from unittest import mock
from urllib.parse import unquote

import numpy as np
import pymupdf
import pytest
from PIL import Image, ImageChops, ImageDraw, ImageFilter

import app as euamopdf
import pki as certs


@pytest.fixture
def client():
    return euamopdf.app.test_client()


def noise(size, sigma, seed=0):
    """Ruído gaussiano como o do Image.effect_noise, mas sempre o mesmo: teste reproduzível."""
    values = np.random.default_rng(seed).normal(128, sigma, (size[1], size[0]))
    return Image.fromarray(values.clip(0, 255).astype(np.uint8))


def make_pdf(pages=3, **save_options):
    doc = pymupdf.open()
    for i in range(pages):
        doc.new_page().insert_text((72, 72), f"Pagina {i + 1}")
    return doc.tobytes(**save_options)


def make_image(mode="RGB", size=(200, 100), color=(0, 0, 255), fmt="PNG", **save_options):
    buf = io.BytesIO()
    Image.new(mode, size, color).save(buf, fmt, **save_options)
    return buf.getvalue()


def post(client, action, *files, headers=None, **form):
    """files: pares (nome, conteúdo)."""
    data = {"action": action, "file": [(io.BytesIO(content), name) for name, content in files], **form}
    return client.post("/convert", data=data, content_type="multipart/form-data", headers=headers or {})


def texts(pdf):
    return [page.get_text().strip() for page in pymupdf.open(stream=pdf, filetype="pdf")]


def unzip(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    return {name: z.read(name) for name in z.namelist()}


# --- Organizar ---

def test_merge_keeps_upload_order(client):
    r = post(client, "merge-pdf", ("b.pdf", make_pdf(2)), ("a.pdf", make_pdf(1)))
    assert r.status_code == 200
    assert texts(r.data) == ["Pagina 1", "Pagina 2", "Pagina 1"]


def test_split_every_page_into_zip(client):
    r = post(client, "split-pdf", ("doc.pdf", make_pdf(3)))
    files = unzip(r.data)
    assert sorted(files) == ["pag_1.pdf", "pag_2.pdf", "pag_3.pdf"]
    assert texts(files["pag_2.pdf"]) == ["Pagina 2"]


@pytest.mark.parametrize("spec, expected", [
    ("2-3", ["Pagina 2", "Pagina 3"]),
    ("3, 1", ["Pagina 3", "Pagina 1"]),
    ("1-2,3", ["Pagina 1", "Pagina 2", "Pagina 3"]),
])
def test_split_page_list(client, spec, expected):
    r = post(client, "split-pdf", ("doc.pdf", make_pdf(3)), pages=spec)
    assert r.status_code == 200
    assert texts(r.data) == expected


@pytest.mark.parametrize("spec", ["0-1", "3-1", "1-9", "4", "-2", "abc", " , "])
def test_split_rejects_invalid_pages(client, spec):
    r = post(client, "split-pdf", ("doc.pdf", make_pdf(3)), pages=spec)
    assert r.status_code == 400


def make_photo_pdf():
    """PDF com uma foto de alta resolução numa área pequena da página."""
    buf = io.BytesIO()
    noise((1200, 1200), 60).convert("RGB").save(buf, "PNG")
    doc = pymupdf.open()
    doc.new_page().insert_image(pymupdf.Rect(72, 72, 272, 272), stream=buf.getvalue())
    return doc.tobytes()


@pytest.mark.parametrize("level", ["recomendada", "forte"])
def test_compress_reduces_images(client, level):
    original = make_photo_pdf()
    r = post(client, "compress-pdf", ("foto.pdf", original), level=level)
    assert r.status_code == 200
    assert len(r.data) < len(original) / 2
    assert "Reduzido de" in unquote(r.headers["X-Mensagem"])


def make_scan_pdf(dpi):
    """Página A4 escaneada: uma foto ocupando a página inteira na resolução dada."""
    size = (round(595 / 72 * dpi), round(842 / 72 * dpi))
    doc = pymupdf.open()
    doc.new_page().insert_image(pymupdf.paper_rect("a4"), stream=make_photo(size, quality=90))
    return doc.tobytes()


@pytest.mark.parametrize("level, width", [("recomendada", 1240), ("forte", 794)])
def test_compress_pdf_reaches_the_target_resolution(client, level, width):
    # 200 DPI -> 150 ou 96 DPI: fatores que não são potência de 2, que o MuPDF não reduzia
    r = post(client, "compress-pdf", ("scan.pdf", make_scan_pdf(200)), level=level)
    [image] = pymupdf.open(stream=r.data, filetype="pdf")[0].get_image_info()
    assert abs(image["width"] - width) <= 2
    assert image["bbox"][2] == pytest.approx(595, abs=1)  # continua ocupando a página


def test_compress_pdf_keeps_transparent_and_small_lossless_images(client):
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_image(pymupdf.Rect(0, 0, 200, 200), stream=make_photo((1000, 1000), fmt="PNG", mode="RGBA"))
    page.insert_image(pymupdf.Rect(0, 300, 300, 600), stream=make_photo((300, 300), fmt="PNG"))  # 72 DPI
    r = post(client, "compress-pdf", ("doc.pdf", doc.tobytes()))
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    assert sorted(info["width"] for info in page.get_image_info()) == [300, 1000]
    assert [item[1] > 0 for item in page.get_images(full=True)].count(True) == 1  # a transparência continua


def test_compress_never_makes_file_bigger(client):
    original = make_pdf(1, garbage=4, deflate=True, clean=True, use_objstms=1)
    r = post(client, "compress-pdf", ("texto.pdf", original))
    assert len(r.data) <= len(original)
    assert "já está otimizado" in unquote(r.headers["X-Mensagem"])


def rotations(pdf):
    return [page.rotation for page in pymupdf.open(stream=pdf, filetype="pdf")]


def test_rotate_all_pages(client):
    r = post(client, "rotate-pdf", ("doc.pdf", make_pdf(3)), angle="90")
    assert rotations(r.data) == [90, 90, 90]


def test_rotate_selected_pages_adds_to_current_rotation(client):
    once = post(client, "rotate-pdf", ("doc.pdf", make_pdf(3)), angle="270", pages="1, 3").data
    twice = post(client, "rotate-pdf", ("doc.pdf", once), angle="180", pages="1").data
    assert rotations(twice) == [90, 0, 270]


def test_rotate_requires_valid_angle(client):
    assert post(client, "rotate-pdf", ("doc.pdf", make_pdf()), angle="45").status_code == 400


def test_protect_then_unlock(client):
    r = post(client, "protect-pdf", ("doc.pdf", make_pdf(2)), password="ação123", password2="ação123")
    locked = pymupdf.open(stream=r.data, filetype="pdf")
    assert locked.needs_pass
    assert locked.authenticate("ação123")

    assert post(client, "unlock-pdf", ("doc.pdf", r.data), password="errada").get_data(as_text=True) == "Senha incorreta."
    r = post(client, "unlock-pdf", ("doc.pdf", r.data), password="ação123")
    assert not pymupdf.open(stream=r.data, filetype="pdf").needs_pass
    assert texts(r.data) == ["Pagina 1", "Pagina 2"]


def test_protect_requires_matching_passwords(client):
    assert post(client, "protect-pdf", ("doc.pdf", make_pdf()), password="", password2="").status_code == 400
    assert post(client, "protect-pdf", ("doc.pdf", make_pdf()), password="a", password2="b").status_code == 400


def test_unlock_removes_restrictions_without_password(client):
    restricted = make_pdf(encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="dono",
                          permissions=pymupdf.PDF_PERM_ACCESSIBILITY)
    r = post(client, "unlock-pdf", ("doc.pdf", restricted))
    assert r.status_code == 200
    assert pymupdf.open(stream=r.data, filetype="pdf").metadata["encryption"] is None


def test_unlock_plain_pdf_is_reported(client):
    r = post(client, "unlock-pdf", ("doc.pdf", make_pdf()))
    assert r.status_code == 400


def visual_lines(page):
    """Linhas de texto com direção e posição como o usuário vê a página (já girada)."""
    m = page.rotation_matrix
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            direction = pymupdf.Point(line["dir"]) * m - pymupdf.Point(0, 0) * m
            text = "".join(span["text"] for span in line["spans"])
            yield text, (round(direction.x, 2), round(direction.y, 2)), pymupdf.Rect(line["bbox"]) * m


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_watermark_rises_diagonally_on_any_rotation(client, rotation):
    doc = pymupdf.open()
    doc.new_page().set_rotation(rotation)
    r = post(client, "watermark-pdf", ("doc.pdf", doc.tobytes()), text="CONFIDENCIAL")
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    [(text, direction, bbox)] = visual_lines(page)
    assert text == "CONFIDENCIAL"
    assert direction == (0.71, -0.71)  # sobe da esquerda para a direita
    assert abs(bbox.x0 + bbox.x1 - page.rect.width) < 20  # centralizada


@pytest.mark.parametrize("text", ["", "   ", "Aprovado ✅"])
def test_watermark_rejects_invalid_text(client, text):
    assert post(client, "watermark-pdf", ("doc.pdf", make_pdf()), text=text).status_code == 400


@pytest.mark.parametrize("fmt, expected", [("n", "2"), ("n-de-t", "2 / 3"), ("pagina", "Página 2 de 3")])
def test_number_pages_formats(client, fmt, expected):
    r = post(client, "number-pages", ("doc.pdf", make_pdf(3)), format=fmt)
    page = pymupdf.open(stream=r.data, filetype="pdf")[1]
    assert expected in [text for text, _, _ in visual_lines(page)]


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_number_pages_at_bottom_center_on_any_rotation(client, rotation):
    doc = pymupdf.open()
    doc.new_page().set_rotation(rotation)
    r = post(client, "number-pages", ("doc.pdf", doc.tobytes()))
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    [(text, direction, bbox)] = visual_lines(page)
    assert (text, direction) == ("1", (1.0, 0.0))  # horizontal, como o usuário lê
    assert bbox.y1 > page.rect.height - 30
    assert abs(bbox.x0 + bbox.x1 - page.rect.width) < 5


def make_scanned_pdf(text, rotation=0):
    """PDF só com a imagem do texto, como um escaneamento. Com rotação, a imagem é gravada
    girada e a página a exibe em pé, como fazem muitos scanners."""
    source = pymupdf.open()
    source.new_page().insert_text((72, 100), text, fontsize=18)
    pix = source[0].get_pixmap(dpi=150)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).rotate(rotation, expand=True)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=img.width * 72 / 150, height=img.height * 72 / 150)
    page.insert_image(page.rect, stream=buf.getvalue())
    page.set_rotation(rotation)
    return doc.tobytes()


needs_tesseract = pytest.mark.skipif(
    not (euamopdf.find_tessdata() and Path(euamopdf.find_tessdata(), "por.traineddata").exists()),
    reason="Tesseract com português não instalado")


@needs_tesseract
@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_ocr_makes_scanned_text_searchable(client, rotation):
    scanned = make_scanned_pdf("Contrato de locação número 42", rotation)
    assert texts(scanned) == [""]
    r = post(client, "ocr-pdf", ("scan.pdf", scanned))
    assert r.status_code == 200
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    assert " ".join(page.get_text().split()) == "Contrato de locação número 42"
    assert page.search_for("locação")  # dá para buscar


def test_invisible_text_ignores_degenerate_ocr_boxes():
    page = pymupdf.open().new_page()
    euamopdf.add_invisible_text(page, [(10, 10, 10, 20, "vazia", 0, 0, 0), (10, 20, 50, 20, "achatada", 0, 1, 0),
                                       (10, 30, 60, 45, "certa", 0, 2, 0)])
    assert page.get_text().split() == ["certa"]


@needs_tesseract
def test_ocr_skips_pages_that_already_have_text(client):
    r = post(client, "ocr-pdf", ("doc.pdf", make_pdf()))
    assert r.status_code == 400
    assert "já têm texto" in r.get_data(as_text=True)


def test_ocr_without_tesseract_explains_what_to_install(client, monkeypatch):
    monkeypatch.setattr(euamopdf, "find_tessdata", lambda: None)
    r = post(client, "ocr-pdf", ("scan.pdf", make_pdf()))
    assert r.status_code == 400
    assert "Tesseract" in r.get_data(as_text=True)


def test_organize_reorders_rotates_duplicates_and_deletes(client):
    order = '[{"pagina": 3, "giro": 90}, {"pagina": 1}, {"pagina": 1, "giro": -90}]'
    r = post(client, "organize-pdf", ("doc.pdf", make_pdf(3)), order=order)
    assert texts(r.data) == ["Pagina 3", "Pagina 1", "Pagina 1"]
    assert rotations(r.data) == [90, 0, 270]


@pytest.mark.parametrize("order", ["", "[]", "nao e json", "[1, 2]", '[{"pagina": 4}]', '[{"pagina": 0}]',
                                   '[{"pagina": 1, "giro": 45}]', '{"pagina": 1}', '[{"page": 1}]'])
def test_organize_rejects_invalid_order(client, order):
    assert post(client, "organize-pdf", ("doc.pdf", make_pdf(3)), order=order).status_code == 400


def test_page_thumbnails(client):
    r = client.post("/pages", data={"file": (io.BytesIO(make_pdf(2)), "a.pdf"), "miniaturas": "1"},
                    content_type="multipart/form-data")
    thumbs = r.get_json()["miniaturas"]
    assert len(thumbs) == 2
    assert all(t.startswith("data:image/jpeg;base64,") for t in thumbs)


def make_photo(size=(1600, 1200), fmt="JPEG", quality=95, exif=None, mode="RGB"):
    """Imagem com gradientes e ruído, que se comprime como uma foto de verdade."""
    w, h = size
    img = Image.merge("RGB", [Image.linear_gradient("L").resize(size), Image.radial_gradient("L").resize(size),
                              noise(size, 30)])
    if mode == "RGBA":
        img.putalpha(Image.linear_gradient("L").resize(size))  # topo transparente, base opaca
    buf = io.BytesIO()
    options = {"quality": quality} if fmt in ("JPEG", "WEBP") else {}
    img.save(buf, fmt, **options, **({"exif": exif} if exif else {}))
    return buf.getvalue()


def opened(data):
    return Image.open(io.BytesIO(data))


def compress_image(client, *files, **form):
    return post(client, "compress-image", *files, **form)


def convert_image(client, *files, **form):
    return post(client, "convert-image", *files, **form)


SOURCES = {  # extensão: (nome do formato no Pillow, modo, como gravar)
    "png": ("PNG", "RGBA", "PNG"), "jpg": ("JPEG", "RGB", "JPEG"), "jpeg": ("JPEG", "RGB", "JPEG"), "ico": ("ICO", "RGBA", "ICO"),
}
TARGET_FORMATS = {"png": "PNG", "jpg": "JPEG", "jpeg": "JPEG", "ico": "ICO"}


def source_image(ext, size=(120, 80)):
    _, mode, fmt = SOURCES[ext]
    img = Image.new(mode, size, (200, 30, 30, 255) if mode == "RGBA" else (200, 30, 30))
    buf = io.BytesIO()
    img.save(buf, fmt, **({"sizes": [(min(size),) * 2]} if fmt == "ICO" else {}))
    return buf.getvalue()


@pytest.mark.parametrize("target", TARGET_FORMATS)
@pytest.mark.parametrize("source", SOURCES)
def test_convert_image_between_png_jpg_jpeg_and_ico(client, source, target):
    """Todas as combinações entre PNG, JPG, JPEG e ICO."""
    original = source_image(source, size=(64, 64) if source == "ico" else (120, 80))
    r = convert_image(client, (f"foto.{source}", original), convert_format=target)
    assert r.status_code == 200
    assert r.headers["Content-Disposition"].endswith(f"filename=foto.{target}")
    img = opened(r.data)
    assert img.format == TARGET_FORMATS[target]
    if target != "ico":
        assert img.size == opened(original).size  # a imagem não muda de tamanho
        assert img.convert("RGB").getpixel((5, 5)) == pytest.approx((200, 30, 30), abs=8)  # nem de cor
    if SOURCES[source][0] == TARGET_FORMATS[target]:
        assert r.data == original  # já estava no formato: não é regravada
        assert "já estava" in unquote(r.headers["X-Mensagem"])
    else:
        assert "Convertida para" in unquote(r.headers["X-Mensagem"])


def test_convert_image_goes_by_the_content_not_by_the_name(client):
    """Uma foto JPEG chamada .png é JPEG de verdade: converter para JPG não pode regravá-la."""
    photo = make_photo((200, 100))
    r = convert_image(client, ("foto.png", photo), convert_format="jpg")
    assert r.data == photo and "já estava" in unquote(r.headers["X-Mensagem"])
    assert opened(convert_image(client, ("foto.png", photo), convert_format="png").data).format == "PNG"


def test_convert_image_to_jpg_puts_the_transparency_on_white(client):
    img = Image.new("RGBA", (40, 40), (0, 0, 0, 0))
    ImageDraw.Draw(img).rectangle((20, 0, 39, 39), fill=(255, 0, 0, 255))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    r = convert_image(client, ("logo.png", buf.getvalue()), convert_format="jpg")
    out = opened(r.data)
    assert out.mode == "RGB" and out.getpixel((5, 20)) == (255, 255, 255)  # o transparente, e não preto
    assert out.getpixel((30, 20))[0] > 240 and out.getpixel((30, 20))[1] < 20
    assert "fundo branco" in unquote(r.headers["X-Mensagem"])
    assert "fundo branco" not in unquote(convert_image(client, ("a.png", make_image()), convert_format="jpg").headers["X-Mensagem"])


def test_convert_image_keeps_the_transparency_between_png_and_ico(client):
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    ImageDraw.Draw(img).ellipse((8, 8, 55, 55), fill=(0, 128, 255, 255))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    ico = convert_image(client, ("a.png", buf.getvalue()), convert_format="ico").data
    assert opened(ico).convert("RGBA").getpixel((0, 0))[3] == 0
    back = opened(convert_image(client, ("a.ico", ico), convert_format="png").data)
    assert back.mode == "RGBA" and back.getpixel((0, 0))[3] == 0 and back.getpixel((32, 32)) == (0, 128, 255, 255)


def test_convert_image_to_ico_is_square_with_several_sizes(client):
    """O ICO é quadrado: uma foto 400x200 cabe inteira num quadrado, sem esticar, com os tamanhos do Windows."""
    img = Image.new("RGB", (400, 200), (255, 0, 0))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    ico = opened(convert_image(client, ("faixa.png", buf.getvalue()), convert_format="ico").data)
    assert ico.size == (256, 256) and sorted(ico.info["sizes"]) == [(s, s) for s in (16, 24, 32, 48, 64, 128, 256)]
    ico = ico.convert("RGBA")
    assert ico.getpixel((128, 128)) == (255, 0, 0, 255)  # o meio é a imagem
    assert ico.getpixel((128, 5))[3] == 0 and ico.getpixel((128, 250))[3] == 0  # em cima e embaixo, o quadrado vazio


def test_convert_image_to_ico_handles_tiny_and_odd_images(client):
    tiny = opened(convert_image(client, ("a.png", make_image(size=(8, 8))), convert_format="ico").data)
    assert tiny.size == (16, 16)  # abaixo do menor tamanho de ícone, sobe para 16
    odd = opened(convert_image(client, ("a.png", make_image(size=(100, 30))), convert_format="ico").data)
    assert odd.size == (100, 100) and (100, 100) in odd.info["sizes"]  # o tamanho da própria imagem fica também
    assert opened(convert_image(client, ("a.jpg", make_photo((1, 1))), convert_format="ico").data).size == (16, 16)


def test_convert_image_keeps_the_photo_orientation_and_color_profile(client):
    exif = Image.Exif()
    exif[0x0112] = 6  # gira 90 graus
    photo = make_photo((200, 100), exif=exif)
    out = opened(convert_image(client, ("foto.jpg", photo), convert_format="png").data)
    assert out.size == (100, 200)  # a foto sai em pé, como se vê no celular
    assert opened(convert_image(client, ("foto.jpg", photo), convert_format="ico").data).size == (200, 200)


def test_convert_image_many_files_come_in_a_zip(client):
    files = [("um.png", source_image("png")), ("dois.jpg", source_image("jpg")), ("tres.ico", source_image("ico", (32, 32))),
             ("um.jpeg", source_image("jpeg"))]
    r = convert_image(client, *files, convert_format="png")
    assert r.status_code == 200 and "Imagens_convertidas.zip" in r.headers["Content-Disposition"]
    zipped = unzip(r.data)
    assert sorted(zipped) == ["dois.png", "tres.png", "um.png", "um_2.png"]  # dois "um" não se sobrescrevem
    assert all(Image.open(io.BytesIO(data)).format == "PNG" for data in zipped.values())
    message = unquote(r.headers["X-Mensagem"])
    assert "4 imagens convertidas para PNG" in message and "Uma já estava em PNG" in message


def test_convert_image_refuses_what_it_does_not_convert(client):
    png = source_image("png")
    assert convert_image(client, ("a.png", png), convert_format="gif").status_code == 400  # destino que não existe
    assert convert_image(client, ("a.png", png)).status_code == 400  # sem destino
    assert convert_image(client, ("a.gif", make_image(fmt="GIF")), convert_format="png").status_code == 400  # origem não aceita
    assert convert_image(client, ("a.png", b"isto nao e uma imagem"), convert_format="jpg").status_code == 400
    assert convert_image(client, ("a.ico", b"\x00\x00\x01\x00lixo"), convert_format="png").status_code == 400


def test_convert_image_is_offered_for_the_four_formats(client):
    page = client.get("/").get_data(as_text=True)
    assert 'data-action="convert-image"' in page and 'data-accept=".png,.jpg,.jpeg,.ico"' in page
    assert all(f'<option value="{target}"' in page.split('id="convert-format"')[1].split("</select>")[0] for target in TARGET_FORMATS)


def test_compress_image_levels_get_progressively_smaller(client):
    photo = make_photo()
    sizes = [len(compress_image(client, ("foto.jpg", photo), image_level=level).data)
             for level in ("leve", "recomendada", "forte", "extrema")]
    assert sizes == sorted(sizes, reverse=True)
    assert sizes[0] < len(photo)
    r = compress_image(client, ("foto.jpg", photo), image_level="recomendada")
    assert r.headers["Content-Disposition"].endswith("foto_comprimida.jpg")
    assert opened(r.data).format == "JPEG"
    assert "Reduzida de" in unquote(r.headers["X-Mensagem"])


def test_compress_image_resizes_only_down(client):
    r = compress_image(client, ("foto.jpg", make_photo((3000, 2000))), max_size="1280")
    assert opened(r.data).size == (1280, 853)
    r = compress_image(client, ("pequena.jpg", make_photo((600, 400))), max_size="1280")
    assert opened(r.data).size == (600, 400)


@pytest.mark.parametrize("target, fmt, ext", [("jpeg", "JPEG", ".jpg"), ("webp", "WEBP", ".webp"), ("png", "PNG", ".png")])
def test_compress_image_converts_format(client, target, fmt, ext):
    r = compress_image(client, ("foto.png", make_photo((600, 400), fmt="PNG")), image_format=target)
    assert opened(r.data).format == fmt
    assert r.headers["Content-Disposition"].endswith(f"foto_comprimida{ext}")


def test_compress_image_png_to_jpg_puts_transparency_on_white(client):
    png = make_photo((200, 200), fmt="PNG", mode="RGBA")
    r = compress_image(client, ("logo.png", png), image_format="jpeg")
    assert opened(r.data).getpixel((100, 0))[0] > 240  # topo transparente vira branco


def test_compress_image_png_keeps_transparency_and_reduces_colors(client):
    png = make_photo((400, 300), fmt="PNG", mode="RGBA")
    r = compress_image(client, ("logo.png", png), image_level="forte")
    img = opened(r.data)
    assert img.format == "PNG" and img.mode == "P"
    assert len(img.getcolors(256)) <= 128
    assert "transparency" in img.info or img.convert("RGBA").getextrema()[3][0] < 255
    assert len(r.data) < len(png)


def exif_with_location():
    exif = Image.Exif()
    exif[0x010F] = "Camera do celular"   # fabricante
    exif[0x0112] = 6                      # orientação: gravada deitada
    exif[0x8825] = {2: (23.0, 32.0, 0.0)}   # GPS: latitude (via get_ifd, o Pillow < 11.1 não grava)
    return exif


def test_compress_image_removes_photo_data_by_default_in_the_ui(client):
    photo = make_photo((400, 300), exif=exif_with_location())
    r = compress_image(client, ("foto.jpg", photo), strip_metadata="1")
    img = opened(r.data)
    assert not img.getexif()
    assert img.size == (300, 400)  # a orientação foi aplicada antes de tirar os dados


def test_compress_image_can_keep_photo_data(client):
    photo = make_photo((400, 300), exif=exif_with_location())
    r = compress_image(client, ("foto.jpg", photo))
    exif = opened(r.data).getexif()
    assert exif[0x010F] == "Camera do celular"
    assert 0x0112 not in exif  # orientação já aplicada: não pode ser girada de novo
    assert exif.get_ifd(0x8825)


def test_compress_image_keeps_already_compressed_original(client):
    small = make_photo((400, 300), quality=30)
    r = compress_image(client, ("leve.jpg", small), image_level="leve")
    assert r.data == small
    assert "já estava bem comprimida" in unquote(r.headers["X-Mensagem"])


def test_compress_image_says_when_the_result_is_bigger(client):
    photo = make_photo((400, 300))  # foto JPG que, em PNG sem perda, fica bem maior
    r = compress_image(client, ("foto.jpg", photo), image_level="leve", image_format="png")
    message = unquote(r.headers["X-Mensagem"])
    assert len(r.data) > len(photo)
    assert message.startswith("Ficou maior") and "% maior" in message


def test_compress_many_images_into_zip_without_name_clashes(client):
    r = compress_image(client, ("foto.jpg", make_photo((400, 300))), ("foto.jpg", make_photo((300, 200))),
                       ("tela.png", make_photo((300, 200), fmt="PNG")))
    assert r.headers["Content-Disposition"].endswith("Imagens_comprimidas.zip")
    assert sorted(unzip(r.data)) == ["foto_comprimida.jpg", "foto_comprimida_2.jpg", "tela_comprimida.png"]
    assert unquote(r.headers["X-Mensagem"]).startswith("3 imagens: de")


@pytest.mark.parametrize("name, content", [("anim.gif", make_image(fmt="GIF")), ("foto.jpg", b"nao e imagem")])
def test_compress_image_rejects_other_files(client, name, content):
    assert compress_image(client, (name, content)).status_code == 400


@pytest.mark.filterwarnings("ignore::PIL.Image.DecompressionBombWarning")  # o app o silencia; o pytest reativa
def test_200_megapixel_photos_are_accepted(client):
    """O Pillow recusa por padrão imagens acima de ~179 MP, e a foto de um celular de 200 MP
    (16320 x 12240) era dada como "não é uma imagem válida" em todas as ferramentas de imagem."""
    buf = io.BytesIO()
    Image.new("L", (16320, 12240), 128).save(buf, "JPEG", quality=50)
    photo = buf.getvalue()
    r = compress_image(client, ("foto.jpg", photo), max_size="1920")
    assert r.status_code == 200 and max(opened(r.data).size) == 1920
    r = client.post("/metadata", data={"file": (io.BytesIO(photo), "foto.jpg")}, content_type="multipart/form-data")
    assert r.status_code == 200


def test_image_above_the_limit_gets_its_own_message(client, monkeypatch):
    monkeypatch.setattr(Image, "MAX_IMAGE_PIXELS", 1000)  # o limite de verdade é de 300 MP
    for action in ("compress-image", "jpg-to-pdf", "edit-metadata"):
        r = post(client, action, ("foto.png", make_image()))
        assert r.status_code == 400 and "grande demais" in r.get_data(as_text=True), action


def estimate(client, action, *files, **form):
    r = client.post("/estimate", data={"action": action, "file": [(io.BytesIO(c), n) for n, c in files], **form},
                    content_type="multipart/form-data")
    return r


@pytest.mark.parametrize("form", [
    {"image_level": "recomendada"},
    {"image_level": "extrema", "image_format": "webp"},
    {"image_level": "forte", "image_format": "png", "max_size": "1280"},
    {"image_level": "leve", "max_size": "800"},
])
def test_image_estimate_is_close_to_the_real_result(client, form):
    photos = [("a.jpg", make_photo((3000, 2000))), ("b.jpg", make_photo((1600, 1200), quality=80))]  # a primeira passa pelo mosaico
    r = estimate(client, "compress-image", *photos, **form)
    assert r.status_code == 200
    body = r.get_json()
    assert body["antes"] == sum(len(content) for _, content in photos)
    real = sum(len(data) for data in unzip(compress_image(client, *photos, **form).data).values())
    assert body["depois"] == pytest.approx(real, rel=0.2)


def test_image_estimate_samples_at_least_three_images(client, monkeypatch):
    monkeypatch.setattr(euamopdf, "ESTIMATE_SECONDS", 0)  # prazo esgotado já na primeira imagem
    files = [("foto.jpg", make_photo((1600, 1200))), ("logo.png", make_photo((600, 600), fmt="PNG", mode="RGBA"))]
    form = {"image_level": "forte", "image_format": "webp"}
    body = estimate(client, "compress-image", *files, **form).get_json()
    real = sum(len(data) for data in unzip(compress_image(client, *files, **form).data).values())
    assert body["depois"] == pytest.approx(real, rel=0.15)


def test_image_estimate_never_exceeds_an_original_that_stays(client):
    small = make_photo((400, 300), quality=30)
    body = estimate(client, "compress-image", ("leve.jpg", small), image_level="leve").get_json()
    assert body["depois"] == len(small)


@pytest.mark.parametrize("level", ["recomendada", "forte"])
def test_pdf_estimate_is_close_to_the_real_result(client, level):
    doc = pymupdf.open()
    for dpi in (200, 250, 150):  # três páginas escaneadas, cada uma numa resolução
        doc.insert_pdf(pymupdf.open(stream=make_scan_pdf(dpi), filetype="pdf"))
    pdf = doc.tobytes()
    body = estimate(client, "compress-pdf", ("scan.pdf", pdf), level=level).get_json()
    real = len(post(client, "compress-pdf", ("scan.pdf", pdf), level=level).data)
    assert body["antes"] == len(pdf)
    assert body["depois"] == pytest.approx(real, rel=0.1)


def test_pdf_estimate_with_uncompressed_image(client):
    # Imagem gravada sem compressão: ao salvar, o PDF a comprime, e a estimativa precisa contar com isso
    doc = pymupdf.open()
    page = doc.new_page()
    xref = page.insert_image(page.rect, stream=make_photo((1240, 1754), fmt="PNG"))
    doc.update_stream(xref, pymupdf.Pixmap(doc, xref).samples, compress=False)
    doc.xref_set_key(xref, "Filter", "null")
    doc.xref_set_key(xref, "DecodeParms", "null")
    pdf = doc.tobytes()
    body = estimate(client, "compress-pdf", ("scan.pdf", pdf), level="forte").get_json()
    real = len(post(client, "compress-pdf", ("scan.pdf", pdf), level="forte").data)
    assert 0 < body["depois"] < body["antes"]
    assert body["depois"] == pytest.approx(real, rel=0.2)


def test_pdf_estimate_never_exceeds_the_original(client):
    pdf = make_pdf(1, garbage=4, deflate=True, clean=True, use_objstms=1)
    body = estimate(client, "compress-pdf", ("texto.pdf", pdf)).get_json()
    assert body["depois"] <= body["antes"]


@pytest.mark.parametrize("action, files, status", [
    ("merge-pdf", [("a.pdf", make_pdf())], 400),                       # ferramenta sem estimativa
    ("compress-pdf", [("a.pdf", b"lixo")], 400),                       # arquivo inválido
    ("compress-pdf", [("a.pdf", make_pdf(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="1", owner_pw="1"))], 400),
    ("compress-image", [("a.gif", make_image(fmt="GIF"))], 400),       # tipo não aceito
])
def test_estimate_rejects_what_the_tool_would_reject(client, action, files, status):
    assert estimate(client, action, *files).status_code == status


def test_spread_picks_items_across_the_list():
    assert euamopdf.spread(list(range(10)), 3) == [0, 3, 6]
    assert euamopdf.spread([1, 2], 3) == [1, 2]


# --- Remover fundo ---

class FakeModel:
    """Faz as vezes do ISNet: a máscara é um disco no centro, qualquer que seja a imagem."""
    def __init__(self, found=True):
        yy, xx = np.mgrid[:1024, :1024]
        self.mask = ((yy - 512) ** 2 + (xx - 512) ** 2 < 300 ** 2).astype(np.float32) * found

    def get_inputs(self):
        return [types.SimpleNamespace(name="entrada")]

    def run(self, outputs, feeds):
        x = feeds["entrada"]
        assert x.shape == (1, 3, 1024, 1024) and x.dtype == np.float32 and -0.51 < x.min() and x.max() < 0.51
        return [self.mask[None, None]]


@pytest.fixture
def fake_model(monkeypatch):
    monkeypatch.setattr(euamopdf, "_bg_session", FakeModel())


def remove_bg(client, *files, **form):
    return post(client, "remove-background", *files, **form)


def test_remove_background_keeps_original_pixels_and_size(client, fake_model):
    photo = make_photo((1600, 1200), fmt="PNG")
    r = remove_bg(client, ("foto.png", photo))
    assert r.headers["Content-Disposition"].endswith("foto_sem_fundo.png")
    out, src = opened(r.data), opened(photo).convert("RGB")
    assert out.format == "PNG" and out.mode == "RGBA" and out.size == src.size
    alpha = np.asarray(out)[..., 3]
    assert alpha[600, 800] == 255 and alpha[0, 0] == 0
    inside = alpha == 255  # no objeto, os pixels são exatamente os da fonte
    assert np.array_equal(np.asarray(out)[..., :3][inside], np.asarray(src)[inside])


def test_remove_background_erases_what_was_behind_transparent_pixels(client, fake_model):
    r = remove_bg(client, ("foto.png", make_photo((400, 300), fmt="PNG")))
    pixels = np.asarray(opened(r.data))
    assert not pixels[pixels[..., 3] == 0].any()  # o fundo não fica escondido atrás da transparência


def test_remove_background_follows_photo_orientation_and_keeps_color_profile(client, fake_model):
    img = Image.open(io.BytesIO(make_photo((600, 400))))
    exif = Image.Exif()
    exif[0x0112] = 6
    buf = io.BytesIO()
    img.save(buf, "JPEG", exif=exif, icc_profile=b"perfil de cor de teste")
    out = opened(remove_bg(client, ("foto.jpg", buf.getvalue())).data)
    assert out.size == (400, 600)
    assert out.info.get("icc_profile") == b"perfil de cor de teste"


@pytest.mark.parametrize("form, color", [
    ({"background": "branco"}, (255, 255, 255)),
    ({"background": "preto"}, (0, 0, 0)),
    ({"background": "cor", "background_color": "#2F80ED"}, (47, 128, 237)),
])
def test_remove_background_paints_new_background(client, fake_model, form, color):
    photo = make_photo((400, 300), fmt="PNG")
    out = opened(remove_bg(client, ("foto.png", photo), **form).data)
    assert out.mode == "RGB"
    assert out.getpixel((0, 0)) == color
    assert out.getpixel((200, 150)) == opened(photo).convert("RGB").getpixel((200, 150))


def test_remove_background_webp_is_lossless(client, fake_model):
    photo = make_photo((400, 300), fmt="PNG")
    r = remove_bg(client, ("foto.png", photo), bg_format="webp")
    out = opened(r.data)
    assert out.format == "WEBP" and r.headers["Content-Disposition"].endswith(".webp")
    assert out.convert("RGB").getpixel((200, 150)) == opened(photo).convert("RGB").getpixel((200, 150))


def test_remove_background_keeps_existing_transparency(client, fake_model):
    png = make_photo((400, 400), fmt="PNG", mode="RGBA")  # transparência em degradê: topo transparente
    alpha = np.asarray(opened(remove_bg(client, ("logo.png", png)).data))[..., 3].astype(int)
    source = np.asarray(opened(png))[..., 3].astype(int)
    for y in (120, 200, 300):  # dentro do disco (raio ~117 px), vale a transparência original
        assert abs(alpha[y, 200] - source[y, 200]) <= 1
    assert alpha[200, 10] == 0  # fora do disco, transparente


def test_remove_background_many_images_and_no_subject(client, monkeypatch):
    monkeypatch.setattr(euamopdf, "_bg_session", FakeModel(found=False))
    r = remove_bg(client, ("a.jpg", make_photo((300, 200))), ("a.jpg", make_photo((200, 300))))
    assert sorted(unzip(r.data)) == ["a_sem_fundo.png", "a_sem_fundo_2.png"]
    assert "Nenhum objeto em destaque" in unquote(r.headers["X-Mensagem"])


def test_remove_background_rejects_invalid_color(client, fake_model):
    r = remove_bg(client, ("a.jpg", make_photo((300, 200))), background="cor", background_color="vermelho")
    assert r.status_code == 400


# --- Prévia e correção do remover fundo ---

def png_bytes(img):
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def scene():
    """Fundo azul com textura e dois retângulos amarelos; o 'modelo' só achou o da esquerda."""
    size = (400, 300)
    channel = lambda low, seed: noise(size, 12, seed).point(lambda v: low + v // 4)
    img = Image.merge("RGB", [channel(10, 1), channel(80, 2), channel(160, 3)])
    draw = ImageDraw.Draw(img)
    draw.rectangle((40, 60, 160, 240), fill=(240, 200, 30))
    draw.rectangle((240, 60, 360, 240), fill=(235, 195, 40))
    mask = Image.new("L", size, 0)
    ImageDraw.Draw(mask).rectangle((40, 60, 160, 240), fill=255)
    return img, mask


def dot(size, center, radius=8, scale=1):
    """Traço como a prévia manda: RGBA colorido e semitransparente, no tamanho da tela."""
    layer = Image.new("RGBA", (round(size[0] * scale), round(size[1] * scale)))
    x, y, r = center[0] * scale, center[1] * scale, radius * scale
    ImageDraw.Draw(layer).ellipse((x - r, y - r, x + r, y + r), fill=(40, 200, 80, 120))
    return layer


def refine(client, img, mask, strokes, mode):
    return client.post("/background/refine", content_type="multipart/form-data", data={
        "modo": mode, "file": (io.BytesIO(png_bytes(img)), "cena.png"),
        "mascara": (io.BytesIO(png_bytes(mask)), "mascara.png"),
        "traco": (io.BytesIO(png_bytes(strokes)), "traco.png")})


def region(mask, box):
    x0, y0, x1, y1 = box
    return np.asarray(mask)[y0:y1 + 1, x0:x1 + 1]


def test_background_mask_route_returns_the_model_mask(client, fake_model):
    r = client.post("/background/mask", data={"action": "remove-background", "file": (io.BytesIO(make_photo((600, 400))), "f.jpg")},
                    content_type="multipart/form-data")
    mask = opened(r.data)
    assert r.mimetype == "image/png" and mask.mode == "L" and mask.size == (600, 400)
    assert mask.getpixel((300, 200)) == 255 and mask.getpixel((0, 0)) == 0


def background_restored(new):
    """Fração do fundo azul (fora dos dois retângulos) que foi restaurada por engano."""
    outside = np.asarray(new).copy()
    outside[58:243, 38:163] = 0
    outside[58:243, 238:363] = 0
    return (outside > 127).mean()


def test_refine_restores_the_rest_of_a_part_the_model_cut(client):
    img, mask = scene()
    ImageDraw.Draw(mask).rectangle((115, 100, 160, 200), fill=0)  # o modelo cortou um pedaço do retângulo
    # um clique só, numa prévia com metade do tamanho da imagem
    new = opened(refine(client, img, mask, dot(img.size, (138, 150), radius=10, scale=0.5), "restaurar").data)
    assert (region(new, (117, 102, 158, 198)) > 127).mean() > 0.95
    assert background_restored(new) < 0.02
    assert (region(new, (242, 62, 358, 238)) == 0).all()  # o outro retângulo não foi tocado


def test_refine_erases_leftover_background_but_keeps_the_object(client):
    img, mask = scene()
    ImageDraw.Draw(mask).rectangle((170, 100, 225, 200), fill=255)  # pedaço de fundo que ficou
    new = opened(refine(client, img, mask, dot(img.size, (198, 150)), "apagar").data)
    assert (region(new, (172, 102, 223, 198)) < 128).mean() > 0.95
    assert (region(new, (42, 62, 158, 238)) == 255).all()


def test_refine_restores_a_whole_object_the_model_missed_painted_over(client):
    img, _ = scene()
    nothing = Image.new("L", img.size, 0)  # o modelo não achou nenhum dos dois
    stroke = Image.new("RGBA", img.size)
    ImageDraw.Draw(stroke).line([(70, 90), (130, 210)], fill=(40, 200, 80, 255), width=16)
    new = opened(refine(client, img, nothing, stroke, "restaurar").data)
    assert (region(new, (42, 62, 158, 238)) > 127).mean() > 0.95
    assert (region(new, (242, 62, 358, 238)) == 0).all()  # o outro retângulo, que não foi pintado, não muda
    assert background_restored(new) < 0.02


def test_refine_makes_a_half_transparent_part_solid(client):
    img, mask = scene()
    ImageDraw.Draw(mask).rectangle((240, 60, 360, 240), fill=150)  # o modelo ficou em dúvida no da direita
    stroke = Image.new("RGBA", img.size)
    ImageDraw.Draw(stroke).line([(260, 90), (340, 210)], fill=(40, 200, 80, 255), width=16)  # pintado por dentro dele
    new = opened(refine(client, img, mask, stroke, "restaurar").data)
    assert (region(new, (244, 64, 356, 236)) >= 250).mean() > 0.95


def test_refine_erases_a_half_transparent_leftover(client):
    img, mask = scene()
    ImageDraw.Draw(mask).rectangle((170, 100, 225, 200), fill=110)  # fundo que ficou meio visível
    new = opened(refine(client, img, mask, dot(img.size, (198, 150)), "apagar").data)
    assert (region(new, (174, 104, 221, 196)) <= 5).mean() > 0.95
    assert (region(new, (42, 62, 158, 238)) == 255).all()


def test_refine_does_not_follow_a_stroke_that_spills_over(client):
    img, mask = scene()
    ImageDraw.Draw(mask).rectangle((115, 100, 160, 200), fill=0)
    # traço grosso que começa no pedaço que faltou e passa um raio de pincel para o fundo azul
    stroke = Image.new("RGBA", img.size)
    ImageDraw.Draw(stroke).line([(130, 150), (170, 150)], fill=(40, 200, 80, 255), width=16)
    new = np.asarray(opened(refine(client, img, mask, stroke, "restaurar").data))
    assert (new[102:199, 117:159] > 127).mean() > 0.95
    assert (new[143:158, 168:186] > 127).mean() < 0.5  # o fundo por onde o traço vazou não volta


def test_refine_without_smart_detection_changes_exactly_what_was_painted(client):
    img, mask = scene()
    stroke = Image.new("RGBA", img.size)
    # um pedaço do retângulo que o modelo não achou: com a detecção, ele voltaria inteiro
    ImageDraw.Draw(stroke).rectangle((250, 100, 290, 140), fill=(40, 200, 80, 255))
    r = client.post("/background/refine", content_type="multipart/form-data", data={
        "modo": "restaurar", "inteligente": "0", "file": (io.BytesIO(png_bytes(img)), "cena.png"),
        "mascara": (io.BytesIO(png_bytes(mask)), "mascara.png"), "traco": (io.BytesIO(png_bytes(stroke)), "traco.png")})
    new = np.asarray(opened(r.data))
    assert (new[100:141, 250:291] == 255).all()        # o que foi pintado voltou
    changed = new != np.asarray(mask)
    changed[100:141, 250:291] = False
    assert not changed.any()                           # e nada além disso mudou


def textured(size, rgb, seed):
    """Cor com a textura de uma foto: cada canal varia um pouco em volta do valor dado."""
    return Image.merge("RGB", [noise(size, 12, seed + i).point(lambda v, c=c: min(255, max(0, c - 32 + v // 4)))
                               for i, c in enumerate(rgb)])


@pytest.mark.parametrize("mode", ["restaurar", "apagar"])
def test_refine_does_not_spread_to_a_color_found_only_near_the_stroke(client, mode):
    """Uma cor que só aparece perto do traço (no fundo ao restaurar, no objeto ao apagar) não vai
    junto com a correção. A versão que partia de toda a vizinhança do traço marcada como o lado
    pedido estragava aqui uma área quase 7 vezes maior que o erro."""
    size, restore = (400, 300), mode == "restaurar"
    img = textured(size, (60, 110, 170), 1)  # fundo azul
    obj = Image.new("L", size, 0)
    ImageDraw.Draw(obj).rectangle((60, 60, 220, 240), fill=255)
    stain = Image.new("L", size, 0)
    if restore:  # mancha verde no fundo, ao lado do pedaço do objeto que faltou
        ImageDraw.Draw(stain).ellipse((200, 80, 320, 200), fill=255)
        img.paste(textured(size, (60, 170, 80), 4), mask=stain)
        img.paste(textured(size, (230, 190, 50), 7), mask=obj)
    else:  # mancha vermelha no objeto, ao lado do fundo que sobrou
        ImageDraw.Draw(stain).ellipse((130, 80, 250, 200), fill=255)
        img.paste(textured(size, (230, 190, 50), 7), mask=obj)
        img.paste(textured(size, (200, 60, 60), 10), mask=ImageChops.multiply(stain, obj))
    gt = np.asarray(obj) > 0
    yy, xx = np.ogrid[:size[1], :size[0]]
    error = ((xx - 220) ** 2 + (yy - 140) ** 2 <= 30 ** 2) & (gt if restore else ~gt)
    mask = Image.fromarray(((gt ^ error) * 255).astype(np.uint8))
    stroke = Image.new("RGBA", size)
    ImageDraw.Draw(stroke).line([(205, 132), (210, 148)] if restore else [(232, 132), (238, 148)],
                                fill=(40, 200, 80, 255), width=10)
    new = np.asarray(opened(refine(client, img, mask, stroke, mode).data)) > 127
    assert (new[error] == restore).mean() > 0.95
    assert ((new != (np.asarray(mask) > 127)) & ~error).sum() < 0.05 * error.sum()

@pytest.mark.parametrize("change, message", [
    ({"modo": "pintar"}, "restaurar e apagar"),
    ({"mascara": None}, "Falta a máscara"),
    ({"mascara": Image.new("L", (10, 10))}, "tamanho da imagem"),
    ({"traco": Image.new("RGBA", (400, 300))}, "Pinte por cima"),
])
def test_refine_rejects_bad_requests(client, change, message):
    img, mask = scene()
    data = {"modo": "restaurar", "file": (io.BytesIO(png_bytes(img)), "cena.png"),
            "mascara": mask, "traco": dot(img.size, (300, 150))}
    data.update(change)
    for field in ("mascara", "traco"):
        if data[field] is None:
            del data[field]
        elif isinstance(data[field], Image.Image):
            data[field] = (io.BytesIO(png_bytes(data[field])), f"{field}.png")
    r = client.post("/background/refine", data=data, content_type="multipart/form-data")
    assert r.status_code == 400
    assert message in r.get_data(as_text=True)


def test_download_uses_the_mask_edited_in_the_preview(client, fake_model):
    img, mask = scene()
    r = client.post("/convert", content_type="multipart/form-data", data={
        "action": "remove-background", "file": (io.BytesIO(png_bytes(img)), "cena.png"),
        "mascara": (io.BytesIO(png_bytes(mask)), "mascara.png")})
    alpha = np.asarray(opened(r.data))[..., 3]
    assert np.array_equal(alpha, np.asarray(mask))  # e não o disco do modelo falso


def test_download_needs_one_mask_per_image(client, fake_model):
    img, mask = scene()
    r = client.post("/convert", content_type="multipart/form-data", data={
        "action": "remove-background",
        "file": [(io.BytesIO(png_bytes(img)), "a.png"), (io.BytesIO(png_bytes(img)), "b.png")],
        "mascara": (io.BytesIO(png_bytes(mask)), "mascara.png")})
    assert r.status_code == 400


@pytest.fixture
def model_source(tmp_path, monkeypatch):
    """Um 'modelo' servido de um arquivo local, com o SHA-256 dele."""
    source = tmp_path / "modelo.onnx"
    source.write_bytes(b"modelo de teste" * 1000)
    monkeypatch.setattr(euamopdf, "BG_MODEL_URL", source.as_uri())
    monkeypatch.setattr(euamopdf, "BG_MODEL_SHA256", hashlib.sha256(source.read_bytes()).hexdigest())
    return source


def test_model_download_puts_the_file_in_place(tmp_path, model_source):
    target = tmp_path / "cache" / "modelo.onnx"
    euamopdf.download_bg_model(target)
    assert target.read_bytes() == model_source.read_bytes()
    assert list(target.parent.iterdir()) == [target]  # nada de .part sobrando


def test_model_download_rejects_a_corrupted_file(tmp_path, model_source, monkeypatch):
    monkeypatch.setattr(euamopdf, "BG_MODEL_SHA256", "0" * 64)
    target = tmp_path / "cache" / "modelo.onnx"
    with pytest.raises(euamopdf.UserError, match="corrompido"):
        euamopdf.download_bg_model(target)
    assert list(target.parent.iterdir()) == []


def test_model_download_without_internet(tmp_path, monkeypatch):
    monkeypatch.setattr(euamopdf, "BG_MODEL_URL", (tmp_path / "nao-existe.onnx").as_uri())
    with pytest.raises(euamopdf.UserError, match="internet"):
        euamopdf.download_bg_model(tmp_path / "cache" / "modelo.onnx")


def test_model_goes_to_the_system_cache(monkeypatch, tmp_path):
    monkeypatch.delenv("LOCALAPPDATA", raising=False)
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path))
    assert euamopdf.bg_model_path() == tmp_path / "euamopdf" / "isnet-general-use.onnx"


def test_first_use_warns_about_the_model_download(client, monkeypatch, tmp_path):
    monkeypatch.setattr(euamopdf, "bg_model_path", lambda: tmp_path / "nao-baixado.onnx")
    assert "baixa o modelo de IA" in client.get("/").get_data(as_text=True)
    monkeypatch.setattr(euamopdf, "bg_model_path", lambda: tmp_path)  # "já baixado"
    assert "baixa o modelo de IA" not in client.get("/").get_data(as_text=True)


@pytest.mark.skipif(not euamopdf.bg_model_path().exists(), reason="modelo de remover fundo não baixado")
def test_remove_background_with_the_real_model(client, monkeypatch):
    monkeypatch.setattr(euamopdf, "_bg_session", None)
    scene = Image.open(io.BytesIO(make_photo((1200, 800)))).filter(ImageFilter.GaussianBlur(25))
    subject = Image.new("L", scene.size, 0)
    ImageDraw.Draw(subject).ellipse((400, 200, 800, 600), fill=255)
    scene.paste(Image.new("RGB", scene.size, (230, 60, 40)), mask=subject)  # disco vermelho em destaque
    buf = io.BytesIO()
    scene.save(buf, "PNG")
    alpha = np.asarray(opened(remove_bg(client, ("cena.png", buf.getvalue())).data))[..., 3] > 127
    truth = np.asarray(subject) > 127
    assert (alpha & truth).sum() / (alpha | truth).sum() > 0.9


# --- Metadados ---

XMP_ANTIGO = """<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/"
    xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"
    pdf:Producer="Produtor antigo" xmp:CreatorTool="Writer" pdfaid:part="2" pdfaid:conformance="B">
  <dc:title><rdf:Alt><rdf:li xml:lang="x-default">Título antigo</rdf:li></rdf:Alt></dc:title>
  <dc:creator><rdf:Seq><rdf:li>Autor antigo</rdf:li></rdf:Seq></dc:creator>
</rdf:Description></rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>"""


def pdf_with_metadata(xmp=None):
    doc = pymupdf.open()
    doc.new_page()
    doc.set_metadata({"title": "Título antigo", "author": "Autor antigo", "producer": "Produtor antigo",
                      "creator": "Writer", "creationDate": "D:20260102030405"})
    if xmp:
        doc.set_xml_metadata(xmp)
    return doc.tobytes()


def edit(client, pdf, **form):
    return post(client, "edit-metadata", ("relatorio.pdf", pdf), **form)


NOVOS = {"meta_title": "Relatório de ação", "meta_author": "João da Silva", "meta_subject": "Contas",
         "meta_keywords": "finanças, 2026", "meta_creator": "", "meta_producer": "EuAmoPDF",
         "meta_created": "2026-01-02T03:04:05", "meta_modified": "2026-09-29T14:30:00"}


def test_metadata_route_shows_current_values(client):
    r = client.post("/metadata", data={"file": (io.BytesIO(pdf_with_metadata()), "a.pdf")}, content_type="multipart/form-data")
    values = r.get_json()
    assert values["meta_title"] == "Título antigo" and values["meta_producer"] == "Produtor antigo"
    assert values["meta_created"] == "2026-01-02T03:04:05" and values["meta_modified"] == ""


def test_edit_metadata_updates_the_info_dictionary(client):
    r = edit(client, pdf_with_metadata(), **NOVOS)
    assert r.headers["Content-Disposition"].endswith("relatorio.pdf")
    meta = pymupdf.open(stream=r.data, filetype="pdf").metadata
    assert (meta["title"], meta["author"], meta["subject"], meta["keywords"], meta["producer"]) == \
        ("Relatório de ação", "João da Silva", "Contas", "finanças, 2026", "EuAmoPDF")
    assert meta["creator"] == ""  # campo esvaziado some
    assert euamopdf.parse_pdf_date(meta["modDate"]) == datetime.fromisoformat("2026-09-29T14:30:00").astimezone()


def test_edit_metadata_keeps_xmp_in_sync_and_the_rest_of_it(client):
    r = edit(client, pdf_with_metadata(XMP_ANTIGO), **NOVOS)
    xmp = pymupdf.open(stream=r.data, filetype="pdf").get_xml_metadata()
    assert "Relatório de ação" in xmp and "João da Silva" in xmp and "EuAmoPDF" in xmp
    assert "antigo" not in xmp and "Writer" not in xmp  # nada do valor velho, nem como atributo
    assert xmp.count("Relatório de ação") == 1
    assert 'pdfaid:part="2"' in xmp  # o que não foi editado continua
    assert "2026-09-29T14:30:00" in xmp


@pytest.mark.parametrize("raw", ["D:20260102030405", "D:20260102030400Z", "D:20260102030405+05'30'",
                                 "20260102030405", "2026-01-02T03:04:05", "Tue Jan 02 03:04:05 2026"])  # sem o D: etc.
def test_pdf_date_saved_unchanged_stays_as_it_was(client, raw):
    doc = pymupdf.open()
    doc.new_page()
    doc.set_metadata({"creationDate": raw})
    pdf = doc.tobytes()
    form = {k: v for k, v in client.post("/metadata", data={"file": (io.BytesIO(pdf), "a.pdf")},
                                         content_type="multipart/form-data").get_json().items() if k.startswith("meta_")}
    form["meta_created"] = form["meta_created"].removesuffix(":00")  # o navegador omite os segundos zerados
    r = edit(client, pdf, meta_title="Outro título", **{k: v for k, v in form.items() if k != "meta_title"})
    meta = pymupdf.open(stream=r.data, filetype="pdf").metadata
    assert meta["title"] == "Outro título" and meta["creationDate"] == raw  # sem ganhar nem trocar o fuso


def test_pdf_metadata_only_in_xmp_is_shown_and_kept(client):
    doc = pymupdf.open()
    doc.new_page()
    doc.set_xml_metadata(XMP_ANTIGO.replace('pdfaid:part', 'xmp:CreateDate="2026-01-02T03:04:05Z" pdfaid:part'))
    pdf = doc.tobytes()
    form = {k: v for k, v in client.post("/metadata", data={"file": (io.BytesIO(pdf), "a.pdf")},
                                         content_type="multipart/form-data").get_json().items() if k.startswith("meta_")}
    assert form["meta_title"] == "Título antigo" and form["meta_producer"] == "Produtor antigo"
    assert form["meta_created"] == datetime(2026, 1, 2, 3, 4, 5, tzinfo=timezone.utc).astimezone().strftime("%Y-%m-%dT%H:%M:%S")
    r = edit(client, pdf, **form | {"meta_subject": "Contas"})
    out = pymupdf.open(stream=r.data, filetype="pdf")
    assert out.metadata["title"] == "Título antigo" and "Título antigo" in out.get_xml_metadata()
    assert "2026-01-02T03:04:05Z" in out.get_xml_metadata()  # a data não mexida fica como estava


def test_edit_metadata_does_not_create_xmp(client):
    r = edit(client, pdf_with_metadata(), **NOVOS)
    assert pymupdf.open(stream=r.data, filetype="pdf").get_xml_metadata() == ""


def test_remove_all_metadata(client):
    r = edit(client, pdf_with_metadata(XMP_ANTIGO), meta_strip="1")
    doc = pymupdf.open(stream=r.data, filetype="pdf")
    assert not any(v for k, v in doc.metadata.items() if k != "format")
    assert doc.get_xml_metadata() == ""
    assert "removidos" in unquote(r.headers["X-Mensagem"])


XMP_FOTO = ('<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:exif="http://ns.adobe.com/exif/1.0/" '
            'exif:GPSLatitude="23,33.0S" exif:GPSLongitude="46,38.0W"><dc:title><rdf:Alt>'
            '<rdf:li xml:lang="en">Old photo</rdf:li><rdf:li xml:lang="x-default">Foto antiga</rdf:li></rdf:Alt></dc:title>'
            '</rdf:Description></rdf:RDF></x:xmpmeta>')


def phone_photo(fmt="JPEG"):
    """Foto como a de um celular: câmera, orientação, localização GPS e XMP."""
    exif = Image.Exif()
    exif[0x010F], exif[0x0110], exif[0x0112] = "Samsung", "Galaxy", 6
    exif[0x8825] = {1: "S", 2: (23.0, 33.0, 0.0), 3: "W", 4: (46.0, 38.0, 0.0)}
    img = opened(make_photo((300, 200)))
    buf = io.BytesIO()
    if fmt == "PNG":
        from PIL import PngImagePlugin
        info = PngImagePlugin.PngInfo()
        info.add_itxt("XML:com.adobe.xmp", XMP_FOTO)
        img.save(buf, "PNG", exif=exif, pnginfo=info)
    elif fmt == "JPEG":  # segmento XMP montado à mão: o parâmetro xmp= do JPEG só existe no Pillow 11
        img.save(buf, "JPEG", exif=exif, quality=90)
        data, xmp = buf.getvalue(), b"http://ns.adobe.com/xap/1.0/\x00" + XMP_FOTO.encode()
        return data[:2] + b"\xff\xe1" + (len(xmp) + 2).to_bytes(2, "big") + xmp + data[2:]
    else:
        img.save(buf, fmt, exif=exif, xmp=XMP_FOTO.encode(), quality=90)
    return buf.getvalue()


def image_metadata(client, data, name):
    return client.post("/metadata", data={"file": (io.BytesIO(data), name)}, content_type="multipart/form-data").get_json()


def same_pixels(a, b):
    return np.array_equal(np.asarray(opened(a).convert("RGBA")), np.asarray(opened(b).convert("RGBA")))


FOTO = {"img_title": "Pôr do sol", "img_description": "Na praia", "img_author": "João", "img_copyright": "© João 2026",
        "img_keywords": "praia, férias", "img_software": "", "img_taken": "2026-01-15T18:20:00"}


@pytest.mark.parametrize("fmt, ext", [("JPEG", "jpg"), ("PNG", "png"), ("WEBP", "webp")])
def test_image_metadata_is_read_and_edited_without_touching_the_image(client, fmt, ext):
    src = phone_photo(fmt)
    before = image_metadata(client, src, f"f.{ext}")
    assert before["tipo"] == "imagem" and before["camera"] == "Samsung Galaxy"
    assert before["img_title"] == "Foto antiga" and before["localizacao"] == "-23.55000, -46.63333"
    r = post(client, "edit-metadata", (f"foto.{ext}", src), **FOTO)
    assert r.headers["Content-Disposition"].endswith(f"foto.{ext}")
    assert same_pixels(src, r.data)
    after = image_metadata(client, r.data, f"f.{ext}")
    assert {k: after[k] for k in FOTO if FOTO[k]} == {k: v for k, v in FOTO.items() if v}
    assert after["localizacao"] == "-23.55000, -46.63333"  # sem pedir, a localização fica
    assert opened(r.data).getexif()[0x0112] == 6


@pytest.mark.parametrize("fmt, ext", [("JPEG", "jpg"), ("PNG", "png"), ("WEBP", "webp")])
def test_image_date_taken_goes_to_exif_and_leaves_no_empty_block(client, fmt, ext):
    src = make_photo((200, 150), fmt=fmt)  # sem EXIF nem XMP: a data só pode ir para o bloco Exif novo
    r = post(client, "edit-metadata", (f"f.{ext}", src), img_taken="2026-05-06T07:08:09")
    assert opened(r.data).getexif().get_ifd(0x8769)[0x9003] == "2026:05:06 07:08:09"
    r = post(client, "edit-metadata", (f"f.{ext}", r.data), img_taken="")
    assert 0x8769 not in opened(r.data).getexif()


@pytest.mark.parametrize("creation", ["ter 29 set 2026 14:21:03", "Tue 29 Sep 2026 02:21:03 PM BRT",
                                      "Tue, 29 Sep 2026 14:21:03 GMT", "Tue Sep 29 14:21:03 2026"])
def test_png_creation_time_in_words_is_read_and_kept(client, creation):
    from PIL import PngImagePlugin
    info = PngImagePlugin.PngInfo()  # como o gnome-screenshot grava (idioma do sistema) e como a norma do PNG pede
    info.add_text("Software", "gnome-screenshot")
    info.add_text("Creation Time", creation)
    buf = io.BytesIO()
    opened(make_photo((50, 40), fmt="PNG")).save(buf, "PNG", pnginfo=info)
    form = {k: v for k, v in image_metadata(client, buf.getvalue(), "f.png").items() if k.startswith("img_")}
    assert form["img_taken"] == "2026-09-29T14:21:03" and form["img_software"] == "gnome-screenshot"
    r = post(client, "edit-metadata", ("f.png", buf.getvalue()), **form | {"img_title": "Tela"})
    assert image_metadata(client, r.data, "f.png")["img_taken"] == "2026-09-29T14:21:03"  # editar não apaga a data


@pytest.mark.parametrize("fmt, ext", [("JPEG", "jpg"), ("PNG", "png"), ("WEBP", "webp")])
def test_image_metadata_saved_unchanged_adds_no_exif_block(client, fmt, ext):
    src = phone_photo(fmt)  # EXIF com câmera e GPS, sem o bloco Exif (0x8769)
    form = {k: v for k, v in image_metadata(client, src, f"f.{ext}").items() if k.startswith("img_")}
    r = post(client, "edit-metadata", (f"f.{ext}", src), **form)
    assert 0x8769 not in opened(r.data).getexif()


@pytest.mark.parametrize("fmt, ext", [("JPEG", "jpg"), ("PNG", "png"), ("WEBP", "webp")])
def test_image_location_is_removed_from_exif_and_xmp(client, fmt, ext):
    r = post(client, "edit-metadata", (f"foto.{ext}", phone_photo(fmt)), img_strip_gps="1", **FOTO)
    img = opened(r.data)
    assert not img.getexif().get_ifd(0x8825)
    xmp = img.info.get("xmp") or img.info.get("XML:com.adobe.xmp") or b""
    assert b"GPS" not in (xmp if isinstance(xmp, bytes) else xmp.encode())
    assert image_metadata(client, r.data, f"f.{ext}")["localizacao"] == ""


def photo_with_something_after_it():
    """Foto com outra imagem grudada depois do fim, com a localização dela: é o que guardam as fotos em
    movimento (um vídeo), o MPO de alguns celulares e o trailer das fotos da Samsung."""
    extra = make_photo((40, 30), exif=exif_with_location())
    return make_photo((200, 150)) + extra, extra


@pytest.mark.parametrize("form", [{"img_strip_gps": "1"}, {"meta_strip": "1"}])
def test_removing_the_location_drops_what_comes_after_the_jpeg(client, form):
    photo, extra = photo_with_something_after_it()
    r = post(client, "edit-metadata", ("foto.jpg", photo), **form)
    assert extra not in r.data
    assert same_pixels(r.data, photo)
    assert "depois da foto" in unquote(r.headers["X-Mensagem"])


@pytest.mark.parametrize("options", [{}, {"progressive": True}, {"restart_marker_rows": 1}])
def test_the_end_of_the_jpeg_is_found_exactly(options):
    """O JPEG progressivo tem várias varreduras e segmentos no meio, e os marcadores RST ficam dentro
    dos dados: cortar antes do fim estragaria a foto."""
    buf = io.BytesIO()
    opened(make_photo((400, 300))).save(buf, "JPEG", quality=90, **options)
    jpeg = buf.getvalue()
    assert euamopdf.jpeg_image_end(jpeg + b"depois", jpeg.index(b"\xff\xda")) == len(jpeg)


def test_editing_the_title_keeps_what_comes_after_the_jpeg(client):
    photo, extra = photo_with_something_after_it()
    r = post(client, "edit-metadata", ("foto.jpg", photo), img_title="Praia")
    assert r.data.endswith(extra)


@pytest.mark.parametrize("fmt, ext", [("JPEG", "jpg"), ("PNG", "png"), ("WEBP", "webp")])
def test_remove_all_image_metadata_keeps_orientation(client, fmt, ext):
    src = phone_photo(fmt)
    r = post(client, "edit-metadata", (f"foto.{ext}", src), meta_strip="1")
    img = opened(r.data)
    assert dict(img.getexif()) == {0x0112: 6}  # sem ela, a foto apareceria deitada
    assert not (img.info.get("xmp") or img.info.get("XML:com.adobe.xmp"))
    assert same_pixels(src, r.data)


def iptc_photo():
    """JPEG com IPTC como o do Photoshop: resumo MD5, outro recurso no bloco e textos em Latin-1."""
    def dataset(number, value, record=2):
        return bytes((0x1C, record, number)) + len(value).to_bytes(2, "big") + value
    iptc = (dataset(0, b"\x00\x04") + dataset(5, "Título IPTC".encode("latin-1")) + dataset(25, b"praia") + dataset(25, b"sol")
            + dataset(55, b"20260102") + dataset(60, b"030405-0300") + dataset(80, b"Ana")
            + dataset(90, "São Paulo".encode("latin-1")) + dataset(120, b"Legenda"))
    def resource(number, data):
        return b"8BIM" + number.to_bytes(2, "big") + b"\x00\x00" + len(data).to_bytes(4, "big") + data + b"\x00" * (len(data) & 1)
    body = b"Photoshop 3.0\x00" + resource(0x03ED, bytes(16)) + resource(0x0404, iptc) + resource(0x0425, hashlib.md5(iptc).digest())
    jpeg = make_photo((60, 40), fmt="JPEG")
    return jpeg[:2] + b"\xff\xed" + (len(body) + 2).to_bytes(2, "big") + body + jpeg[2:]


def test_jpeg_iptc_is_read_and_updated_keeping_the_rest(client):
    from PIL import IptcImagePlugin
    src = iptc_photo()
    form = {k: v for k, v in image_metadata(client, src, "f.jpg").items() if k.startswith("img_")}
    assert (form["img_title"], form["img_description"], form["img_author"], form["img_keywords"], form["img_taken"]) == \
        ("Título IPTC", "Legenda", "Ana", "praia, sol", "2026-01-02T03:04:05")
    r = post(client, "edit-metadata", ("f.jpg", src), **form | {"img_title": "Pôr do sol", "img_description": ""})
    img = opened(r.data)
    iptc = IptcImagePlugin.getiptcinfo(img)
    assert iptc[(2, 5)] == "Pôr do sol".encode() and (2, 120) not in iptc  # senão a legenda voltaria na próxima leitura
    assert iptc[(2, 25)] == [b"praia", b"sol"] and iptc[(2, 55)] == b"20260102"
    assert iptc[(2, 90)] == "São Paulo".encode() and iptc[(1, 90)] == b"\x1b%G"  # o que não é do formulário fica, em UTF-8
    body = next(data for marker, data in img.applist if marker == "APP13")
    resources = euamopdf.photoshop_resources(body[len(b"Photoshop 3.0\x00"):])
    assert [r[0] for r in resources] == [b"\x03\xed", b"\x04\x04", b"\x04\x25"]
    assert resources[2][2] == hashlib.md5(resources[1][2]).digest()
    assert image_metadata(client, r.data, "f.jpg")["img_description"] == ""
    assert same_pixels(src, r.data)
    assert "photoshop" not in opened(post(client, "edit-metadata", ("f.jpg", phone_photo()), **FOTO).data).info  # sem IPTC, não ganha um


def test_jpeg_image_data_stays_byte_for_byte_identical(client):
    src = phone_photo("JPEG")
    out = post(client, "edit-metadata", ("foto.jpg", src), **FOTO).data
    assert out[out.index(b"\xff\xda"):] == src[src.index(b"\xff\xda"):]  # nada recomprimido


@pytest.mark.parametrize("lossless, mode", [(False, "RGB"), (True, "RGBA")])  # com perda e transparência já vem estendido
def test_simple_webp_gets_the_extended_header_for_metadata(client, lossless, mode):
    buf = io.BytesIO()
    opened(make_photo((120, 80), fmt="PNG", mode=mode)).save(buf, "WEBP", lossless=lossless)
    src = buf.getvalue()
    assert src[12:16] in (b"VP8 ", b"VP8L")  # sem VP8X
    out = post(client, "edit-metadata", ("icone.webp", src), img_author="João").data
    assert out[12:16] == b"VP8X"
    assert image_metadata(client, out, "i.webp")["img_author"] == "João"
    assert same_pixels(src, out)


def test_edit_metadata_rejects_invalid_date(client):
    assert edit(client, pdf_with_metadata(), meta_created="ontem").status_code == 400


# --- Converter de PDF ---

def test_pdf_to_jpg_converts_every_page(client):
    r = post(client, "pdf-to-jpg", ("doc.pdf", make_pdf(3)), dpi="72")
    files = unzip(r.data)
    assert sorted(files) == ["doc_pag_1.jpg", "doc_pag_2.jpg", "doc_pag_3.jpg"]
    assert Image.open(io.BytesIO(files["doc_pag_1.jpg"])).size == (595, 842)


def test_pdf_to_jpg_single_page_returns_jpg(client):
    r = post(client, "pdf-to-jpg", ("doc.pdf", make_pdf(1)))
    assert Image.open(io.BytesIO(r.data)).format == "JPEG"


def test_pdf_to_word(client):
    r = post(client, "pdf-to-word", ("doc.pdf", make_pdf(2)))
    assert r.status_code == 200
    assert b"Pagina 2" in unzip(r.data)["word/document.xml"]


def test_pdf_to_word_puts_side_by_side_tables_back_side_by_side(tmp_path):
    """Na nova tentativa (sem a detecção de tabelas sem bordas do pdf2docx), as caixas que no PDF ficam
    lado a lado (Data de Nascimento, Identidade, CPF, Sexo) saíam uma embaixo da outra, em escada."""
    docx = pytest.importorskip("docx")
    from docx.oxml.ns import qn
    document = docx.Document()
    document.add_paragraph("Ficha")
    labels = ["Data de Nascimento", "Identidade", "CPF", "Sexo", "Endereço"]
    for label in labels:
        document.add_table(rows=1, cols=1).cell(0, 0).text = label
        document.add_paragraph()  # o pdf2docx separa as tabelas com um parágrafo vazio
    path = tmp_path / "ficha.docx"
    document.save(path)
    blocks = [(0, "TextBlock", (214, 25, 379, 43))] + [(0, "TableBlock", box) for box in (
        (66, 162, 170, 199), (176, 162, 317, 199), (324, 162, 464, 199), (470, 162, 529, 199),
        (66, 206, 529, 243))]  # o Endereço fica embaixo, sozinho
    euamopdf.fix_docx(path, blocks=blocks)
    body = docx.Document(path).element.body
    top = body.findall(qn("w:tbl"))
    assert len(top) == 2  # a linha das quatro caixas e o Endereço
    row = top[0].findall(qn("w:tr"))
    assert len(row) == 1
    inner = [" ".join(t.text for t in tbl.iter(qn("w:t"))) for tbl in row[0].iter(qn("w:tbl"))]
    assert inner == labels[:4]
    assert " ".join(t.text for t in top[1].iter(qn("w:t"))) == "Endereço"


def test_pdf_to_word_puts_a_table_beside_text_where_it_was(tmp_path):
    """Uma tabela ao lado de texto (a caixa "Inscrição Nº" ao lado do título da ficha) saía embaixo
    dele, empurrando a página para baixo. Ela vai para uma caixa de texto na posição do PDF, e o
    título continua centralizado na página."""
    docx = pytest.importorskip("docx")
    from docx.oxml.ns import qn
    document = docx.Document()
    document.add_paragraph("ESCOLINHA DE AIRBADMINTON")
    document.add_table(rows=1, cols=1).cell(0, 0).text = "Inscrição Nº"
    document.add_paragraph()
    document.add_paragraph("ARENA CABO BRANCO")
    path = tmp_path / "ficha.docx"
    document.save(path)
    blocks = [(0, "TextBlock", (62, 32, 405, 74)), (0, "TableBlock", (430, 31, 529, 68)), (0, "TextBlock", (223, 74, 368, 89))]
    euamopdf.fix_docx(path, blocks=blocks)
    body = docx.Document(path).element.body
    assert body.findall(qn("w:tbl")) == []
    anchor = body.find(f"{qn('w:p')}//{qn('wp:anchor')}")
    assert anchor is not None and anchor.getparent().getparent().getparent() is body.findall(qn("w:p"))[0]  # drawing > r > p
    assert anchor.find(f"{qn('wp:positionH')}/{qn('wp:posOffset')}").text == str(430 * 12700)
    assert "Inscrição Nº" in "".join(t.text for t in anchor.iter(qn("w:t")))
    assert [p.text for p in docx.Document(path).paragraphs if p.text] == ["ESCOLINHA DE AIRBADMINTON", "ARENA CABO BRANCO"]


def test_pdf_to_word_column_sections_work_in_any_editor(tmp_path):
    """O pdf2docx grava duas assinaturas lado a lado como duas seções de 2 colunas, a segunda começando
    na próxima coluna: o LibreOffice não conhece esse tipo de quebra e começava uma página nova. E o
    parágrafo vazio de uma quebra de seção, numa página já cheia, abria uma página em branco."""
    docx = pytest.importorskip("docx")
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn

    def section_break(kind, columns=1):
        paragraph = document.add_paragraph()
        paragraph._p.get_or_add_pPr().append(parse_xml(
            f'<w:sectPr {nsdecls("w")}><w:type w:val="{kind}"/><w:cols w:num="{columns}" w:space="720"/></w:sectPr>'))

    document = docx.Document()
    document.add_paragraph("Termo")
    document.add_table(rows=1, cols=1).cell(0, 0).text = "Uniforme"
    document.add_paragraph()  # o separador que o pdf2docx põe depois de toda tabela
    section_break("nextPage")
    document.add_paragraph("Assinatura do aluno")
    section_break("continuous", 2)
    document.add_paragraph("Assinatura do responsável")
    section_break("nextColumn", 2)
    document.add_paragraph("Conta")
    path = tmp_path / "termo.docx"
    document.save(path)
    euamopdf.fix_docx(path)
    body = docx.Document(path).element.body
    kinds = [sect.find(qn("w:type")).get(qn("w:val")) for sect in body.iter(qn("w:sectPr")) if sect.find(qn("w:type")) is not None]
    assert "nextColumn" not in kinds and kinds.count("continuous") == 1
    texts = [el for el in body if el.tag == qn("w:p")]
    signature = next(i for i, p in enumerate(texts) if "aluno" in "".join(t.text for t in p.iter(qn("w:t"))))
    after = texts[signature + 1]
    assert after.find(f".//{qn('w:br')}").get(qn("w:type")) == "column"  # a segunda assinatura vai para a outra coluna
    assert after.find(f"{qn('w:pPr')}/{qn('w:spacing')}").get(qn("w:lineRule")) == "exact"  # a quebra de coluna não ocupa uma linha
    assert after.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:sz')}").get(qn("w:val")) == "2"
    for paragraph in texts:
        if paragraph.find(f".//{qn('w:sectPr')}") is not None and not "".join(t.text for t in paragraph.iter(qn("w:t"))):
            assert paragraph.find(f"{qn('w:pPr')}/{qn('w:spacing')}").get(qn("w:lineRule")) == "exact"
            assert paragraph.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:sz')}").get(qn("w:val")) == "2"  # fonte de 1 pt
    # Entre a tabela e a quebra de seção não sobra o separador: a própria quebra fecha a tabela
    table = body.find(qn("w:tbl"))
    assert table.getnext().find(f".//{qn('w:sectPr')}") is not None


def test_pdf_to_word_keeps_the_table_column_widths(client):
    """O pdf2docx grava a largura certa em cada célula, mas a grade da tabela com as colunas iguais, e
    os editores desenham pela grade: a coluna estreitada quebrava o texto, e a altura exata o cortava."""
    docx = pytest.importorskip("docx")
    from docx.oxml.ns import qn
    doc = pymupdf.open()
    page = doc.new_page()
    for r in range(3):
        x = 72
        for c, width in enumerate((40, 260, 90)):
            cell = pymupdf.Rect(x, 72 + r * 24, x + width, 96 + r * 24)
            page.draw_rect(cell, color=(0, 0, 0), width=0.5)
            page.insert_text(cell.bl + (4, -7), f"L{r}C{c}")
            x += width
    r = post(client, "pdf-to-word", ("tabela.pdf", doc.tobytes()))
    table = docx.Document(io.BytesIO(r.data)).tables[0]._tbl
    grid = [col.get(qn("w:w")) for col in table.tblGrid.findall(qn("w:gridCol"))]
    cells = [tc.tcPr.find(qn("w:tcW")).get(qn("w:w")) for tc in table.findall(qn("w:tr"))[0].findall(qn("w:tc"))]
    assert len(set(cells)) == 3  # as três larguras do PDF
    assert grid == cells


@pytest.fixture
def fake_pdf2docx(monkeypatch):
    """pdf2docx simulado: a conversão n grava um .docx com o texto texts[n]. Devolve (opções de cada
    conversão, texts)."""
    docx = pytest.importorskip("docx")
    import pdf2docx
    calls, texts = [], []

    class Converter:
        def __init__(self, path):
            pass

        def convert(self, out, **options):
            calls.append(options)
            document = docx.Document()
            document.add_paragraph(texts[len(calls) - 1])
            document.save(out)

        def close(self):
            pass

    monkeypatch.setattr(pdf2docx, "Converter", Converter)
    return calls, texts


def test_pdf_to_word_tries_again_when_text_is_lost(client, fake_pdf2docx):
    """A detecção de tabelas sem bordas do pdf2docx descartava o texto de um PDF do "Microsoft Print to
    PDF" (41% das palavras): sem ela, a segunda tentativa traz o texto de volta."""
    calls, texts = fake_pdf2docx
    texts += ["Pagina 1", "Pagina 1 Pagina 2 Pagina 3"]
    r = post(client, "pdf-to-word", ("doc.pdf", make_pdf(3)))
    assert calls == [{}, {"parse_stream_table": False}]
    assert b"Pagina 3" in unzip(r.data)["word/document.xml"]
    assert "X-Mensagem" not in r.headers


def test_pdf_to_word_warns_when_text_is_still_missing(client, fake_pdf2docx):
    calls, texts = fake_pdf2docx
    texts += ["Pagina 1", "Pagina 1 Pagina 2"]
    r = post(client, "pdf-to-word", ("doc.pdf", make_pdf(3)))
    assert b"Pagina 2" in unzip(r.data)["word/document.xml"]  # fica a tentativa com mais texto
    assert "Parte do texto" in unquote(r.headers["X-Mensagem"])


def test_pdf_to_word_uses_the_real_font_name(client):
    """O "Microsoft Print to PDF" chama todas as fontes de CIDFont+F1, F2...; o editor não conhece esse
    nome e usava outra fonte, mais larga, que cortava o texto. O nome real está no arquivo da fonte."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_font(fontname="F1", fontbuffer=pymupdf.Font("tiro").buffer)  # Nimbus Roman, embutida
    page.insert_text((72, 100), "Texto com a fonte renomeada", fontname="F1", fontsize=12)
    pdf = pymupdf.open(stream=doc.tobytes())
    for xref in range(1, pdf.xref_length()):
        for key in ("BaseFont", "FontName"):
            if pdf.xref_get_key(xref, key)[0] == "name":
                pdf.xref_set_key(xref, key, "/CIDFont+F1")
    xml = unzip(post(client, "pdf-to-word", ("doc.pdf", pdf.tobytes())).data)["word/document.xml"].decode()
    assert set(re.findall(r'w:ascii="([^"]+)"', xml)) == {"Nimbus Roman"}


def test_pdf_to_word_keeps_the_image_of_an_annotation(client):
    """O pdf2docx só tira as imagens do conteúdo da página: o selo visível de uma assinatura (gov.br),
    que fica num campo ou numa anotação, sumia."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 100), "Documento assinado")
    try:
        page.add_stamp_annot(pymupdf.Rect(72, 200, 252, 290), stamp=make_image())
    except TypeError:
        pytest.skip("este PyMuPDF não põe imagem num carimbo para montar o PDF do teste")
    xml = unzip(post(client, "pdf-to-word", ("doc.pdf", doc.tobytes())).data)["word/document.xml"].decode()
    assert xml.count("<pic:pic") == 1


def test_pdf_to_word_keeps_the_checkbox_mark(client):
    """O checkbox marcado virava "3", o código do ✓ na fonte ZapfDingbats."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 100), "Aceito os termos")
    box = pymupdf.Widget()
    box.field_type, box.field_name, box.field_value = pymupdf.PDF_WIDGET_TYPE_CHECKBOX, "aceito", True
    box.rect = pymupdf.Rect(190, 88, 204, 102)
    page.add_widget(box)
    xml = unzip(post(client, "pdf-to-word", ("doc.pdf", doc.tobytes())).data)["word/document.xml"].decode()
    assert "✓" in xml and not re.search(r"<w:t[^>]*>\s*3\s*</w:t>", xml)


def test_pdf_to_word_converts_once_when_no_text_is_lost(client, monkeypatch):
    from pdf2docx import Converter
    calls = []
    convert = Converter.convert
    monkeypatch.setattr(Converter, "convert", lambda self, *args, **kwargs: calls.append(kwargs) or convert(self, *args, **kwargs))
    assert post(client, "pdf-to-word", ("doc.pdf", make_pdf(3))).status_code == 200
    assert calls == [{}]


def page_sizes(docx_bytes):
    """(largura, altura) em pontos de cada seção do .docx."""
    xml = unzip(docx_bytes)["word/document.xml"].decode()
    return [(int(w) / 20, int(h) / 20) for w, h in re.findall(r'<w:pgSz w:w="(\d+)" w:h="(\d+)"', xml)]


def test_pdf_to_word_shrinks_pages_bigger_than_word_accepts(client):
    """O Word só aceita página de até 22 polegadas (1584 pt) e corrigia sozinho a que passava disso: uma
    planta A1 saía com altura negativa, e uma A0 com 93 pt. A página é reduzida para caber, com aviso."""
    doc = pymupdf.open()
    doc.new_page(width=595, height=842).insert_text((72, 100), "Pagina A4")
    doc.new_page(width=1684, height=2384).insert_text((100, 200), "Planta A1", fontsize=60)
    doc.new_page(width=2384, height=3370).insert_text((100, 200), "Planta A0", fontsize=60)
    r = post(client, "pdf-to-word", ("planta.pdf", doc.tobytes()))
    assert r.status_code == 200
    sizes = page_sizes(r.data)
    assert len(sizes) == 3 and all(max(size) <= euamopdf.WORD_MAX_PAGE for size in sizes)
    assert sizes[0] == (595, 842)  # a que já cabia não muda
    for (w, h), (full_w, full_h) in zip(sizes[1:], [(1684, 2384), (2384, 3370)]):
        assert w / h == pytest.approx(full_w / full_h, rel=0.01)  # a proporção fica
    xml = unzip(r.data)["word/document.xml"].decode()
    assert all(text in xml for text in ("Pagina A4", "Planta A1", "Planta A0"))
    assert "2 página(s)" in unquote(r.headers["X-Mensagem"])


def test_pdf_to_word_shrinks_a_page_that_is_big_only_after_rotation(client):
    doc = pymupdf.open()
    page = doc.new_page(width=1000, height=2000)
    page.insert_text((72, 100), "Faixa girada", fontsize=40)
    page.set_rotation(90)  # na tela fica 2000 x 1000
    sizes = page_sizes(post(client, "pdf-to-word", ("faixa.pdf", doc.tobytes())).data)
    assert sizes[0][0] == euamopdf.WORD_MAX_PAGE and sizes[0][0] > sizes[0][1]


def test_pdf_to_word_does_not_touch_pages_that_fit(client):
    r = post(client, "pdf-to-word", ("doc.pdf", make_pdf(2)))
    assert page_sizes(r.data) == [(595, 842)] * 2
    assert "X-Mensagem" not in r.headers


def test_fit_pages_to_word_leaves_the_document_alone_when_everything_fits():
    doc = pymupdf.open()
    doc.new_page(width=1584, height=1584)  # exatamente o limite
    fitted, reduced = euamopdf.fit_pages_to_word(doc)
    assert fitted is doc and reduced == 0


LEFT_COLUMN = ["alfa bravo charlie delta echo foxtrot", "golf hotel india juliet kilo lima", "mike november oscar papa quebec", "romeo sierra tango"]
RIGHT_COLUMN = ["omega sigma tau upsilon phi chi", "psi rho pi xi nu mu lambda", "kappa iota theta eta zeta epsilon", "delta gamma beta"]


def two_column_pdf(background=True):
    """Duas colunas de texto justificado como as do Google Docs: o espaço que sobra em cada linha fica
    entre as palavras, cada uma um texto separado, e o fundo branco do tamanho da página vem antes."""
    doc = pymupdf.open()
    page = doc.new_page()
    if background:
        page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
    page.insert_text((200, 60), "Titulo do artigo", fontsize=16)
    font = pymupdf.Font("helv")
    for lines, (x0, x1) in ((LEFT_COLUMN, (60, 290)), (RIGHT_COLUMN, (300, 530))):  # uma coluna inteira, depois a outra
        for i, line in enumerate(lines):
            words, y = line.split(), 120 + 14 * i
            if i == len(lines) - 1:  # a última linha do parágrafo não é justificada
                page.insert_text((x0, y), line, fontsize=10)
                continue
            widths = [font.text_length(word, 10) for word in words]
            x, gap = x0, (x1 - x0 - sum(widths)) / (len(words) - 1)
            for word, width in zip(words, widths):
                page.insert_text((x, y), word + " ", fontsize=10)  # com o espaço depois, como no Google Docs
                x += width + gap
    return doc.tobytes()


def test_pdf_to_word_keeps_two_columns_of_justified_text(client):
    """O MuPDF parte a linha justificada em uma palavra por pedaço, e o Google Docs ainda põe um fundo
    branco do tamanho da página: o pdf2docx via uma página de uma coluna só, com o texto das duas
    colunas misturado em uma tabela. Agora são duas colunas, cada uma na sua ordem."""
    xml = unzip(post(client, "pdf-to-word", ("artigo.pdf", two_column_pdf())).data)["word/document.xml"].decode()
    assert re.search(r'<w:cols [^>]*w:num="2"', xml) and "<w:tbl>" not in xml
    words = " ".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml)).split()
    for column in (LEFT_COLUMN[:3], RIGHT_COLUMN[:3]):
        positions = [words.index(word) for line in column for word in line.split()]
        assert positions == sorted(positions)


def test_drop_page_backgrounds_removes_the_white_page_rectangle():
    pdf = pymupdf.open(stream=two_column_pdf(), filetype="pdf")
    page = pdf[0]
    page.draw_line((100, 300), (400, 300))  # uma linha de verdade, que não pode sair
    before = page.get_text()
    assert euamopdf.drop_page_backgrounds(pdf) == 1
    assert [d["rect"] for d in page.get_drawings()] == [pymupdf.Rect(100, 300, 400, 300)]
    assert page.get_text() == before


def test_drop_page_backgrounds_keeps_a_colored_background_and_the_rest_of_the_page():
    pdf = pymupdf.open(stream=two_column_pdf(background=False), filetype="pdf")
    pdf[0].draw_rect(pdf[0].rect, color=None, fill=(0.9, 0.9, 0.6))  # o amarelo aparece no Word
    pdf[0].draw_rect(pymupdf.Rect(50, 50, 200, 100), color=(0, 0, 0), fill=(1, 1, 1))  # uma caixa branca
    assert euamopdf.drop_page_backgrounds(pdf) == 0
    assert len(pdf[0].get_drawings()) == 2


def test_join_line_fragments_joins_the_pieces_of_a_justified_line():
    page = pymupdf.open(stream=two_column_pdf(), filetype="pdf")[0]
    raw = page.get_text("rawdict", flags=64)["blocks"]
    assert sum(len(block["lines"]) for block in raw if block["type"] == 0) > 20  # uma palavra por linha
    blocks = euamopdf.join_line_fragments(raw)
    lines = [["".join(c["c"] for s in line["spans"] for c in s["chars"]).strip() for line in block["lines"]] for block in blocks]
    assert lines == [["Titulo do artigo"], LEFT_COLUMN, RIGHT_COLUMN]


def test_join_line_fragments_leaves_alone_a_line_that_does_not_reach_the_edge():
    """Uma linha com um vão grande no meio (um preço à direita de um nome) que não vai até a borda do
    texto do bloco não é justificada: fica em pedaços, como o pdf2docx a entende melhor."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((60, 100), "Item de uma lista bem comprida que vai ate o fim", fontsize=10)
    page.insert_text((60, 114), "Cafe", fontsize=10)
    page.insert_text((150, 114), "R$ 5,00", fontsize=10)
    page.insert_text((60, 128), "Pao", fontsize=10)
    page.insert_text((150, 128), "R$ 2,00", fontsize=10)
    raw = page.get_text("rawdict", flags=64)["blocks"]
    before = [len(block["lines"]) for block in raw]
    assert [len(block["lines"]) for block in euamopdf.join_line_fragments(raw)] == before


def scanned_pdf(pages=2, text=False):
    doc = pymupdf.open()
    for _ in range(pages):
        page = doc.new_page()
        page.insert_image(page.rect, stream=make_image(size=(300, 400)))
        if text:
            page.insert_text((72, 100), "Legenda da foto")
    return doc.tobytes()


def test_pdf_to_word_warns_when_the_pdf_is_scanned(client):
    """Um PDF só de imagens saía como um .docx só com as imagens, sem dizer nada: quem esperava um
    Word editável não percebia. O OCR deixa o texto selecionável antes da conversão."""
    r = post(client, "pdf-to-word", ("scan.pdf", scanned_pdf()))
    assert r.status_code == 200
    assert "OCR" in unquote(r.headers["X-Mensagem"])
    assert unzip(r.data)["word/document.xml"].decode().count("<pic:pic") == 2


def test_pdf_to_word_does_not_warn_about_ocr_when_there_is_text(client):
    assert "X-Mensagem" not in post(client, "pdf-to-word", ("foto.pdf", scanned_pdf(text=True))).headers
    blank = pymupdf.open()
    blank.new_page()
    assert "X-Mensagem" not in post(client, "pdf-to-word", ("branco.pdf", blank.tobytes())).headers


def test_pdf_to_word_joins_the_warnings_in_one_message(client, fake_pdf2docx):
    """O cabeçalho X-Mensagem leva uma mensagem só: os avisos da mesma conversão vêm juntos."""
    calls, texts = fake_pdf2docx
    texts += ["x", "x"]
    doc = pymupdf.open()
    doc.new_page(width=2000, height=2000).insert_text((72, 100), "Pagina grande com bastante texto")
    message = unquote(post(client, "pdf-to-word", ("g.pdf", doc.tobytes())).headers["X-Mensagem"])
    assert "reduzidas" in message and "Parte do texto" in message


def test_pdf_to_word_converts_one_file_at_a_time(tmp_path, monkeypatch):
    """O pdf2docx guarda a rotação da página numa variável de classe: duas conversões ao mesmo tempo
    (o servidor usa threads) poderiam usar a matriz uma da outra."""
    docx = pytest.importorskip("docx")
    import pdf2docx
    import threading
    state = {"now": 0, "most": 0}
    guard = threading.Lock()

    class Converter:
        def __init__(self, path):
            pass

        def convert(self, out, **options):
            with guard:
                state["now"] += 1
                state["most"] = max(state["most"], state["now"])
            time.sleep(0.05)
            document = docx.Document()
            document.add_paragraph("Pagina 1 Pagina 2 Pagina 3")
            document.save(out)
            with guard:
                state["now"] -= 1

        def close(self):
            pass

    monkeypatch.setattr(pdf2docx, "Converter", Converter)
    errors = []

    def run(n):
        folder = tmp_path / str(n)
        folder.mkdir()
        path = folder / "in.pdf"
        path.write_bytes(make_pdf(3))
        try:
            euamopdf.pdf_to_word([(path, "doc")], {}, folder)
        except Exception as e:  # a thread não propaga a falha sozinha
            errors.append(e)

    threads = [threading.Thread(target=run, args=(n,)) for n in range(4)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert not errors and state["most"] == 1


def make_table_pdf(rows):
    """PDF com uma tabela de bordas desenhadas, como as geradas por planilhas."""
    doc = pymupdf.open()
    page = doc.new_page()
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = pymupdf.Rect(72 + c * 120, 72 + r * 24, 192 + c * 120, 96 + r * 24)
            page.draw_rect(cell, color=(0, 0, 0), width=0.5)
            page.insert_text(cell.bl + (4, -7), value)
    return doc.tobytes()


def test_pdf_to_excel_extracts_tables(client):
    openpyxl = pytest.importorskip("openpyxl")
    rows = [["Produto", "Preço"], ["Café", "12,50"], ["Pão", "0,75"]]
    r = post(client, "pdf-to-excel", ("tabela.pdf", make_table_pdf(rows)))
    assert r.status_code == 200
    sheet = openpyxl.load_workbook(io.BytesIO(r.data)).worksheets[0]
    assert [[cell.value for cell in row] for row in sheet.iter_rows()] == [["Produto", "Preço"], ["Café", 12.5], ["Pão", 0.75]]


def draw_table(page, rows, top):
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = pymupdf.Rect(72 + c * 150, top + r * 22, 222 + c * 150, top + 22 + r * 22)
            page.draw_rect(cell, color=(0, 0, 0), width=0.5)
            page.insert_text(cell.bl + (4, -7), value, fontsize=9)


def test_pdf_to_excel_joins_a_table_that_continues_on_the_next_page(client):
    """Uma tabela longa, que passa para a página seguinte repetindo o cabeçalho, virava uma aba por
    página."""
    openpyxl = pytest.importorskip("openpyxl")
    doc = pymupdf.open()
    for p in range(2):
        draw_table(doc.new_page(), [["Item", "Quantidade"]] + [[f"Item {p * 30 + i + 1}", "1"] for i in range(30)], 60)
    wb = openpyxl.load_workbook(io.BytesIO(post(client, "pdf-to-excel", ("longa.pdf", doc.tobytes())).data))
    assert len(wb.worksheets) == 1
    values = [row for row in wb.worksheets[0].iter_rows(values_only=True)]
    assert values[0] == ("Item", "Quantidade") and len(values) == 61 and values[-1] == ("Item 60", "1")


def test_pdf_to_excel_keeps_different_tables_apart(client):
    openpyxl = pytest.importorskip("openpyxl")
    doc = pymupdf.open()
    page = doc.new_page()
    draw_table(page, [["Produto", "Preço"], ["Café", "12,50"]], 60)
    draw_table(page, [["Cidade", "Estado"], ["Recife", "PE"]], 400)
    draw_table(doc.new_page(), [["Nome", "Idade"], ["Ana", "30"]], 600)  # nem no alto da página seguinte
    wb = openpyxl.load_workbook(io.BytesIO(post(client, "pdf-to-excel", ("tabelas.pdf", doc.tobytes())).data))
    assert len(wb.worksheets) == 3


def test_pdf_to_excel_finds_tables_without_borders(client):
    """Extratos de banco alinham as colunas sem desenhar linhas: a busca por linhas não achava nada, e
    a mensagem mandava passar OCR num PDF que já tem texto."""
    openpyxl = pytest.importorskip("openpyxl")
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((60, 60), "Extrato da conta corrente - outubro de 2026", fontsize=12)
    rows = [("Data", "Descrição", "Valor", "Saldo"), ("01/10/2026", "PIX recebido", "1.234,56", "5.000,00"),
            ("02/10/2026", "Boleto pago", "-250,00", "4.750,00"), ("03/10/2026", "Tarifa", "-12,90", "4.737,10")]
    for i, row in enumerate(rows):
        for x, text in zip((60, 150, 330, 430), row):
            page.insert_text((x, 100 + 18 * i), text, fontsize=10)
    r = post(client, "pdf-to-excel", ("extrato.pdf", doc.tobytes()))
    assert r.status_code == 200
    sheet = openpyxl.load_workbook(io.BytesIO(r.data)).worksheets[0]
    values = [[cell.value for cell in row] for row in sheet.iter_rows()]
    assert [datetime(2026, 10, 1), "PIX recebido", 1234.56, 5000.0] in values
    assert not any(all(v is None for v in row) for row in values)  # sem as linhas vazias da detecção
    assert "linhas" in unquote(r.headers["X-Mensagem"])  # avisa que a tabela pode precisar de ajuste


def test_pdf_to_excel_writes_amounts_and_dates_as_such(client):
    """Valores e datas entravam como texto, e o Excel não somava nem ordenava por data. Inteiros
    continuam texto: contas, CEPs e documentos têm zeros à esquerda."""
    openpyxl = pytest.importorskip("openpyxl")
    rows = [["Data", "Valor", "CPF", "Conta"],
            ["01/10/2026", "1.234,56", "123.456.789-00", "000123"],
            ["31/12/2026", "-12,90", "01001-000", "R$ 10,00"]]
    r = post(client, "pdf-to-excel", ("extrato.pdf", make_table_pdf(rows)))
    sheet = openpyxl.load_workbook(io.BytesIO(r.data)).worksheets[0]
    assert [[cell.value for cell in row] for row in sheet.iter_rows(min_row=2)] == [
        [datetime(2026, 10, 1), 1234.56, "123.456.789-00", "000123"],
        [datetime(2026, 12, 31), -12.9, "01001-000", 10.0]]
    assert sheet["B2"].number_format == "#,##0.00" and sheet["A2"].number_format == "dd/mm/yyyy"


def test_pdf_to_excel_without_tables(client):
    r = post(client, "pdf-to-excel", ("texto.pdf", make_pdf()))
    assert r.status_code == 400
    assert "Nenhuma tabela" in r.get_data(as_text=True)


def test_pdf_to_ppt_one_slide_per_page(client):
    pptx = pytest.importorskip("pptx")
    doc = pymupdf.open()
    doc.new_page(width=842, height=595)  # A4 deitada
    doc.new_page(width=595, height=842)  # A4 em pé: deve caber sem distorcer
    r = post(client, "pdf-to-ppt", ("slides.pdf", doc.tobytes()))
    assert r.status_code == 200
    prs = pptx.Presentation(io.BytesIO(r.data))
    assert len(prs.slides) == 2
    assert prs.slide_width > prs.slide_height
    picture = prs.slides[1].shapes[0]
    assert picture.height == prs.slide_height
    assert abs(picture.width / picture.height - 595 / 842) < 0.01


def ppt_texts(data):
    pptx = pytest.importorskip("pptx")
    prs = pptx.Presentation(io.BytesIO(data))
    return prs, [[shape.text_frame.text for shape in slide.shapes if shape.has_text_frame] for slide in prs.slides]


def test_pdf_to_ppt_text_is_editable(client):
    """Cada página virava uma imagem só, e o texto não dava para editar (o iLovePDF entrega editável)."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.draw_rect(pymupdf.Rect(60, 200, 300, 260), color=None, fill=(0.2, 0.4, 0.8))  # o desenho fica no fundo
    page.insert_text((72, 100), "Relatório anual", fontsize=20)
    page.insert_text((72, 130), "Receita cresceu 12%", fontsize=11, color=(0.8, 0, 0))
    prs, texts = ppt_texts(post(client, "pdf-to-ppt", ("relatorio.pdf", doc.tobytes())).data)
    assert texts == [["Relatório anual", "Receita cresceu 12%"]]
    shapes = prs.slides[0].shapes
    title, line = shapes[1].text_frame.paragraphs[0].runs[0], shapes[2].text_frame.paragraphs[0].runs[0]
    assert round(title.font.size.pt) == 20 and str(line.font.color.rgb) == "CC0000"
    # Na imagem de fundo, onde estava o texto agora é só o branco da página; o desenho continua lá
    background = Image.open(io.BytesIO(shapes[0].image.blob)).convert("L")
    dpi = background.width / 595
    assert background.crop([round(v * dpi) for v in (72, 82, 230, 104)]).getextrema()[0] > 200
    assert background.getpixel((round(150 * dpi), round(230 * dpi))) < 150


def test_pdf_to_ppt_scanned_page_stays_an_image(client):
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_image(page.rect, stream=make_photo((400, 560)))
    # O texto invisível que o OCR põe por cima da imagem não pode virar texto visível no slide
    page.insert_text((72, 100), "texto do OCR", render_mode=3)
    prs, texts = ppt_texts(post(client, "pdf-to-ppt", ("escaneado.pdf", doc.tobytes())).data)
    assert texts == [[]]
    assert len(prs.slides[0].shapes) == 1


# --- Converter para PDF ---

def test_images_to_pdf_one_a4_page_per_image(client):
    r = post(client, "jpg-to-pdf", ("a.png", make_image()), ("b.jpg", make_image(fmt="JPEG")))
    doc = pymupdf.open(stream=r.data, filetype="pdf")
    assert doc.page_count == 2
    assert [round(x) for x in doc[0].rect] == [0, 0, 842, 595]  # imagem deitada, A4 deitada


def test_images_to_pdf_transparency_becomes_white(client):
    r = post(client, "jpg-to-pdf", ("t.png", make_image("RGBA", color=(0, 0, 0, 0))))
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    assert page.get_pixmap(dpi=10).pixel(10, 10) == (255, 255, 255)


def test_images_to_pdf_follows_exif_orientation(client):
    img = Image.new("RGB", (400, 300))
    exif = img.getexif()
    exif[0x0112] = 6  # foto de celular: gravada deitada, deve ser exibida em pé
    buf = io.BytesIO()
    img.save(buf, "JPEG", exif=exif)
    r = post(client, "jpg-to-pdf", ("foto.jpg", buf.getvalue()))
    page = pymupdf.open(stream=r.data, filetype="pdf")[0]
    assert page.rect.height > page.rect.width


def test_images_to_pdf_keeps_every_page_of_a_tiff(client):
    """TIFF de scanner ou fax costuma ter várias páginas; só a primeira ia para o PDF."""
    pages = [Image.new("L", (200, 300), shade) for shade in (40, 128, 220)]
    buf = io.BytesIO()
    pages[0].save(buf, "TIFF", save_all=True, append_images=pages[1:])
    r = post(client, "jpg-to-pdf", ("digitalizado.tif", buf.getvalue()))
    assert pymupdf.open(stream=r.data).page_count == 3


def test_images_to_pdf_keeps_16_bit_images(client):
    """PNG de 16 bits em tons de cinza saía como uma página branca."""
    gradient = np.tile(np.linspace(0, 65535, 600), (400, 1)).astype(np.uint16)
    buf = io.BytesIO()
    Image.fromarray(gradient).save(buf, "PNG")
    r = post(client, "jpg-to-pdf", ("cinza.png", buf.getvalue()))
    pix = pymupdf.open(stream=r.data)[0].get_pixmap(dpi=30)
    assert len(set(pix.samples)) > 100


def test_images_to_pdf_does_not_render_other_files_named_as_images(client):
    """O MuPDF, que agora monta o PDF, abre também HTML e PDF: o que não for imagem é recusado antes."""
    for content in (b"<html><body><h1>Oi</h1></body></html>", make_pdf(1)):
        r = post(client, "jpg-to-pdf", ("foto.jpg", content))
        assert r.status_code == 400 and "não é uma imagem válida" in r.get_data(as_text=True)


def test_images_to_pdf_puts_the_jpeg_in_as_it_is(client):
    """A foto era recomprimida (o PDF ficava maior que ela e pior) e perdia o perfil de cor."""
    from PIL import ImageCms
    icc = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
    photo = make_photo((400, 300), quality=85)
    buf = io.BytesIO()
    Image.open(io.BytesIO(photo)).save(buf, "JPEG", quality=85, icc_profile=icc)
    r = post(client, "jpg-to-pdf", ("foto.jpg", buf.getvalue()))
    doc = pymupdf.open(stream=r.data)
    xref = doc[0].get_images(full=True)[0][0]
    assert doc.xref_stream_raw(xref) == buf.getvalue()
    if pymupdf.pymupdf_version_tuple >= (1, 28):  # verificado na 1.28; o MuPDF da 1.25 ainda não embute o perfil
        assert doc.xref_get_key(xref, "ColorSpace")[0] == "xref"
        assert "ICCBased" in doc.xref_object(int(doc.xref_get_key(xref, "ColorSpace")[1].split()[0]))


needs_libreoffice = pytest.mark.skipif(not euamopdf.find_soffice(), reason="LibreOffice não instalado")


@needs_libreoffice
def test_word_to_pdf(client):
    docx = pytest.importorskip("docx")
    document = docx.Document()
    document.add_paragraph("Olá, documento")
    buf = io.BytesIO()
    document.save(buf)
    r = post(client, "word-to-pdf", ("carta.docx", buf.getvalue()))
    assert r.status_code == 200
    assert "Olá, documento" in texts(r.data)[0]


def tracked_changes_docx():
    """.docx com alterações controladas pendentes, como o de um contrato em negociação."""
    docx = pytest.importorskip("docx")
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    def change(kind, text):
        element = OxmlElement(f"w:{kind}")
        element.set(qn("w:id"), str(len(text)))
        element.set(qn("w:author"), "Revisor")
        run, t = OxmlElement("w:r"), OxmlElement("w:delText" if kind == "del" else "w:t")
        t.text = text
        t.set(qn("xml:space"), "preserve")
        run.append(t)
        element.append(run)
        return element

    document = docx.Document()
    value = document.add_paragraph("Valor do contrato: ")
    value._p.append(change("del", "R$ 9.000 (VALOR ANTIGO)"))
    value._p.append(change("ins", "R$ 10.000 (VALOR NOVO)"))
    gone = document.add_paragraph()  # parágrafo inteiro excluído, com a marca de parágrafo
    gone._p.append(change("del", "CLÁUSULA EXCLUÍDA"))
    deleted_mark, mark = OxmlElement("w:del"), OxmlElement("w:rPr")
    deleted_mark.set(qn("w:id"), "99")
    deleted_mark.set(qn("w:author"), "Revisor")
    mark.append(deleted_mark)
    gone._p.get_or_add_pPr().append(mark)
    commented = document.add_paragraph("Parágrafo com comentário.")
    if hasattr(document, "add_comment"):  # python-docx 1.2 em diante
        document.add_comment(commented.runs[0], text="COMENTÁRIO DO REVISOR", author="Revisor")
    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def test_tracked_changes_are_accepted_before_libreoffice(tmp_path):
    """O LibreOffice imprimia o texto excluído riscado ao lado do inserido; o iLovePDF, que converte
    pelo Word, mostra a versão final."""
    docx = pytest.importorskip("docx")
    src = tmp_path / "contrato.docx"
    src.write_bytes(tracked_changes_docx())
    out = euamopdf.accept_changes(src, tmp_path)
    texts = [p.text for p in docx.Document(out).paragraphs]
    assert texts == ["Valor do contrato: R$ 10.000 (VALOR NOVO)", "Parágrafo com comentário."]
    assert b"w:del" not in unzip(out.read_bytes())["word/document.xml"]


def test_docx_without_tracked_changes_goes_unchanged(tmp_path):
    docx = pytest.importorskip("docx")
    document = docx.Document()
    document.add_paragraph("Sem alterações")
    src = tmp_path / "carta.docx"
    document.save(src)
    assert euamopdf.accept_changes(src, tmp_path) == src


@needs_libreoffice
def test_word_to_pdf_shows_the_final_version(client):
    r = post(client, "word-to-pdf", ("contrato.docx", tracked_changes_docx()))
    pdf = pymupdf.open(stream=r.data)
    text = pdf[0].get_text()
    assert "VALOR NOVO" in text
    assert "VALOR ANTIGO" not in text and "EXCLUÍDA" not in text and "COMENTÁRIO" not in text
    assert not pdf[0].get_drawings()  # sem a barra de alteração na margem


def test_microsoft_word_accepts_the_changes_before_saving(fake_msoffice, tmp_path):
    document = fake_msoffice.Documents.Open.return_value
    order = []
    document.Revisions.AcceptAll.side_effect = lambda: order.append("aceita")
    document.DeleteAllComments.side_effect = lambda: order.append("apaga comentários")
    document.SaveAs.side_effect = lambda *args, **kwargs: order.append("salva o PDF")
    euamopdf.msoffice_to_pdf(tmp_path / "a.docx", tmp_path / "a.pdf", "Word.Application")
    assert order == ["aceita", "apaga comentários", "salva o PDF"]  # só no documento aberto, que não é salvo


@needs_libreoffice
def test_corrupted_office_file_is_reported(client):
    r = post(client, "word-to-pdf", ("quebrado.docx", b"PK\x03\x04lixo"))
    assert r.status_code == 400


# O LibreOffice e o Microsoft Office simulados: estes testes rodam em qualquer sistema, com ou sem eles

@pytest.fixture
def fake_soffice(monkeypatch):
    """Troca o LibreOffice por um que só registra a chamada; devolve a lista de chamadas."""
    calls = []
    monkeypatch.setattr(euamopdf, "find_soffice", lambda: "soffice")
    monkeypatch.setattr(euamopdf, "msoffice_to_pdf", mock.Mock(side_effect=OSError("sem Office")))  # no Windows
    monkeypatch.setattr(euamopdf, "run_soffice", lambda args, timeout: calls.append((args, {"timeout": timeout})))
    return calls


def test_libreoffice_runs_with_its_own_profile_and_a_time_limit(client, fake_soffice):
    post(client, "word-to-pdf", ("a.docx", b"PK"))
    post(client, "word-to-pdf", ("a.docx", b"PK"))
    (first, options), (second, _) = fake_soffice
    assert options["timeout"] == euamopdf.LIBREOFFICE_TIMEOUT
    profiles = [next(a for a in args if a.startswith("-env:UserInstallation=")) for args in (first, second)]
    outdir = Path(first[first.index("--outdir") + 1])
    assert profiles[0] == f"-env:UserInstallation={(outdir / 'perfil').as_uri()}"  # dentro da pasta da conversão
    assert profiles[0] != profiles[1]  # cada conversão com o seu


@pytest.mark.parametrize("run, message", [
    (lambda args, timeout: None, "não conseguiu converter"),  # sai sem erro e sem PDF
    (mock.Mock(side_effect=subprocess.TimeoutExpired("soffice", 180)), "demorou demais"),
])
def test_libreoffice_failures_are_reported(client, fake_soffice, monkeypatch, run, message):
    monkeypatch.setattr(euamopdf, "run_soffice", run)
    r = post(client, "word-to-pdf", ("a.docx", b"PK"))
    assert r.status_code == 400 and message in r.get_data(as_text=True)


@pytest.mark.skipif(not Path("/proc/self/stat").exists(), reason="usa o /proc do Linux para ver os processos")
def test_libreoffice_timeout_kills_every_process_it_started(tmp_path):
    """O soffice só lança o soffice.bin, que é quem converte: o timeout matava só o primeiro, e um
    documento que trava deixava o LibreOffice rodando para sempre."""
    grandchild = tmp_path / "neto.pid"
    soffice = tmp_path / "soffice"
    soffice.write_text(f"#!/bin/sh\nsleep 60 &\necho $! > {grandchild}\nwait\n")
    soffice.chmod(0o755)
    with pytest.raises(subprocess.TimeoutExpired):
        euamopdf.run_soffice([str(soffice)], timeout=1)
    pid = grandchild.read_text().strip()
    # O SIGKILL chega ao neto de forma assíncrona: logo depois do killpg ele ainda pode aparecer como R
    # (medido: até ~17 ms com a CPU ocupada, que é o caso do runner). Espera ele morrer, com folga,
    # em vez de olhar uma vez só; um neto que sobrevive de verdade continua reprovando depois do prazo.
    prazo = time.monotonic() + 5
    while True:
        try:
            state = Path(f"/proc/{pid}/stat").read_text().rsplit(")", 1)[1].split()[0]
        except (FileNotFoundError, ProcessLookupError):  # sumiu antes ou durante a leitura
            state = "morto"
        if state in ("morto", "Z", "X") or time.monotonic() > prazo:
            break
        time.sleep(0.01)
    assert state in ("morto", "Z", "X")  # Z e X: morto, sendo recolhido


@pytest.mark.parametrize("encoding", ["utf-8-sig", "utf-8", "cp1252"])
@pytest.mark.parametrize("separator", [";", ","])
def test_csv_goes_to_the_converter_as_a_spreadsheet(client, fake_soffice, monkeypatch, encoding, separator):
    """O Excel em português grava CSV com ponto e vírgula, vírgula decimal e em Windows-1252; o
    LibreOffice e o Excel por automação o liam com vírgula, e a tabela saía numa coluna só."""
    openpyxl = pytest.importorskip("openpyxl")
    sheets = []
    monkeypatch.setattr(euamopdf, "run_soffice", lambda args, timeout: sheets.append(openpyxl.load_workbook(args[-1]).active))
    value = "1.234,56" if separator == ";" else '"1.234,56"'
    csv = f"Nome{separator}Cidade{separator}Valor\nJoão{separator}São Paulo{separator}{value}\n"
    post(client, "excel-to-pdf", ("Relatório de vendas.csv", csv.encode(encoding)))
    sheet, = sheets
    assert sheet.title == "Relatório de vendas"  # o LibreOffice o imprime no cabeçalho da página
    assert [[cell.value for cell in row] for row in sheet.iter_rows()] == [
        ["Nome", "Cidade", "Valor"], ["João", "São Paulo", "1.234,56"]]


@needs_libreoffice
def test_brazilian_csv_to_pdf(client):
    csv = "Nome;Cidade;Valor\nJoão;São Paulo;1.234,56\n".encode("cp1252")
    r = post(client, "excel-to-pdf", ("vendas.csv", csv))
    words = [w[4] for w in pymupdf.open(stream=r.data)[0].get_text("words")]
    assert "1.234,56" in words and "João" in words
    assert not any(";" in word for word in words)


def test_libreoffice_is_found_in_program_files_on_windows(monkeypatch, tmp_path):
    exe = tmp_path / "LibreOffice" / "program" / "soffice.exe"
    exe.parent.mkdir(parents=True)
    exe.touch()
    monkeypatch.setattr(euamopdf.sys, "platform", "win32")
    monkeypatch.setattr(euamopdf.shutil, "which", lambda name: None)  # o instalador não põe no PATH
    monkeypatch.setenv("PROGRAMFILES", str(tmp_path))
    assert euamopdf.find_soffice() == str(exe)


@pytest.mark.parametrize("app_name, opened_files, save", [
    ("Word.Application", "Documents", "SaveAs"),
    ("Excel.Application", "Workbooks", "ExportAsFixedFormat"),
    ("PowerPoint.Application", "Presentations", "SaveAs"),
])
def test_microsoft_office_uses_its_own_instance_and_always_quits(monkeypatch, tmp_path, app_name, opened_files, save):
    office = mock.MagicMock()
    document = getattr(office, opened_files).Open.return_value
    getattr(document, save).side_effect = RuntimeError("falhou no meio")
    client_module = types.SimpleNamespace(DispatchEx=mock.Mock(return_value=office))
    pythoncom = mock.Mock()
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom)
    monkeypatch.setitem(sys.modules, "win32com", types.SimpleNamespace(client=client_module))
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    with pytest.raises(RuntimeError):
        euamopdf.msoffice_to_pdf(tmp_path / "a", tmp_path / "a.pdf", app_name)
    client_module.DispatchEx.assert_called_once_with(app_name)  # instância própria: não fecha o Office do usuário
    assert getattr(office, opened_files).Open.call_args.kwargs["ReadOnly"] is True
    document.Close.assert_called_once()
    office.Quit.assert_called_once()
    pythoncom.CoUninitialize.assert_called_once()


OFFICE_DOCUMENTS = {"Word.Application": "Documents", "Excel.Application": "Workbooks", "PowerPoint.Application": "Presentations"}


@pytest.fixture
def fake_msoffice(monkeypatch):
    """Microsoft Office simulado: devolve o objeto do aplicativo, que registra o que o app fez nele."""
    office = mock.MagicMock()
    client_module = types.SimpleNamespace(DispatchEx=mock.Mock(return_value=office))
    monkeypatch.setitem(sys.modules, "pythoncom", mock.Mock())
    monkeypatch.setitem(sys.modules, "win32com", types.SimpleNamespace(client=client_module))
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    return office


@pytest.mark.parametrize("office_opens, message", [
    (True, "O Microsoft Office não conseguiu converter"),  # abriu e falhou no arquivo: não é falta de programa
    (False, "é preciso ter o Microsoft Office"),
])
def test_office_failure_without_libreoffice_says_what_went_wrong(fake_msoffice, monkeypatch, tmp_path, office_opens, message):
    monkeypatch.setattr(euamopdf.sys, "platform", "win32")
    monkeypatch.setattr(euamopdf, "find_soffice", lambda: None)
    if office_opens:
        fake_msoffice.Documents.Open.side_effect = RuntimeError("arquivo corrompido")
    else:
        sys.modules["win32com.client"].DispatchEx.side_effect = OSError("sem Office")
    (tmp_path / "a.docx").write_bytes(b"PK")
    with pytest.raises(euamopdf.UserError, match=message):
        euamopdf.office_to_pdf(tmp_path / "a.docx", tmp_path, "Word.Application")


@pytest.mark.parametrize("app_name, password", [("Word.Application", "PasswordDocument"), ("Excel.Application", "Password")])
def test_microsoft_office_does_not_wait_for_a_password(fake_msoffice, tmp_path, app_name, password):
    """Com o Office invisível, a janela de senha de um documento protegido ninguém via, e a conversão
    ficava presa para sempre. Com uma senha qualquer, o Office dá erro na hora; sem proteção, ela é
    ignorada."""
    euamopdf.msoffice_to_pdf(tmp_path / "a", tmp_path / "a.pdf", app_name)
    assert getattr(fake_msoffice, OFFICE_DOCUMENTS[app_name]).Open.call_args.kwargs[password]


def test_office_document_with_a_password_is_reported(client, fake_soffice):
    # .docx, .xlsx e .pptx com senha não são ZIP: o pacote vai criptografado num contêiner OLE
    protected = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(504) + "EncryptedPackage".encode("utf-16-le")
    r = post(client, "word-to-pdf", ("contrato.docx", protected))
    assert r.status_code == 400 and "tem senha" in r.get_data(as_text=True)
    assert fake_soffice == []  # nem chega ao conversor


@pytest.mark.parametrize("app_name", OFFICE_DOCUMENTS)
def test_microsoft_office_opens_files_with_macros_disabled(fake_msoffice, tmp_path, app_name):
    opened = getattr(fake_msoffice, OFFICE_DOCUMENTS[app_name]).Open
    security_when_opened = []
    opened.side_effect = lambda *args, **kwargs: security_when_opened.append(fake_msoffice.AutomationSecurity) or mock.MagicMock()
    euamopdf.msoffice_to_pdf(tmp_path / "a", tmp_path / "a.pdf", app_name)
    # Por automação, o Office roda as macros do arquivo sem perguntar; 3 (ForceDisable) as desliga antes de abrir
    assert security_when_opened == [3]
    if app_name == "Excel.Application":
        assert opened.call_args.kwargs["UpdateLinks"] == 0  # não busca planilhas vinculadas pela rede
    if app_name == "Word.Application":
        assert opened.call_args.kwargs["AddToRecentFiles"] is False


# --- Assinatura digital ---

def signed_pdf(signed=True, **save_options):
    """PDF com um campo de assinatura, preenchido (com /V, como o de um documento assinado no gov.br)
    ou vazio, à espera de assinatura."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Contrato")
    field = pymupdf.Widget()
    field.field_type, field.field_name = pymupdf.PDF_WIDGET_TYPE_SIGNATURE, "Assinatura"
    field.rect = pymupdf.Rect(72, 700, 272, 760)
    page.add_widget(field)
    if signed:
        value = doc.get_new_xref()
        doc.update_object(value, "<</Type/Sig/Filter/Adobe.PPKLite/SubFilter/ETSI.CAdES.detached/ByteRange[0 0 0 0]/Contents<00>>>")
        doc.xref_set_key(page.first_widget.xref, "V", f"{value} 0 R")
    return doc.tobytes(**save_options)


@pytest.mark.parametrize("action, form", [("merge-pdf", {}), ("rotate-pdf", {"angle": "90"}),
                                          ("edit-metadata", {"meta_title": "Novo"}), ("number-pages", {})])
def test_rewriting_a_signed_pdf_flags_that_the_signature_stops_counting(client, action, form):
    """A assinatura digital (a do gov.br, por exemplo) cobre os bytes exatos do arquivo assinado: no
    PDF gravado de novo ela não vale mais, mesmo que o selo continue aparecendo na página. O servidor
    só sinaliza (a tela pergunta antes de baixar); o texto do aviso não viaja mais na mensagem."""
    r = post(client, action, ("assinado.pdf", signed_pdf()), **form)
    assert r.status_code == 200
    assert r.headers["X-Assinatura"] == "perdida"
    assert "assinatura" not in unquote(r.headers.get("X-Mensagem", ""))


def test_no_signature_warning_without_a_signature(client):
    for pdf in (make_pdf(), signed_pdf(signed=False)):  # campo de assinatura vazio: o documento não foi assinado
        assert "X-Assinatura" not in post(client, "merge-pdf", ("a.pdf", pdf)).headers


def test_no_signature_warning_when_the_pdf_is_not_rewritten(client):
    assert "X-Assinatura" not in post(client, "pdf-to-jpg", ("assinado.pdf", signed_pdf())).headers  # não é PDF
    # Já otimizado: o Comprimir devolve o próprio arquivo, e a assinatura continua valendo
    optimized = signed_pdf(garbage=4, deflate=True, clean=True, use_objstms=1)
    r = post(client, "compress-pdf", ("assinado.pdf", optimized))
    assert r.data == optimized and "X-Assinatura" not in r.headers


# --- Validar assinatura digital ---

@pytest.fixture(scope="module")
def pki():
    """Duas AC independentes (a "do gov.br" do teste e uma qualquer), geradas uma vez por módulo."""
    return types.SimpleNamespace(govbr=certs.new_authority("AC Raiz de Teste"), other=certs.new_authority("AC Qualquer"),
                                 issue=certs.issue_person)


def sign_pdf_with(person, pdf=None):
    return certs.sign_pdf(person, pdf or make_pdf(1))


@pytest.fixture
def govbr(pki, monkeypatch):
    """A cadeia do gov.br passa a ser a AC de teste, e a internet fica proibida até o teste liberar."""
    monkeypatch.setattr(euamopdf, "govbr_chain", lambda: (pki.govbr.asn1, []))
    def no_network():
        raise AssertionError("a validação foi à internet sem o usuário pedir")
    monkeypatch.setattr(euamopdf, "fetch_crls", no_network)
    return pki.govbr


@pytest.fixture
def signed(pki, govbr):
    return sign_pdf_with(pki.issue(govbr))


def row(entry, label):
    return next(item for item in entry["itens"] if item["rotulo"] == label)


def test_a_valid_signature_names_the_signer_and_masks_the_cpf(signed):
    [entry] = euamopdf.check_signatures(signed)
    assert entry["veredito"] == "ok" and entry["confirmado"]
    assert entry["nome"] == "MARIA DE TESTE" and entry["cpf"] == "***.982.247-**"
    assert row(entry, "Conteúdo")["ok"] is True and row(entry, "Certificado")["ok"] is True
    assert row(entry, "Revogação")["texto"].startswith("Não conferida")  # não pedida: não finge que conferiu
    # o certificado carrega a data de nascimento e o CPF inteiro, e nada disso sai daqui
    assert certs.GOOD_CPF not in json.dumps(entry) and certs.BIRTH not in json.dumps(entry)


def test_a_pdf_without_signatures_has_an_empty_report(govbr):
    assert euamopdf.check_signatures(make_pdf()) == []


def test_changing_the_signed_content_invalidates_the_signature(signed):
    tampered = bytearray(signed)
    at = tampered.index(b"/Type/Page") + 1
    tampered[at] = ord("t")
    [entry] = euamopdf.check_signatures(bytes(tampered))
    assert entry["veredito"] == "invalida" and not entry["confirmado"]
    assert row(entry, "Conteúdo")["ok"] is False
    assert row(entry, "Certificado")["texto"].startswith("Não avaliado")  # o nome não está comprovado


def test_a_page_added_after_signing_invalidates_it(signed):
    [entry] = euamopdf.check_signatures(certs.append_update(signed, "page"))
    assert entry["veredito"] == "invalida" and "alterado depois" in entry["resumo"]


def test_changes_the_signature_allows_ask_for_attention_not_for_alarm(signed):
    [entry] = euamopdf.check_signatures(certs.append_update(signed, "title"))
    assert entry["veredito"] == "atencao" and row(entry, "Conteúdo")["ok"] is None


def test_the_signature_a_merge_copies_does_not_hold_in_the_merged_file(client, signed):
    """O caso que apareceu à mão: o Juntar copia o campo de assinatura com o /ByteRange do original, e o
    arquivo juntado passa a trazer uma assinatura que não fecha, com o selo ainda na página."""
    merged = post(client, "merge-pdf", ("a.pdf", signed), ("b.pdf", make_pdf(1))).data
    [entry] = euamopdf.check_signatures(merged)
    assert entry["veredito"] == "invalida" and row(entry, "Conteúdo")["ok"] is False
    # o ByteRange copiado aponta além do fim do arquivo juntado, e o VALIDAR do ITI mostra isso como "assinatura desconhecida"
    assert "bytes além do fim do arquivo" in row(entry, "Conteúdo")["texto"] and "cortado ou regravado" in entry["resumo"]


def test_a_certificate_from_another_authority_is_not_taken_as_govbr(pki, govbr):
    [entry] = euamopdf.check_signatures(sign_pdf_with(pki.issue(pki.other, name="FULANO QUALQUER")))
    assert entry["veredito"] == "atencao" and not entry["confirmado"]
    assert row(entry, "Conteúdo")["ok"] is True  # o conteúdo confere; quem assinou é que não está comprovado
    assert row(entry, "Certificado")["texto"].startswith("Não foi possível confirmar")


def test_an_expired_certificate_is_judged_at_the_date_the_signer_declared(signed):
    later = datetime.now(timezone.utc) + timedelta(days=2 * 365)
    [entry] = euamopdf.check_signatures(signed, now=later)
    assert entry["veredito"] == "atencao" and entry["confirmado"]  # o nome é dela; o que não se garante é a data
    assert row(entry, "Certificado")["texto"].startswith("Venceu em")


def test_revocation_is_only_checked_when_asked_and_reports_each_outcome(pki, govbr, monkeypatch):
    person = pki.issue(govbr)
    pdf = sign_pdf_with(person)
    monkeypatch.setattr(euamopdf, "fetch_crls", lambda: [certs.crl_of(govbr)])
    [entry] = euamopdf.check_signatures(pdf, check_revocation=True)
    assert entry["veredito"] == "ok" and row(entry, "Revogação")["texto"].startswith("Conferida")
    monkeypatch.setattr(euamopdf, "fetch_crls", lambda: [certs.crl_of(govbr, revoked=[person.cert.serial_number])])
    [entry] = euamopdf.check_signatures(pdf, check_revocation=True)
    assert entry["veredito"] == "invalida" and row(entry, "Revogação")["ok"] is False
    def offline():
        raise OSError("sem internet")
    monkeypatch.setattr(euamopdf, "fetch_crls", offline)
    [entry] = euamopdf.check_signatures(pdf, check_revocation=True)
    assert entry["veredito"] == "atencao" and row(entry, "Revogação")["texto"].startswith("Não consegui conferir")


def test_the_revocation_lists_come_only_from_the_fixed_urls_and_are_cached(pki, monkeypatch):
    asked = []
    class Response:
        def __init__(self, url): self.url = url
        def __enter__(self): return self
        def __exit__(self, *exc): return False
        def read(self, limit): return certs.crl_of(pki.govbr).dump()
    monkeypatch.setattr(euamopdf, "CRL_CACHE", {})
    monkeypatch.setattr(euamopdf, "CRL_OPENER", types.SimpleNamespace(open=lambda url, timeout: asked.append(url) or Response(url)))
    assert len(euamopdf.fetch_crls()) == 3
    euamopdf.fetch_crls()
    assert asked == list(euamopdf.GOVBR_CRLS)  # a segunda chamada saiu do cache, que vale até o prazo da lista
    assert all(url.startswith("http://repo.iti.br/") for url in asked)


def test_the_identity_never_exposes_more_than_the_name_and_a_masked_cpf(pki, govbr):
    person = lambda **options: pki.issue(govbr, **options).asn1  # noqa: E731
    assert euamopdf.signer_identity(person()) == ("MARIA DE TESTE", "***.982.247-**")
    assert euamopdf.signer_identity(person(personal=(certs.BIRTH + "52998224726" + "0" * 26).encode()))[1] is None  # CPF inválido
    assert euamopdf.signer_identity(person(personal=None)) == ("MARIA DE TESTE", None)
    assert euamopdf.signer_identity(person(name=f"MARIA DE TESTE:{certs.GOOD_CPF}"))[0] == "MARIA DE TESTE"  # e-CPF: sem o CPF no nome


def two_signatures(pki, govbr, first_permission):
    """O fluxo do gov.br: o aluno assina primeiro, como certificação, e depois o orientador, num campo visível novo."""
    first = certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=first_permission)
    return certs.sign_pdf(pki.issue(govbr, name="SEGUNDO ASSINANTE"), first, field_name="Signature2", box=(72, 700, 272, 760))


def test_a_second_visible_signature_after_a_certification_keeps_the_first_one_valid(pki, govbr):
    """Caso real, medido contra o validador do gov.br: a primeira assinatura de um documento com duas era dada
    como inválida, porque o pyHanko reprova por padrão um campo visível novo depois de uma certificação."""
    first, second = euamopdf.check_signatures(two_signatures(pki, govbr, certs.MDPPerm.FILL_FORMS))
    assert first["veredito"] == "ok" and second["veredito"] == "ok"
    assert row(first, "Conteúdo")["texto"].endswith("recebeu mais 1 assinatura, o que esta assinatura permite.")
    assert row(second, "Conteúdo")["texto"] == "O documento é o mesmo que foi assinado."


def test_a_certification_that_allows_no_changes_is_still_broken_by_a_new_signature_field(pki, govbr):
    """O pyHanko nem assina depois de uma certificação sem mudanças; o campo visível novo, que uma segunda
    assinatura criaria, entra por atualização incremental, e a primeira tem que continuar reprovada."""
    pdf = certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=certs.MDPPerm.NO_CHANGES)
    [entry] = euamopdf.check_signatures(certs.append_update(pdf, "field"))
    assert entry["veredito"] == "invalida" and row(entry, "Conteúdo")["ok"] is False


def test_the_exception_for_later_signatures_does_not_hide_other_changes(pki, govbr):
    pdf = certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=certs.MDPPerm.FILL_FORMS)
    [entry] = euamopdf.check_signatures(certs.append_update(pdf, "page"))
    assert entry["veredito"] == "invalida"


def test_the_declared_date_is_the_one_in_the_signature_dictionary():
    """O validador do gov.br mostra o /M; o signing-time de dentro do CMS saiu 1 s à frente no documento comparado."""
    sig = types.SimpleNamespace(sig_object={"/M": "D:20260325155916-03'00'"},
                                self_reported_timestamp=datetime(2000, 1, 1, tzinfo=timezone.utc))
    assert euamopdf.declared_time(sig).isoformat() == "2026-03-25T15:59:16-03:00"
    sig.sig_object = {}
    assert euamopdf.declared_time(sig).year == 2000  # sem /M, vale o signing-time


def test_a_later_signature_is_expected_with_or_without_a_declared_permission(pki, govbr):
    """Medido contra o VALIDAR: a 1ª assinatura de 3 PDFs sem DocMDP nenhum (Anexo I, Anexo IV e o relatório) foi aprovada
    quando só a 2ª assinatura entrou depois, embora a cartilha dele diga que "poderá" dar indeterminada."""
    first = sign_pdf_with(pki.issue(govbr))
    both = certs.sign_pdf(pki.issue(govbr, name="SEGUNDO ASSINANTE"), first, field_name="Signature2", box=(72, 700, 272, 760))
    first_entry, second_entry = euamopdf.check_signatures(both)
    assert first_entry["veredito"] == "ok" and row(first_entry, "Conteúdo")["texto"].endswith("recebeu mais 1 assinatura.")
    assert second_entry["veredito"] == "ok"


def test_other_changes_after_a_signature_that_does_not_declare_what_it_allows_stay_amber(pki, govbr):
    pdf = sign_pdf_with(pki.issue(govbr))
    [entry] = euamopdf.check_signatures(certs.append_update(pdf, "title"))
    assert entry["veredito"] == "atencao" and "não declara o que permite" in row(entry, "Conteúdo")["texto"]


def test_a_document_timestamp_is_not_taken_for_a_signature_nor_for_a_change(pki, govbr):
    stamped = certs.timestamp_pdf(govbr, certs.sign_pdf(pki.issue(govbr), make_pdf(1)))
    [entry] = euamopdf.check_signatures(stamped)  # antes saía um cartão vermelho a mais, "não consegui ler esta assinatura"
    assert entry["veredito"] == "ok" and row(entry, "Conteúdo")["texto"] == "O documento é o mesmo que foi assinado."
    assert "carimbo de tempo, que não é analisado" in row(entry, "Data")["texto"]


def test_a_revocation_after_the_declared_date_is_a_caveat_and_before_it_is_a_failure(pki, govbr, monkeypatch):
    person = pki.issue(govbr)
    pdf = sign_pdf_with(person)
    later = datetime.now(timezone.utc) + timedelta(minutes=5)
    def revoked_at(when):
        return lambda: [certs.crl_of(govbr, revoked=[person.cert.serial_number], when=when)]
    monkeypatch.setattr(euamopdf, "fetch_crls", revoked_at(datetime.now(timezone.utc) - timedelta(hours=1)))
    [entry] = euamopdf.check_signatures(pdf, check_revocation=True)
    assert entry["veredito"] == "invalida" and "antes da data que o assinante declarou" in row(entry, "Revogação")["texto"]
    monkeypatch.setattr(euamopdf, "fetch_crls", revoked_at(datetime.now(timezone.utc) + timedelta(minutes=2)))
    [entry] = euamopdf.check_signatures(pdf, check_revocation=True, now=later)
    assert entry["veredito"] == "atencao" and "depois da data" in row(entry, "Revogação")["texto"]


def test_a_date_without_a_time_zone_is_read_as_utc_and_a_broken_signature_is_not_called_invalid(monkeypatch, signed):
    sig = types.SimpleNamespace(sig_object={"/M": "D:20260325155916"}, self_reported_timestamp=None)
    assert euamopdf.declared_time(sig).isoformat() == "2026-03-25T15:59:16+00:00"
    def broken(*args, **kwargs):
        raise ValueError("assinatura que o pyHanko não consegue abrir")
    monkeypatch.setattr(euamopdf, "describe_signature", broken)
    [entry] = euamopdf.check_signatures(signed)
    assert entry["veredito"] == "atencao" and entry["resumo"] == "Não consegui conferir esta assinatura."  # e não "inválida"


def test_an_irregular_pdf_is_read_leniently_and_trusted_only_while_the_reader_has_no_complaints(pki, govbr, monkeypatch):
    """Medido em PDFs reais: o modo estrito do pyHanko recusava a geração 4294967295 no objeto 0 e as referências
    híbridas, e o VALIDAR aprova esses arquivos. O modo tolerante troca por nulo o que não lê, e isso é avisado: com
    aviso, a análise de alterações depois da assinatura não vale."""
    import logging
    import pyhanko.pdf_utils.reader as reader_module
    two = two_signatures(pki, govbr, certs.MDPPerm.FILL_FORMS)
    single = sign_pdf_with(pki.issue(govbr))
    complaints = []

    class Irregular(reader_module.PdfFileReader):
        def __init__(self, stream, strict=True):
            if strict:
                raise reader_module.PdfStrictReadError("Illegal generation 4294967295 for object ID 0.")
            super().__init__(stream, strict=False)
            for text in complaints:
                logging.getLogger("pyhanko.pdf_utils.reader").warning(text)

    monkeypatch.setattr(reader_module, "PdfFileReader", Irregular)
    [entry] = euamopdf.check_signatures(single)
    assert entry["veredito"] == "ok" and "estrutura fora do padrão" in row(entry, "Estrutura")["texto"]
    first, second = euamopdf.check_signatures(two)  # leitor sem queixas: vale a análise, como no relatório do VALIDAR
    assert first["veredito"] == "ok" and second["veredito"] == "ok"
    complaints.append("Invalid stream (index 0) within object 7 0: dado ilegível")
    first, second = euamopdf.check_signatures(two)  # o leitor trocou algo por nulo: não dá para dizer o que mudou
    assert first["veredito"] == "atencao" and "não consigo conferir o que mudou" in row(first, "Conteúdo")["texto"]
    assert second["veredito"] == "ok"  # cobre o arquivo inteiro: só o hash, que não depende do leitor


def test_a_damaged_pdf_is_reported_as_unreadable_whatever_the_parser_raises(monkeypatch, client, signed):
    """Em 650 arquivos corrompidos de propósito, 48 faziam o pyHanko levantar ValueError, KeyError, AssertionError ou
    CMSExtractionError, e saía o erro genérico do servidor em vez da mensagem desta ferramenta."""
    import pyhanko.pdf_utils.reader as reader_module
    for error in (ValueError("invalid literal"), KeyError("/Type"), AssertionError()):
        def broken(*args, **kwargs):
            raise error
        monkeypatch.setattr(reader_module, "PdfFileReader", broken)
        r = client.post("/signatures", data={"file": (io.BytesIO(signed), "a.pdf")})  # com assinatura: pode ter sido adulterada
        assert r.status_code == 400 and "assinatura que não consigo ler" in r.get_data(as_text=True)
        r = client.post("/signatures", data={"file": (io.BytesIO(make_pdf()), "a.pdf")})  # sem assinatura: só um arquivo ruim
        assert r.status_code == 400 and "Não consegui ler as assinaturas" in r.get_data(as_text=True)


def test_a_certificate_of_the_govbr_chain_that_is_not_a_person_signature_one_is_not_trusted_for_the_name(pki, govbr):
    """A cadeia pode emitir outros tipos de certificado; o perfil medido nos certificados reais é o único aceito."""
    [entry] = euamopdf.check_signatures(sign_pdf_with(pki.issue(govbr, policy=False)))
    assert entry["veredito"] == "atencao" and not entry["confirmado"]
    assert "não é um certificado de assinatura de pessoa" in row(entry, "Certificado")["texto"]


def test_a_date_before_the_certificate_existed_is_not_a_valid_signature(signed, monkeypatch):
    real = euamopdf.declared_time
    monkeypatch.setattr(euamopdf, "declared_time", lambda sig: real(sig) - timedelta(days=60))  # o certificado vale desde 30 dias atrás
    [entry] = euamopdf.check_signatures(signed)
    assert entry["veredito"] == "invalida" and "anterior à emissão do certificado" in entry["resumo"]


def test_a_certificate_that_claims_to_be_from_an_unknown_govbr_authority_asks_for_an_update(pki, govbr):
    unknown = certs.new_authority("AC Final do Governo Federal do Brasil v9", org="Gov-Br")
    [entry] = euamopdf.check_signatures(sign_pdf_with(pki.issue(unknown)))
    assert entry["veredito"] == "atencao" and "falta atualizar o EuAmoPDF" in row(entry, "Certificado")["texto"]


def test_the_name_shown_has_no_control_or_direction_characters_and_a_limited_size(pki, govbr):
    """O nome sai de um certificado, que é entrada do usuário: uma marca de direção do texto reordena o que se lê."""
    name, _ = euamopdf.signer_identity(pki.issue(govbr, name="\u202eAAAA\nBBBB\u200bCCCC").asn1)
    assert name == "AAAA BBBBCCCC" and not any(unicodedata.category(ch) in ("Cc", "Cf") for ch in name)
    # o X.509 limita o CN a 64 caracteres, mas um certificado forjado à mão não obedece
    long = types.SimpleNamespace(subject=types.SimpleNamespace(native={"common_name": "X" * 300}), subject_alt_name_value=None)
    assert len(euamopdf.signer_identity(long)[0]) == 120


def test_too_many_signatures_are_refused_instead_of_freezing_the_window(pki, govbr, monkeypatch):
    two = certs.sign_pdf(pki.issue(govbr, name="SEGUNDO"), sign_pdf_with(pki.issue(govbr)), field_name="Signature2")
    monkeypatch.setattr(euamopdf, "MAX_SIGNATURES", 1)
    with pytest.raises(euamopdf.UserError, match="mais de 1 assinaturas"):
        euamopdf.check_signatures(two)


def test_the_revocation_download_never_follows_a_redirect(monkeypatch):
    """Quem estivesse no caminho da conexão em HTTP puro poderia mandar o app a outro endereço, até a própria máquina."""
    import http.server
    import threading
    hits = []

    class Redirecting(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            hits.append(self.path)
            if self.path == "/lista.crl":
                self.send_response(302)
                self.send_header("Location", f"http://127.0.0.1:{self.server.server_port}/outro")
                self.end_headers()
            else:
                self.send_response(200)
                self.end_headers()

        def log_message(self, *args):
            pass

    server = http.server.HTTPServer(("127.0.0.1", 0), Redirecting)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        monkeypatch.setattr(euamopdf, "GOVBR_CRLS", (f"http://127.0.0.1:{server.server_port}/lista.crl",))
        monkeypatch.setattr(euamopdf, "CRL_CACHE", {})
        with pytest.raises(OSError):  # o 302 vira HTTPError, que a validação trata como "não consegui conferir"
            euamopdf.fetch_crls()
    finally:
        server.shutdown()
    assert hits == ["/lista.crl"]


def test_a_certification_that_allows_no_changes_is_broken_even_by_a_metadata_change(pki, govbr):
    """Medido: o pyHanko trata os metadados como inofensivos, e um título trocado depois de uma certificação P=1
    ("nenhuma mudança") saía verde."""
    pdf = certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=certs.MDPPerm.NO_CHANGES)
    [entry] = euamopdf.check_signatures(certs.append_update(pdf, "title"))
    assert entry["veredito"] == "invalida"


@pytest.mark.parametrize("permission", [None, certs.MDPPerm.FILL_FORMS, certs.MDPPerm.NO_CHANGES])
def test_bytes_nobody_signed_after_the_end_of_the_file_are_never_green(pki, govbr, permission):
    """Dados depois do %%EOF não alteram o documento, mas são um lugar para esconder o que ninguém assinou."""
    pdf = certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=permission) + b"\n% escondido\n99 0 obj << /Hacked true >> endobj\n"
    [entry] = euamopdf.check_signatures(pdf)
    assert entry["veredito"] == "atencao" and "dados depois do que foi assinado" in row(entry, "Conteúdo")["texto"]


def test_changing_one_digit_of_the_signed_text_is_invalid_for_every_kind_of_signature(pki, govbr):
    for permission in (None, certs.MDPPerm.FILL_FORMS, certs.MDPPerm.ANNOTATE, certs.MDPPerm.NO_CHANGES):
        pdf = bytearray(certs.sign_pdf(pki.issue(govbr), make_pdf(1), certify=permission))
        at = re.search(rb"\[<([0-9a-f]{8,})>\]TJ", pdf).start(1) + 7
        pdf[at] = ord("3") if pdf[at] != ord("3") else ord("4")
        [entry] = euamopdf.check_signatures(bytes(pdf))
        assert entry["veredito"] == "invalida", permission


def test_a_forged_signature_container_says_it_may_have_been_tampered_with(signed):
    """Os ataques USF e SWA (pdf-insecurity.org) mexem no contêiner da assinatura para o validador não achá-la."""
    pdf = bytearray(signed)
    contents = re.search(rb"/Contents\s*<([0-9a-fA-F]+)>", pdf)
    pdf[contents.start(1):contents.start(1) + 4] = b"0000"
    with pytest.raises(euamopdf.UserError, match="danificado ou a assinatura foi adulterada"):
        euamopdf.check_signatures(bytes(pdf))


def test_the_embedded_govbr_chain_is_the_expected_one_and_a_swapped_file_is_refused(monkeypatch):
    euamopdf.govbr_chain.cache_clear()
    try:
        root, intermediates = euamopdf.govbr_chain()
        assert hashlib.sha256(root.dump()).hexdigest() == euamopdf.GOVBR_ROOT_SHA256
        assert "Raiz do Governo Federal" in root.subject.native["common_name"] and len(intermediates) == 2
        euamopdf.govbr_chain.cache_clear()
        monkeypatch.setattr(euamopdf, "GOVBR_ROOT_SHA256", "0" * 64)
        with pytest.raises(RuntimeError):
            euamopdf.govbr_chain()
    finally:
        monkeypatch.undo()
        euamopdf.govbr_chain.cache_clear()


def test_the_signatures_route_reports_and_refuses_what_it_cannot_read(client, signed):
    def send(data, name="a.pdf", **form):
        return client.post("/signatures", data={"file": (io.BytesIO(data), name), **form})
    r = send(signed)
    assert r.status_code == 200 and r.get_json()["assinaturas"][0]["veredito"] == "ok"
    assert send(make_pdf()).get_json() == {"assinaturas": []}
    assert send(b"x", name="a.txt").status_code == 400
    assert send(b"", name="a.pdf").status_code == 400
    locked = pymupdf.open(stream=make_pdf(), filetype="pdf").tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256,
                                                                      user_pw="a", owner_pw="b")
    assert "senha" in send(locked).get_data(as_text=True)
    assert client.post("/convert", data={"action": "verify-signature", "file": (io.BytesIO(signed), "a.pdf")}).status_code == 400


# --- Validação ---

@pytest.mark.parametrize("action, files, message", [
    ("nao-existe", [("a.pdf", make_pdf())], "desconhecida"),
    ("merge-pdf", [], "Escolha um arquivo"),
    ("split-pdf", [("a.jpg", make_image())], "não é do tipo aceito"),
    ("split-pdf", [("a.pdf", make_pdf()), ("b.pdf", make_pdf())], "um arquivo por vez"),
    ("split-pdf", [("a.pdf", b"")], "vazio"),
    ("split-pdf", [("a.pdf", b"isto nao e um pdf")], "não é um PDF válido"),
    ("jpg-to-pdf", [("a.png", b"isto nao e uma imagem")], "não é uma imagem válida"),
    ("split-pdf", [("a.pdf", make_pdf(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="1", owner_pw="1"))],
     "protegido por senha"),
])
def test_rejects_bad_input_with_message(client, action, files, message):
    r = post(client, action, *files)
    assert r.status_code == 400
    assert message in r.get_data(as_text=True)


def test_unexpected_error_gives_generic_message(client, monkeypatch):
    def broken(files, form, tmp):
        raise RuntimeError("/caminho/interno/que/nao/deve/vazar")
    monkeypatch.setitem(euamopdf.ACTIONS, "merge-pdf", (broken, (".pdf",), True))
    r = post(client, "merge-pdf", ("a.pdf", make_pdf()))
    assert r.status_code == 500
    assert "Não foi possível processar" in r.get_data(as_text=True)
    assert "caminho" not in r.get_data(as_text=True)


def test_unknown_route_is_still_404(client):
    assert client.get("/nao-existe").status_code == 404


def test_rejects_upload_over_limit(client, monkeypatch):
    monkeypatch.setitem(euamopdf.app.config, "MAX_CONTENT_LENGTH", 100)
    assert post(client, "merge-pdf", ("a.pdf", make_pdf())).status_code == 413


def test_parse_pages():
    assert euamopdf.parse_pages("1-3, 5", 5) == [0, 1, 2, 4]
    with pytest.raises(euamopdf.UserError):
        euamopdf.parse_pages("6", 5)


# --- Interface ---

def test_index_has_a_button_for_every_tool(client):
    page = client.get("/").get_data(as_text=True)
    for action in euamopdf.ACTIONS:
        assert f'data-action="{action}"' in page


def test_page_count(client):
    r = client.post("/pages", data={"file": (io.BytesIO(make_pdf(4)), "a.pdf")}, content_type="multipart/form-data")
    assert r.get_json() == {"paginas": 4}
    r = client.post("/pages", data={"file": (io.BytesIO(b"lixo"), "a.pdf")}, content_type="multipart/form-data")
    assert r.status_code == 400


# --- Segurança e isolamento ---

def test_upload_names_cannot_escape_temp_folder(client, tmp_path):
    outside = tmp_path / "fora.pdf"
    relative = Path(tempfile.gettempdir(), "euamopdf_escapou.pdf")
    for name in (str(outside), "../euamopdf_escapou.pdf", "..\\euamopdf_escapou.pdf"):
        assert post(client, "split-pdf", (name, make_pdf())).status_code == 200
    assert not outside.exists()
    assert not relative.exists()


@pytest.mark.parametrize("headers, base_url", [
    ({"Origin": "https://site-malicioso.com"}, "http://127.0.0.1:5000"),
    ({"Origin": "null"}, "http://127.0.0.1:5000"),
    ({}, "http://site-malicioso.com"),  # DNS rebinding
])
def test_rejects_requests_from_other_sites(client, headers, base_url):
    r = client.post("/convert", base_url=base_url, headers=headers, content_type="multipart/form-data",
                    data={"action": "merge-pdf", "file": (io.BytesIO(make_pdf()), "a.pdf")})
    assert r.status_code == 403


def test_responses_carry_security_headers(client):
    """Segunda camada para o dia em que a checagem de origem mudar: nada de outro site roda na página,
    ninguém a põe num iframe, e o texto de um erro (que pode ter o nome do arquivo) não vira HTML."""
    page = client.get("/")
    assert page.headers["X-Content-Type-Options"] == "nosniff"
    assert "frame-ancestors 'none'" in page.headers["Content-Security-Policy"]
    assert "default-src 'self'" in page.headers["Content-Security-Policy"]
    error = post(client, "split-pdf", ("<b>x</b>.jpg", make_image()))
    assert error.status_code == 400 and error.mimetype == "text/plain"


def test_accepts_requests_from_the_app_itself(client):
    r = post(client, "merge-pdf", ("a.pdf", make_pdf()), headers={"Origin": "http://127.0.0.1:5000"})
    assert r.status_code == 200


def test_leaves_no_files_behind(client, tmp_path, monkeypatch):
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    post(client, "split-pdf", ("a.pdf", make_pdf()))
    post(client, "pdf-to-jpg", ("a.pdf", make_pdf()))
    post(client, "split-pdf", ("a.pdf", b"invalido"))
    assert list(tmp_path.iterdir()) == []


@pytest.mark.skipif(not Path("/proc/self/fd").is_dir(), reason="usa o /proc do Linux para ver os arquivos abertos")
def test_no_upload_stays_open_when_the_temp_folder_is_deleted(client, monkeypatch):
    """No Windows, arquivo aberto não pode ser apagado: a limpeza da pasta temporária quebraria e
    a mensagem de erro viraria um erro 500. No Linux a limpeza funciona mesmo assim, então o
    teste confere, na hora dela, que nada lá dentro continua aberto."""
    left_open = []

    class CheckedFolder(tempfile.TemporaryDirectory):
        def cleanup(self):
            for fd in Path("/proc/self/fd").iterdir():
                try:
                    target = str(fd.readlink())
                except OSError:
                    continue  # fechado durante a listagem
                if target.startswith(self.name):
                    left_open.append(target)
            super().cleanup()

    monkeypatch.setattr(tempfile, "TemporaryDirectory", CheckedFolder)
    from pdf2docx import Converter
    monkeypatch.setattr(Converter, "convert", lambda self, *args, **kwargs: 1 / 0)  # falha no meio da conversão
    assert post(client, "split-pdf", ("a.pdf", make_pdf()), pages="9").status_code == 400  # erro com o PDF já aberto
    assert post(client, "pdf-to-word", ("a.pdf", make_pdf())).status_code == 500
    assert post(client, "jpg-to-pdf", ("a.jpg", make_photo((200, 150)))).status_code == 200
    assert left_open == []


def test_old_conversion_folders_are_removed_at_startup(tmp_path, monkeypatch):
    """Fechar o terminal ou o app cair no meio de uma conversão deixava a pasta dela, com o documento,
    no temporário, que no Windows ninguém limpa."""
    import os
    import time
    monkeypatch.setattr(tempfile, "tempdir", str(tmp_path))
    old, recent, other = tmp_path / "euamopdf-antiga", tmp_path / "euamopdf-recente", tmp_path / "outro-programa"
    for folder in (old, recent, other):
        folder.mkdir()
        (folder / "entrada0.pdf").write_bytes(b"%PDF")
    two_days_ago = time.time() - 2 * 86400
    for folder in (old, other):
        os.utime(folder, (two_days_ago, two_days_ago))
    euamopdf.remove_leftovers()
    assert not old.exists()
    assert recent.exists() and other.exists()  # a recente pode ser de outra janela do app aberta


def test_same_file_name_never_returns_previous_result(client):
    first = post(client, "split-pdf", ("mesmo.pdf", make_pdf(3)))
    second = post(client, "split-pdf", ("mesmo.pdf", make_pdf(2)))
    assert len(unzip(first.data)) == 3
    assert len(unzip(second.data)) == 2


def test_free_port_skips_busy_port():
    import socket
    with socket.socket() as busy:
        busy.bind(("127.0.0.1", 0))
        busy.listen()
        port = busy.getsockname()[1]
        assert euamopdf.free_port(port) != port
