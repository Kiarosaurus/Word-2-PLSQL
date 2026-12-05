"""Modo layout: imágenes de Static Application Files marcadas en el Word."""

from __future__ import annotations

import io
import struct
import tempfile
import unittest
import zlib
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

from corporate_report_compiler.diagnostics import Diagnostics
from corporate_report_compiler.docx_reader import read_template
from corporate_report_compiler.layout_reader import read_layout_template
from corporate_report_compiler.security import inspect_docx_zip
from tests.test_layout import base_document, codes, data_table, save, tool


def _png() -> bytes:
    """PNG de 1x1 (el contenido da igual: el compilador nunca lo lee)."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF)

    header = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
            + chunk(b"IDAT", zlib.compress(b"\x00\xff\xff\xff")) + chunk(b"IEND", b""))


PNG = _png()


def picture(run, alt: str | None, width_mm: float = 30, height_mm: float = 10):
    shape = run.add_picture(io.BytesIO(PNG), width=Mm(width_mm), height=Mm(height_mm))
    if alt is not None:
        shape._inline.docPr.set("descr", alt)
    return shape._inline


def floating(run, alt: str, *, behind: bool = False, horizontal=("column", "posOffset", "360000"),
             vertical=("paragraph", "posOffset", "180000"), wrap: str = "<wp:wrapNone/>",
             layout_in_cell: str = "1", width_mm: float = 40, height_mm: float = 40):
    """Imagen «Delante/Detrás del texto»: convierte la imagen en línea en un ancla de Word."""

    inline = picture(run, alt, width_mm, height_mm)
    h_from, h_kind, h_value = horizontal
    v_from, v_kind, v_value = vertical
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic", "r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="2" behindDoc="{1 if behind else 0}" locked="0" layoutInCell="{layout_in_cell}" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="{h_from}"><wp:{h_kind}>{h_value}</wp:{h_kind}></wp:positionH>'
        f'<wp:positionV relativeFrom="{v_from}"><wp:{v_kind}>{v_value}</wp:{v_kind}></wp:positionV>'
        f'{wrap}</wp:anchor>')
    wrap_node = anchor[-1] if len(anchor) > 3 else None
    for child in list(inline):
        if child.tag == qn("wp:extent"):
            anchor.insert(3, child)
        else:
            anchor.append(child)
    if wrap_node is not None:                 # orden del esquema: extent, wrap, docPr, graphic
        anchor.remove(wrap_node)
        anchor.insert(4, wrap_node)
    inline.getparent().replace(inline, anchor)
    return anchor


class LayoutImageTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def read(self, document: Document):
        diagnostics = Diagnostics(strict=True)
        path = save(document, self.root / "t.docx")
        return read_layout_template(path, diagnostics), diagnostics

    def test_inline_pictures_keep_only_name_and_size_from_word(self) -> None:
        document = base_document()
        header = document.sections[0].header.paragraphs[0]
        picture(header.add_run(), "static:logo_oee.jpg", 30, 12)
        paragraph = document.add_paragraph("Lima, ")
        picture(paragraph.add_run(), "static: ENCABEZADO CARTA26.jpg ", 50, 8)
        paragraph.add_run(" fin")
        table = tool.new_table(document, 1, [60, 60])
        tool.text_cell(table.rows[0].cells[0], "Jefe")
        picture(table.rows[0].cells[1].paragraphs[0].add_run(), "STATIC:firma.jpg", 25, 15)
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        layout = template.layout
        self.assertEqual(layout["header"][0]["ln"], [[{"t": "", "img": "logo_oee.jpg", "w": 30.0, "h": 12.0}]])
        body = layout["body"][0]["ln"][0]
        self.assertEqual([run.get("img", run["t"]) for run in body], ["Lima, ", "ENCABEZADO CARTA26.jpg", " fin"])
        self.assertEqual((body[1]["w"], body[1]["h"]), (50.0, 8.0))
        cell = layout["body"][1]["rs"][0]["cs"][1]["ps"][0]
        self.assertEqual(cell["ln"], [[{"t": "", "img": "firma.jpg", "w": 25.0, "h": 15.0}]])
        # Los bytes del Word no pasan a la definición.
        self.assertNotIn("PNG", repr(layout))

    def test_floating_pictures_are_anchored_to_their_paragraph(self) -> None:
        document = base_document()
        paragraph = document.add_paragraph("Firma del jefe")
        floating(paragraph.add_run(), "static:SELLO CARTA.jpg")
        background = document.sections[0].header.paragraphs[0]
        floating(background.add_run(), "static:Fondo3.jpg", behind=True,
                 horizontal=("page", "align", "center"), vertical=("page", "posOffset", "0"),
                 width_mm=210, height_mm=297)
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        seal = template.layout["body"][0]
        self.assertEqual([run["t"] for run in seal["ln"][0]], ["Firma del jefe"])
        self.assertEqual(seal["im"], [{"img": "SELLO CARTA.jpg", "w": 40.0, "h": 40.0, "z": "F",
                                       "hr": "C", "hx": 10.0, "vr": "P", "vy": 5.0}])
        # Un párrafo del encabezado que solo tiene la imagen de fondo no se descarta.
        self.assertEqual(template.layout["header"][-1]["im"],
                         [{"img": "Fondo3.jpg", "w": 210.0, "h": 297.0, "z": "B",
                           "hr": "G", "ha": "C", "vr": "G", "vy": 0.0}])

    def test_floating_picture_in_cell_uses_the_cell_unless_word_says_otherwise(self) -> None:
        document = base_document()
        table = tool.new_table(document, 1, [60, 60])
        tool.text_cell(table.rows[0].cells[0], "Firma")
        floating(table.rows[0].cells[0].paragraphs[0].add_run(), "static:sello.jpg")
        tool.text_cell(table.rows[0].cells[1], "Otra")
        floating(table.rows[0].cells[1].paragraphs[0].add_run(), "static:sello.jpg", layout_in_cell="0")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        cells = template.layout["body"][0]["rs"][0]["cs"]
        self.assertEqual([cell["ps"][0]["im"][0]["hr"] for cell in cells], ["C", "M"])

    def test_pictures_without_a_usable_static_file_are_rejected(self) -> None:
        cases = {
            "sin texto alternativo": lambda run: picture(run, None),
            "texto alternativo sin static:": lambda run: picture(run, "Logo de la empresa"),
            "static: sin nombre": lambda run: picture(run, "static:   "),
            "ajuste cuadrado": lambda run: floating(run, "static:a.jpg", wrap='<wp:wrapSquare wrapText="bothSides"/>'),
            "relativa a la línea": lambda run: floating(run, "static:a.jpg", vertical=("line", "posOffset", "0")),
            "alineación interior": lambda run: floating(run, "static:a.jpg", horizontal=("margin", "align", "inside")),
        }
        for label, add in cases.items():
            with self.subTest(label):
                document = base_document()
                add(document.add_paragraph("Texto").add_run())
                template, diagnostics = self.read(document)
                self.assertIsNone(template)
                self.assertIn("LAYOUT-IMAGE-001", codes(diagnostics), diagnostics.to_dict())

    def test_rotated_or_cropped_pictures_are_rejected(self) -> None:
        for change in ("rotate", "crop"):
            with self.subTest(change):
                document = base_document()
                inline = picture(document.add_paragraph().add_run(), "static:a.jpg")
                pic = next(inline.iter(qn("pic:pic")))
                if change == "rotate":
                    pic.find(qn("pic:spPr")).find(qn("a:xfrm")).set("rot", "5400000")
                else:
                    blip_fill = pic.find(qn("pic:blipFill"))
                    blip_fill.insert(1, parse_xml(f'<a:srcRect {nsdecls("a")} l="1000"/>'))
                template, diagnostics = self.read(document)
                self.assertIsNone(template)
                messages = " ".join(item.message for item in diagnostics.items)
                self.assertIn("girada" if change == "rotate" else "recortada", messages)

    def test_file_name_can_come_from_the_data(self) -> None:
        document = base_document()
        picture(document.add_paragraph().add_run(), "static:firma_{{FIELD:DEPARTAMENTO}}.jpg")
        data_table(document, ["{{COLUMN:Q.NOMBRE}}", "{{COLUMN:Q.CARGO}}"])
        cell = document.tables[0].rows[1].cells[1].paragraphs[0]
        picture(cell.add_run(), "static:{{FIELD:Q.ARCHIVO_FIRMA}}")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        self.assertIn("DEPARTAMENTO", template.fields)
        self.assertEqual(template.layout["body"][0]["ln"][0][0]["img"], "firma_{{FIELD:DEPARTAMENTO}}.jpg")
        # En la fila de detalle, el campo de su consulta es el valor de cada fila.
        self.assertIn("ARCHIVO_FIRMA", template.queries["Q"])
        detail = repr(template.layout["body"][1])
        self.assertIn("'img': '{{COLUMN:Q.ARCHIVO_FIRMA}}'", detail)

    def test_file_name_only_admits_field_markers(self) -> None:
        document = base_document()
        picture(document.add_paragraph().add_run(), "static:{{KEEP}}firma.jpg")
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertIn("LAYOUT-IMAGE-002", codes(diagnostics))

    def test_picture_only_paragraphs_count_as_content(self) -> None:
        document = base_document()
        document.add_paragraph("Texto")
        keep = document.add_paragraph("{{KEEP}}")
        picture(keep.add_run(), "static:firma.jpg")
        document.add_paragraph("{{KEEP_END}}")
        template, diagnostics = self.read(document)
        self.assertIsNotNone(template, diagnostics.to_dict())
        images = [run["img"] for block in template.layout["body"] if block["k"] == "P"
                  for line in block["ln"] for run in line if "img" in run]
        self.assertEqual(images, ["firma.jpg"])

    def test_picture_inside_a_hyperlink_is_reported(self) -> None:
        document = base_document()
        paragraph = document.add_paragraph("Ver ")
        run = paragraph.add_run()
        picture(run, "static:a.jpg")
        link = parse_xml(f'<w:hyperlink {nsdecls("w")} w:anchor="inicio"/>')
        paragraph._p.append(link)
        link.append(run._r)
        template, diagnostics = self.read(document)
        self.assertIsNone(template)
        self.assertIn("LAYOUT-IMAGE-005", codes(diagnostics))

    def test_simple_mode_still_rejects_pictures(self) -> None:
        document = Document()
        picture(document.add_paragraph().add_run(), "static:a.jpg")
        path = save(document, self.root / "simple.docx")
        diagnostics = Diagnostics(strict=True)
        self.assertIsNone(read_template(path, diagnostics))
        self.assertIn("OOXML-001", codes(diagnostics))
        layout_diagnostics = Diagnostics(strict=True)
        self.assertIsNotNone(inspect_docx_zip(path, layout_diagnostics, allow_images=True),
                             layout_diagnostics.to_dict())


class PdfImageSourceTests(unittest.TestCase):
    """RPT_PDF: imágenes JPEG sin cambiar los PDF que no las usan."""

    root = Path(__file__).resolve().parents[1] / "sql" / "modo_layout"

    def test_pdf_without_images_keeps_the_same_objects_and_resources(self) -> None:
        pdf = (self.root / "rpt_pdf.pkb").read_text(encoding="utf-8")
        get_pdf = pdf[pdf.index("FUNCTION get_pdf"):pdf.index("END get_pdf;")]
        # Los recursos de siempre, y XObject/ExtGState solo si hay imágenes.
        self.assertIn("l_res     VARCHAR2(32767) := '/Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >>';", get_pdf)
        self.assertIn("'] /Resources << ' || l_res || ' >>'", get_pdf)
        guarded = get_pdf[get_pdf.index("IF l_images > 0 THEN"):]
        self.assertLess(guarded.index("/XObject <<"), guarded.index("END IF;"))
        self.assertLess(guarded.index("/BM /Multiply"), guarded.index("END IF;"))
        # Las imágenes van después de las hojas: los números de objeto de siempre no cambian.
        self.assertIn("l_base    PLS_INTEGER := 6 + g_page_count * 2;", get_pdf)
        self.assertIn("l_objects PLS_INTEGER := l_base + l_images;", get_pdf)
        self.assertLess(get_pdf.index("page_stream(g_pages(i));"), get_pdf.index("begin_object(l_base + k);"))
        self.assertIn("' /Filter /DCTDecode /Length '", get_pdf)
        # La capa de fondo se escribe antes que el resto de la hoja.
        under = get_pdf[get_pdf.index("IF g_under.EXISTS(i) THEN"):get_pdf.index("page_stream(l_content);")]
        self.assertLess(under.index("DBMS_LOB.APPEND(l_content, g_under(i));"),
                        under.index("DBMS_LOB.APPEND(l_content, g_pages(i));"))

    def test_image_modes_and_document_reset(self) -> None:
        pdf = (self.root / "rpt_pdf.pkb").read_text(encoding="utf-8")
        image = pdf[pdf.index("    PROCEDURE image("):pdf.index("END image;")]
        self.assertIn("CASE WHEN l_mode = 'M' THEN '/GSM gs ' END", image)
        self.assertIn("append(g_under(g_current), l_cmd || CHR(10));", image)
        self.assertIn("out(l_cmd);", image)
        reset = pdf[pdf.index("PROCEDURE new_document("):pdf.index("END new_document;")]
        for statement in ("g_images.DELETE;", "g_under.DELETE;", "DBMS_LOB.FREETEMPORARY(g_images(i).data);"):
            self.assertIn(statement, reset)
        info = pdf[pdf.index("FUNCTION jpeg_info("):pdf.index("END jpeg_info;")]
        self.assertIn("IF l_marker IN (192, 193, 194) THEN", info)       # base, extendido, progresivo
        self.assertIn("check_orientation(l_pos + 4, l_pos + 1 + l_size);", info)
        spec = (self.root / "rpt_pdf.pks").read_text(encoding="utf-8")
        for declaration in ("FUNCTION  add_image(p_data IN BLOB) RETURN PLS_INTEGER;",
                            "FUNCTION  image_width_px(p_image IN PLS_INTEGER)  RETURN PLS_INTEGER;",
                            "FUNCTION  image_height_px(p_image IN PLS_INTEGER) RETURN PLS_INTEGER;"):
            self.assertIn(declaration, spec)


if __name__ == "__main__":
    unittest.main()
