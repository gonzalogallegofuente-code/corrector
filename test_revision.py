import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader
from reportlab.pdfgen import canvas

from corregir_docx import corregir_documento
from corregir_pdf import corregir_pdf
from ortotipografia import CorrectorOrtotipografico


ORIGINAL = "Pensé que…podría aceptarlo."
CORREGIDO = "Pensé que… podría aceptarlo."


def texto_con_decision(parrafo, aceptar):
    """Proyecta el texto que debería quedar al aceptar o rechazar las revisiones."""
    texto = []
    for elemento in parrafo._p:
        if elemento.tag == qn("w:r"):
            texto.extend(n.text or "" for n in elemento.iter(qn("w:t")))
        elif aceptar and elemento.tag == qn("w:ins"):
            texto.extend(n.text or "" for n in elemento.iter(qn("w:t")))
        elif not aceptar and elemento.tag == qn("w:del"):
            texto.extend(n.text or "" for n in elemento.iter(qn("w:delText")))
    return "".join(texto)


class RevisionEditorialTest(unittest.TestCase):
    def test_espacio_tras_suspensivos_y_referencia(self):
        corrector = CorrectorOrtotipografico()
        resultado = corrector.corregir(ORIGINAL)
        self.assertEqual(resultado.texto, CORREGIDO)
        self.assertEqual([c.regla for c in resultado.cambios], ["SUS-05"])
        for fuente in ("Martínez de Sousa", "RAE y ASALE", "FundéuRAE"):
            self.assertIn(fuente, resultado.comentario_revision(ORIGINAL))
        self.assertEqual(corrector.corregir("Leí novelas…, ensayos.").texto,
                         "Leí novelas…, ensayos.")
        self.assertEqual(CorrectorOrtotipografico({"SUS-05": False}).corregir(ORIGINAL).texto,
                         ORIGINAL)

    def test_word_con_insercion_eliminacion_y_formato(self):
        with tempfile.TemporaryDirectory() as carpeta:
            origen = Path(carpeta) / "original.docx"
            documento = Document()
            parrafo = documento.add_paragraph()
            parrafo.add_run("Pensé que...").bold = True
            parrafo.add_run("podría aceptarlo.").italic = True
            documento.save(origen)
            salida, informe, _, _ = corregir_documento(origen, revision=True)
            revisado = Document(salida)
            parrafo = revisado.paragraphs[0]
            self.assertEqual(texto_con_decision(parrafo, True), CORREGIDO)
            self.assertEqual(texto_con_decision(parrafo, False), "Pensé que...podría aceptarlo.")
            self.assertTrue(parrafo._p.xpath("./w:ins/w:r/w:rPr/w:b"))
            self.assertTrue(parrafo._p.xpath("./w:del/w:r/w:delText"))
            self.assertTrue(parrafo._p.xpath("./w:r/w:rPr/w:i"))
            self.assertEqual(len(revisado.comments), 1)
            self.assertIn("p. 328", next(iter(revisado.comments)).text)
            self.assertIn("CAMBIOS PROPUESTOS", informe.read_text(encoding="utf-8"))
            self.assertEqual(Document(origen).paragraphs[0].text, "Pensé que...podría aceptarlo.")

    def test_word_preserva_una_revision_existente(self):
        with tempfile.TemporaryDirectory() as carpeta:
            origen = Path(carpeta) / "original.docx"
            documento = Document()
            documento.add_paragraph(ORIGINAL)
            documento.save(origen)
            primera, _, _, _ = corregir_documento(origen, revision=True)
            segunda, informe, cambios, avisos = corregir_documento(primera, revision=True)
            parrafo = Document(segunda).paragraphs[0]
            self.assertEqual(texto_con_decision(parrafo, True), CORREGIDO)
            self.assertEqual(texto_con_decision(parrafo, False), ORIGINAL)
            self.assertEqual((cambios, avisos), (0, 1))
            self.assertIn("REV-01", informe.read_text(encoding="utf-8"))

    def test_word_mantiene_modo_normal(self):
        with tempfile.TemporaryDirectory() as carpeta:
            origen = Path(carpeta) / "original.docx"
            documento = Document()
            documento.add_paragraph(ORIGINAL)
            documento.save(origen)
            salida, informe, cambios, _ = corregir_documento(origen)
            corregido = Document(salida)
            self.assertEqual(salida.name, "original_corregido.docx")
            self.assertEqual(corregido.paragraphs[0].text, CORREGIDO)
            self.assertEqual(cambios, 1)
            self.assertFalse(corregido.paragraphs[0]._p.xpath("./w:ins | ./w:del"))
            self.assertIn("CAMBIOS APLICADOS", informe.read_text(encoding="utf-8"))

    def test_pdf_anota_el_pasaje_y_conserva_el_texto(self):
        with tempfile.TemporaryDirectory() as carpeta:
            origen = Path(carpeta) / "original.pdf"
            pagina = canvas.Canvas(str(origen), pagesize=(300, 250))
            pagina.drawString(42, 180, ORIGINAL)
            pagina.showPage()
            pagina.showPage()
            pagina.save()
            salida, informe, numero = corregir_pdf(origen)
            antes = PdfReader(origen)
            revisado = PdfReader(salida)
            self.assertEqual(numero, 1)
            self.assertEqual(len(revisado.pages), 2)
            self.assertEqual(antes.pages[0].extract_text(), revisado.pages[0].extract_text())
            anotacion = revisado.pages[0]["/Annots"][0].get_object()
            self.assertEqual(anotacion["/Subtype"], "/Highlight")
            self.assertLess(anotacion["/Rect"][2] - anotacion["/Rect"][0], 25)
            self.assertIn(CORREGIDO, anotacion["/Contents"])
            self.assertIn("p. 328", anotacion["/Contents"])
            self.assertIn("PDF-01", informe.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
