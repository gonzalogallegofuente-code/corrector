#!/usr/bin/env python3
"""Añade propuestas ortotipográficas a un PDF con texto seleccionable."""

from __future__ import annotations

import argparse
import difflib
from pathlib import Path

from ortotipografia import Aviso, CorrectorOrtotipografico, Resultado


def _fragmentos_visuales(pagina):
    """Mantiene apartados los tramos de una línea separados por un hueco amplio."""
    import pdfplumber.utils

    for linea in pagina.dedupe_chars().extract_text_lines(return_chars=True):
        glifos = sorted(linea["chars"], key=lambda c: c["x0"])
        grupos = []
        for glifo in glifos:
            if (not grupos
                    or glifo["x0"] - grupos[-1][-1]["x1"] > max(12, glifo["size"] * 1.5)):
                grupos.append([])
            grupos[-1].append(glifo)
        for grupo in grupos:
            texto = (linea["text"] if len(grupos) == 1
                     else pdfplumber.utils.extract_text(grupo).strip())
            if texto:
                yield texto, grupo


def _glifos_cambiados(original, corregido, glifos):
    """Relaciona espacios virtuales del extractor con glifos visibles."""
    caracter_a_glifo = [glifo for glifo in glifos for _ in glifo["text"]]
    bruto = "".join(glifo["text"] for glifo in glifos)
    mapa = {}
    for bloque in difflib.SequenceMatcher(None, original, bruto, autojunk=False).get_matching_blocks():
        mapa.update((bloque.a + i, caracter_a_glifo[bloque.b + i]) for i in range(bloque.size))
    incluidos = []
    for operacion, i1, i2, _, _ in difflib.SequenceMatcher(
        None, original, corregido, autojunk=False
    ).get_opcodes():
        if operacion == "equal":
            continue
        visibles = [mapa[i] for i in range(i1, i2) if i in mapa]
        if not visibles:
            visibles = [mapa[i] for i in (i1 - 1, i2) if i in mapa]
        incluidos.extend(visibles)
    return incluidos or glifos


def _coordenadas(pagina_pdf, pagina_lectura, glifos):
    x_origen, y_origen, _, _ = pagina_lectura.bbox
    izquierdo, inferior, derecho, superior = map(float, pagina_pdf.mediabox)

    def a_pdf(x, y):
        x, y = x - x_origen, y - y_origen
        if pagina_pdf.rotation == 90:
            return izquierdo + y, inferior + x
        if pagina_pdf.rotation == 180:
            return derecho - x, inferior + y
        if pagina_pdf.rotation == 270:
            return derecho - y, superior - x
        return izquierdo + x, superior - y

    x0 = min(g["x0"] for g in glifos)
    x1 = max(g["x1"] for g in glifos)
    arriba = min(g["top"] for g in glifos)
    abajo = max(g["bottom"] for g in glifos)
    vertices = [a_pdf(x, y) for y in (arriba, abajo) for x in (x0, x1)]
    xs, ys = zip(*vertices)
    rectangulo = (min(xs), min(ys), max(xs), max(ys))
    return rectangulo, [valor for punto in vertices for valor in punto]


def corregir_pdf(ruta: Path, config: dict | None = None) -> tuple[Path, Path, int]:
    import pdfplumber
    from pypdf import PdfReader, PdfWriter
    from pypdf.annotations import Highlight
    from pypdf.generic import ArrayObject, FloatObject, NameObject, TextStringObject

    # La orientación de comillas y el balance de signos requieren el párrafo.
    reglas = dict(config or {})
    reglas.update({regla: False for regla in ("COM-01", "AVI-01", "AVI-04")})
    corrector = CorrectorOrtotipografico(reglas)
    lector = PdfReader(ruta)
    if lector.is_encrypted:
        raise ValueError("El PDF está cifrado. Se necesita una copia autorizada con acceso al texto.")
    escritor = PdfWriter(clone_from=lector)
    total = Resultado(texto="")
    anotaciones = 0
    paginas_con_texto = 0

    with pdfplumber.open(ruta) as pdf:
        for indice, pagina in enumerate(pdf.pages):
            fragmentos = list(_fragmentos_visuales(pagina))
            if not fragmentos:
                total.avisos.append(
                    Aviso("PDF-01", "Página sin texto seleccionable. Requiere OCR y cotejo.",
                          "Revisión de PDF", f"pág. {indice + 1}", "")
                )
                continue
            paginas_con_texto += 1
            for numero, (texto, glifos) in enumerate(fragmentos, 1):
                resultado = corrector.corregir(texto)
                comentario = resultado.comentario_revision(texto)
                if not comentario:
                    continue
                cambio = resultado.texto != texto
                ubicacion = f"pág. {indice + 1}, fragmento {numero}"
                visibles = _glifos_cambiados(texto, resultado.texto, glifos) if cambio else glifos
                rect, vertices = _coordenadas(lector.pages[indice], pagina, visibles)
                anotacion = Highlight(
                    rect=rect,
                    quad_points=ArrayObject([FloatObject(v) for v in vertices]),
                    highlight_color="F5D567" if cambio else "8AC7ED",
                )
                anotacion[NameObject("/T")] = TextStringObject("IA corrector")
                anotacion[NameObject("/Subj")] = TextStringObject(
                    "Corrección propuesta" if cambio else "Revisión editorial"
                )
                anotacion[NameObject("/Contents")] = TextStringObject(
                    f"{texto}\n→ {resultado.texto}\n\n{comentario}" if cambio else comentario
                )
                escritor.add_annotation(page_number=indice, annotation=anotacion)
                anotaciones += 1
                for entrada in resultado.cambios + resultado.avisos:
                    entrada.linea = ubicacion
                if cambio:
                    total.cambios.extend(resultado.cambios)
                total.avisos.extend(resultado.avisos)

    if not paginas_con_texto:
        raise ValueError("El PDF carece de texto seleccionable. Se necesita OCR antes de anotarlo.")
    salida = ruta.with_name(ruta.stem + "_revisado.pdf")
    informe = ruta.with_name(ruta.stem + "_informe_revision.txt")
    escritor.write(salida)
    informe.write_text(total.informe(propuestas=True), encoding="utf-8")
    return salida, informe, anotaciones


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("entrada", type=Path)
    parser.add_argument("--desactivar", nargs="*", default=[], help="IDs de reglas a desactivar")
    args = parser.parse_args(argv)
    try:
        salida, informe, numero = corregir_pdf(args.entrada, dict.fromkeys(args.desactivar, False))
    except ImportError:
        parser.exit(1, "Instala pdfplumber y pypdf con: python -m pip install pdfplumber pypdf\n")
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")
    print(f"{numero} anotaciones en {salida.name}. Informe en {informe.name}.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
