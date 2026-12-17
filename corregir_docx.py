#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
corregir_docx.py — Corrección ortotipográfica de ficheros Word (.docx)
=======================================================================

Aplica el motor de `ortotipografia.py` directamente sobre documentos Word,
PRESERVANDO el formato de carácter (negritas, cursivas, versalitas, color,
fuente...), que es imprescindible para la maquetación posterior.

Cómo lo consigue
----------------
Un párrafo de Word se compone de "runs": fragmentos consecutivos de texto
que comparten formato. Este programa:

  1. Reconstruye el texto completo del párrafo uniendo sus runs.
  2. Lo pasa por el corrector ortotipográfico.
  3. Reparte el texto corregido entre los runs originales mediante un
     algoritmo de diferencias (difflib), de modo que cada run conserva su
     formato y solo cambia su texto. Una corrección que cae dentro de una
     cursiva sigue en cursiva.

Alcance: cuerpo del documento, tablas (incluidas tablas anidadas),
encabezados y pies de página.
Límites declarados: notas al pie/finales y cuadros de texto no se procesan
en esta versión (python-docx no los expone); se indican en el informe si
se detectan.

Uso:
    python3 corregir_docx.py documento.docx
    → documento_corregido.docx + documento_informe.txt

    python3 corregir_docx.py carpeta/ --lote
    → corrige todos los .docx de la carpeta

    python3 corregir_docx.py documento.docx --revision
    → documento_revisado.docx + documento_informe_revision.txt

    Reglas desactivables igual que en el corrector base:
    python3 corregir_docx.py documento.docx --desactivar NUM-01
"""

from __future__ import annotations

import argparse
import difflib
import sys
from copy import deepcopy
from datetime import datetime, timezone
from itertools import count
from pathlib import Path

try:
    import docx  # python-docx
    from docx.document import Document as _Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.run import Run
except ImportError:
    sys.exit("Falta python-docx. Instálalo con:  pip install python-docx")

from ortotipografia import Aviso, CorrectorOrtotipografico, Resultado


AUTOR_REVISION = "IA corrector"


# ---------------------------------------------------------------------------
# Reparto del texto corregido entre los runs (preservación de formato)
# ---------------------------------------------------------------------------
def _repartir_en_runs(runs, original: str, corregido: str) -> None:
    """Asigna `corregido` a los runs que contenían `original`, manteniendo
    el formato de cada run. Las inserciones se adjudican al run donde se
    produce el cambio; los borrados simplemente vacían su parte."""
    # Límite [inicio, fin) de cada run dentro del texto original.
    limites, pos = [], 0
    for r in runs:
        limites.append((pos, pos + len(r.text)))
        pos += len(r.text)

    def run_de(idx: int) -> int:
        """Índice del run que contiene la posición `idx` del original."""
        for k, (a, b) in enumerate(limites):
            if a <= idx < b:
                return k
        return len(runs) - 1  # posición final → último run

    nuevos = [""] * len(runs)
    sm = difflib.SequenceMatcher(None, original, corregido, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            # Repartir el tramo igual respetando las fronteras de run.
            for k, (a, b) in enumerate(limites):
                lo, hi = max(i1, a), min(i2, b)
                if lo < hi:
                    nuevos[k] += corregido[j1 + (lo - i1): j1 + (hi - i1)]
        elif op in ("replace", "insert"):
            destino = run_de(i1) if op == "replace" else run_de(max(i1 - 1, 0))
            nuevos[destino] += corregido[j1:j2]
        # 'delete': no se añade nada.

    for r, t in zip(runs, nuevos):
        if r.text != t:
            r.text = t


def _motivo_exclusion(parrafo) -> str | None:
    """Identifica contenido con el que una edición de texto no es reversible."""
    if parrafo._p.xpath(".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | "
                        ".//w:rPrChange | .//w:pPrChange"):
        return "Contiene revisiones previas. Revisar el pasaje manualmente."
    hijos_admitidos = {
        qn(f"w:{etiqueta}") for etiqueta in (
            "pPr", "r", "proofErr", "bookmarkStart", "bookmarkEnd",
            "commentRangeStart", "commentRangeEnd",
        )
    }
    if any(hijo.tag not in hijos_admitidos for hijo in parrafo._p):
        return "Contiene campos, enlaces u otros elementos en línea. Revisar el pasaje manualmente."
    elementos_admitidos = {
        qn(f"w:{etiqueta}") for etiqueta in ("rPr", "t", "tab", "br", "cr", "commentReference")
    }
    if (any(hijo.tag not in elementos_admitidos for run in parrafo.runs for hijo in run._r)
            or any(run.text and run._r.xpath("./w:commentReference") for run in parrafo.runs)
            or parrafo._p.xpath('.//w:br[@w:type="page" or @w:type="column"]')):
        return "Contiene contenido especial o un salto de maquetación. Revisar el pasaje manualmente."
    return None


def _siguiente_id_revision(documento) -> int:
    ids = (
        nodo.get(qn("w:id"), "")
        for parte in documento.part.package.parts
        if hasattr(parte, "element")
        for nodo in parte.element.iter()
    )
    return 1 + max((int(i) for i in ids if i.isdecimal()), default=0)


def _pieza_revision(run, texto, tipo, ids, fecha):
    copia = Run(deepcopy(run._r), run._parent)
    copia.text = texto
    if tipo is None:
        return copia._r
    if tipo == "del":
        for nodo in copia._r.xpath("./w:t"):
            nodo.tag = qn("w:delText")
    cambio = OxmlElement(f"w:{tipo}")
    cambio.set(qn("w:id"), str(next(ids)))
    cambio.set(qn("w:author"), AUTOR_REVISION)
    cambio.set(qn("w:date"), fecha)
    cambio.append(copia._r)
    return cambio


def _marcar_revision(runs, original, corregido, ids, fecha) -> None:
    """Genera inserciones y eliminaciones nativas junto a los runs de origen."""
    tramos = []
    inicio = 0
    for run in runs:
        fin = inicio + len(run.text)
        if inicio < fin:
            tramos.append((run, inicio, fin))
        inicio = fin

    piezas = [[] for _ in tramos]
    diferencias = difflib.SequenceMatcher(None, original, corregido, autojunk=False)
    for operacion, i1, i2, j1, j2 in diferencias.get_opcodes():
        if operacion != "insert":
            tipo = None if operacion == "equal" else "del"
            for indice, (run, desde, hasta) in enumerate(tramos):
                a, b = max(i1, desde), min(i2, hasta)
                if a < b:
                    piezas[indice].append(_pieza_revision(run, original[a:b], tipo, ids, fecha))
        if operacion in ("replace", "insert"):
            posicion = i1 if operacion == "replace" else max(i1 - 1, 0)
            indice = next(k for k, (_, a, b) in enumerate(tramos) if a <= posicion < b)
            run = tramos[indice][0]
            piezas[indice].append(_pieza_revision(run, corregido[j1:j2], "ins", ids, fecha))

    for (run, _, _), nuevos in zip(tramos, piezas):
        for nuevo in nuevos:
            run._r.addprevious(nuevo)
        run._r.getparent().remove(run._r)


# ---------------------------------------------------------------------------
# Recorrido del documento
# ---------------------------------------------------------------------------
def _parrafos_de_tabla(tabla: Table, etiqueta: str):
    for f, fila in enumerate(tabla.rows, 1):
        for c, celda in enumerate(fila.cells, 1):
            sub = f"{etiqueta} f{f}c{c}"
            for p in celda.paragraphs:
                yield p, sub
            for j, t in enumerate(celda.tables, 1):
                yield from _parrafos_de_tabla(t, f"{sub} tabla{j}")


def _todos_los_parrafos(documento: _Document):
    """Genera (parrafo, etiqueta_de_ubicacion) de cuerpo, tablas y
    encabezados/pies."""
    for i, p in enumerate(documento.paragraphs, 1):
        yield p, f"¶{i}"
    for i, t in enumerate(documento.tables, 1):
        yield from _parrafos_de_tabla(t, f"tabla{i}")
    for s, seccion in enumerate(documento.sections, 1):
        for nombre, parte in (("encabezado", seccion.header),
                              ("pie", seccion.footer)):
            if parte is None:
                continue
            for p in parte.paragraphs:
                yield p, f"{nombre} secc.{s}"


def corregir_documento(ruta: Path, config: dict | None = None, *, revision: bool = False
                       ) -> tuple[Path, Path, int, int]:
    corrector = CorrectorOrtotipografico(config)
    documento = docx.Document(str(ruta))
    if revision and not hasattr(documento, "add_comment"):
        raise ValueError("El modo --revision requiere python-docx 1.2 o posterior.")

    total = Resultado(texto="")
    ids = count(_siguiente_id_revision(documento)) if revision else None
    fecha = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    vistos = set()
    for parrafo, etiqueta in _todos_los_parrafos(documento):
        if revision:
            if parrafo._p in vistos:
                continue
            vistos.add(parrafo._p)
            motivo = _motivo_exclusion(parrafo)
            if motivo:
                total.avisos.append(Aviso("REV-01", motivo, "Revisión manual de Word",
                                          etiqueta, parrafo.text[:80]))
                continue
        runs = parrafo.runs
        original = "".join(r.text for r in runs)
        if not original.strip():
            continue
        res = corrector.corregir(original)
        if revision:
            comentario = res.comentario_revision(original)
            if comentario and parrafo.part is documento.part:
                documento.add_comment(runs, text=comentario, author=AUTOR_REVISION, initials="IA")
            if res.texto != original:
                _marcar_revision(runs, original, res.texto, ids, fecha)
        elif res.texto != original:
            _repartir_en_runs(runs, original, res.texto)
        # Reetiquetar ubicación (el corrector reporta "línea 1" siempre).
        for c in res.cambios:
            c.linea = etiqueta
        for a in res.avisos:
            a.linea = etiqueta
        if not revision or res.texto != original:
            total.cambios.extend(res.cambios)
        total.avisos.extend(res.avisos)

    salida = ruta.with_name(ruta.stem + ("_revisado.docx" if revision else "_corregido.docx"))
    informe = ruta.with_name(ruta.stem + ("_informe_revision.txt" if revision else "_informe.txt"))
    documento.save(str(salida))
    informe.write_text(total.informe(propuestas=revision), encoding="utf-8")
    return salida, informe, len(total.cambios), len(total.avisos)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main(argv=None) -> int:
    p = argparse.ArgumentParser(
        description="Corrección ortotipográfica de .docx preservando formato.")
    p.add_argument("entrada", help=".docx o carpeta (con --lote)")
    p.add_argument("--lote", action="store_true",
                   help="procesar todos los .docx de la carpeta")
    p.add_argument("--revision", action="store_true",
                   help="generar un Word con control de cambios y comentarios")
    p.add_argument("--desactivar", nargs="*", default=[],
                   help="IDs de reglas a desactivar (p. ej. NUM-01 SIG-01)")
    args = p.parse_args(argv)

    config = {regla: False for regla in args.desactivar}
    ruta = Path(args.entrada)

    if args.lote:
        ficheros = sorted(f for f in ruta.glob("*.docx")
                          if not f.stem.endswith(("_corregido", "_revisado"))
                          and not f.name.startswith("~$"))
        if not ficheros:
            sys.exit(f"No hay .docx en {ruta}")
    else:
        ficheros = [ruta]

    for f in ficheros:
        try:
            salida, informe, nc, na = corregir_documento(f, config, revision=args.revision)
        except ValueError as error:
            p.exit(1, f"{f.name}: {error}\n")
        print(f"✓ {f.name}: {nc} cambios · {na} avisos")
        print(f"    → {salida.name}  +  {informe.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
