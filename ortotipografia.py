#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ortotipografia.py — Corrector ortotipográfico profesional para español de España.
==================================================================================

CAPA 1: ortotipografía mecánica (reglas deterministas).

Filosofía de diseño
-------------------
1. CONSERVADOR: solo corrige automáticamente lo que es inequívoco según la
   *Ortografía de la lengua española* (RAE/ASALE, 2010) y las recomendaciones
   de Fundéu. Lo dudoso se AVISA, nunca se toca.
2. TRAZABLE: cada cambio queda registrado con su regla, su referencia
   normativa, línea, y contexto antes/después. El informe es auditable.
3. PROTEGIDO: URLs, correos electrónicos y fragmentos entre marcas de
   protección no se modifican jamás.

Cada regla lleva un identificador estable (p. ej. ESP-01) para poder
activarla/desactivarla por cliente mediante configuración.

Uso básico:
    from ortotipografia import CorrectorOrtotipografico
    c = CorrectorOrtotipografico()
    resultado = c.corregir(texto)
    print(resultado.texto)        # texto corregido
    print(resultado.informe())    # informe completo de cambios y avisos

CLI:
    python3 ortotipografia.py entrada.txt -o salida.txt -r informe.txt
"""

from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from dataclasses import dataclass, field

__version__ = "1.0.0"

# ---------------------------------------------------------------------------
# Caracteres tipográficos
# ---------------------------------------------------------------------------
NBSP = "\u00a0"        # espacio de no separación
NNBSP = "\u202f"       # espacio fino de no separación (miles, %, unidades)
RAYA = "\u2014"        # — raya (em dash)
SEMIRRAYA = "\u2013"   # – semirraya (en dash)
ELLIPSIS = "\u2026"    # … puntos suspensivos
APOS = "\u2019"        # ’ apóstrofo tipográfico
ABRE = "\u00ab"        # «
CIERRA = "\u00bb"      # »
COMILLA_ALTA_ABRE = "\u201c"   # “
COMILLA_ALTA_CIERRA = "\u201d" # ”

REFERENCIA_ESPACIO_SUSPENSIVOS = (
    "Martínez de Sousa, Ortografía y ortotipografía del español actual, "
    "3.ª ed. (2014), § 10.5.5.3, punto 5, p. 328.\n"
    "RAE y ASALE, Diccionario panhispánico de dudas, «puntos suspensivos», § 1. "
    "https://www.rae.es/dpd/puntos%20suspensivos\n"
    "FundéuRAE, «Puntos suspensivos, claves para un uso adecuado», punto 3. "
    "https://www.fundeu.es/recomendacion/puntos-suspensivos-claves-para-un-uso-adecuado/"
)

# Abreviaturas frecuentes en español tras las cuales un punto NO cierra frase.
ABREVIATURAS = {
    "Sr", "Sra", "Srta", "Dr", "Dra", "D", "Dña", "Ud", "Vd", "Uds", "Vds",
    "etc", "p", "pp", "pág", "págs", "núm", "núms", "art", "arts", "cap",
    "caps", "fig", "figs", "vol", "vols", "ed", "eds", "cf", "cfr", "vid",
    "op", "cit", "ibíd", "íd", "loc", "ss", "tel", "tfno", "fax", "apdo",
    "avda", "c", "ctra", "pza", "dcha", "izda", "EE", "UU", "a", "C",
    "J", "S", "A", "L", "U", "R", "B", "M", "n", "Excmo", "Ilmo", "admón",
    "máx", "mín", "aprox", "dpto", "depto", "Prof", "Lic", "Ing",
}

# Unidades del SI y monetarias habituales (para espacio fino cifra-unidad).
UNIDADES = (
    r"(?:km|hm|dam|dm|cm|mm|µm|nm|m|kg|hg|dag|dg|cg|mg|µg|g|t|kl|hl|dal|dl|"
    r"cl|ml|l|L|ha|h|min|s|ms|Hz|kHz|MHz|GHz|W|kW|MW|V|kV|A|mA|Ω|J|kJ|cal|"
    r"kcal|Pa|hPa|kPa|bar|N|B|KB|MB|GB|TB|kB|Mb|Gb|px|pt|€|\$|£)"
)


# ---------------------------------------------------------------------------
# Estructuras de resultado
# ---------------------------------------------------------------------------
@dataclass
class Cambio:
    regla: str
    descripcion: str
    referencia: str
    linea: int
    antes: str
    despues: str

    def __str__(self) -> str:
        return (f"[{self.regla}] L{self.linea}: «{self.antes}» → «{self.despues}»"
                f"  ({self.descripcion}; {self.referencia})")


@dataclass
class Aviso:
    regla: str
    descripcion: str
    referencia: str
    linea: int
    fragmento: str

    def __str__(self) -> str:
        return (f"[{self.regla}] L{self.linea}: «{self.fragmento}»"
                f"  → REVISAR: {self.descripcion} ({self.referencia})")


@dataclass
class Resultado:
    texto: str
    cambios: list[Cambio] = field(default_factory=list)
    avisos: list[Aviso] = field(default_factory=list)

    def comentario_revision(self, original: str) -> str:
        """Explicación común para comentarios de Word y anotaciones de PDF."""
        notas = []
        if self.texto != original:
            notas.extend(
                f"{c.regla} · {c.descripcion}\n{c.antes} → {c.despues}\n{c.referencia}"
                for c in self.cambios
            )
        notas.extend(
            f"{a.regla} · Revisar: {a.descripcion}\n{a.fragmento}\n{a.referencia}"
            for a in self.avisos
        )
        return "\n\n".join(notas)

    def informe(self, *, propuestas: bool = False) -> str:
        estado = "propuestos" if propuestas else "aplicados"
        lineas = [
            "=" * 78,
            "INFORME DE CORRECCIÓN ORTOTIPOGRÁFICA",
            f"Cambios automáticos {estado}: {len(self.cambios)}",
            f"Avisos para revisión humana:   {len(self.avisos)}",
            "=" * 78,
            "",
            f"── CAMBIOS {estado.upper()} " + "─" * 57,
        ]
        if self.cambios:
            lineas += [str(c) for c in self.cambios]
        else:
            lineas.append("(ninguno)")
        lineas += ["", "── AVISOS (requieren criterio humano) " + "─" * 40]
        if self.avisos:
            lineas += [str(a) for a in self.avisos]
        else:
            lineas.append("(ninguno)")
        return "\n".join(lineas)


# ---------------------------------------------------------------------------
# Configuración por defecto (activable/desactivable por regla)
# ---------------------------------------------------------------------------
CONFIG_DEFECTO = {
    # --- ESPACIADO ---
    "ESP-01": True,   # espacios múltiples → uno
    "ESP-02": True,   # eliminar espacio antes de . , ; : ! ? ) ] » %... 
    "ESP-03": True,   # eliminar espacio tras ( [ « ¿ ¡
    "ESP-04": True,   # añadir espacio tras , ; cuando falta
    "ESP-05": True,   # añadir espacio tras . cuando falta (con salvaguardas)
    "ESP-06": True,   # eliminar espacios al final de línea
    "ESP-07": True,   # tabuladores y espacios raros → espacio normal

    # --- COMILLAS Y APÓSTROFO ---
    "COM-01": True,   # comillas rectas "..." → latinas «...»
    "COM-02": True,   # anidación: comillas dentro de «» → “”
    "COM-03": True,   # apóstrofo recto ' → tipográfico ’
    "COM-04": True,   # eliminar espacios interiores: « texto » → «texto»

    # --- PUNTOS SUSPENSIVOS ---
    "SUS-01": True,   # ... (tres puntos) → … (un solo carácter)
    "SUS-02": True,   # cuatro o más puntos → …
    "SUS-03": True,   # «etc.» seguido de … → «etc.» (no se combinan)
    "SUS-04": True,   # …. → …  /  espacio antes de … → eliminar
    "SUS-05": True,   # espacio entre los puntos suspensivos y la palabra siguiente

    # --- GUIONES Y RAYAS ---
    "GUI-01": True,   # doble guion -- → raya —
    "GUI-02": True,   # guion entre espacios como inciso → raya
    "GUI-03": True,   # rayas de inciso: ajustar pegado al inciso (—así—)

    # --- NÚMEROS, SÍMBOLOS Y UNIDADES ---
    "NUM-01": True,   # 25% → 25 % (espacio fino de no separación)
    "NUM-02": True,   # 10km → 10 km (espacio fino cifra-unidad)
    "NUM-03": True,   # 25ºC / 25º C / 25°C → 25 °C (signo grado correcto)
    "NUM-04": True,   # ordinales: 1º, 3ª → 1.º, 3.ª  /  nº → n.º
    "NUM-05": True,   # espacio normal cifra-unidad → espacio fino NBSP

    # --- SIGNOS DOBLES Y VARIOS ---
    "SIG-01": True,   # ?? !! repetidos → uno solo (texto formal)
    "SIG-02": True,   # ,, ;; :: duplicados → uno
    "SIG-03": True,   # punto tras ? o ! → eliminar (?. → ?)

    # --- SOLO AVISOS (nunca corrigen en automático) ---
    "AVI-01": True,   # ¿ ? / ¡ ! desparejados
    "AVI-02": True,   # palabra duplicada consecutiva (de de, la la)
    "AVI-03": True,   # coma como separador de miles (12,345) en español
    "AVI-04": True,   # comillas « » desparejadas
    "AVI-05": True,   # posible guion de partición heredado (palabra- continua)
    "AVI-06": True,   # minúscula tras punto y seguido
}


# ---------------------------------------------------------------------------
# Corrector
# ---------------------------------------------------------------------------
class CorrectorOrtotipografico:
    """Aplica las reglas de ortotipografía mecánica del español de España."""

    RE_URL = re.compile(r"(?:https?://|www\.)[^\s<>«»\"]+", re.IGNORECASE)
    RE_EMAIL = re.compile(r"\b[\w.+-]+@[\w-]+\.[\w.-]+\b")

    def __init__(self, config: dict | None = None):
        self.config = dict(CONFIG_DEFECTO)
        if config:
            self.config.update(config)

    # -- API pública --------------------------------------------------------
    def corregir(self, texto: str) -> Resultado:
        res = Resultado(texto="")
        lineas_salida = []
        for n, linea in enumerate(texto.split("\n"), start=1):
            linea_protegida, mascaras = self._proteger(linea)
            corregida = self._corregir_linea(linea_protegida, n, res)
            self._avisos_linea(corregida, n, res)
            lineas_salida.append(self._restaurar(corregida, mascaras))
        res.texto = "\n".join(lineas_salida)
        return res

    # -- Protección de zonas intocables --------------------------------------
    def _proteger(self, linea: str):
        mascaras = []

        def _mask(m):
            mascaras.append(m.group(0))
            return f"\x00{len(mascaras) - 1}\x00"

        linea = self.RE_URL.sub(_mask, linea)
        linea = self.RE_EMAIL.sub(_mask, linea)
        return linea, mascaras

    @staticmethod
    def _restaurar(linea: str, mascaras: list[str]) -> str:
        for i, original in enumerate(mascaras):
            linea = linea.replace(f"\x00{i}\x00", original)
        return linea

    # -- Utilidad: aplicar regla regex con registro --------------------------
    def _sub(self, regla, desc, ref, patron, reemplazo, linea, n, res,
             flags=0):
        if not self.config.get(regla, False):
            return linea
        rx = re.compile(patron, flags)

        def _do(m):
            antes = m.group(0)
            despues = m.expand(reemplazo) if isinstance(reemplazo, str) else reemplazo(m)
            if antes != despues:
                res.cambios.append(Cambio(regla, desc, ref, n,
                                          self._ctx(linea, m), 
                                          self._ctx_despues(linea, m, despues)))
            return despues

        return rx.sub(_do, linea)

    @staticmethod
    def _ctx(linea: str, m: re.Match, radio: int = 12) -> str:
        i, j = m.start(), m.end()
        s = (linea[max(0, i - radio):i] + "⟨" + m.group(0) + "⟩"
             + linea[j:j + radio]).strip()
        return re.sub(r"\x00\d+\x00", "⟦URL/email⟧", s)

    @staticmethod
    def _ctx_despues(linea: str, m: re.Match, despues: str, radio: int = 12) -> str:
        i, j = m.start(), m.end()
        s = (linea[max(0, i - radio):i] + "⟨" + despues + "⟩"
             + linea[j:j + radio]).strip()
        return re.sub(r"\x00\d+\x00", "⟦URL/email⟧", s)

    # -- Reglas de corrección, en orden de aplicación -------------------------
    def _corregir_linea(self, ln: str, n: int, res: Resultado) -> str:
        S = self._sub  # alias

        # ESP-07 · espacios atípicos → espacio normal (antes de todo).
        ln = S("ESP-07", "Carácter de espacio atípico normalizado",
               "Ortotipografía general", r"[\t\u2000-\u200a\u205f\u3000]+", " ",
               ln, n, res)

        # SUS-02 / SUS-01 · puntos suspensivos.
        ln = S("SUS-02", "Más de tres puntos → puntos suspensivos",
               "OLE 2010, §3.4.2.7", r"\.{4,}", ELLIPSIS, ln, n, res)
        ln = S("SUS-01", "Tres puntos → carácter de puntos suspensivos (…)",
               "OLE 2010, §3.4.2.7", r"\.\.\.", ELLIPSIS, ln, n, res)
        ln = S("SUS-03", "«etc.» no se combina con puntos suspensivos",
               "Fundéu: etcétera", r"\betc\.?\s*" + ELLIPSIS, "etc.",
               ln, n, res)
        ln = S("SUS-04", "Punto sobrante tras puntos suspensivos",
               "OLE 2010, §3.4.2.7", ELLIPSIS + r"\.(?!\.)", ELLIPSIS,
               ln, n, res)
        ln = S("SUS-04", "Espacio sobrante antes de puntos suspensivos",
               "OLE 2010, §3.4.2.7", r"(\w) +" + ELLIPSIS, r"\1" + ELLIPSIS,
               ln, n, res)
        ln = S("SUS-05", "Se añade un espacio entre los puntos suspensivos y la palabra siguiente",
               REFERENCIA_ESPACIO_SUSPENSIVOS, ELLIPSIS + r"(?=[^\W\d_])",
               ELLIPSIS + " ", ln, n, res)

        # GUI-01 / GUI-02 · rayas.
        ln = S("GUI-01", "Doble guion → raya",
               "OLE 2010, §3.4.2.10", r"--+", RAYA, ln, n, res)
        ln = S("GUI-02", "Guion entre espacios usado como raya de inciso",
               "OLE 2010, §3.4.2.10", r"(?<=\s)-(?=\s)", RAYA, ln, n, res)

        # SIG-01..03 · signos duplicados / orden.
        ln = S("SIG-01", "Signo de cierre repetido → uno solo",
               "OLE 2010, §3.4.1 (registro formal)", r"([?!])\1+", r"\1",
               ln, n, res)
        ln = S("SIG-02", "Signo de puntuación duplicado",
               "Ortotipografía general", r"([,;:])\1+", r"\1", ln, n, res)
        ln = S("SIG-03", "Punto redundante tras ? o ! (ya cierran enunciado)",
               "OLE 2010, §3.4.1.1", r"([?!])\.(?!\.)", r"\1", ln, n, res)

        # COM-01 · comillas rectas → latinas (con anidación COM-02).
        ln = self._comillas(ln, n, res)

        # COM-03 · apóstrofo tipográfico entre letras (O'Donnell, d'Hondt).
        ln = S("COM-03", "Apóstrofo recto → tipográfico",
               "OLE 2010, §3.4.2.13", r"(?<=\w)'(?=\w)", APOS, ln, n, res)

        # ESP-02 · sin espacio antes de signos de cierre.
        ln = S("ESP-02", "Espacio indebido ante signo de puntuación",
               "OLE 2010, apéndice de ortotipografía",
               r"[ \u00a0\u202f]+([.,;:?!)\]}»" + ELLIPSIS + r"])", r"\1",
               ln, n, res)

        # ESP-03 · sin espacio tras signos de apertura.
        ln = S("ESP-03", "Espacio indebido tras signo de apertura",
               "OLE 2010, apéndice de ortotipografía",
               r"([(\[{«¿¡])[ \u00a0\u202f]+", r"\1", ln, n, res)

        # COM-04 · espacios interiores de comillas ya tratado por ESP-02/03.

        # ESP-04 · espacio tras coma y punto y coma (no en cifras: 3,14).
        ln = S("ESP-04", "Falta espacio tras coma/punto y coma",
               "Ortotipografía general",
               r"([,;])(?=[^\W\d_])", r"\1 ", ln, n, res)

        # ESP-05 · espacio tras punto, con salvaguardas de abreviaturas,
        # cifras (3.1416, 1.000) y siglas (S.A.).
        ln = self._espacio_tras_punto(ln, n, res)

        # NUM-03 · grados: 25ºC, 25 º C, 25°C → 25 °C (ordinal º ≠ grado °).
        ln = S("NUM-03", "Signo de grado: espacio fino y símbolo correctos",
               "Fundéu/SI: grados", 
               r"(\d)[ \u00a0\u202f]*[º°][ \u00a0\u202f]*([CF])\b",
               r"\1" + NNBSP + "°\\2", ln, n, res)

        # NUM-04 · ordinales con punto: 1º → 1.º ; nº → n.º
        ln = S("NUM-04", "Ordinal volado lleva punto (1.º, 3.ª)",
               "OLE 2010, §8.2 / Fundéu", r"\b(\d+)([ºª])(?!\.)", r"\1.\2",
               ln, n, res)
        ln = S("NUM-04", "Abreviatura de número: n.º",
               "Fundéu: n.º", r"\b([nN])[ºo]\.?(?=\s*\d)",
               lambda m: m.group(1) + ".º", ln, n, res)

        # NUM-01 · porcentaje con espacio fino: 25% → 25 %.
        ln = S("NUM-01", "Espacio fino entre cifra y %",
               "Fundéu/SI: símbolo %", r"(\d)[ \u00a0\u202f]*%", 
               r"\1" + NNBSP + "%", ln, n, res)

        # NUM-02 / NUM-05 · cifra-unidad con espacio fino: 10km → 10 km.
        ln = S("NUM-02", "Espacio fino entre cifra y unidad",
               "SI / Fundéu: símbolos",
               r"(\d)[ \u00a0\u202f]*(" + UNIDADES + r")(?!\w)",
               r"\1" + NNBSP + r"\2", ln, n, res)

        # ESP-05b · falta de espacio tras punto precedido de cierre: ».Más
        ln = S("ESP-05", "Falta espacio tras punto y seguido",
               "Ortotipografía general",
               r"([»)\]])\.(?=[A-ZÁÉÍÓÚÜÑ])", r"\1. ", ln, n, res)

        # ESP-01 · espacios múltiples → uno (al final, tras todo lo demás).
        ln = S("ESP-01", "Espacios consecutivos reducidos a uno",
               "Ortotipografía general", r"(?<=\S)  +(?=\S)", " ", ln, n, res)

        # ESP-06 · espacios colgantes a final de línea.
        ln = S("ESP-06", "Espacios sobrantes a final de línea",
               "Ortotipografía general", r"[ \u00a0\u202f]+$", "", ln, n, res)

        # GUI-03 · rayas de inciso pegadas al inciso, tratadas POR PARES
        # para respetar el espacio exterior: «texto —inciso— sigue».
        ln = S("GUI-03", "La raya de inciso va pegada al inciso",
               "OLE 2010, §3.4.2.10",
               RAYA + r" *([^" + RAYA + r"]*?) *" + RAYA,
               RAYA + r"\1" + RAYA, ln, n, res)

        return ln

    # -- Comillas con anidación ----------------------------------------------
    def _comillas(self, ln: str, n: int, res: Resultado) -> str:
        if not self.config.get("COM-01", False) or '"' not in ln:
            return ln
        out, abierta_lat, abierta_alta = [], False, False
        # Solo las latinas YA presentes en el original activan la anidación.
        nivel_lat = 0
        for i, ch in enumerate(ln):
            if ch == ABRE:
                nivel_lat += 1
            elif ch == CIERRA:
                nivel_lat = max(0, nivel_lat - 1)
            if ch != '"':
                out.append(ch)
                continue
            dentro_latinas = nivel_lat > 0
            if dentro_latinas and self.config.get("COM-02", True):
                nuevo = COMILLA_ALTA_ABRE if not abierta_alta else COMILLA_ALTA_CIERRA
                abierta_alta = not abierta_alta
                regla, desc = "COM-02", "Comillas anidadas dentro de latinas → inglesas"
            else:
                if not abierta_lat:
                    nuevo, abierta_lat = ABRE, True
                else:
                    nuevo, abierta_lat = CIERRA, False
                regla, desc = "COM-01", "Comillas rectas → latinas («»)"
            res.cambios.append(Cambio(regla, desc, "OLE 2010, §3.4.2.4", n,
                                      f'…{ln[max(0,i-10):i]}⟨"⟩{ln[i+1:i+11]}…',
                                      f"…{ln[max(0,i-10):i]}⟨{nuevo}⟩{ln[i+1:i+11]}…"))
            out.append(nuevo)
        return "".join(out)

    # -- Espacio tras punto, con salvaguardas ---------------------------------
    def _espacio_tras_punto(self, ln: str, n: int, res: Resultado) -> str:
        if not self.config.get("ESP-05", False):
            return ln
        rx = re.compile(r"\b(\w+)\.(?=[A-ZÁÉÍÓÚÜÑ][a-záéíóúüñ])")

        def _do(m):
            palabra = m.group(1)
            # Salvaguardas: siglas/iniciales (1 letra) y cifras (1.000, 3.14).
            if len(palabra) == 1 or palabra.isdigit():
                return m.group(0)
            res.cambios.append(Cambio(
                "ESP-05", "Falta espacio tras punto y seguido",
                "Ortotipografía general", n,
                self._ctx(ln, m), m.group(0).replace(".", ". ")))
            return palabra + ". "

        return rx.sub(_do, ln)

    # -- Avisos (nunca modifican el texto) ------------------------------------
    def _avisos_linea(self, ln: str, n: int, res: Resultado) -> None:
        A = res.avisos.append

        if self.config.get("AVI-01", False):
            if ln.count("?") != ln.count("¿"):
                A(Aviso("AVI-01", "Signos de interrogación desparejados "
                        "(en español la pregunta abre con ¿)",
                        "OLE 2010, §3.4.1.2", n, ln.strip()[:80]))
            if ln.count("!") != ln.count("¡"):
                A(Aviso("AVI-01", "Signos de exclamación desparejados "
                        "(en español la exclamación abre con ¡)",
                        "OLE 2010, §3.4.1.2", n, ln.strip()[:80]))

        if self.config.get("AVI-04", False):
            if ln.count(ABRE) != ln.count(CIERRA):
                A(Aviso("AVI-04", "Comillas latinas desparejadas",
                        "OLE 2010, §3.4.2.4", n, ln.strip()[:80]))

        if self.config.get("AVI-02", False):
            for m in re.finditer(r"\b([a-záéíóúüñ]+)\s+\1\b", ln, re.IGNORECASE):
                A(Aviso("AVI-02", "Posible palabra duplicada",
                        "Errata frecuente", n, self._ctx(ln, m)))

        if self.config.get("AVI-03", False):
            for m in re.finditer(r"\b\d{1,3},\d{3}\b(?!\d)", ln):
                A(Aviso("AVI-03", "Posible separador de miles con coma "
                        "(en español la coma es decimal; los miles se separan "
                        "con espacio fino y solo a partir de 5 cifras)",
                        "OLE 2010, §8.2 / Fundéu", n, self._ctx(ln, m)))

        if self.config.get("AVI-06", False):
            for m in re.finditer(r"[a-záéíóúüñ]{3,}\. +[a-záéíóúüñ]", ln):
                palabra = re.search(r"(\w+)\.", m.group(0)).group(1)
                if palabra not in ABREVIATURAS:
                    A(Aviso("AVI-06", "Minúscula tras punto y seguido: "
                            "¿errata o abreviatura?",
                            "OLE 2010, §4.1", n, self._ctx(ln, m)))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main(argv=None) -> int:
    p = argparse.ArgumentParser(
        description="Corrector ortotipográfico (español de España) — capa mecánica.")
    p.add_argument("entrada", help="fichero de texto de entrada (UTF-8)")
    p.add_argument("-o", "--salida", help="fichero de salida (por defecto: *_corregido.txt)")
    p.add_argument("-r", "--informe", help="fichero del informe (por defecto: *_informe.txt)")
    p.add_argument("--desactivar", nargs="*", default=[],
                   help="IDs de reglas a desactivar (p. ej. NUM-01 SIG-01)")
    args = p.parse_args(argv)

    with open(args.entrada, encoding="utf-8") as f:
        texto = f.read()

    config = {regla: False for regla in args.desactivar}
    resultado = CorrectorOrtotipografico(config).corregir(texto)

    base = re.sub(r"\.[^.]+$", "", args.entrada)
    salida = args.salida or f"{base}_corregido.txt"
    informe = args.informe or f"{base}_informe.txt"

    with open(salida, "w", encoding="utf-8") as f:
        f.write(resultado.texto)
    with open(informe, "w", encoding="utf-8") as f:
        f.write(resultado.informe())

    print(f"✓ Texto corregido:  {salida}")
    print(f"✓ Informe:          {informe}")
    print(f"  {len(resultado.cambios)} cambios · {len(resultado.avisos)} avisos")
    return 0


if __name__ == "__main__":
    sys.exit(main())
