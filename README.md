# Corrector ortotipográfico — español de España (capa mecánica) · v1.0

Programa de corrección ortotipográfica **determinista y auditable** para
español de España, basado en la *Ortografía de la lengua española* (RAE/ASALE,
2010) y las recomendaciones de Fundéu.

## Filosofía

1. **Conservador.** Solo corrige en automático lo inequívoco. Lo que requiere
   criterio (¿interrogación sin abrir, palabra duplicada, coma de miles?) se
   reporta como **aviso** y nunca se toca.
2. **Trazable.** Cada cambio queda registrado con su regla, referencia
   normativa, línea y contexto antes/después. El informe es presentable a un
   cliente.
3. **Protegido.** URLs y correos electrónicos no se modifican jamás.

## Uso

```bash
python3 ortotipografia.py texto.txt
# genera: texto_corregido.txt  +  texto_informe.txt

# Desactivar reglas concretas para un cliente:
python3 ortotipografia.py texto.txt --desactivar NUM-01 SIG-01
```

Como módulo:

```python
from ortotipografia import CorrectorOrtotipografico
r = CorrectorOrtotipografico().corregir(texto)
r.texto      # texto corregido
r.cambios    # lista de cambios aplicados
r.avisos     # lista de casos para revisión humana
r.informe()  # informe completo en texto
```

## Ficheros Word (.docx)

`corregir_docx.py` aplica el mismo motor directamente sobre Word,
**preservando negritas, cursivas y todo el formato de carácter** (corrige
run a run mediante un algoritmo de diferencias). Procesa cuerpo, tablas
(también anidadas), encabezados y pies. Genera `*_corregido.docx` — el
original nunca se toca — más el informe.

```bash
pip install python-docx          # solo la primera vez

python3 corregir_docx.py documento.docx
python3 corregir_docx.py carpeta/ --lote        # todos los .docx de una carpeta
python3 corregir_docx.py doc.docx --desactivar NUM-01
```

Límites de la versión Word: notas al pie/finales y cuadros de texto no se
procesan (limitación de python-docx). En raras ocasiones, un signo de
puntuación corregido junto a la frontera de una negrita/cursiva puede
heredar ese formato; es el único efecto colateral conocido.

## Revisión editorial en Word y PDF

El modo de revisión de Word genera `*_revisado.docx` con inserciones y
eliminaciones aceptables o rechazables desde **Revisar**. Los comentarios
del cuerpo y las tablas recogen el motivo y las referencias del pasaje.
El informe incluye también las intervenciones en encabezados y pies.
Los párrafos con revisiones previas, campos o enlaces quedan señalados
para revisión manual.

```bash
python -m pip install "python-docx>=1.2" "pdfplumber>=0.11.9" "pypdf>=6.21.4"
python corregir_docx.py documento.docx --revision
python corregir_pdf.py documento.pdf
```

El PDF revisado conserva el texto de la página y añade anotaciones con las
propuestas de corrección. En esta versión se analiza el texto seleccionable
por fragmentos de línea. El informe señala las páginas que requieren OCR.
Las dos salidas de revisión incluyen un informe `*_informe_revision.txt`.

La regla **SUS-05** incorpora el cotejo con Martínez de Sousa, 3.ª ed. (2014),
§ 10.5.5.3, punto 5, p. 328, el DPD de la RAE y la ASALE, «puntos suspensivos»,
§ 1, y la recomendación de FundéuRAE, punto 3.

## Reglas (resumen)

| Grupo | Qué hace |
|---|---|
| ESP-01..07 | Espaciado: múltiples, antes/después de signos, tras punto (con salvaguardas de siglas, iniciales y cifras), espacios atípicos |
| COM-01..04 | Comillas rectas → latinas «»; anidación → “ ”; apóstrofo tipográfico ’ |
| SUS-01..05 | Puntos suspensivos: … único, sin combinarse con «etc.» y espacio antes de la palabra siguiente |
| GUI-01..03 | Rayas: -- → —, guion-inciso → raya, raya pegada al inciso |
| NUM-01..05 | 25 % · 10 km · 25 °C · 1.º/3.ª/n.º (espacio fino U+202F cifra-símbolo) |
| SIG-01..03 | ?? !! ,, duplicados; punto redundante tras ?/! |
| AVI-01..06 | **Solo avisos:** ¿?/¡! desparejados, palabra duplicada, coma de miles, comillas desparejadas, minúscula tras punto |

Cada regla se activa/desactiva por su ID (configuración por cliente).

## Garantía de calidad

`test_revision.py` verifica el modo de corrección habitual, la posibilidad de
aceptar y rechazar revisiones, la conservación del formato, las referencias
y las anotaciones de PDF. Ejecutar tras cualquier modificación:

```bash
python -m pip install reportlab
python -m unittest -v test_revision
```

**Regla de mantenimiento:** ningún cambio en el corrector se da por bueno sin
añadir su caso de prueba y sin que la suite completa pase al 100 %.

## Límites declarados (capa 1)

Este programa **no** hace: ortografía léxica (erratas — capa 2, vía
diccionario Hunspell), ni corrección contextual (*más/mas*, *sí/si*,
concordancias — capa 3, requiere revisión humana o IA con validación).
Esos casos quedan fuera a propósito: prometer fiabilidad ahí sería falso.

## Notas tipográficas

- El espacio cifra-símbolo usa el **espacio fino de no separación** (U+202F),
  que InDesign respeta. Si el destino no lo soporta, sustituir por U+00A0.
- La salida es UTF-8. Para flujo con InDesign, el texto puede importarse
  directamente o integrarse en el etiquetado de estilos.
