"""Arma el borrador del informe de Meta (Word) con el formato de la pauta del curso.

Pauta: Times New Roman 12, interlineado 1,5, márgenes 2,5 cm, 10 páginas de contenido + 5 de anexos; portada con
universidad, título, asignatura, semestre, estudiantes, profesor, ayudante, fecha y rúbrica.

Cifras: Meta_Datos_Graficos.xlsx (hojas Fig_*, Res_*, Precio_Objetivo) y Meta_Conjeturas_y_Supuestos.docx.
Lo pendiente va en amarillo entre [[...]]; **texto** sale en negrita.

Dos formatos con el mismo contenido:
  python3 armar_borrador.py           → formato de la pauta (Times 12, 1,5)          Meta_Informe_Borrador_v1.docx
  python3 armar_borrador.py --cfa     → formato CFA: texto 60% a la izquierda y
                                        gráficos 40% a la derecha, junto a su cita   Meta_Informe_CFA_v2.docx
(antes: python3 ../graficos/figuras_borrador.py)
"""
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

AQUI = Path(__file__).resolve().parent
FIGS = AQUI / "figuras"
CFA = "--cfa" in sys.argv
SALIDA = AQUI / ("Meta_Informe_CFA_v3.docx" if CFA else "Meta_Informe_Pauta_v3.docx")
IZQ, DER = Cm(11.3), Cm(7.29)          # CFA: columna de texto (~60%) y de gráficos (~40%) sobre 18,59 cm útiles
ANCHO_FIG_CFA = Inches(2.75)
AZUL = RGBColor(0x00, 0x64, 0xE0)
FUENTE = "Fuente: Bloomberg (extracción al 20-11-2026); elaboración propia. USD nominales."

doc = Document()
nfig = [0]
ntab = [0]
# Tablas: todas van en Anexos, numeradas en el orden de su primera cita en el texto ({T:clave} en el texto).
ORDEN_TABLAS = ["decisiones", "conjeturas", "pestel", "porter", "comparables", "vrio", "foda", "gobierno",
                "resultados", "flujo", "balance", "horizontal", "dupont", "proyeccion", "predictibilidad", "wacc",
                "dcf_inverso", "sensibilidad", "riesgos"]
TNUM = {k: i + 1 for i, k in enumerate(ORDEN_TABLAS)}
PEND = {}
LIBRO_BBG = AQUI.parent / "modelos" / "META_Bloomberg_RC_VF.xlsx"
ACT = {"izq": None, "der": None, "anexo": False, "usados": set()}


# ------------------------------------------------------------------ bloques CFA (tabla de 2 celdas: texto | gráficos)
def nuevo_bloque():
    if doc.element.body[-2].tag == qn("w:tbl"):      # separa tablas seguidas (si no, Word/LibreOffice las funden)
        sep = doc.add_paragraph(); sep.paragraph_format.space_after = Pt(0); sep.paragraph_format.line_spacing = 1.0
        sep.add_run().font.size = Pt(2)
    t = doc.add_table(rows=1, cols=2)
    sin_bordes(t)
    t.autofit = False
    for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), (IZQ, DER)):
        g.set(qn("w:w"), str(int(w.twips)))
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); t._tbl.tblPr.append(lay)
    izq, der = t.rows[0].cells
    izq.width, der.width = IZQ, DER
    for c, (l, r) in ((izq, (0, 230)), (der, (115, 0))):
        mar = OxmlElement("w:tcMar")
        for lado, v in (("left", l), ("right", r), ("top", 0), ("bottom", 0)):
            e = OxmlElement(f"w:{lado}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); mar.append(e)
        c._tc.get_or_add_tcPr().append(mar)
    ACT["izq"], ACT["der"] = izq, der


def cerrar():
    ACT["izq"] = ACT["der"] = None


def cont():
    """Dónde va el texto: el documento (pauta) o la celda izquierda del bloque actual (CFA)."""
    if not CFA or ACT["anexo"]:
        return doc
    if ACT["izq"] is None:
        nuevo_bloque()
    return ACT["izq"]


def nuevo_par(c, style=None):
    """Párrafo nuevo en el contenedor; en una celda reutiliza su primer párrafo vacío."""
    if c is not doc and id(c._tc) not in ACT["usados"]:
        ACT["usados"].add(id(c._tc))
        p = c.paragraphs[0]
        if style:
            p.style = doc.styles[style]
        return p
    return c.add_paragraph(style=style) if style else c.add_paragraph()


# ------------------------------------------------------------------ formato base
def base():
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21.59), Cm(27.94)          # carta
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(s, m, Cm(1.5 if CFA else 2.5))
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    st.font.size = Pt(10 if CFA else 12)
    pf = st.paragraph_format
    pf.line_spacing = 1.15 if CFA else 1.5
    pf.space_after = Pt(2)
    pf.space_before = Pt(0)
    for n, tam in (("Heading 1", 12.5 if CFA else 14), ("Heading 2", 10.5 if CFA else 12)):
        h = doc.styles[n]
        h.font.name = "Times New Roman"
        h.element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
        h.element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            h.element.rPr.rFonts.attrib.pop(qn(a), None)
        h.font.size = Pt(tam)
        h.font.bold = True
        h.font.color.rgb = AZUL if n == "Heading 1" else RGBColor(0, 0, 0)
        h.paragraph_format.space_before = Pt(10 if n == "Heading 1" else 6)
        h.paragraph_format.space_after = Pt(3)
        h.paragraph_format.line_spacing = 1.15
        h.paragraph_format.keep_with_next = True


def runs(p, texto, tam=None, color=None):
    """Agrega texto con **negrita** y [[pendiente]] (resaltado amarillo); {T:clave} → número de la tabla en Anexos."""
    texto = re.sub(r"\{T:(\w+)\}", lambda m: str(TNUM[m.group(1)]), texto)
    for parte in re.split(r"(\*\*.+?\*\*|\[\[.+?\]\])", texto):
        if not parte:
            continue
        if parte.startswith("**"):
            r = p.add_run(parte[2:-2]); r.bold = True
        elif parte.startswith("[["):
            r = p.add_run("[" + parte[2:-2] + "]"); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        else:
            r = p.add_run(parte)
        if tam:
            r.font.size = Pt(tam)
        if color is not None:
            r.font.color.rgb = color
    return p


def par(texto, just=True, **kw):
    p = runs(nuevo_par(cont()), texto, **kw)
    if just:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p


def vinetas(items):
    for t in items:
        p = runs(nuevo_par(cont(), "List Bullet"), t)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(1)


def captura(texto):
    """Recuadro de la evidencia que exige la pauta (captura de la fuente original)."""
    p = nuevo_par(cont())
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(f"[CAPTURA PENDIENTE: {texto}]")
    r.font.size = Pt(9); r.italic = True; r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    sombra(p, "F2F2F2")


def sombra(p, color):
    pPr = p._p.get_or_add_pPr()
    sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color)
    pPr.append(sh)


def sin_bordes(t):
    tblPr = t._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{lado}"); e.set(qn("w:val"), "nil"); b.append(e)
    tblPr.append(b)


def celda_fondo(c, color):
    tcPr = c._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color)
    tcPr.append(sh)


def leyenda(contenedor, texto, tam=10, negrita=True, antes=0):
    p = nuevo_par(contenedor)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(antes)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = negrita
    runs(p, texto, tam=tam)
    if negrita:
        for r in p.runs:
            r.bold = True
    return p


def figuras(*pares):
    """Una o dos figuras lado a lado: pares = (archivo, título). Numera en orden de aparición.
    En CFA (cuerpo) se apilan en la columna derecha del bloque actual, junto al texto que las cita."""
    if CFA and not ACT["anexo"]:
        cont()
        der = ACT["der"]
        for archivo, titulo in pares:
            nfig[0] += 1
            p = nuevo_par(der); p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0 if len(der.paragraphs) == 1 else 6)
            p.paragraph_format.keep_with_next = True
            runs(p, f"**Figura {nfig[0]}: {titulo}**", tam=8.5, color=AZUL)
            q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0; q.paragraph_format.keep_with_next = True
            q.add_run().add_picture(str(FIGS / f"{archivo}.png"), width=ANCHO_FIG_CFA)
            q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0
            runs(q, FUENTE, tam=7)
        return nfig[0]
    ancho = Inches(3.0) if len(pares) == 2 else Inches(3.4)
    t = doc.add_table(rows=1, cols=len(pares))
    sin_bordes(t)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, (archivo, titulo) in zip(t.rows[0].cells, pares):
        nfig[0] += 1
        c.paragraphs[0].paragraph_format.line_spacing = 1.0
        runs(c.paragraphs[0], f"**Figura {nfig[0]}: {titulo}**", tam=9.5)
        p = c.add_paragraph(); p.paragraph_format.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(FIGS / f"{archivo}.png"), width=ancho)
        q = c.add_paragraph(); q.paragraph_format.line_spacing = 1.0
        runs(q, FUENTE, tam=8)
    fila = t.rows[0]._tr
    trPr = fila.get_or_add_trPr(); cs = OxmlElement("w:cantSplit"); trPr.append(cs)
    return nfig[0]


def tabla(titulo, enc, filas, anchos=None, tam=9, nota=FUENTE, resaltar=()):
    cerrar()
    tam = min(tam, 8) if CFA else tam
    ntab[0] += 1
    leyenda(doc, f"Tabla {ntab[0]}: {titulo}", tam=9.5, antes=4)
    t = doc.add_table(rows=1 + len(filas), cols=len(enc))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, fila in enumerate([enc] + filas):
        for j, v in enumerate(fila):
            c = t.cell(i, j)
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(0)
            runs(p, str(v), tam=tam)
            if j > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if re.match(r"^[−\-+]?[\d.,]+[%x]?$|^USD", str(v)) else WD_ALIGN_PARAGRAPH.LEFT
            if i == 0:
                celda_fondo(c, "0064E0")
                for r in p.runs:
                    r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
            elif i in resaltar:
                celda_fondo(c, "DCEBFF")
                for r in p.runs:
                    r.bold = True
            if anchos:
                c.width = Cm(anchos[j])
    for fila in t.rows[:-1]:                     # la tabla no se parte entre páginas
        for celda in fila.cells:
            for q in celda.paragraphs:
                q.paragraph_format.keep_with_next = True
    if anchos:                                   # anchos fijos (LibreOffice ignora el ancho de celda sin la grilla)
        t.autofit = False
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), anchos):
            g.set(qn("w:w"), str(int(w * 567)))
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); t._tbl.tblPr.append(lay)
    if nota:
        leyenda(doc, nota, tam=8, negrita=False)
    return ntab[0]


def diferir(clave, *a, **k):
    """Guarda una tabla para emitirla en Anexos (en el orden de ORDEN_TABLAS)."""
    PEND[clave] = (a, k)


def h1(t):
    cerrar()
    h = doc.add_heading(t, level=1)
    if CFA:                                      # filete azul bajo el título de sección, a todo el ancho
        pPr = h._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
        for k, v in (("val", "single"), ("sz", "8"), ("space", "1"), ("color", "0082FB")):
            b.set(qn(f"w:{k}"), v)
        bd.append(b); pPr.append(bd)


def h2(t):
    cerrar()                                     # CFA: cada subsección abre su bloque, así sus figuras quedan al lado
    h = nuevo_par(cont(), "Heading 2"); h.add_run(t)
    if CFA and not ACT["anexo"]:
        h.paragraph_format.keep_with_next = False       # en una celda, «mantener con el siguiente» impide partir la fila


def salto():
    cerrar()
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def pie_pagina():
    s = doc.sections[0]
    p = s.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    for tipo, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if tipo:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tipo); r._r.append(e)
        else:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt; r._r.append(e)
    r.font.size = Pt(10)
    s.different_first_page_header_footer = True
    h = s.header.paragraphs[0]
    h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rr = h.add_run("Meta Platforms, Inc. (META US) · Análisis fundamental · " + ("BORRADOR v3 (formato CFA)" if CFA else "BORRADOR v3"))
    rr.font.size = Pt(9); rr.font.color.rgb = RGBColor(0x5F, 0x5F, 0x5F)


# ------------------------------------------------------------------ portada
def portada():
    for t, tam, b in (("Universidad de Concepción", 16, True), ("Facultad de Ciencias Económicas y Administrativas", 12, False),
                      ("Departamento de Administración", 12, False)):
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(t); r.font.size = Pt(tam); r.bold = b
    for _ in range(3):
        doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Meta Platforms, Inc. (META US)"); r.font.size = Pt(22); r.bold = True; r.font.color.rgb = AZUL
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Trabajo de análisis fundamental"); r.font.size = Pt(16)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Recomendación: MANTENER · Precio objetivo 12 meses USD 690 (+10,1%)"); r.font.size = Pt(13); r.bold = True
    doc.add_paragraph()
    datos = [("Asignatura", "Análisis de Inversiones II"), ("Semestre", "II - 2026"),
             ("Estudiantes", "[[Nombre Estudiante 1]] y [[Nombre Estudiante 2]]"), ("Profesor", "Cristian Muñoz U."),
             ("Ayudante", "Claudio San Martín B."), ("Fecha de entrega", "4 de diciembre de 2026")]
    t = doc.add_table(rows=len(datos), cols=2); sin_bordes(t); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (a, b) in enumerate(datos):
        runs(t.cell(i, 0).paragraphs[0], f"**{a}:**"); runs(t.cell(i, 1).paragraphs[0], b)
        t.cell(i, 0).width, t.cell(i, 1).width = Cm(4.5), Cm(8)
    doc.add_paragraph()
    p = leyenda(doc, "Rúbrica de evaluación", tam=11); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rub = [("Resumen de inversión", "15"), ("Descripción del negocio", "10"), ("Industria y posicionamiento competitivo", "10"),
           ("Valuación", "25"), ("Análisis financiero", "25"), ("Riesgos de inversión", "15"), ("Total", "100")]
    t = doc.add_table(rows=len(rub) + 1, cols=3); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(("Criterio de evaluación", "Puntaje máximo", "Puntaje obtenido")):
        c = t.cell(0, j); c.text = ""; runs(c.paragraphs[0], f"**{h}**", tam=10); celda_fondo(c, "DCEBFF")
    for i, (a, b) in enumerate(rub, 1):
        runs(t.cell(i, 0).paragraphs[0], f"**{a}**" if a == "Total" else a, tam=10)
        runs(t.cell(i, 1).paragraphs[0], f"{b} puntos", tam=10)
    for fila in t.rows:
        for c, w in zip(fila.cells, (8, 3.5, 3.5)):
            c.width = Cm(w)
            c.paragraphs[0].paragraph_format.line_spacing = 1.0
    salto()


# ------------------------------------------------------------------ cuerpo
def banner():
    """Banda CFA de la primera página: emisor, recomendación, precio objetivo y precio."""
    t = doc.add_table(rows=1, cols=1); sin_bordes(t)
    c = t.cell(0, 0); celda_fondo(c, "0064E0")
    p = c.paragraphs[0]; p.paragraph_format.line_spacing = 1.0; p.paragraph_format.space_before = Pt(3)
    r = p.add_run("Meta Platforms, Inc. (META US)  ·  Internet: publicidad digital  ·  NASDAQ"); r.bold = True
    r.font.size = Pt(14); r.font.color.rgb = RGBColor(255, 255, 255)
    q = c.add_paragraph(); q.paragraph_format.line_spacing = 1.0; q.paragraph_format.space_after = Pt(3)
    r = q.add_run("Recomendación: MANTENER     Precio objetivo 12 meses: USD 690 (+10,1%)     Precio: USD 626,42 (20-11-2026)")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(255, 255, 255)


def datos_clave():
    """Tabla de datos de mercado en la columna derecha de la primera página (CFA)."""
    der = ACT["der"]
    p = nuevo_par(der); p.paragraph_format.line_spacing = 1.0
    runs(p, "**Datos de mercado**", tam=9, color=AZUL)
    filas = [("Precio (PX_LAST)", "USD 626,42"), ("Precio objetivo 12m", "USD 690"), ("Alza / caída", "+10,1%"),
             ("Recomendación", "MANTENER"), ("Valor DCF hoy / 12m", "USD 473 / 521"), ("Valor por múltiplos", "USD 732"),
             ("Ponderación DCF / múltiplos", "20% / 80%"), ("Cuota publicitaria 2026e", "26,8% (1.º)"),
             ("Objetivo de consenso", "USD 843 (+34,5%)"), ("Compra / mantener / venta", "73 / 6 / 1"),
             ("Rango 52 semanas", "USD 525 – 778"), ("Capitalización", "USD 1,63 billones"),
             ("Acciones (todas las clases)", "2.596 MM"), ("Beta ajustada 5 años", "1,27"), ("WACC / Ke", "10,4% / 10,6%"),
             ("Rating S&P / Moody's", "AA- / Aa3"), ("Próximos resultados", "28-01-2027")]
    t = der.add_table(rows=len(filas), cols=2)
    for i, (a, b) in enumerate(filas):
        for j, v in enumerate((a, b)):
            c = t.cell(i, j); c.width = Cm(4.2 if j == 0 else 2.9)
            q = c.paragraphs[0]; q.paragraph_format.line_spacing = 1.0; q.paragraph_format.space_after = Pt(0)
            runs(q, f"**{v}**" if i == 3 and j == 1 else v, tam=8)
            if j == 1:
                q.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if i % 2 == 0:
                celda_fondo(c, "E6F2FF")
    q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0
    runs(q, FUENTE, tam=7)


def resumen():
    if CFA:
        banner()
    h1("1. Resumen de inversión")
    if CFA:
        cont(); datos_clave()
    par("**Recomendamos MANTENER Meta Platforms (META US) con un precio objetivo a 12 meses de USD 690, 10,1% sobre el "
        "precio de mercado de USD 626,42** (último precio del libro de Bloomberg; tasas e historiales al 20-11-2026 "
        "[[confirmar fecha y hora del precio en la captura]]). El precio objetivo pondera 20% nuestro DCF de flujo libre a la "
        "firma llevado a 12 meses (USD 521) y 80% el P/E forward de los comparables Google y Amazon (19,7x) aplicado a la "
        "utilidad por acción de consenso de 2027 (USD 732). Usamos 20/80 y no 50/50 porque el flujo libre de Meta es "
        "impredecible: cayó en tres de los últimos cinco años y el consenso lo espera negativo entre 2026 y 2028. Con bandas de "
        "±15%, un alza de 10,1% queda en la zona de Mantener (Figura 1).")
    captura("Bloomberg GP o DES de META US con precio, fecha y capitalización bursátil visibles")
    figuras(("F01", "El precio objetivo (USD 690) queda sobre el precio; el DCF solo daría Vender"),
            ("F05", "Los métodos no coinciden: el precio está bajo el consenso y sobre el DCF"))
    par("**Tesis.** Meta es líder del mercado publicitario mundial (26,8% de participación estimada para 2026, a la par de "
        "Google) y su negocio es más rentable que el de sus comparables: margen operacional de 41,4% y ROIC de 24,0%, frente "
        "a 32,0% y 20,3% de Google y 11,2% y 11,3% de Amazon. Aun así transa a 17,0 veces la utilidad esperada, bajo las "
        "19,7 veces de sus comparables, porque el ciclo de inversión en infraestructura de IA consume la caja: el capex LTM "
        "fue USD 104.438 millones y el consenso espera USD 218.930 millones en 2027. **Compartimos** con el mercado la calidad "
        "del negocio; **cuestionamos** el precio objetivo de consenso de USD 843 (+34,5%; 73 recomendaciones de compra, 6 de "
        "mantener y 1 de venta), que a nuestro juicio supone no restar la remuneración en acciones (USD 26.943 millones LTM, "
        "11% de las ventas) y que el capex rendirá sin presionar el margen. A USD 626,42 el precio no ofrece un margen de "
        "seguridad suficiente para comprar: el alza (10,1%) no supera el umbral de 15%.")
    par("Declaramos una tensión: el DCF por sí solo indicaría VENDER (USD 521, −16,8%) y los múltiplos solos COMPRAR "
        "(USD 732, +16,8%). La recomendación depende de la regla de ponderación y del set de comparables, ambas definidas por "
        "el equipo (Figura 2; Anexo, Tabla {T:decisiones}).")
    par("**Qué acercaría la acción al precio objetivo** (cada uno es una conjetura contrastable, no un hecho; "
        "Anexo, Tabla {T:conjeturas}):")
    vinetas(["Resultados del 4T26 (28-01-2027) con guía de capex 2027 bajo el consenso: un recorte de 20% sin perder "
             "crecimiento subiría el precio objetivo a USD 708.",
             "Normalización del gasto G&A, que en el 3T26 superó en USD 11.253 millones su mediana reciente.",
             "Recuperación del múltiplo: el P/E forward de Meta cayó de 19,6x a 16,7x en 12 meses mientras la utilidad "
             "esperada subió 12%; cerrar el descuento frente a sus comparables (19,7x) llevaría la acción cerca de USD 732."])
    par("**Qué nos haría revisar la recomendación:** como 80% del valor viene de los múltiplos, pasaríamos a VENDER si el P/E "
        "forward de los comparables cae bajo 14,4x (hoy 19,7x), y a COMPRAR si sube sobre 20,7x, o si se confirma que los "
        "analistas suman de vuelta la remuneración en acciones (precio objetivo USD 754, +20,3%). Si el flujo libre se "
        "estabilizara y la ponderación volviera a 50/50, el precio objetivo sería USD 627 (0,0%).")


def industria():
    h1("2. Industria y posicionamiento competitivo")
    par("Seguimos un enfoque **top-down**: primero el entorno (PESTEL), luego la estructura de la industria (Porter y "
        "participación de mercado) y al final la posición de Meta frente a sus comparables. Comparamos cuatro empresas: "
        "Meta, Google (Alphabet), Amazon y ByteDance (TikTok y Douyin). ByteDance no cotiza en bolsa y no publica estados "
        "financieros auditados, por lo que solo entra en la participación de mercado.")
    h2("2.1 Entorno (PESTEL)")
    par("El entorno favorece a los grandes actores digitales, pero con más regulación (Anexo, Tabla {T:pestel}). Lo **político "
        "y legal** pesa más: leyes de competencia y de mercados digitales en EE. UU. y Europa, normas de privacidad y protección "
        "de menores, y la situación regulatoria de TikTok en EE. UU. [[verificar el estado de cada proceso en el 10-K 2025, "
        "Item 1A e Item 3, y 10-Q 3T26]]. Lo **económico** liga la inversión publicitaria al ciclo y al dólar (56% de los "
        "ingresos de Meta viene de fuera de EE. UU. y Canadá). Lo **tecnológico** es el principal motor: la IA mejora la "
        "segmentación y la medición de anuncios, pero exige inversiones en centros de datos que también elevan el consumo de "
        "energía (factor **ecológico**).")
    h2("2.2 Tamaño, estructura y crecimiento")
    par("Para 2026 se estiman ingresos publicitarios netos de USD 243,5 mil millones para Meta, USD 239,5 mil millones para "
        "Google y USD 82,1 mil millones para Amazon, con participaciones globales de 26,8%, 26,4% y 9,0%; ByteDance tendría "
        "7,9% (TikTok 4,8% y Douyin 3,1%) (Figura 3) [[citar la fuente oficial de estas cifras con fecha y captura]]. Las cifras "
        "implican un mercado cercano a USD 910 mil millones. Las cuatro empresas concentran 70,1% del mercado y el índice "
        "Herfindahl de ese grupo es de unos 1.560 puntos, una industria moderadamente concentrada y dominada por dos líderes. "
        "Entre los tres comparables que cotizan, la participación de Meta en los ingresos publicitarios subió de 32% en "
        "2019 a 35% en 2025 y la de Amazon de 6% a 12%, mientras la de Google bajó de 62% a 53% (Figura 4; 10-K de cada "
        "empresa). En índice, los ingresos publicitarios del grupo pasaron de 39 en 2019 a 100 en 2025. Si cada una mantuviera su crecimiento anual de 2023-2025 (Meta 21,9%, Google 11,3% y Amazon 21,0%), en "
        "2030 el índice llegaría a 216 y Meta tendría 44% del grupo, Google 42% y Amazon 15%; es una proyección del equipo, "
        "no un dato. Estas cifras son "
        "brutas (Google incluye lo que paga a los sitios de su red), por eso difieren de las participaciones netas de la "
        "Figura 3. "
        "El consenso espera que Meta crezca 27,8% en 2026 y 22,1% en 2027, sobre Amazon (15,6% y 15,8%) (Figura 5) "
        "[[revisar Google: el salto de 7,8% a 31,3% puede ser un efecto de la extracción]].")
    figuras(("F21", "Meta y Google concentran 53% del mercado publicitario global (participación 2026e)"),
            ("F24", "Ingresos publicitarios de los comparables (total 2025 = 100): el grupo se duplica a 2030E y Meta llega a 44%"),
            ("F04", "Meta crecería 27,8% en 2026, sobre Amazon y Google (crecimiento de ventas, %)"))
    h2("2.3 Fuerzas competitivas (Porter)")
    par("La industria es atractiva para quien tiene escala (Anexo, Tabla {T:porter}). La **rivalidad es alta**: los "
        "anunciantes mueven presupuesto entre plataformas según el retorno medido. La **amenaza de entrada es baja a media**: "
        "los efectos de red y los datos propios son barreras altas, aunque TikTok mostró que un formato nuevo puede ganar "
        "audiencia rápido. El **poder de los compradores es bajo**, porque millones de anunciantes compran en subasta; el de "
        "los **proveedores es medio-alto**: los dueños de los sistemas operativos móviles (Apple y Google) controlan la señal "
        "de datos y la distribución, y pocos fabricantes proveen los chips de IA. Los **sustitutos** (televisión conectada, "
        "publicidad en tiendas en línea) son una amenaza media.")
    h2("2.4 Comparables y drivers de rentabilidad")
    par("Meta tiene el mayor margen operacional (41,4%) y el mayor ROIC (24,0%) del grupo, y casi no tiene deuda neta "
        "(0,03 veces el EBITDA), pero es la que más invierte: su capex equivale a 35% de las ventas, frente a 23% en Google y "
        "18% en Amazon (Figura 6; Anexo, Tabla {T:comparables}). Los drivers de rentabilidad difieren: en **Meta**, el precio "
        "por anuncio y las impresiones en sus aplicaciones, con un costo casi fijo por usuario; en **Google**, la publicidad "
        "en el buscador y YouTube, más el crecimiento de Google Cloud; en **Amazon**, la nube (AWS) y la publicidad dentro de su "
        "tienda, que se suman a un comercio minorista de margen bajo; en **ByteDance**, el video corto y el comercio dentro "
        "de la aplicación [[confirmar segmentos en los 10-K 2025 de Alphabet y Amazon]]. **Conclusión:** con crecimiento y "
        "rentabilidad sobre sus comparables, Meta está en condiciones de **mantener o ganar participación**; el riesgo está "
        "en el costo de sostenerla (capex), no en la demanda.")
    figuras(("F22", "Meta lidera en margen y ROIC, pero invierte más y transa con descuento en P/E"),)


def negocio():
    h1("3. Descripción del negocio")
    par("Meta opera las aplicaciones Facebook, Instagram, Messenger, WhatsApp y Threads (segmento **Family of Apps**, FoA), "
        "que conectan a personas y comunidades de forma gratuita, y vende a los anunciantes la posibilidad de llegar a esa "
        "audiencia con anuncios segmentados y medibles. El segundo segmento, **Reality Labs** (RL), desarrolla hardware y "
        "software de realidad virtual y aumentada (visores Quest y lentes inteligentes) [[confirmar descripción en 10-K 2025, "
        "Item 1]]. Al último año fiscal tenía 78.865 empleados.")
    captura("10-K 2025, Item 1 (Business) o Bloomberg DES")
    par("En los últimos doce meses (LTM, 4T25-3T26) Meta ingresó USD 241.606 millones, 27,5% más que el periodo previo. "
        "**La publicidad aporta 97,5%**; otros ingresos de FoA (mensajería de negocios, pagos) pesan 1,6% y crecen 65%, y RL "
        "solo 0,9% (Figura 7). FoA generó USD 98.177 millones de resultado operacional LTM y RL perdió USD 18.797 millones, "
        "19% de lo que gana FoA (Anexo, Figura 16). EE. UU. y Canadá concentran 44% de los ingresos y crecen 32%; Europa aporta "
        "23%, Asia-Pacífico 19% y el resto del mundo 14% (Figura 8). Por cliente no hay concentración relevante: millones de "
        "anunciantes compran espacio [[verificar en 10-K: ningún cliente sobre 10% de los ingresos]].")
    figuras(("F02", "La publicidad genera 97,5% de los ingresos LTM (USD miles de MM)"),
            ("F13", "EE. UU. y Canadá aportan 44% de los ingresos y crecen 32% (USD miles de MM)"))
    captura("Bloomberg FA, ingresos por segmento y por región (o nota de segmentos del 10-Q 3T26)")
    par("**Cómo cobra y qué determina el margen.** Los anuncios se venden en una subasta automática: el anunciante paga por "
        "impresión o por acción (clic, instalación, compra), y el ingreso depende de las impresiones y del precio promedio por "
        "anuncio [[impresiones, precio por anuncio y usuarios diarios: release 3T26]]. RL cobra por unidad vendida. Los "
        "costos principales son el costo de ingresos (centros de datos y depreciación; 20,7% de las ventas en el 3T26), "
        "investigación y desarrollo (31%, incluida RL), ventas y marketing (5%) y gastos generales (que incluyen costos "
        "legales). El margen depende del precio por anuncio, de la depreciación que dejará el capex (ya 4,2 veces la "
        "depreciación) y de las pérdidas de RL.")
    h2("3.1 Recursos y posición estratégica (VRIO y FODA)")
    par("Según el análisis VRIO (Anexo, Tabla {T:vrio}), la ventaja sostenible de Meta descansa en dos recursos: la red de "
        "usuarios de sus aplicaciones y los datos propios con que su IA ordena contenido y anuncios. Ambos son valiosos, raros, "
        "difíciles de imitar y la organización los explota. La capacidad financiera y el talento en IA solo dan paridad, porque "
        "Google, Amazon y Microsoft también los tienen; Reality Labs aún no demuestra valor. El FODA (Anexo, Tabla {T:foda}) "
        "resume la tensión central: **fortalezas** de escala y rentabilidad frente a la **debilidad** de depender 97,5% de la "
        "publicidad, con **oportunidades** en mensajería y en anuncios automatizados con IA y **amenazas** regulatorias y "
        "competitivas.")
    h2("3.2 Gerencia y directorio")
    par("Mark Zuckerberg, fundador, es presidente del directorio desde 2012 y CEO desde 2004. Controla 60,8% del poder de "
        "voto a través de 99,8% de las acciones clase B (10 votos por acción), por lo que Meta es una «controlled company» "
        "según las reglas de Nasdaq (proxy DEF 14A, 16-04-2026; Anexo, Tabla {T:gobierno}). El equipo ejecutivo es estable y con "
        "experiencia: Javier Olivan (COO), Susan Li (CFO) y Andrew Bosworth (CTO) desde 2022, Chris Cox (CPO) desde 2020, y "
        "en 2026 se sumaron Dina Powell McCormick como presidenta y vicepresidenta del directorio y C.J. Mahoney como "
        "director legal. El directorio tiene 12 miembros, 11 independientes, con Robert Kimmitt como director independiente "
        "líder y tres comités (auditoría y privacidad; compensación, nominación y gobierno; riesgo y estrategia).")
    par("**Evaluación.** El control del fundador permite sostener apuestas de largo plazo, como el capex en IA y Reality Labs, "
        "pero limita la capacidad de los accionistas minoritarios de corregirlas: es la base de la conjetura C09. La "
        "remuneración del CEO (USD 25,1 millones en 2025) es casi toda seguridad personal y no está ligada a resultados; la "
        "de los demás ejecutivos (USD 20-25 millones) es mayoritariamente en acciones, lo que alinea incentivos con el precio "
        "pero contribuye a la remuneración en acciones que restamos del flujo. La aprobación del voto consultivo de "
        "remuneraciones fue cercana a 89%. [[Verificar cambios en el directorio y la gerencia después de abril de 2026.]]")
    captura("Proxy DEF 14A 2026 (SEC EDGAR): tabla de propiedad y directorio")


def financiero():
    h1("4. Análisis financiero")
    h2("4.1 Ingresos, márgenes y utilidad")
    par("Los ingresos pasaron de USD 70.697 millones en 2019 a USD 241.606 millones en el LTM, 3,4 veces. El margen "
        "operacional cayó a 24,8% en 2022 (caída de la publicidad y fuerte gasto en RL), se recuperó hasta 42,2% en 2024 y "
        "41,4% en 2025, y bajó a 32,9% en el LTM (Figura 9; estado de resultados en Anexo, Tabla {T:resultados}). La caída se "
        "concentra en los dos últimos trimestres: el margen del 3T26 fue 20,1%, frente a 40,1% un año antes (Figura 10).")
    figuras(("F07", "Los ingresos se multiplican por 3,4 desde 2019; el margen LTM cae a 32,9%"),
            ("F03", "El margen cae a 20,1% en el 3T26: el G&A sube a 23% de las ventas (%)"))
    captura("Bloomberg FA, estado de resultados anual y trimestral")
    par("**Recurrente versus extraordinario.** Separamos dos efectos atípicos: (i) el G&A del 3T26 superó en USD 11.253 "
        "millones su mediana de los cuatro trimestres previos; sin ese exceso el margen del 3T26 habría sido 37,5% [[causa no "
        "identificada: release 3T26]]; (ii) cargos y beneficios tributarios llevaron la tasa efectiva a 87,5% en el 3T25 y "
        "−23,1% en el 1T26. Usamos como tasa normal el promedio de cinco años (19,0%), no la del LTM (4,6%). La parte "
        "estructural del deterioro es el costo de ingresos, que subió de 18,0% a 20,7% de las ventas por la mayor depreciación.")
    h2("4.2 Generación de caja")
    par("El flujo operativo LTM fue USD 133.088 millones, pero el capex se triplicó, de USD 37.256 millones en 2024 a "
        "USD 104.438 millones, y el flujo libre bajó a USD 28.650 millones. El consenso proyecta capex de USD 139.369 millones "
        "en 2026 y USD 218.930 millones en 2027, con flujo libre negativo en ambos años (Figura 11; flujo de caja histórico en "
        "Anexo, Tabla {T:flujo}). Si la remuneración en acciones se trata como costo, el flujo libre LTM queda en USD 1.707 "
        "millones (Figura 12). Meta redujo las recompras de USD 44.648 millones en 2025 a USD 17.040 millones en el LTM.")
    figuras(("F08", "El capex absorbe la caja: flujo libre negativo esperado en 2026 y 2027"),
            ("F16", "Neto de remuneración en acciones, el flujo libre LTM es casi cero (USD miles de MM)"))
    captura("Bloomberg FA, flujo de caja (flujo operativo, capex, SBC y recompras)")
    h2("4.3 Liquidez y endeudamiento: análisis horizontal")
    par("El análisis horizontal (Figura 13; Anexo, Tablas {T:balance} y {T:horizontal}) muestra que Meta financia parte del "
        "capex con deuda. La deuda financiera sin arrendamientos pasó de USD 581 millones en 2021 a USD 59.928 millones en "
        "2025 y a USD 80.922 millones en el 3T26 (+35% en nueve meses), mientras la caja e inversiones de corto plazo subió "
        "de USD 47.998 a 82.449 millones (+72% desde 2021). La deuda total equivale a 1,1 veces el EBITDA (0,3 veces en 2021) "
        "y el gasto en intereses LTM (USD 2.778 millones) más que duplica el de 2025: la cobertura bajó de 104,8 veces en "
        "2023 a 28,6 veces. La **liquidez** sigue holgada: la caja cubre 33 veces la deuda de corto plazo y, sin "
        "arrendamientos, Meta está prácticamente en caja neta (−USD 1.527 millones); su clasificación es AA- (S&P) y Aa3 "
        "(Moody's). [[Faltan activos y pasivos corrientes y el calendario de vencimientos: 10-Q 3T26 y Bloomberg DDIS.]]")
    figuras(("F23", "La deuda crece más rápido que la caja: deuda total / EBITDA de 0,3x a 1,1x"),)
    captura("Bloomberg FA, balance, y DDIS con vencimientos de deuda")
    h2("4.4 Ratios clave y drivers de la rentabilidad")
    par("La descomposición DuPont (Anexo, Tabla {T:dupont}) muestra que el ROE se mantiene cerca de 28% (31,5% en 2021, "
        "27,8% en 2025 y 27,6% en el LTM) por razones distintas a las del pasado: el margen neto se mantiene en torno a 30%, "
        "pero la rotación de activos cae de 0,71 a 0,51 veces porque los activos fijos crecen más rápido que las ventas, y lo "
        "compensa un mayor apalancamiento (activos sobre patrimonio de 1,33 a 1,76 veces). Frente a sus comparables, Meta "
        "conserva el mayor margen y ROIC, pero es la que más capital necesita por dólar vendido (Figura 6).")
    h2("4.5 Proyecciones")
    par("Para 2027-2030 usamos el consenso de ventas, resultado operacional y capex; para 2031-2035, una convergencia propia: "
        "el crecimiento converge al perpetuo, el capex baja a 22% de las ventas y la depreciación sube a 17%. La variación de "
        "capital de trabajo se supone cero y la remuneración en acciones se trata como costo de caja (Anexo, Tabla "
        "{T:proyeccion}). El flujo libre a la firma es negativo en 2027 y 2028 y positivo desde 2029; con el mismo resultado "
        "operacional y capex, nuestro flujo queda unos USD 22.000 a 34.000 millones por año bajo el del consenso (Anexo, "
        "Figura 17).")
    captura("Bloomberg EE, estimaciones de consenso 2027-2030")


def valuacion():
    h1("5. Valuación")
    h2("5.1 Método y ponderación")
    par("Usamos dos métodos: un **DCF de flujo libre a la firma** en dos etapas (2027-2035 y perpetuidad), que captura el "
        "retorno del ciclo de inversión, y **múltiplos comparables** (P/E forward de Google y Amazon; ByteDance no cotiza), "
        "que reflejan cómo el mercado valora hoy negocios similares. La ponderación sigue una regla del equipo: si los flujos "
        "son predecibles, 50% DCF y 50% múltiplos; si son impredecibles, 20% DCF y 80% múltiplos. El flujo libre de Meta es "
        "**impredecible** (Anexo, Tabla {T:predictibilidad}): su variación anual tiene una desviación de 65 puntos "
        "porcentuales (18 en el flujo operativo), cayó en tres de cinco años y el consenso lo espera negativo en 2026, 2027 y "
        "2028. Además, 86% del valor empresa del DCF está en el valor terminal (Anexo, Figura 18). Por eso ponderamos 20/80.")
    h2("5.2 Supuestos")
    par("Usamos la WACC calculada en el modelo del equipo, 10,36%, sin métodos alternativos (Anexo, Tabla {T:wacc}): bono "
        "del Tesoro a 10 años de 4,94%, beta ajustada a cinco años de 1,27, prima de riesgo de mercado de 4,5% [[citar su "
        "fuente con fecha y captura]], costo del patrimonio de 10,64% y costo de la deuda después de impuestos de 4,70% con un "
        "peso de 4,7%. El crecimiento perpetuo es 3,5% nominal y el retorno sobre capital nuevo 15%, igual al histórico. Para "
        "los múltiplos usamos la mediana del P/E forward de Google (18,3x) y Amazon (21,0x), 19,7x, sobre la utilidad por "
        "acción de consenso de 2027 (USD 37,20).")
    captura("Bloomberg USGG10YR, BETA y RV (múltiplos de comparables)")
    h2("5.3 Del valor de la empresa al precio objetivo")
    par("El valor presente de los flujos es USD 1.226.795 millones: −24.352 del 4T26, −100.701 de 2027-2030, +291.573 de "
        "2031-2035 y +1.060.276 del valor terminal. Sumando la caja neta sin arrendamientos (USD 1.527 millones) y dividiendo "
        "por 2.596 millones de acciones, el **valor DCF de hoy es USD 473 por acción**; llevado a 12 meses con el costo del "
        "patrimonio y descontado el dividendo (USD 2,10), queda en USD 521. Por múltiplos: 19,7 × 37,20 = USD 732. "
        "**Precio objetivo: 20% × 521 + 80% × 732 = USD 690.**")
    h2("5.4 Contraste con el mercado")
    par("El precio de mercado queda sobre todo nuestro rango DCF base y bajo el precio objetivo de consenso (USD 843) "
        "(Figura 2). Nuestra **conjetura** es que la mayor parte de la diferencia con el consenso se explica porque no resta la "
        "remuneración en acciones: si la sumamos de vuelta, el DCF sube a USD 762. El DCF inverso indica qué hay que creer "
        "para justificar USD 626,42 solo con flujos, una variable a la vez: un capex 2027-2030 37% bajo el consenso, un margen "
        "7,4 puntos mayor, un WACC de 9,1% o un crecimiento 31% sobre el consenso (Anexo, Tabla {T:dcf_inverso}). En "
        "múltiplos, Meta transa a 17,0x frente a 19,7x de sus comparables, y a 11,1x EV/EBITDA frente a 12,1x de Google y "
        "9,8x de Amazon (Figura 6).")
    captura("Bloomberg ANR (precio objetivo de consenso y recomendaciones)")
    h2("5.5 Sensibilidad")
    figuras(("F06", "Valor DCF de hoy según WACC y crecimiento perpetuo (USD/acción)"),
            ("F11", "La prima de riesgo mueve el DCF más que cualquier supuesto operativo (USD/acción)"))
    par("Un punto menos de WACC lleva el DCF a USD 589 y un punto más a USD 388 (Figura 14); la variable que más mueve el DCF "
        "es la prima de riesgo, seguida de la beta y del crecimiento del consenso (Figura 15). Como el DCF pesa 20%, su efecto "
        "sobre el precio objetivo es acotado (Anexo, Tabla {T:sensibilidad}): con prima de 3,5% el objetivo sube a USD 720 "
        "(+15,0%, en el límite de Comprar) y con 5,5% baja a USD 669; el escenario bajista lo deja en USD 643 y el alcista en "
        "USD 738 (Comprar). El supuesto decisivo es el múltiplo: con los cinco pares originales (incluye Microsoft, Snap y "
        "Pinterest) el objetivo es USD 650, y si se agrega Microsoft a Google y Amazon, USD 730 (Comprar).")


def riesgos():
    h1("6. Riesgos de inversión")
    par("Cuantificamos cada riesgo como un cambio en el DCF de hoy y en el precio objetivo, de a uno y sin sumarlos (Anexo, "
        "Tabla {T:riesgos}; matriz de probabilidad e impacto en Anexo, Figura 19). Las probabilidades son juicio del equipo "
        "[[por validar]].")
    captura("10-K 2025, Item 1A (factores de riesgo) e Item 3 (procesos legales)")
    par("**El riesgo principal es de valoración relativa (R0):** con 80% del precio objetivo en múltiplos, una caída de 20% del "
        "P/E de los comparables (de 19,7x a 15,7x, por ejemplo por una corrección del sector tecnológico) bajaría el objetivo "
        "a USD 573 (−8,6%). Le sigue que el capex de 2027-2030 rinda solo su costo de capital (R1): el resultado operacional "
        "debe llegar a USD 183.160 millones en 2030 para sostener el retorno incremental de 14,5% del consenso, solo 4 "
        "puntos sobre el WACC; si no, el DCF cae USD 167 y el objetivo a USD 653. Un margen estructural 5 puntos bajo el "
        "consenso (R2) restaría USD 104 al DCF. **Riesgos en contra de nuestra tesis** (al alza): que se confirme la lectura "
        "del consenso sobre la remuneración en acciones (objetivo USD 754, Comprar), que el capex se recorte 20% sin perder "
        "crecimiento (USD 708) o que la pérdida de Reality Labs se reduzca a la mitad (USD 697).")


# ------------------------------------------------------------------ anexos
def anexos():
    cerrar()
    ACT["anexo"] = True
    h1("Anexos")
    doc.paragraphs[-1].paragraph_format.page_break_before = True   # sin párrafo de salto: evita una página en blanco
    tablas_eeff()
    tablas_equipo()
    h2("A. Tablas")
    falta = [k for k in ORDEN_TABLAS if k not in PEND]
    assert not falta, f"tablas sin definir: {falta}"
    for clave in ORDEN_TABLAS:
        a, k = PEND[clave]
        tabla(*a, **k)
    h2("B. Figuras")
    figuras(("F19", "Reality Labs consume 19% del resultado operacional de FoA (USD miles de MM)"),
            ("F18", "Nuestro flujo libre está bajo el del consenso (USD miles de MM)"))
    figuras(("R09", "86% del valor empresa del DCF está en el valor terminal (USD miles de MM)"),
            ("F12", "Los riesgos de retorno del capex y de margen combinan mayor impacto y probabilidad"))


def tablas_equipo():
    """Tablas cualitativas y de valoración (juicio del equipo y modelo), en el orden de ORDEN_TABLAS."""
    sys.path.insert(0, str(AQUI.parent / "graficos"))
    import valor_meta
    V = valor_meta.precio_objetivo()
    P = valor_meta.pares()
    pr = V["pred"]

    def n(v, d=0):
        s_ = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return ("−" if v < 0 else "") + s_

    diferir("decisiones", "Decisiones del equipo: definidas y pendientes",
            ["ID", "Decisión", "Criterio adoptado", "Estado"],
            [["D04", "Ponderación DCF / múltiplos", "Flujos impredecibles → 20% DCF y 80% múltiplos (predecibles: 50/50)", "Definida"],
             ["D09", "Comparables", "Google y Amazon (ByteDance no cotiza); 5 pares como sensibilidad", "Definida"],
             ["D02", "Tasa de descuento", "WACC del modelo (10,36%), sin métodos alternativos", "Definida; citar fuente de la prima"],
             ["D01", "Remuneración en acciones", "Costo de caja (sumada: DCF USD 762)", "Por aprobar"],
             ["D03", "Capex 2027-2030", "Consenso; revisar con la guía del 4T26", "Por aprobar"],
             ["D07", "3T26 e impuestos atípicos", "Mostrar reportado y ajustado", "Por aprobar"],
             ["D10", "Crecimiento perpetuo / RONIC", "3,5% y 15%", "Por aprobar"],
             ["D05 / D06", "Arrendamientos / acciones", "Excluir arrendamientos operativos; 2.596 MM de acciones", "Por aprobar"]],
            anchos=(1.8, 4.2, 8.0, 3.6), tam=8.5, nota=None)
    diferir("conjeturas", "Conjeturas contrastables (no son hechos; efectos de a una, no aditivos; DCF base con SBC como costo)",
            ["ID", "Conjetura", "Postura", "Efecto DCF", "Qué la refutaría"],
            [["C01", "El consenso no resta la remuneración en acciones", "En contra", "+288", "DCF con SBC a >15% del objetivo de consenso"],
             ["C03", "El capex 2027-30 rendirá claramente sobre el WACC", "En contra", "+31 / −167", "Res. operacional 2027E < USD 90.000 MM"],
             ["C02", "El precio supone menos capex o más margen, no más crecimiento", "Neutral", "+153", "DCF a <5% del precio"],
             ["C06", "Margen de largo plazo 5 pp bajo consenso", "A favor", "−104", "Margen ≥40% dos trimestres seguidos"],
             ["C04", "La baja es del múltiplo y puede revertir", "En contra", "+97*", "BPA 2027 cae >5% tras el 4T26"],
             ["C12", "El capex puede recortarse 20% (bloqueada)", "En contra", "+83", "Guía 2027 ≥ consenso"],
             ["C11", "El crecimiento superará al consenso en 15%", "En contra", "+71", "Un trimestre bajo consenso"],
             ["C08", "Más deuda y menos recompras elevan la beta", "A favor", "−65", "Flujo libre 2027E positivo"],
             ["C09", "La doble clase justifica +0,5 pp de costo de capital", "A favor", "−46", "Sin descuento vs comparables"],
             ["C05", "El G&A extra del 3T26 es recurrente", "A favor", "−39", "G&A 4T26 < USD 5.400 MM × 1,5"],
             ["C07", "Reducir a la mitad la pérdida de RL agrega valor", "En contra", "+33", "Pérdida trimestral ≥ USD 4.000 MM"],
             ["C10", "Contingencias legales ≥ USD 30.000 MM (bloqueada)", "A favor", "−12", "Provisiones + exposición < USD 10.000 MM"]],
            anchos=(1.1, 6.3, 1.7, 1.8, 5.1), tam=8,
            nota="Postura respecto de la tesis «a USD 626,42 el precio no ofrece margen de seguridad suficiente». *C04 se mide contra "
                 "el precio, no contra el DCF.")
    diferir("pestel", "PESTEL: el entorno favorece a los líderes digitales, con más regulación",
            ["Factor", "Qué ocurre", "Efecto en Meta"],
            [["Político", "Presión regulatoria sobre grandes plataformas en EE. UU. y la UE; situación de TikTok en EE. UU.", "Mixto: límites a adquisiciones; posible ganancia de audiencia"],
             ["Económico", "La inversión publicitaria sigue el ciclo; 56% de los ingresos fuera de EE. UU. y Canadá", "Ingresos sensibles al PIB y al dólar"],
             ["Social", "Más tiempo en video corto y mensajería; preocupación por menores y salud mental", "Uso alto; riesgo reputacional y legal"],
             ["Tecnológico", "IA generativa para segmentar y crear anuncios; cambios de privacidad en sistemas operativos", "Mejora el precio por anuncio; exige capex"],
             ["Ecológico", "Consumo de energía y agua de los centros de datos", "Costos y exigencias de reporte"],
             ["Legal", "Leyes de privacidad (GDPR), mercados digitales (DMA, DSA) y juicios de competencia y protección de menores", "Multas y límites al uso de datos [[10-K Item 3]]"]],
            anchos=(2.3, 9.0, 6.3), tam=8.5,
            nota="Fuente: 10-K 2025 de Meta (Item 1A, factores de riesgo) [[captura]]; elaboración propia.")
    diferir("porter", "Cinco fuerzas de Porter: industria atractiva para quien tiene escala",
            ["Fuerza", "Intensidad", "Por qué"],
            [["Rivalidad entre competidores", "Alta", "Google, Amazon y ByteDance compiten por el mismo presupuesto; el anunciante mide retorno y cambia rápido"],
             ["Amenaza de nuevos entrantes", "Baja-media", "Efectos de red, datos propios y capex de IA son barreras; TikTok mostró que un formato nuevo puede entrar"],
             ["Poder de los compradores", "Baja", "Millones de anunciantes fragmentados que compran en subasta"],
             ["Poder de los proveedores", "Media-alta", "Apple y Google controlan sistemas operativos y tiendas; pocos proveedores de chips de IA"],
             ["Amenaza de sustitutos", "Media", "Televisión conectada, publicidad en tiendas en línea (retail media) y buscadores"]],
            anchos=(4.6, 2.2, 10.8), tam=8.5,
            nota="Cuota de las cuatro mayores: 70,1% (Meta 26,8%, Google 26,4%, Amazon 9,0%, ByteDance 7,9%; 2026e) "
                 "[[fuente de las cuotas]]. Elaboración propia.")
    m, g, a = P["META US Equity"], P["GOOGL US Equity"], P["AMZN US Equity"]
    fila = lambda nombre, f, d=1: [nombre] + [n(f(x), d) for x in (m, g, a)] + ["n.d."]
    diferir("comparables", "Comparables: ratios clave y drivers de rentabilidad",
            ["", "Meta", "Google", "Amazon", "ByteDance"],
            [["Ingresos publicitarios 2026e (USD mil MM)", "243,5", "239,5", "82,1", "n.d."],
             ["Participación global 2026e", "26,8%", "26,4%", "9,0%", "7,9%"],
             fila("Ventas último FY (USD mil MM)", lambda x: x["Ventas último FY (USD MM)"] / 1000),
             fila("Crecimiento de ventas 2026E (%)", lambda x: x["Crec. ventas 1FY (%)"] * 100),
             fila("Margen operacional (%)", lambda x: x["Margen operacional (%)"]),
             fila("ROIC (%)", lambda x: x["ROIC (%)"]),
             fila("Capex / ventas (%)", lambda x: x["Capex / ventas (%)"] * 100),
             fila("Deuda neta / EBITDA (x)", lambda x: x["Deuda neta / EBITDA (x)"], 2),
             fila("FCF yield LTM (%)", lambda x: x["FCF yield LTM (%)"]),
             fila("P/E forward (x)", lambda x: x["P/E fwd (x)"]),
             fila("EV/EBITDA forward (x)", lambda x: x["EV/EBITDA fwd (x)"]),
             ["Driver principal de rentabilidad", "Precio por anuncio × impresiones en sus apps", "Buscador, YouTube y nube",
              "Nube (AWS) y anuncios en su tienda", "Video corto y comercio en la app"]],
            anchos=(5.0, 3.3, 3.1, 3.1, 3.1), tam=8,
            nota="Bloomberg, hoja Pares (día de extracción); ingresos publicitarios y cuotas: datos del equipo [[citar fuente]]. "
                 "ByteDance no cotiza. Drivers: 10-K 2025 de cada empresa [[captura]].")
    diferir("vrio", "VRIO: la red de usuarios y los datos propios son la ventaja sostenible",
            ["Recurso o capacidad", "Valioso", "Raro", "Difícil de imitar", "Organizado", "Resultado"],
            [["Red de usuarios de Facebook, Instagram y WhatsApp", "Sí", "Sí", "Sí", "Sí", "Ventaja sostenible"],
             ["Datos propios e IA para ordenar contenido y anuncios", "Sí", "Sí", "Sí", "Sí", "Ventaja sostenible"],
             ["Capacidad financiera para invertir en IA", "Sí", "No", "—", "—", "Paridad"],
             ["Talento e investigación en IA (modelos Llama)", "Sí", "No", "—", "—", "Paridad"],
             ["Reality Labs (hardware de RV y RA)", "Incierto", "Sí", "No probado", "Sí", "Por demostrar"],
             ["Control del fundador (horizonte largo)", "Sí", "Sí", "Sí", "Sí", "Ventaja con riesgo de gobierno"]],
            anchos=(6.4, 1.6, 1.4, 2.4, 2.1, 3.7), tam=8.5, nota="Elaboración propia con datos de este informe.")
    diferir("foda", "FODA de Meta",
            ["Fortalezas", "Debilidades"],
            [["Líder con 26,8% del mercado; margen operacional 41,4% y ROIC 24,0% (2025); rating AA-",
              "97,5% de los ingresos viene de publicidad; Reality Labs pierde USD 18.797 MM LTM"],
             ["Flujo operativo LTM de USD 133.088 MM; caja neta sin arrendamientos",
              "Capex de 35% de las ventas; remuneración en acciones de 11% de las ventas"],
             ["**Oportunidades**", "**Amenazas**"],
             ["Anuncios automatizados con IA; monetización de WhatsApp y Threads (otros ingresos +65%)",
              "Regulación de privacidad, competencia y menores en EE. UU. y la UE"],
             ["Lentes inteligentes y nuevos formatos de IA", "Competencia de Google y ByteDance; dependencia de Apple y Google en móviles"]],
            anchos=(8.8, 8.8), tam=8.5, resaltar=(3,), nota="Elaboración propia con datos de Bloomberg y del 10-K 2025.")
    diferir("gobierno", "Gerencia y directorio de Meta (proxy DEF 14A, 16-04-2026)",
            ["Nombre", "Cargo", "Desde / nota"],
            [["Mark Zuckerberg", "Fundador, presidente del directorio y CEO", "CEO 2004; presidente 2012; 60,8% del voto"],
             ["Dina Powell McCormick", "Presidenta y vicepresidenta del directorio", "2026"],
             ["Javier Olivan", "Director de operaciones (COO)", "2022"],
             ["Susan Li", "Directora de finanzas (CFO)", "2022"],
             ["Andrew Bosworth", "Director de tecnología (CTO)", "2022"],
             ["Chris Cox", "Director de producto (CPO)", "2014-2019 y desde 2020"],
             ["C.J. Mahoney", "Director legal (CLO)", "2026"],
             ["Robert M. Kimmitt", "Director independiente líder", "Directorio desde 2020"],
             ["Directorio (12)", "11 independientes: Alford, Andreessen, Arnold, Collison, Elkann, Houston, Killefer, Kimmitt, Songhurst, White, Xu",
              "Comités: Auditoría y Privacidad (Killefer); Compensación, Nominación y Gobierno (Alford); Riesgo y Estrategia (Songhurst)"],
             ["Remuneración 2025", "CEO USD 25,1 MM (casi todo seguridad); CFO 20,1; COO 24,5; CTO 22,0; CPO 21,7",
              "Razón CEO / empleado mediano 65:1; voto consultivo ≈89% a favor"]],
            anchos=(3.6, 7.0, 7.0), tam=8,
            nota="Fuentes: proxy DEF 14A 2026 (SEC EDGAR, 16-04-2026) y investor.atmeta.com/leadership-and-governance. "
                 "Zuckerberg tiene 99,8% de la clase B y prendó 12 MM de acciones clase B (≈2,1% del voto). [[Verificar cambios "
                 "posteriores a abril de 2026; captura]].")
    var = lambda v: f"{v * 100:+.0f}%".replace("-", "−")
    diferir("predictibilidad", "Predictibilidad del flujo libre: impredecible → ponderación 20% DCF y 80% múltiplos",
            ["USD millones", "2021", "2022", "2023", "2024", "2025", "LTM"],
            [["Flujo operativo"] + [n(x) for x in pr["cfo"]],
             ["  Variación anual", "—"] + [var(x) for x in pr["var_cfo"]],
             ["Flujo libre (CFO + capex)"] + [n(x) for x in pr["fcf"]],
             ["  Variación anual", "—"] + [var(x) for x in pr["var_fcf"]],
             ["Desviación de la variación: CFO / flujo libre", f"{pr['de_cfo'] * 100:.0f} pp", f"{pr['de_fcf'] * 100:.0f} pp", "", "", "", ""],
             ["Años con caída: CFO / flujo libre", f"{pr['caidas_cfo']} de 5", f"{pr['caidas_fcf']} de 5", "", "", "", ""],
             ["Flujo libre consenso 2026E-2029E"] + [n(x) for x in pr["cons"]] + ["", ""],
             ["Resultado", "IMPREDECIBLE" if not pr["predecible"] else "PREDECIBLE", "", "", "", "", ""]],
            anchos=[5.6] + [2.0] * 6, tam=8, resaltar=(8,),
            nota="Criterio del equipo: predecible si la desviación de la variación anual del flujo libre es menor a 25 pp, cae a lo "
                 "más 1 año de 5 y no hay flujo negativo proyectado. Fuente: Bloomberg (EEFF_Anual, EEFF_Trim y Consenso).")
    diferir("proyeccion", "Proyección base: el flujo libre recién es positivo desde 2029 (USD miles de millones)",
            ["", "2027E", "2028E", "2029E", "2030E", "2031E", "2032E", "2033E", "2034E", "2035E"],
            [["Ventas", "313,6", "375,3", "443,9", "505,8", "565,9", "621,2", "668,9", "706,3", "731,1"],
             ["Crecimiento", "—", "19,7%", "18,3%", "14,0%", "11,9%", "9,8%", "7,7%", "5,6%", "3,5%"],
             ["Margen operacional", "33,2%", "33,6%", "35,5%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%"],
             ["Capex", "218,9", "239,3", "230,4", "235,1", "235,3", "227,9", "212,7", "190,0", "160,8"],
             ["Flujo libre a la firma", "−80,8", "−58,0", "1,4", "34,0", "57,9", "85,5", "115,6", "146,9", "177,8"]],
            tam=8.5, anchos=[3.4] + [1.4] * 9,
            nota="2027-2030: consenso de Bloomberg (media); 2031-2035: convergencia del equipo. Flujo con la remuneración en "
                 "acciones como costo. " + FUENTE)
    diferir("wacc", "WACC del modelo: 10,36%",
            ["Componente", "Valor", "Fuente o criterio"],
            [["Tasa libre de riesgo (UST 10 años)", "4,94%", "Bloomberg, 20-11-2026"],
             ["Beta ajustada 5 años semanal vs S&P 500", "1,27", "Bloomberg (WACC!B10)"],
             ["Prima de riesgo de mercado", "4,50%", "Modelo del equipo [[citar fuente con fecha]]"],
             ["Costo del patrimonio (Ke)", "10,64%", "CAPM"],
             ["Costo de la deuda después de impuestos", "4,70%", "5,80% (Bloomberg WACC) × (1 − 19,0%)"],
             ["Peso de la deuda", "4,74%", "Deuda sin arrendamientos / (deuda + capitalización)"],
             ["WACC", "10,36%", "Calculada en el modelo; sin métodos alternativos"],
             ["Crecimiento perpetuo nominal / RONIC", "3,5% / 15%", "Juicio del equipo; ROIC incremental histórico 15%"]],
            anchos=(6.5, 2.2, 8.9), resaltar=(7,))
    diferir("dcf_inverso", "DCF inverso: qué hay que creer para justificar USD 626,42 (una variable a la vez)",
            ["Variable", "Base", "Implícito en el precio"],
            [["WACC", "10,36%", "9,10%"], ["Margen operacional 2030", "36,2%", "43,6%"],
             ["Capex 2027-2030 vs consenso", "1,00x", "0,63x"], ["Crecimiento vs consenso", "1,00x", "1,31x"],
             ["Crecimiento perpetuo", "3,5%", "Sin solución entre 0% y 6%"], ["RONIC", "15%", "Sin solución entre 4% y 200%"]],
            anchos=(6.5, 3, 6.5))
    diferir("sensibilidad", "Sensibilidad del precio objetivo (20% DCF y 80% múltiplos): el múltiplo decide",
            ["Cambio (uno a la vez)", "Precio objetivo", "vs precio", "Recomendación"],
            [["Base (Google y Amazon; 20/80)", "USD 690", "+10,1%", "Mantener"],
             ["Prima de riesgo 3,5%", "USD 720", "+15,0%", "Comprar (límite)"],
             ["Prima de riesgo 5,5%", "USD 669", "+6,7%", "Mantener"],
             ["Escenario bajista del DCF", "USD 643", "+2,7%", "Mantener"],
             ["Escenario alcista del DCF", "USD 738", "+17,8%", "Comprar"],
             ["Cinco pares (con MSFT, SNAP, PINS)", "USD 650", "+3,8%", "Mantener"],
             ["Google, Amazon y Microsoft", "USD 730", "+16,5%", "Comprar"],
             ["P/E de comparables −20% (15,7x)", "USD 573", "−8,6%", "Mantener"],
             ["Ponderación 50/50 (flujos predecibles)", "USD 627", "0,0%", "Mantener"],
             ["Solo DCF (100%)", "USD 521", "−16,8%", "Vender"],
             ["Solo múltiplos (100%)", "USD 732", "+16,8%", "Comprar"]],
            anchos=(7, 3, 2.5, 3.5), resaltar=(1,),
            nota="Bandas: Comprar sobre +15%, Vender bajo −15%. Escenario bajista: crecimiento ×0,85, margen −4 pp, capex ×1,10, "
                 "RONIC 12%, g 3,0%; alcista: ×1,10, +3 pp, ×0,85, 20%, 3,5%. " + FUENTE)
    diferir("riesgos", "Riesgos priorizados: transmisión, impacto y mitigación",
            ["Riesgo", "Cómo se transmite", "Prob.", "Efecto DCF / P. obj.", "Mitigación y exposición remanente"],
            [["R0 Compresión del múltiplo de comparables (−20%)", "80% del objetivo depende del P/E de Google y Amazon", "Media", "— / USD 573",
              "Ninguna propia: depende del mercado. Persiste completa"],
             ["R1 El capex no rinde sobre el WACC", "Mayor depreciación sin ingresos: margen −5,8 pp", "Media", "−167 / USD 653",
              "Capex parcialmente discrecional [[guía 2027]]. Persiste: contratos de largo plazo"],
             ["R2 Margen estructural 5 pp bajo consenso", "Costo de ingresos y D&A crecientes", "Media", "−104 / USD 667",
              "Eficiencia en IA y precio por anuncio. Persiste: depreciación comprometida"],
             ["R4 Más deuda y menos recompras (beta 1,44)", "Flujo negativo 2026-28: mayor riesgo percibido", "Media", "−65 / USD 676",
              "Rating AA-, caja neta sin arrendamientos"],
             ["R5 Gobierno: control del fundador", "60,8% del voto; prima de 0,5 pp", "Baja", "−46 / USD 680",
              "Directorio con 11 independientes. Persiste: control"],
             ["R3 G&A del 3T26 recurrente", "Costos legales o generales cada año", "Media", "−39 / USD 681", "[[causa en el release 3T26]]"],
             ["R6 Contingencias legales y regulatorias", "Multas, límites al uso de datos", "Media", "−12 / USD 687",
              "[[provisiones en 10-K; USD 30.000 MM ilustrativo]]"]],
            anchos=(3.8, 3.9, 1.3, 2.6, 6.0), tam=8.5)


def tablas_eeff():
    """Estados financieros resumidos leídos del libro original de Bloomberg (EEFF_Anual y EEFF_Trim)."""
    import openpyxl
    wb = openpyxl.load_workbook(LIBRO_BBG, data_only=True)

    def hoja(nombre, cols):
        filas = list(wb[nombre].iter_rows(values_only=True))
        i0 = next(i for i, r in enumerate(filas) if r[0] == "Concepto")
        enc = filas[i0]
        idx = [enc.index(c) for c in cols]
        return {r[0]: [r[i] for i in idx] for r in filas[i0 + 1:] if r[0]}

    anios = ["FY 2021", "FY 2022", "FY 2023", "FY 2024", "FY 2025"]
    A = hoja("EEFF_Anual", anios)
    T = hoja("EEFF_Trim", ["Q3 2026", "LTM"])

    def n(v, d=0):
        s_ = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return ("−" if v < 0 else "") + s_

    def pc(v):
        return n(v * 100, 1) + "%"

    def fila(nombre, clave, ltm="LTM", f=n, signo=1):
        vals = A[clave] + [T[clave][1 if ltm == "LTM" else 0]]
        return [nombre] + [f(signo * v) for v in vals]

    enc = ["USD millones"] + [a.replace("FY ", "") for a in anios] + ["LTM 3T26"]
    ing = A["Ingresos"] + [T["Ingresos"][1]]
    ro = A["Resultado operacional"] + [T["Resultado operacional"][1]]
    ua = A["Utilidad antes de impuestos"] + [T["Utilidad antes de impuestos"][1]]
    imp = A["Impuesto a la renta"] + [T["Impuesto a la renta"][1]]
    diferir("resultados", "Estado de resultados resumido: los ingresos crecen, pero el margen LTM cae a 32,9%",
            enc, [fila("Ingresos", "Ingresos"),
                  ["Crecimiento", "—"] + [pc(ing[i] / ing[i - 1] - 1) for i in range(1, 5)] + ["—"],
                  fila("Costo de ingresos", "Costo de ingresos"),
                  fila("Investigación y desarrollo", "Gastos de investigación y desarrollo"),
                  fila("Ventas y marketing", "Gastos de ventas y marketing"),
                  fila("Generales y administración", "Gastos generales y de administración (cálculo = SG&A − ventas y marketing)"),
                  fila("Resultado operacional", "Resultado operacional"),
                  ["Margen operacional"] + [pc(r / i) for r, i in zip(ro, ing)],
                  fila("Depreciación y amortización", "Depreciación y amortización"),
                  fila("EBITDA (Bloomberg)", "EBITDA (Bloomberg)"),
                  fila("Gasto por intereses", "Gasto por intereses"),
                  fila("Utilidad antes de impuestos", "Utilidad antes de impuestos"),
                  ["Tasa efectiva de impuestos"] + [pc(t / u) for t, u in zip(imp, ua)],
                  fila("Utilidad neta", "Utilidad neta"),
                  fila("Utilidad por acción diluida (USD)", "EPS diluido", f=lambda v: n(v, 2))],
            anchos=[5.2] + [1.9] * 6, resaltar=(7,),
            nota="G&A = SG&A − ventas y marketing (Bloomberg no tiene campo propio). EBITDA de Bloomberg con la remuneración "
                 "en acciones como gasto. LTM = 4T25-3T26. Fuente: Bloomberg, EEFF_Anual y EEFF_Trim; elaboración propia.")
    diferir("flujo", "Flujo de caja resumido: el capex triplica en dos años y el flujo libre neto de SBC queda casi en cero",
            enc, [fila("Flujo operativo", "Flujo operativo"),
                  fila("Capex", "Capex"),
                  fila("Flujo libre (CFO + capex)", "Flujo libre (Bloomberg)"),
                  fila("Remuneración en acciones (SBC)", "Remuneración basada en acciones (SBC)"),
                  ["Flujo libre neto de SBC"] + [n(f - c) for f, c in zip(A["Flujo libre (Bloomberg)"] + [T["Flujo libre (Bloomberg)"][1]],
                                                                       A["Remuneración basada en acciones (SBC)"] + [T["Remuneración basada en acciones (SBC)"][1]])],
                  fila("Recompras de acciones", "Recompras de acciones"),
                  fila("Dividendos pagados", "Dividendos pagados"),
                  fila("Impuestos pagados en efectivo", "Impuestos pagados en efectivo")],
            anchos=[5.2] + [1.9] * 6, resaltar=(3,),
            nota="Negativo = salida de caja. LTM = 4T25-3T26. Fuente: Bloomberg, EEFF_Anual y EEFF_Trim; elaboración propia.")
    encb = ["USD millones (saldos)"] + [a.replace("FY ", "") for a in anios] + ["3T26"]
    filb = lambda nombre, clave: fila(nombre, clave, ltm="3T26")
    op = lambda i: (A["Arrendamiento operativo — corto plazo"] + [T["Arrendamiento operativo — corto plazo"][0]])[i] + \
        (A["Arrendamiento operativo — largo plazo"] + [T["Arrendamiento operativo — largo plazo"][0]])[i]
    deuda = A["Deuda total (Bloomberg)"] + [T["Deuda total (Bloomberg)"][0]]
    caja = [a + b for a, b in zip(A["Caja y equivalentes"] + [T["Caja y equivalentes"][0]],
                                 A["Inversiones de corto plazo"] + [T["Inversiones de corto plazo"][0]])]
    diferir("balance", "Balance resumido: los activos fijos se triplican desde 2022 y la deuda financia parte del capex",
            encb, [filb("Caja y equivalentes", "Caja y equivalentes"),
                   filb("Inversiones de corto plazo", "Inversiones de corto plazo"),
                   filb("Propiedades y equipos (neto)", "Propiedades y equipos (neto)"),
                   filb("Total activos", "Total activos"),
                   filb("Deuda total (incluye arrendamientos)", "Deuda total (Bloomberg)"),
                   ["  de la cual: arrendamientos operativos"] + [n(op(i)) for i in range(6)],
                   ["Deuda neta sin arrend. operativos"] + [n(deuda[i] - op(i) - caja[i]) for i in range(6)],
                   filb("Total pasivos", "Total pasivos"),
                   filb("Patrimonio", "Patrimonio")],
            anchos=[5.2] + [1.9] * 6, resaltar=(7,),
            nota="Negativo = caja neta. [[Faltan activos y pasivos corrientes: el libro no los trae.]] Fuente: Bloomberg, "
                 "EEFF_Anual y EEFF_Trim; elaboración propia.")
    diferir("dcf_inverso", "DCF inverso: qué hay que creer para justificar USD 626,42 (una variable a la vez)",
          ["Variable", "Base", "Implícito en el precio"],
          [["WACC", "10,36%", "9,10%"], ["Margen operacional 2030", "36,2%", "43,6%"],
           ["Capex 2027-2030 vs consenso", "1,00x", "0,63x"], ["Crecimiento vs consenso", "1,00x", "1,31x"],
           ["Crecimiento perpetuo", "3,5%", "Sin solución entre 0% y 6%"], ["RONIC", "15%", "Sin solución entre 4% y 200%"]],
          anchos=(6.5, 3, 6.5))
    diferir("conjeturas", "Conjeturas contrastables (no son hechos; efectos de a una, no aditivos; DCF base con SBC como costo)",
          ["ID", "Conjetura", "Postura", "Efecto DCF", "Qué la refutaría"],
          [["C01", "El consenso no resta la remuneración en acciones", "En contra", "+288", "DCF con SBC a >15% del objetivo de consenso"],
           ["C03", "El capex 2027-30 rendirá claramente sobre el WACC", "En contra", "+31 / −167", "Res. operacional 2027E < USD 90.000 MM"],
           ["C02", "El precio supone menos capex o más margen, no más crecimiento", "Neutral", "+153", "DCF a <5% del precio con ERP validada"],
           ["C06", "Margen de largo plazo 5 pp bajo consenso", "A favor", "−104", "Margen ≥40% dos trimestres seguidos"],
           ["C04", "La baja es del múltiplo y puede revertir", "En contra", "+97*", "BPA 2027 cae >5% tras el 4T26"],
           ["C12", "El capex puede recortarse 20% (bloqueada)", "En contra", "+83", "Guía 2027 ≥ consenso"],
           ["C11", "El crecimiento superará al consenso en 15%", "En contra", "+71", "Un trimestre bajo consenso"],
           ["C08", "Más deuda y menos recompras elevan la beta", "A favor", "−65", "Flujo libre 2027E positivo"],
           ["C09", "La doble clase justifica +0,5 pp de costo de capital", "A favor", "−46", "Sin descuento vs MSFT y GOOGL"],
           ["C05", "El G&A extra del 3T26 es recurrente", "A favor", "−39", "G&A 4T26 < USD 5.400 MM × 1,5"],
           ["C07", "Reducir a la mitad la pérdida de RL agrega valor", "En contra", "+33", "Pérdida trimestral ≥ USD 4.000 MM"],
           ["C10", "Contingencias legales ≥ USD 30.000 MM (bloqueada)", "A favor", "−12", "Provisiones + exposición < USD 10.000 MM"]],
          anchos=(1.1, 6.3, 1.7, 1.8, 5.1), tam=8,
          nota="Postura respecto de la tesis «a USD 626,42 el precio no ofrece margen de seguridad». *C04 se mide contra el precio, "
               "no contra el DCF. Prima de riesgo provisional (4,5%) en todas.")
    diferir("decisiones", "Decisiones del equipo pendientes de aprobación",
          ["ID", "Decisión", "Recomendación (no aprobada)", "Consecuencia"],
          [["D02", "Prima de riesgo y beta", "4,5% con fuente externa; beta 1,27", "ERP 5,5%: DCF 373; 3,5%: 618"],
           ["D04", "Mantener con USD 602 (50/50)", "Aceptar; el DCF solo es muy sensible", "Solo DCF: USD 521, Vender"],
           ["D01", "Remuneración en acciones como costo", "Sí (costo)", "Sumada: DCF 762"],
           ["D03", "Capex 2027-2030", "Consenso; revisar con la guía", "20% menos: DCF 556"],
           ["D07", "Presentación del 3T26 e impuestos", "Reportado y ajustado", "G&A recurrente: DCF 434"],
           ["D09", "Set de pares", "5 pares; GOOGL, AMZN, MSFT como sensibilidad", "USD 652 con 3 pares"],
           ["D10", "Crecimiento perpetuo y RONIC", "3,5% y 15%", "g 2,5%: DCF 436"],
           ["D06 / D05", "Acciones / arrendamientos en la deuda", "2.596 MM / excluirlos", "±USD 13 / DCF 461"]],
          anchos=(1.6, 4.5, 5.6, 4.3), tam=8.5, nota=None)

    # análisis horizontal de deuda y liquidez (saldos a fin de año y 3T26; flujos FY y LTM)
    g = lambda k, ltm=False: A[k] + [T[k][1 if ltm else 0]]
    caja2 = [x + y for x, y in zip(g("Caja y equivalentes"), g("Inversiones de corto plazo"))]
    arr = [x + y for x, y in zip(g("Arrendamiento operativo — corto plazo"), g("Arrendamiento operativo — largo plazo"))]
    dtot = g("Deuda total (Bloomberg)")
    dfin = [d - r for d, r in zip(dtot, arr)]
    dneta = [d - c for d, c in zip(dfin, caja2)]
    ebd = g("EBITDA (Bloomberg)", True)
    ro2 = g("Resultado operacional", True)
    inte = g("Gasto por intereses", True)
    dcp = g("Deuda de corto plazo")
    pas, pat = g("Total pasivos"), g("Patrimonio")
    dv = lambda v: [f"{(v[4] / v[3] - 1) * 100:+.0f}%".replace("-", "−"), f"{(v[5] / v[4] - 1) * 100:+.0f}%".replace("-", "−")]
    encz = ["USD millones"] + [a.replace("FY ", "") for a in anios] + ["3T26/LTM", "Δ 2025", "Δ 3T26"]
    fz = lambda nombre, v, f=n: [nombre] + [f(x) for x in v] + dv(v)
    diferir("horizontal", "Análisis horizontal de deuda y liquidez: la deuda crece más rápido que la caja",
            encz, [fz("Caja e inversiones de corto plazo", caja2),
                   fz("Deuda financiera (sin arrendamientos)", dfin),
                   fz("Arrendamientos operativos", arr),
                   fz("Deuda total", dtot),
                   ["Deuda neta sin arrendamientos"] + [n(x) for x in dneta] + ["", ""],
                   fz("EBITDA (FY / LTM)", ebd),
                   fz("Gasto por intereses (FY / LTM)", inte),
                   ["Deuda total / EBITDA (x)"] + [n(d / e, 2) for d, e in zip(dtot, ebd)] + ["", ""],
                   ["Cobertura de intereses (x)"] + [n(r / i, 1) for r, i in zip(ro2, inte)] + ["", ""],
                   ["Caja / deuda de corto plazo (x)"] + [n(c / d, 1) for c, d in zip(caja2, dcp)] + ["", ""],
                   ["Pasivos / patrimonio (x)"] + [n(a_ / b_, 2) for a_, b_ in zip(pas, pat)] + ["", ""]],
            anchos=[4.6] + [1.45] * 6 + [1.35, 1.35], tam=8, resaltar=(2,),
            nota="Δ 2025: variación 2025 vs 2024; Δ 3T26: 3T26 (o LTM) vs 2025. Cobertura = resultado operacional / gasto por "
                 "intereses. [[Faltan activos y pasivos corrientes y vencimientos.]] Fuente: Bloomberg, EEFF_Anual y EEFF_Trim; "
                 "elaboración propia.")
    ni, ven = g("Utilidad neta", True), g("Ingresos", True)
    act = g("Total activos")
    diferir("dupont", "DuPont: el ROE se sostiene con más apalancamiento mientras cae la rotación de activos",
            ["", "2021", "2022", "2023", "2024", "2025", "LTM 3T26"],
            [["Margen neto (utilidad / ventas)"] + [pc(a_ / b_) for a_, b_ in zip(ni, ven)],
             ["Rotación de activos (ventas / activos, x)"] + [n(a_ / b_, 2) for a_, b_ in zip(ven, act)],
             ["Apalancamiento (activos / patrimonio, x)"] + [n(a_ / b_, 2) for a_, b_ in zip(act, pat)],
             ["ROE (utilidad / patrimonio)"] + [pc(a_ / b_) for a_, b_ in zip(ni, pat)],
             ["ROA (utilidad / activos)"] + [pc(a_ / b_) for a_, b_ in zip(ni, act)],
             ["Margen operacional"] + [pc(a_ / b_) for a_, b_ in zip(ro2, ven)]],
            anchos=[5.6] + [2.0] * 6, tam=8.5, resaltar=(4,),
            nota="Saldos de cierre (sin promediar). La utilidad LTM incluye beneficios tributarios atípicos (tasa efectiva 4,6%). "
                 "Fuente: Bloomberg, EEFF_Anual y EEFF_Trim; elaboración propia.")


def main(salida=SALIDA):
    base()
    pie_pagina()
    portada()
    resumen(); industria(); negocio(); financiero(); valuacion(); riesgos(); anexos()
    doc.save(salida)
    print("guardado", salida, "·", nfig[0], "figuras ·", ntab[0], "tablas")


if __name__ == "__main__":
    main(*[a for a in sys.argv[1:2] if not a.startswith("--")])
