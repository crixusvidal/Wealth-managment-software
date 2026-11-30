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
SALIDA = AQUI / ("Meta_Informe_CFA_v2.docx" if CFA else "Meta_Informe_Borrador_v1.docx")
IZQ, DER = Cm(11.3), Cm(7.29)          # CFA: columna de texto (~60%) y de gráficos (~40%) sobre 18,59 cm útiles
ANCHO_FIG_CFA = Inches(2.75)
AZUL = RGBColor(0x00, 0x64, 0xE0)
FUENTE = "Fuente: Bloomberg (extracción al 20-11-2026); elaboración propia. USD nominales."

doc = Document()
nfig = [0]
ntab = [0]
# Tablas: todas van en Anexos, numeradas en el orden de su primera cita en el texto ({T:clave} en el texto).
ORDEN_TABLAS = ["decisiones", "conjeturas", "resultados", "flujo", "balance", "solvencia", "proyeccion", "wacc",
                "dcf_inverso", "sensibilidad", "riesgos"]
TNUM = {k: i + 1 for i, k in enumerate(ORDEN_TABLAS)}
PEND = {}
LIBRO_BBG = AQUI.parent / "modelos" / "META_Bloomberg_RC_VF.xlsx"
ACT = {"izq": None, "der": None, "anexo": False, "usados": set()}


# ------------------------------------------------------------------ bloques CFA (tabla de 2 celdas: texto | gráficos)
def nuevo_bloque():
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
    nuevo_par(cont(), "Heading 2").add_run(t)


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
    rr = h.add_run("Meta Platforms, Inc. (META US) · Análisis fundamental · " + ("BORRADOR v2 (formato CFA)" if CFA else "BORRADOR v1"))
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
    r = p.add_run("Recomendación: MANTENER · Precio objetivo 12 meses USD 602 (−3,9%)"); r.font.size = Pt(13); r.bold = True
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
    r = q.add_run("Recomendación: MANTENER     Precio objetivo 12 meses: USD 602 (−3,9%)     Precio: USD 626,42 (20-11-2026)")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(255, 255, 255)


def datos_clave():
    """Tabla de datos de mercado en la columna derecha de la primera página (CFA)."""
    der = ACT["der"]
    p = nuevo_par(der); p.paragraph_format.line_spacing = 1.0
    runs(p, "**Datos de mercado**", tam=9, color=AZUL)
    filas = [("Precio (PX_LAST)", "USD 626,42"), ("Precio objetivo 12m", "USD 602"), ("Alza / caída", "−3,9%"),
             ("Recomendación", "MANTENER"), ("Valor DCF hoy / 12m", "USD 473 / 521"),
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
    runs(q, FUENTE + " Prima de riesgo provisional (4,5%).", tam=7)


def resumen():
    if CFA:
        banner()
    h1("1. Resumen de inversión")
    if CFA:
        cont(); datos_clave()
    par("**Recomendamos MANTENER Meta Platforms (META US) con un precio objetivo a 12 meses de USD 602, 3,9% bajo el precio "
        "de mercado de USD 626,42** (último precio del libro de Bloomberg; tasas e historiales al 20-11-2026 "
        "[[confirmar fecha y hora del precio en la captura]]). El precio objetivo combina en partes iguales nuestro DCF llevado "
        "a 12 meses (USD 521) y el P/E forward mediano de los pares aplicado a la utilidad por acción de consenso de 2027 "
        "(USD 682). Con bandas de ±15%, una caída de 3,9% cae en la zona de Mantener (Figura 1).")
    captura("Bloomberg GP o DES de META US con precio, fecha y capitalización bursátil visibles")
    figuras(("F01", "El precio objetivo (USD 602) queda bajo el precio; el DCF solo daría Vender"),
            ("F05", "Los métodos no coinciden: el precio está bajo el consenso y sobre el DCF"))
    par("**Tesis.** A USD 626,42 el precio no ofrece margen de seguridad: el DCF de hoy (USD 473, tratando la remuneración en "
        "acciones como costo) queda 24% abajo, porque el ciclo de inversión en infraestructura de IA consume la caja hasta "
        "cerca de 2029 y 86% del valor depende del valor terminal. Compartimos con el mercado que Meta es un negocio de "
        "altísima rentabilidad, que crece casi el doble que sus pares (27,8% esperado en 2026) y que genera un retorno sobre la "
        "inversión incremental de 15%, sobre su costo de capital de 10,4%. **Cuestionamos** dos expectativas del consenso, que "
        "publica un precio objetivo de USD 843 (+34,5%; 73 recomendaciones de compra, 6 de mantener y 1 de venta): que el "
        "flujo libre puede medirse sin restar la remuneración en acciones (USD 26.943 millones en los últimos doce meses, "
        "11% de las ventas) y que el capex de USD 219 mil millones esperado para 2027 rendirá sin presionar el margen.")
    par("Declaramos una tensión: la tesis nace del DCF, que por sí solo indicaría VENDER (USD 521 a 12 meses, −16,8%). "
        "La recomendación Mantener depende de ponderar 50% el múltiplo de pares y de las bandas de ±15%, ambas decisiones "
        "del equipo pendientes de aprobación (Figura 2; Anexo, Tabla {T:decisiones}).")
    par("**Qué acercaría la acción al precio objetivo** (cada uno es una conjetura contrastable, no un hecho; "
        "Anexo, Tabla {T:conjeturas}):")
    vinetas(["Resultados del 4T26 (28-01-2027) con guía de capex 2027 bajo el consenso: un recorte de 20% sin perder "
             "crecimiento subiría el precio objetivo a USD 648.",
             "Normalización del gasto G&A, que en el 3T26 superó en USD 11.253 millones su mediana reciente: si es recurrente, "
             "el precio objetivo baja a USD 580; si no, se confirma la base.",
             "Revisión de la utilidad de 2027: el múltiplo cayó de 19,6x a 16,7x en 12 meses mientras la utilidad esperada "
             "subió 12%; volver a la mediana propia implicaría unos USD 723."])
    par("**Qué nos haría revisar la recomendación:** pasaríamos a VENDER si el resultado operacional 2027E de consenso baja de "
        "USD 90.000 millones sin recorte de capex (el capex solo rendiría el costo de capital: precio objetivo USD 510, "
        "−18,7%). Pasaríamos a COMPRAR si se confirma que los analistas suman de vuelta la remuneración en acciones y el "
        "mercado lo valida (precio objetivo USD 761, +21,5%), o si la prima de riesgo validada resulta 3,5% (USD 678, +8,3%, "
        "aún Mantener). [[La prima de riesgo de 4,5% es provisional: falta fijarla con fuente externa fechada (Damodaran o Kroll).]]")


def negocio():
    h1("2. Descripción del negocio")
    par("Meta opera las aplicaciones Facebook, Instagram, Messenger, WhatsApp y Threads (segmento **Family of Apps**, FoA), "
        "que conectan a personas y comunidades de forma gratuita, y vende a los anunciantes la posibilidad de llegar a esa "
        "audiencia con anuncios segmentados y medibles. El segundo segmento, **Reality Labs** (RL), desarrolla hardware y "
        "software de realidad virtual y aumentada (visores Quest y lentes inteligentes) y la plataforma de IA de la compañía "
        "[[confirmar descripción y productos en 10-K, Item 1]]. Al último año fiscal tenía 78.865 empleados.")
    captura("10-K 2025, Item 1 (Business) o Bloomberg DES")
    par("En los últimos doce meses (LTM, 4T25-3T26) Meta ingresó USD 241.606 millones, 27,5% más que el periodo previo. "
        "**La publicidad aporta 97,5%** y creció 27,5%; otros ingresos de FoA (mensajería de negocios, pagos) pesan 1,6% y "
        "RL solo 0,9%, con una caída de 4% (Figura 3). Por rentabilidad, FoA generó USD 98.177 millones de resultado "
        "operacional LTM y RL perdió USD 18.797 millones, equivalentes a 19% de lo que gana FoA (Anexo, Figura 13).")
    figuras(("F02", "La publicidad genera 97,5% de los ingresos LTM (USD miles de MM)"),
            ("F13", "EE. UU. y Canadá aportan 44% de los ingresos y crecen 32% (USD miles de MM)"))
    captura("Bloomberg FA, ingresos por segmento y por región (o nota de segmentos del 10-Q 3T26)")
    par("**Mercados.** EE. UU. y Canadá concentran 44% de los ingresos (USD 106.272 millones) y crecen 32%; Europa aporta 23% "
        "(+27%), Asia-Pacífico 19% (+11%) y el resto del mundo 14% (+42%). Las ventas se concentran en mercados desarrollados, "
        "(Figura 4), donde el ingreso por usuario es mayor, lo que expone a Meta a su regulación de privacidad y competencia. Por cliente "
        "no hay concentración relevante: millones de anunciantes compran espacio, en su mayoría pequeñas y medianas empresas "
        "[[verificar en 10-K: ningún cliente sobre 10% de los ingresos]].")
    par("**Cómo cobra.** Los anuncios se venden en una subasta automática: el anunciante paga por impresión o por acción "
        "(clic, instalación, conversión) y el ingreso depende del número de impresiones y del precio promedio por anuncio. "
        "RL cobra por unidad de hardware vendida. [[Impresiones, precio por anuncio y usuarios diarios (DAP) no están en el "
        "libro: completar desde el release 3T26.]]")
    par("**Costos y margen.** Los principales costos son el costo de ingresos (centros de datos, depreciación de "
        "servidores, contenido y pagos a socios; 20,7% de las ventas en el 3T26), investigación y desarrollo (31%, incluida la "
        "pérdida de RL y la IA), ventas y marketing (5%) y gastos generales (G&A, que incluye costos legales). El margen "
        "depende de tres variables: el precio por anuncio (que mejora con la segmentación por IA), la depreciación que "
        "dejará el ciclo de capex (el capex ya es 4,2 veces la depreciación) y el tamaño de las pérdidas de RL.")


def industria():
    h1("3. Industria y posicionamiento competitivo")
    par("Meta compite en el mercado de **publicidad digital**, que ya representa la mayor parte de la inversión publicitaria "
        "mundial. [[PENDIENTE: tamaño del mercado de publicidad digital 2025, crecimiento esperado 2026-2030 y cuota de Meta, "
        "con fuente externa fechada (p. ej. eMarketer, Magna o GroupM) y su captura. El libro de Bloomberg no trae este dato.]]")
    par("**Impulsores de la demanda.** (i) El traslado del presupuesto publicitario desde medios tradicionales hacia el "
        "móvil y el video corto; (ii) la IA aplicada a la recomendación de contenido y a la segmentación y medición de "
        "anuncios, que eleva el retorno para el anunciante; (iii) la monetización de la mensajería (WhatsApp). **Cambios "
        "tecnológicos y regulatorios:** las restricciones de privacidad en los sistemas operativos móviles redujeron la señal "
        "para medir anuncios desde 2021; en Europa la Ley de Mercados Digitales y la Ley de Servicios Digitales limitan el uso "
        "de datos; y en EE. UU. existen procesos de competencia y de protección de menores [[verificar el estado de cada "
        "proceso en el 10-K, Item 1A y Item 3]]. La carrera por la IA eleva la inversión en infraestructura de todo el sector.")
    figuras(("F04", "Meta crecería 27,8% en 2026, casi el doble de la mediana de pares (15,0%)"),
            ("F14", "Meta rinde 24% sobre el capital, el doble de la mediana de pares (11%)"))
    par("**Competidores.** Comparamos a Meta con Alphabet (GOOGL: buscador y YouTube), Amazon (AMZN: publicidad en su "
        "tienda), Microsoft (MSFT: LinkedIn y buscador; además compite por talento e infraestructura de IA), Snap y Pinterest. "
        "TikTok, competidor directo en video corto, no cotiza y no está en la muestra. El consenso espera que Meta crezca "
        "27,8% en 2026 y 22,1% en 2027, frente a medianas de pares de 15,0% y 15,8% (Figura 5); en 2027 GOOGL crecería 31,3% "
        "[[revisar: el salto de 7,8% a 31,3% de GOOGL puede ser un efecto de la extracción]]. Meta tiene un margen "
        "operacional de 41,4% y un ROIC de 24,0%, solo comparables con MSFT (46,8% y 24,1%) (Figura 6). [[Falta la "
        "participación de mercado de cada competidor (fuente externa).]]")
    par("**Ventajas:** escala de audiencia (varias aplicaciones con miles de millones de usuarios [[cifra del release]]), "
        "datos propios para segmentar, costo marginal bajo por usuario y caja para financiar la IA. **Desventajas:** depende "
        "de sistemas operativos y tiendas de terceros, enfrenta más regulación que pares menos expuestos al usuario final, y "
        "su capex y pérdidas en RL no tienen retorno probado. **Conclusión:** con un crecimiento cercano al doble de sus pares, "
        "Meta está en condiciones de **mantener o ganar participación** en publicidad digital en los próximos dos años; el "
        "riesgo no está en la demanda sino en el costo de sostenerla.")


def financiero():
    h1("4. Análisis financiero")
    h2("4.1 Ingresos, márgenes y utilidad")
    par("Los ingresos pasaron de USD 70.697 millones en 2019 a USD 241.606 millones en el LTM, 3,4 veces. El margen "
        "operacional cayó a 24,8% en 2022 (caída de la publicidad y fuerte gasto en RL), se recuperó hasta 42,2% en 2024 y "
        "41,4% en 2025, y bajó a 32,9% en el LTM (Figura 7; estado de resultados en Anexo, Tabla {T:resultados}). La caída se concentra en los dos últimos trimestres: el margen "
        "del 3T26 fue 20,1%, frente a 40,1% un año antes (Figura 8).")
    figuras(("F07", "Los ingresos se multiplican por 3,4 desde 2019; el margen LTM cae a 32,9%"),
            ("F03", "El margen cae a 20,1% en el 3T26: el G&A sube a 23% de las ventas (%)"))
    captura("Bloomberg FA, estado de resultados anual y trimestral")
    par("**Recurrente versus extraordinario.** Separamos dos efectos atípicos para fijar la base de proyección: (i) el G&A del "
        "3T26 superó en USD 11.253 millones su mediana de los cuatro trimestres previos; sin ese exceso el margen del 3T26 "
        "habría sido 37,5% [[causa no identificada en el libro: obtenerla del release 3T26]]; (ii) cargos y beneficios "
        "tributarios llevaron la tasa efectiva a 87,5% en el 3T25 y −23,1% en el 1T26, por lo que la utilidad neta osciló "
        "entre USD 2.709 y 26.773 millones por trimestre. Usamos como tasa normal el promedio de cinco años (19,0%), no la "
        "del LTM (4,6%). La parte estructural del deterioro es el costo de ingresos, que subió de 18,0% a 20,7% de las ventas "
        "por la mayor depreciación.")
    h2("4.2 Generación de caja")
    par("El flujo operativo LTM fue USD 133.088 millones, pero el capex se triplicó, de USD 37.256 millones en 2024 a "
        "USD 104.438 millones, y el flujo libre bajó a USD 28.650 millones. El consenso proyecta capex de USD 139.369 millones "
        "en 2026 y USD 218.930 millones en 2027, con flujo libre negativo en ambos años (Figura 9; flujo de caja histórico en Anexo, Tabla {T:flujo}). Además, si la remuneración en "
        "acciones se trata como costo, el flujo libre LTM queda en solo USD 1.707 millones (Figura 10). Meta redujo las "
        "recompras de USD 44.648 millones en 2025 a USD 17.040 millones en el LTM y mantiene un dividendo de unos "
        "USD 5.400 millones al año.")
    figuras(("F08", "El capex absorbe la caja: flujo libre negativo esperado en 2026 y 2027"),
            ("F16", "Neto de remuneración en acciones, el flujo libre LTM es casi cero (USD miles de MM)"))
    captura("Bloomberg FA, flujo de caja (flujo operativo, capex, SBC y recompras)")
    h2("4.3 Liquidez, endeudamiento y cobertura")
    diferir("solvencia", "Meta conserva holgura financiera, pero la cobertura de intereses cae de 105 a 29 veces",
          ["USD millones", "2023", "2024", "2025", "3T26 / LTM"],
          [["Caja e inversiones de corto plazo", "65.403", "77.815", "81.592", "82.449"],
           ["Deuda total (con arrendamientos)", "37.924", "49.769", "85.081", "112.095"],
           ["Deuda de corto plazo", "1.713", "2.018", "2.521", "2.522"],
           ["Deuda neta sin arrend. operativos", "−46.328", "−48.280", "−21.664", "−1.527"],
           ["Deuda / EBITDA (x)", "0,6", "0,6", "0,8", "1,1"],
           ["Cobertura de intereses (x)", "104,8", "97,0", "71,5", "28,6"]], anchos=(6.2, 2.2, 2.2, 2.2, 2.6))
    par("Al 3T26 (Anexo, Tablas {T:balance} y {T:solvencia}) la caja cubre 33 veces la deuda de corto plazo y, sin arrendamientos operativos, Meta está prácticamente "
        "en caja neta (deuda neta de −USD 1.527 millones). Su clasificación es AA- (S&P) y Aa3 (Moody's). La deuda creció "
        "para financiar el capex: la deuda total subió de USD 49.769 millones en 2024 a USD 112.095 millones. [[Faltan los "
        "activos y pasivos corrientes (razón corriente) y el calendario de vencimientos: 10-Q 3T26 y Bloomberg DDIS.]]")
    captura("Bloomberg FA, balance, y DDIS con vencimientos de deuda")
    h2("4.4 Proyecciones")
    par("Para 2027-2030 usamos el consenso de ventas, resultado operacional y capex; para 2031-2035, una convergencia propia: "
        "el crecimiento converge al perpetuo, el capex baja a 22% de las ventas y la depreciación sube a 17%. La variación de "
        "capital de trabajo se supone cero y la remuneración en acciones se trata como costo de caja (Anexo, Tabla {T:proyeccion}). El flujo "
        "libre a la firma es negativo en 2027 y 2028 y positivo desde 2029; con el mismo resultado operacional y capex, "
        "nuestro flujo queda unos USD 22.000 a 34.000 millones por año bajo el del consenso (Anexo, Figura 14).")
    diferir("proyeccion", "Proyección base: el flujo libre recién es positivo desde 2029 (USD miles de millones)",
          ["", "2027E", "2028E", "2029E", "2030E", "2031E", "2032E", "2033E", "2034E", "2035E"],
          [["Ventas", "313,6", "375,3", "443,9", "505,8", "565,9", "621,2", "668,9", "706,3", "731,1"],
           ["Crecimiento", "—", "19,7%", "18,3%", "14,0%", "11,9%", "9,8%", "7,7%", "5,6%", "3,5%"],
           ["Margen operacional", "33,2%", "33,6%", "35,5%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%"],
           ["Capex", "218,9", "239,3", "230,4", "235,1", "235,3", "227,9", "212,7", "190,0", "160,8"],
           ["Flujo libre a la firma", "−80,8", "−58,0", "1,4", "34,0", "57,9", "85,5", "115,6", "146,9", "177,8"]],
          tam=8.5, anchos=[3.4] + [1.4] * 9, nota="2027-2030: consenso de Bloomberg (media); 2031-2035: convergencia del equipo. Flujo con la remuneración "
                        "en acciones como costo. " + FUENTE)
    captura("Bloomberg EE, estimaciones de consenso 2027-2030")


def valuacion():
    h1("5. Valuación")
    h2("5.1 Método")
    par("Usamos un **DCF de flujo libre a la firma** en dos etapas (2027-2035 y perpetuidad), porque el valor de Meta depende "
        "de cuánto retorno dejará un ciclo de inversión sin precedentes, algo que un múltiplo sobre la utilidad actual no "
        "captura. Lo contrastamos con **múltiplos comparables** (P/E forward), que reflejan cómo el mercado valora negocios "
        "similares hoy. Como 86% del valor empresa del DCF está en el valor terminal (Anexo, Figura 15), el precio objetivo "
        "pondera ambos métodos 50/50 [[decisión D04 por aprobar]].")
    h2("5.2 Supuestos")
    diferir("wacc", "WACC base: 10,4%, con prima de riesgo provisional",
          ["Componente", "Valor", "Fuente o criterio"],
          [["Tasa libre de riesgo (UST 10 años)", "4,94%", "Bloomberg, 20-11-2026 (DATO)"],
           ["Beta ajustada 5 años semanal vs S&P 500", "1,27", "Bloomberg; se descartan 1,44 y 1,43 (ESTIMACIÓN)"],
           ["Prima de riesgo de mercado", "4,50%", "[[PROVISIONAL: fijar con Damodaran o Kroll]]"],
           ["Costo del patrimonio (Ke)", "10,64%", "CAPM"],
           ["Costo de la deuda después de impuestos", "4,70%", "5,80% × (1 − 19,0%)"],
           ["Peso de la deuda", "4,74%", "Deuda sin arrendamientos / (deuda + capitalización)"],
           ["WACC", "10,36%", ""],
           ["Crecimiento perpetuo nominal / RONIC", "3,5% / 15%", "Juicio del equipo; ROIC incremental histórico 15%"]],
          anchos=(6.5, 2.2, 7.3), resaltar=(7,))
    captura("Bloomberg USGG10YR, BETA y WACC; fuente de la prima de riesgo con fecha")
    par("El WACC base es 10,4%, con un costo del patrimonio de 10,6% (Anexo, Tabla {T:wacc}). La beta de cinco años refleja mejor el riesgo de largo plazo que la de dos años, influida por la caída de 2022. "
        "El crecimiento perpetuo de 3,5% equivale a un crecimiento nominal de la economía de EE. UU.; el retorno sobre "
        "capital nuevo de 15% (igual al histórico) limita cuánto valor agrega ese crecimiento.")
    h2("5.3 Del valor de la empresa al precio objetivo")
    par("El valor presente de los flujos es USD 1.226.795 millones: −24.352 del 4T26, −100.701 de 2027-2030, +291.573 de "
        "2031-2035 y +1.060.276 del valor terminal. Sumando la caja neta sin arrendamientos (USD 1.527 millones) y dividiendo "
        "por 2.596 millones de acciones de todas las clases, el **valor DCF de hoy es USD 473 por acción**. Llevado a 12 meses "
        "con el costo del patrimonio (10,64%) y descontado el dividendo (USD 2,10), queda en USD 521. El múltiplo da USD 682 "
        "(P/E forward mediano de pares 18,3x × utilidad por acción de consenso 2027 de USD 37,20). **Precio objetivo: "
        "50% × 521 + 50% × 682 = USD 602.**")
    h2("5.4 Contraste con el mercado")
    par("El precio de mercado queda sobre todo nuestro rango DCF base y bajo el precio objetivo de consenso (USD 843) (Figura 2). "
        "Nuestra **conjetura** es que la mayor parte de la diferencia se explica porque el consenso no resta la remuneración "
        "en acciones: si la sumamos de vuelta, el DCF sube a USD 762, a 10% del objetivo de consenso. Se refutaría si los "
        "informes de analistas muestran que la restan. El DCF inverso indica qué hay que creer para justificar USD 626,42, una "
        "variable a la vez: un capex 2027-2030 37% bajo el consenso, un margen 7,4 puntos mayor, un WACC de 9,1% o un "
        "crecimiento 31% sobre el consenso (Anexo, Tabla {T:dcf_inverso}). En múltiplos, Meta transa a 17,0x utilidad esperada frente a "
        "18,3x de la mediana de pares, pero sobre la mediana en EV/EBITDA (11,1x frente a 9,8x) (Anexo, Figura 16).")
    captura("Bloomberg ANR (precio objetivo de consenso y recomendaciones) y RV (comparables)")
    h2("5.5 Sensibilidad")
    figuras(("F06", "Valor DCF de hoy según WACC y crecimiento perpetuo (USD/acción)"),
            ("F11", "La prima de riesgo mueve el valor más que cualquier supuesto operativo (USD/acción)"))
    par("Un punto menos de WACC lleva el DCF a USD 589 y un punto más a USD 388; casi toda la grilla queda bajo el precio "
        "(Figura 11). La variable que más mueve el valor es la prima de riesgo, aún pendiente, seguida de la beta y del "
        "crecimiento del consenso (Figura 12). Sobre el precio objetivo (Anexo, Tabla {T:sensibilidad}): una prima de "
        "riesgo de 3,5% lo sube a USD 678 y una de 5,5% lo baja a USD 549, ambos aún Mantener; llevan a Vender el escenario "
        "bajista del DCF (USD 486), el P/E de pares en su percentil 25 (USD 426) o usar solo el DCF (USD 521), y a Comprar "
        "solo el escenario alcista (USD 721).")
    diferir("sensibilidad", "Sensibilidad del precio objetivo: la recomendación cambia con la prima de riesgo, los pares y la ponderación",
          ["Cambio (uno a la vez)", "Precio objetivo", "vs precio", "Recomendación"],
          [["Base", "USD 602", "−3,9%", "Mantener"], ["Prima de riesgo 3,5%", "USD 678", "+8,3%", "Mantener"],
           ["Prima de riesgo 5,5%", "USD 549", "−12,4%", "Mantener"], ["Escenario bajista del DCF", "USD 486", "−22,4%", "Vender"],
           ["Escenario alcista del DCF", "USD 721", "+15,1%", "Comprar"], ["Pares: solo GOOGL, AMZN, MSFT", "USD 652", "+4,0%", "Mantener"],
           ["P/E de pares en percentil 25", "USD 426", "−31,9%", "Vender"], ["Solo DCF (100%)", "USD 521", "−16,8%", "Vender"],
           ["Solo múltiplo (100%)", "USD 682", "+8,9%", "Mantener"]], anchos=(7, 3, 2.5, 3), resaltar=(1,),
          nota="Bandas: Comprar sobre +15%, Vender bajo −15%. Escenario bajista: crecimiento ×0,85, margen −4 pp, capex ×1,10, "
               "RONIC 12%, g 3,0%; alcista: ×1,10, +3 pp, ×0,85, 20%, 3,5%. " + FUENTE)


def riesgos():
    h1("6. Riesgos de inversión")
    par("Cuantificamos cada riesgo como un cambio en el DCF de hoy (USD 473 por acción) y su efecto en el precio objetivo, "
        "de a uno y sin sumarlos (Anexo, Tabla {T:riesgos}; matriz de probabilidad e impacto en Anexo, Figura 17). Las probabilidades son juicio del equipo [[por validar]].")
    captura("10-K 2025, Item 1A (factores de riesgo) e Item 3 (procesos legales)")
    diferir("riesgos", "Riesgos priorizados: transmisión, impacto y mitigación",
          ["Riesgo", "Cómo se transmite", "Prob.", "Efecto DCF / P. obj.", "Mitigación y exposición remanente"],
          [["R1 El capex no rinde sobre el WACC", "Mayor depreciación sin ingresos: margen −5,8 pp", "Media", "−167 / USD 510 (Vender)",
            "Capex parcialmente discrecional; [[guía 2027]]. Persiste: contratos de largo plazo"],
           ["R2 Margen estructural 5 pp bajo consenso", "Costo de ingresos y D&A crecientes", "Media", "−104 / USD 545",
            "Eficiencia en IA y precio por anuncio. Persiste: depreciación ya comprometida"],
           ["R4 Más deuda y menos recompras (beta 1,44)", "Flujo negativo 2026-28: mayor riesgo percibido", "Media", "−65 / USD 567",
            "Rating AA-, caja neta sin arrendamientos"],
           ["R5 Gobierno: doble clase", "Clase B: 13% del capital y 60% del voto; prima de 0,5 pp", "Baja", "−46 / USD 577",
            "[[confirmar en proxy DEF 14A]]. Persiste: control del fundador"],
           ["R3 G&A del 3T26 recurrente", "Costos legales o generales cada año", "Media", "−39 / USD 580",
            "[[causa en el release 3T26]]"],
           ["R6 Contingencias legales y regulatorias", "Multas, límites al uso de datos", "Media", "−12 / USD 595",
            "[[provisiones en 10-K; cifra de USD 30.000 MM ilustrativa]]"]],
          anchos=(3.6, 3.9, 1.3, 2.7, 4.5), tam=8.5)
    par("**El riesgo principal (R1)** es que el capex de 2027-2030 rinda solo su costo de capital: el resultado operacional "
        "debe llegar a USD 183.160 millones en 2030 para sostener el retorno incremental de 14,5% del consenso, solo 4 "
        "puntos sobre el WACC. Si no, el precio objetivo baja a USD 510 (−18,7%): Vender. **Riesgos en contra de nuestra tesis** (al alza): que se confirme la "
        "lectura del consenso sobre la remuneración en acciones (+USD 288 en el DCF, precio objetivo USD 761, Comprar), que el "
        "múltiplo vuelva a su mediana de cinco años (+USD 97 frente al precio), que el capex se recorte 20% sin perder "
        "crecimiento (+USD 83) o que la pérdida de Reality Labs se reduzca a la mitad (+USD 33).")


# ------------------------------------------------------------------ anexos
def anexos():
    salto()
    ACT["anexo"] = True
    h1("Anexos")
    tablas_eeff()
    h2("A. Tablas")
    for clave in ORDEN_TABLAS:
        a, k = PEND[clave]
        tabla(*a, **k)
    h2("B. Figuras")
    figuras(("F19", "Reality Labs consume 19% del resultado operacional de FoA (USD miles de MM)"),
            ("F18", "Nuestro flujo libre está bajo el del consenso (USD miles de MM)"))
    figuras(("R09", "86% del valor empresa del DCF está en el valor terminal (USD miles de MM)"),
            ("F15", "P/E bajo la mediana de pares, EV/EBITDA sobre ella (x, forward)"))
    figuras(("F12", "Los riesgos de retorno del capex y de margen combinan mayor impacto y probabilidad"),)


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


def main(salida=SALIDA):
    base()
    pie_pagina()
    portada()
    resumen(); negocio(); industria(); financiero(); valuacion(); riesgos(); anexos()
    doc.save(salida)
    print("guardado", salida, "·", nfig[0], "figuras ·", ntab[0], "tablas")


if __name__ == "__main__":
    main(*[a for a in sys.argv[1:2] if not a.startswith("--")])
