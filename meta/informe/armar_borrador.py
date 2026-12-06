"""Arma el borrador del informe de Meta (Word) con el formato de la pauta del curso.

Pauta: Times New Roman 12, interlineado 1,5, márgenes 2,5 cm, 10 páginas de contenido + 5 de anexos; portada con
universidad, título, asignatura, semestre, estudiantes, profesor, ayudante, fecha y rúbrica.

Cifras: modelos/Meta_Datos_Graficos.xlsx (hojas Fig_*, Res_*, Precio_Objetivo), valuacion/valor_meta.py y los 10-K citados.
Entregables: informe/vigente/ (versión actual) e informe/anterior/ (penúltima).
Lo pendiente va en amarillo entre [[...]]; **texto** sale en negrita.

Dos formatos con el mismo contenido:
  python3 armar_borrador.py           → formato de la pauta (Times 12, 1,5)          Meta_Informe_Borrador_v1.docx
  python3 armar_borrador.py --cfa     → formato CFA: texto 60% a la izquierda y
                                        gráficos 40% a la derecha, junto a su cita   vigente/Meta_Informe_CFA_VF.docx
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
SALIDA = AQUI / "vigente" / ("Meta_Informe_CFA_VF.docx" if CFA else "Meta_Informe_Pauta_VF.docx")
IZQ, DER = Cm(11.3), Cm(7.29)          # CFA: columna de texto (~60%) y de gráficos (~40%) sobre 18,59 cm útiles
ANCHO_FIG_CFA = Inches(2.78)
AZUL = RGBColor(0x00, 0x64, 0xE0)
FUENTE = "Fuente: Bloomberg; precios al lunes 23-11-2026; elaboración propia. USD nominales."
FUENTES = {"X01": "Fuente: Meta, Formulario 10-K 2025; elaboración propia. USD millones.",
           "X02": "Fuente: modelo DCF del equipo y múltiplos Bloomberg; cierre de USD 597,60 del 23-11-2026. USD por acción.",
           "X07": "Fuente: Meta, comunicados trimestrales (8-K, Anexo 99.1), 3T24 a 3T26.",
           "X06": "Fuente: modelo DCF y múltiplos del equipo; cada riesgo se mide solo. USD por acción.",
           "X05": "Fuente: Meta, resultados 3T26; consenso Bloomberg de ventas totales; elaboración propia.",
           "F21": "Fuente: eMarketer (13-04-2026), ingresos netos; elaboración propia."}
REGLA_FECHA = ("Regla de fechas: todos los precios, capitalizaciones y múltiplos están al lunes 23-11-2026. La tasa del "
               "Tesoro y las betas usan el último dato disponible (viernes 20-11-2026) y los estados financieros llegan al "
               "3T26 (30-09-2026). El DCF descuenta desde el 20-11-2026; llevarlo al 23-11 cambia el valor en menos de 0,1% "
               "(USD 0,4 por acción), por lo que no se ajusta.")

doc = Document()
nfig = [0]
ntab = [0]
# Tablas: todas van en Anexos, numeradas en el orden de su primera cita en el texto ({T:clave} en el texto).
ORDEN_TABLAS = ["decisiones", "fuentes", "conjeturas", "foda", "gobierno", "pestel", "porter", "comparables", "vrio",
                "resultados", "flujo", "horizontal", "liquidez", "dupont", "proyeccion", "predictibilidad",
                "wacc", "seleccion", "sensibilidad", "dcf_inverso", "riesgos", "estres"]
TNUM = {k: i + 1 for i, k in enumerate(ORDEN_TABLAS)}
PEND = {}
LIBRO_BBG = AQUI.parent / "modelos" / "META_Bloomberg_RC_VF.xlsx"
FNUM = {k: i + 1 for i, k in enumerate(['F01', 'F05', 'F26', 'F13', 'X07', 'F21', 'F24', 'F04', 'F22', 'X05', 'F07', 'F03', 'F25', 'X01', 'F08', 'F16', 'F23', 'R09', 'F28', 'X04', 'F27', 'X02', 'F12', 'X06', 'F19', 'F18'])}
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
    texto = re.sub(r"\{F:(\w+)\}", lambda m: str(FNUM[m.group(1)]), texto)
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


def figuras(*pares, ancho_cfa=None):
    """Una o dos figuras lado a lado: pares = (archivo, título). Numera en orden de aparición.
    En CFA (cuerpo) se apilan en la columna derecha del bloque actual, junto al texto que las cita."""
    if CFA and not ACT["anexo"]:
        cont()
        der = ACT["der"]
        for archivo, titulo in pares:
            nfig[0] += 1
            assert FNUM[archivo] == nfig[0], f"orden de figuras: {archivo} es la {nfig[0]} y FNUM dice {FNUM[archivo]}"
            p = nuevo_par(der); p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0 if len(der.paragraphs) == 1 else 6)
            p.paragraph_format.keep_with_next = True
            runs(p, f"**Figura {nfig[0]}: {titulo}**", tam=8.5, color=AZUL)
            q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0; q.paragraph_format.keep_with_next = True
            q.add_run().add_picture(str(FIGS / f"{archivo}.png"), width=ancho_cfa or ANCHO_FIG_CFA)
            q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0
            runs(q, FUENTES.get(archivo, FUENTE), tam=7)
        return nfig[0]
    ancho = (Inches(2.55) if CFA else Inches(3.0)) if len(pares) == 2 else (Inches(2.0) if CFA else Inches(3.4))
    t = doc.add_table(rows=1, cols=len(pares))
    sin_bordes(t)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, (archivo, titulo) in zip(t.rows[0].cells, pares):
        nfig[0] += 1
        assert FNUM[archivo] == nfig[0], f"orden de figuras (anexo): {archivo}"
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
    tam = min(tam, 7.0) if CFA else tam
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
    for fila in (t.rows[:-1] if len(filas) <= 9 else t.rows[:3]):   # las tablas cortas no se parten entre páginas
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
    if CFA and t[:2] in ("2.", "3.", "4.", "5.", "6."):
        h.paragraph_format.page_break_before = True          # cada sección parte en página nueva (presupuesto de páginas)
    if CFA:                                      # filete azul bajo el título de sección, a todo el ancho
        pPr = h._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); b = OxmlElement("w:bottom")
        for k, v in (("val", "single"), ("sz", "8"), ("space", "1"), ("color", "0082FB")):
            b.set(qn(f"w:{k}"), v)
        bd.append(b); pPr.append(bd)


def h2(t):
    if ACT["anexo"]:
        cerrar()
    h = nuevo_par(cont(), "Heading 2"); h.add_run(t)      # CFA: un solo bloque por sección (texto corrido, figuras a la derecha)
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
    rr = h.add_run("Meta Platforms, Inc. (META US) · Análisis fundamental · " + ("Informe de inversión" if CFA else "Informe de inversión"))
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
    r = p.add_run("Recomendación: MANTENER · Precio objetivo 12 meses USD 656 (+9,8%)"); r.font.size = Pt(13); r.bold = True
    doc.add_paragraph()
    datos = [("Asignatura", "Análisis de Inversiones II"), ("Semestre", "II - 2026"),
             ("Estudiantes", "Cristian Vidal y Mario Trebilcock"), ("Profesor", "Cristian Muñoz U."),
             ("Ayudante", "Claudio San Martín B."), ("Fecha de entrega", "6 de diciembre de 2026")]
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
    r = q.add_run("Recomendación: MANTENER     Precio objetivo 12 meses: USD 656 (+9,8%)     Precio: USD 597,60 (cierre lun 23-11-2026)")
    r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(255, 255, 255)


def datos_clave():
    """Tabla de datos de mercado en la columna derecha de la primera página (CFA)."""
    der = ACT["der"]
    p = nuevo_par(der); p.paragraph_format.line_spacing = 1.0
    runs(p, "**Datos de mercado**", tam=9, color=AZUL)
    filas = [("Precio (cierre 23-11-2026)", "USD 597,60"), ("Precio objetivo 12m", "USD 656"), ("Alza / caída", "+9,8%"),
             ("Recomendación", "MANTENER"), ("Valor DCF hoy / 12m", "USD 500 / 551"), ("Valor por múltiplos", "USD 682"),
             ("Ponderación DCF / múltiplos", "20% / 80%"), ("Cuota publicitaria 2026e", "26,8% (1.º)"),
             ("Objetivo de consenso", "USD 843 (+41%)"), ("Compra / mantener / venta", "73 / 6 / 1"),
             ("Rango 52 semanas (23-11-2026)", "USD 520 – 780"), ("Capitalización", "USD 1,53 billones"),
             ("Acciones (al 16-10-2026)", "2.556 MM"), ("Beta ajustada 5 años", "1,27"), ("WACC / Ke", "10,35% / 10,64%"),
             ("Rating S&P / Moody's", "AA- (neg.) / Aa3"), ("Próximos resultados", "28-01-2027")]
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
    q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0
    runs(q, "**Regla de fechas: precios, capitalización y múltiplos al lunes 23-11-2026; tasa del Tesoro y betas al "
            "20-11-2026 (último dato); estados financieros al 3T26. El DCF descuenta desde el 20-11 (efecto < 0,1%).**", tam=7)


def resumen():
    if CFA:
        banner()
    h1("1. Resumen de inversión")
    if CFA:
        cont(); datos_clave()
    par("**Recomendamos MANTENER Meta Platforms (META US) con un precio objetivo a 12 meses (al 23-11-2027) de USD 656, 9,8% sobre el "
        "cierre de USD 597,60 del lunes 23-11-2026**, fecha a la que ajustamos todos los precios del informe (regla del "
        "equipo; Anexo, Tabla {T:decisiones}). El precio objetivo pondera 20% "
        "nuestro DCF de flujo libre a la firma llevado a 12 meses (USD 551) y 80% el P/E forward mediano de los comparables "
        "Google, Microsoft y Reddit (18,3x) aplicado a la utilidad por acción de consenso de 2027 (USD 682). Usamos 20/80 "
        "porque el flujo libre es impredecible: cayó en tres de cinco años y el consenso lo espera negativo en 2026-2028. "
        "Con bandas de ±15%, un alza de 9,8% queda en la zona de Mantener (Figura {F:F01}; fuentes primarias en Anexo, "
        "Tabla {T:fuentes}).")
    figuras(("F01", "El precio objetivo (USD 656) queda 9,8% sobre el precio"),
            ("F05", "El objetivo queda entre el DCF y los múltiplos; el consenso queda muy arriba"), ancho_cfa=Inches(2.35))
    par("**Escenarios del DCF (Figura {F:F01}):** bajista USD 279 y alcista USD 727, con cinco supuestos a la vez "
        "(Anexo, Tabla {T:decisiones}); sin probabilidades asignadas.")
    par("**Tesis: negocio excelente, capex que aún no demuestra retorno y exposición legal creciente.** Meta es líder del mercado publicitario mundial (26,8% de participación estimada para 2026, a la par de "
        "Google) y su negocio es más rentable que el de sus comparables: margen operacional de 41,4% y ROIC de 24,0% en "
        "2025. Aun así transa a 16,2 veces la utilidad esperada, bajo las 18,3 veces de sus comparables, porque el ciclo de "
        "inversión en IA consume la caja (capex de USD 104.438 millones LTM y USD 218.930 millones esperados para 2027) y "
        "por una exposición legal creciente: un cargo de USD 9.890 millones en el 3T26 y una multa de USD 25.000 millones en "
        "Nuevo México, que apelará. Para financiarse, entre octubre y noviembre levantó USD 68.000 millones "
        "(§4.3). **Compartimos** con el mercado la calidad del negocio; "
        "**cuestionamos** el precio objetivo de consenso de USD 843 (+41%), que equivale a 22,7 veces la utilidad de 2027, "
        "el múltiplo de Microsoft y no el de Google.")
    par("**Ambos métodos, por separado, dan Mantener.** El DCF a 12 meses (USD 551, −7,8%) y los múltiplos (USD 682, "
        "+14,2%) quedan en la banda. El DCF marca el piso: con supuestos de consenso y la remuneración en acciones como "
        "costo, el capex no crea valor suficiente para el precio. Los múltiplos marcan el techo: Meta debería transar al "
        "menos como Google (Figura {F:F05}).")
    par("**Qué acercaría la acción al precio objetivo** (cada uno es una conjetura contrastable, no un hecho; "
        "Anexo, Tabla {T:conjeturas}):")
    vinetas(["Resultados del 4T26 (28-01-2027) con guía de capex 2027 bajo el consenso: −20% sin perder crecimiento da USD 675.",
             "Que no se repitan cargos legales como el del 3T26 (sin él, el margen del trimestre habría sido 35,4% y no 20,1%).",
             "Cierre del descuento: el P/E forward cayó de 19,6x a 16,2x en 12 meses con la utilidad esperada al alza."])
    par("**La recomendación depende del múltiplo:** pasaríamos a COMPRAR si el P/E forward mediano de los comparables "
        "sube sobre 19,4x (hoy 18,3x), por ejemplo con solo Google y Microsoft (USD 720), y a VENDER si cae bajo 13,4x.")

def industria():
    h1("3. Industria y posicionamiento competitivo")
    par("**La industria favorece a Meta: lidera un mercado concentrado y crece más que sus pares; el riesgo para la tesis "
        "está en el costo de sostener esa posición, no en la demanda.** Usamos un enfoque **top-down** frente a Google, "
        "Amazon y ByteDance (no cotiza; solo entra en la participación de mercado).")
    h2("3.1 Entorno (PESTEL)")
    par("**El entorno favorece a los grandes actores digitales, pero con más regulación** (Anexo, Tabla {T:pestel}). Pesan "
        "más lo **político y legal** (leyes de competencia, privacidad y protección de menores, y TikTok en EE. UU., hoy en "
        "una sociedad conjunta) y lo **tecnológico**: la IA mejora la segmentación y medición de anuncios, pero exige "
        "centros de datos. Lo **económico** liga la publicidad al ciclo y al dólar (56% de los ingresos viene de fuera de "
        "EE. UU. y Canadá).")
    h2("3.2 Tamaño, estructura y crecimiento")
    par("**Meta lidera un mercado moderadamente concentrado y gana participación.** Para 2026 se estiman ingresos "
        "publicitarios netos de USD 243,5 mil millones para Meta, 239,5 para Google y 82,1 para Amazon (26,8%, 26,4% y 9,0% "
        "del mercado global; ByteDance 7,9%, con TikTok 4,8% y Douyin 3,1%) (Figura {F:F21}). Las cuatro concentran 70,1% de "
        "un mercado de unos USD 910 mil millones; el índice Herfindahl del grupo (1.560) lo hace moderadamente concentrado y "
        "dominado por dos líderes. Entre los tres que cotizan, Meta subió de 32% a 35% de los ingresos publicitarios entre "
        "2019 y 2025 y Amazon de 6% a 12%, mientras Google bajó de 62% a 53% (Figura {F:F24}; cifras brutas, por eso difieren "
        "de las netas de la Figura {F:F21}). Con el crecimiento de 2023-2025 (Meta 21,9%, Google 11,3%, Amazon 21,0%), en "
        "2030 Meta tendría 44% del grupo, Google 42% y Amazon 15%: proyección del equipo, no un dato. El consenso espera que "
        "Meta crezca 27,8% en 2026 y 22,1% en 2027, sobre Amazon (15,6% y 15,8%) (Figura {F:F04}).")
    figuras(("F21", "Meta y Google concentran 53% del mercado publicitario global (participación 2026e)"),
            ("F24", "Ingresos publicitarios de los comparables (total 2025 = 100): el grupo se duplica a 2030E y Meta llega a 44%"),
            ("F04", "Meta crecería 27,8% en 2026, sobre Amazon y Google (crecimiento de ventas, %)"))
    h2("3.3 Fuerzas competitivas (Porter)")
    par("**La industria es atractiva para quien tiene escala** (Anexo, Tabla {T:porter}). **Rivalidad alta**: los "
        "anunciantes mueven presupuesto según el retorno medido. **Entrada baja a media**: efectos de red y datos propios, "
        "aunque TikTok mostró que un formato nuevo puede ganar audiencia. **Compradores, poder bajo**: millones de "
        "anunciantes en una plataforma de autoservicio. **Proveedores, medio-alto**: Apple y Google controlan la señal de "
        "datos y la distribución, y pocos fabricantes proveen chips de IA. **Sustitutos** (TV conectada, tiendas en "
        "línea): media.")
    h2("3.4 Comparables y drivers de rentabilidad")
    par("**Meta es la más rentable del grupo y la que más invierte.** Tiene el mayor margen operacional y ROIC (§3.5) y casi "
        "no tiene deuda neta (0,03 veces el EBITDA), pero su capex es 35% de las ventas, frente a 23% en Google y 18% en "
        "Amazon (Figura {F:F22}; Anexo, Tabla {T:comparables}). Los drivers de Google son el buscador, YouTube y la nube; los "
        "de Amazon, AWS y la publicidad en su tienda; los de ByteDance, el video corto y el comercio en su app.")
    par("**El consenso exige que impresiones y precio por anuncio crezcan a la vez.** Son los dos drivers de Meta (Figura "
        "{F:X05}): cada punto del plano es un crecimiento del ingreso y las líneas marcan el que espera el consenso (27,8% en "
        "2026 y 22,1% en 2027). En el 3T26 las impresiones subieron 10% y el precio 14%, unos 25%, entre ambas líneas; para "
        "sostener 22% en 2027 con impresiones de +5%, el precio debe subir 16%. Como 80% del objetivo usa el BPA 2027, una "
        "desaceleración simultánea de ambas palancas pondría en riesgo los USD 656.")
    h2("3.5 Recursos y ventaja competitiva (VRIO)")
    par("**La ventaja sostenible está en la red y en los datos, no en el gasto.** El VRIO (Anexo, Tabla {T:vrio}) "
        "complementa a Porter: si las cinco fuerzas muestran que la industria es atractiva para quien tiene escala, el VRIO "
        "identifica qué parte de la posición de Meta puede sostenerse. La red y los datos se refuerzan: más usuarios generan "
        "más datos, que mejoran el orden del contenido y de los anuncios. Es coherente con el margen operacional de 41,4% y "
        "el ROIC de 24,0% de 2025, sobre Google (32,0% y 20,3%) y Amazon (11,2% y 11,3%). En cambio, el capital y el "
        "talento en IA dan solo paridad, por lo que invertir más que sus pares (§3.4) no crea por sí mismo una ventaja.")
    par("**La ventaja no asegura que el capex rinda.** Respalda que Meta puede mantener o ganar participación, pero no que "
        "el capex rinda sobre el costo de capital. Esa es la distancia entre un buen negocio y una recomendación de compra, "
        "y se recoge en el riesgo R1 (precio objetivo de USD 521). Hay que vigilar el crecimiento de usuarios, el precio por "
        "anuncio y los cambios de datos en los sistemas de Apple y Google.")
    par("**La concentración explica parte del descuento.** Meta es la menos diversificada del grupo (publicidad: 97,6% de "
        "sus ingresos de 2025, frente a 73,1% en Alphabet y 9,6% en Amazon); si el capex rinde lo que exige su precio es la "
        "pregunta de las secciones 4 y 5.")
    figuras(("F22", "Meta lidera en margen y ROIC, pero invierte más y transa con descuento en P/E"),
            ("X05", "El consenso exige que impresiones y precio por anuncio sigan creciendo a la vez"))


def negocio():
    h1("2. Descripción del negocio")
    par("**Meta es un negocio de publicidad casi puro, muy rentable, cuyo crecimiento ya depende de monetizar una base de "
        "usuarios casi estable.** Esa calidad es el primer pilar de la tesis; su concentración, un límite. Meta reporta dos "
        "segmentos. **Family of Apps** (FoA: Facebook, Instagram, Messenger, Meta AI, Threads y WhatsApp) conecta personas "
        "y comunidades, descubre contenido y ayuda a crecer a los negocios; casi todos sus ingresos vienen de la venta de "
        "publicidad. **Reality Labs** (RL) vende Quest, la tienda Horizon y gafas con IA. Ningún cliente representó 10% o "
        "más de los ingresos.")
    par("**La publicidad aporta 97,5% de los ingresos LTM (97,6% en 2025).** En los últimos doce meses (LTM, 4T25-3T26) Meta ingresó USD "
        "241.606 millones, 27,5% más que el periodo previo. Otros ingresos de FoA (mensajería de negocios, pagos) pesan 1,6% "
        "y crecen 65%, y RL solo 0,9% (Figura {F:F26}). FoA generó USD 98.177 millones de resultado operacional LTM y RL "
        "perdió USD 18.797 millones, 19% de lo que gana FoA (§6.3, Figura {F:F19}). EE. UU. y Canadá concentran 44% de los "
        "ingresos y crecen 32%; Europa aporta 23%, Asia-Pacífico 19% y el resto del mundo 14% (Figura {F:F13}). Los usuarios "
        "casi no crecen: las personas activas diarias (DAP) son 3.640 millones, +3% frente a +8% un año antes; el ingreso "
        "crece por impresiones (de +19% en el 1T26 a +10% en el 3T26) y por precio por anuncio (+14%) (Figura {F:X07}).")
    figuras(("F26", "Meta es la menos diversificada: 97,6% de sus ingresos de 2025 viene de publicidad"),
            ("F13", "EE. UU. y Canadá aportan 44% de los ingresos y crecen 32% (USD miles de MM)"),
            ("X07", "Los usuarios crecen 3%; el ingreso depende de impresiones y precio por anuncio"))
    par("**El margen depende del precio por anuncio, de la depreciación que dejará el capex y de las pérdidas de RL.** Meta "
        "vende publicidad con una plataforma de autoservicio y una fuerza de ventas, y cobra por impresiones entregadas o "
        "por acciones, como los clics. Sus costos principales son el costo de ingresos (centros de datos y depreciación; "
        "20,7% de las ventas en el 3T26), investigación y desarrollo (31%, incluida RL), ventas y marketing (5%) y gastos "
        "generales (que incluyen costos legales). El capex ya equivale a 4,2 veces la depreciación: ese es el canal por el "
        "que el ciclo de IA llega al margen (§4.1).")
    h2("2.1 Recursos y posición estratégica (VRIO y FODA)")
    par("**La ventaja descansa en la red y los datos, no en el capital.** La red de usuarios y los datos propios son la "
        "ventaja sostenible (VRIO, §3.5); el capital y el talento en IA solo dan paridad y Reality Labs aún no demuestra "
        "valor. El FODA (Anexo, Tabla {T:foda}) resume el balance: escala y rentabilidad frente a depender 97,5% de la "
        "publicidad.")
    h2("2.2 Gerencia y directorio")
    par("**El control del fundador sostiene el ciclo de inversión, pero limita a los minoritarios.** Mark Zuckerberg, "
        "fundador, es presidente del directorio y CEO; controla 60,8% del voto con 99,8% de las acciones clase B (10 "
        "votos), por lo que Meta es una «controlled company» (Anexo, Tabla {T:gobierno}). El directorio tiene 12 miembros, "
        "11 independientes, con Robert Kimmitt como director líder; la junta del 27-05-2026 rechazó la propuesta sobre la "
        "estructura dual. A nuestro juicio, el control permite sostener apuestas de largo plazo (capex en IA, Reality Labs), "
        "pero limita la capacidad de los minoritarios de corregirlas (conjetura C09). La remuneración de los ejecutivos es "
        "mayoritariamente en acciones: alinea incentivos, pero suma a la que restamos del flujo (§4.2).")


def financiero():
    h1("4. Análisis financiero")
    par("**Meta sigue siendo muy rentable, pero el capex, la I+D y los costos legales absorben el crecimiento y la caja; "
        "falta evidencia de que la inversión se traduzca en flujo libre. Esto respalda MANTENER.**")
    h2("4.1 Ingresos, márgenes y utilidad")
    par("**El crecimiento no llegó al resultado.** Los ingresos pasaron de USD 70.697 millones en 2019 a USD 241.606 "
        "millones en el LTM (3,4 veces), pero el resultado operacional LTM (USD 79.380 millones) es menor que el de 2025 "
        "(USD 83.276 millones), pese a que los ingresos de 2025 fueron USD 200.966 millones. El margen operacional cayó a "
        "24,8% en 2022, se recuperó a 42,2% en 2024 y 41,4% en 2025, y bajó a 32,9% en el LTM (Figura {F:F07}; Anexo, Tabla "
        "{T:resultados}). La caída se concentra en los dos últimos trimestres: de 40,1% en el 3T25 a 20,1% en el 3T26 (Figura "
        "{F:F03}). De esos 20 puntos, 15,3 corresponden al cargo legal y 4,7 persisten al excluirlo; esa parte es la que hay "
        "que seguir en el 4T26.")
    figuras(("F07", "Los ingresos se multiplican por 3,4 desde 2019; el margen LTM cae a 32,9%"),
            ("F03", "El margen cae a 20,1% en el 3T26: el G&A sube a 23% de las ventas (%)"),
            ("F25", "El margen bruto se mantiene cerca de 81%; la caída está bajo la utilidad bruta"),
            ("X01", "De cada USD 1 de ingreso, Meta retuvo 41 centavos como margen operativo en 2025 (% de los ingresos)"), ancho_cfa=Inches(2.45))
    par("**El deterioro no viene del precio de los anuncios.** El margen bruto es estable (78%-82% desde 2019); la caída "
        "está en gastos operativos y depreciación: el margen EBITDA bajó de 52% a 43% y el operacional de 41% a 33%, o 37% "
        "sin el cargo legal del 3T26 (Figura {F:F25}). La parte estructural es el costo de ingresos, de 18,0% a 20,7% de las "
        "ventas por la mayor depreciación. La Figura {F:X01} descompone el margen de 2025: de cada dólar de ingreso, 18 "
        "centavos van a costo de ventas, 28,5 a I+D, 6 a marketing y 6 a G&A, y quedan 41 como margen operativo. Costo de "
        "ventas e I+D suman 46,5 puntos, cuatro quintos de los costos. Por eso un margen de 41,4% es una base exigente: si "
        "I+D y depreciación siguen absorbiendo margen, cinco puntos menos que el consenso llevan el objetivo a USD 549 (R2).")
    par("**La presión recurrente viene de I+D y depreciación.** De los 8,5 puntos que cae el margen entre 2025 y el LTM, el "
        "G&A explica 5,0 (de 6,0% a 11,1% de las ventas, con los cargos legales), I+D 3,1 (de 28,5% a 31,7%) y el costo de "
        "ingresos 1,0 (de 18,0% a 19,0%), mientras ventas y marketing baja de 6,0% a 5,4% y compensa 0,6.")
    par("**Tres partidas son extraordinarias; la exposición legal, no.** (i) El G&A del 3T26 incluye un cargo de USD 9.890 "
        "millones (11.890 en nueve meses) por el acuerdo de agosto de 2026 con 52 fiscales estatales, con pagos de hasta "
        "USD 18.590 millones; sin él, el margen operacional del 3T26 habría sido 35,4% y no 20,1%. Lo tratamos como "
        "extraordinario, pero no la exposición: quedan USD 5.300 millones contingentes y la multa de USD 25.000 millones de "
        "Nuevo México (21-10-2026, en apelación), que llevamos a riesgos; las provisiones registradas (USD 19.881 millones) "
        "se restan como deuda. (ii)-(iii) Un cargo tributario de USD 15.930 millones (OBBBA, 3T25) y un beneficio de USD "
        "8.030 millones (impuesto mínimo, 1T26): sin ellos, la tasa efectiva promedio es 15,3% y no 19,0%.")
    h2("4.2 Generación de caja")
    par("**El capex consume una parte creciente del flujo operativo: 41% en 2024, 60% en 2025 y 78% en el LTM.** El flujo "
        "operativo LTM fue USD 133.088 millones, pero el capex se triplicó, de USD 37.256 millones en 2024 a USD 104.438 "
        "millones, y el flujo libre bajó a USD 28.650 millones. El consenso proyecta capex de USD 139.369 millones en 2026 "
        "(en la guía de la empresa) y USD 218.930 millones en 2027, sin guía, con flujo libre negativo en ambos años y "
        "recién positivo en 2029 (USD 23.198 millones) (Figura {F:F08}; Anexo, Tabla {T:flujo}). La **remuneración en "
        "acciones** (SBC, principalmente RSU) no usa caja, pero diluye o exige recomprar: sumó USD 26.943 millones en el LTM "
        "(11% de las ventas) y quedan USD 75.590 millones por reconocer. Tratada como costo, el flujo libre LTM es USD 1.707 "
        "millones (Figura {F:F16}).")
    par("**El retorno al accionista ya supera la caja disponible.** En el LTM, las recompras (USD 17.040 millones) y los "
        "dividendos (USD 5.398 millones) sumaron USD 22.438 millones, frente a un flujo libre neto de SBC de USD 1.707 "
        "millones; las recompras venían de USD 44.648 millones en 2025. Esto explica el bajo peso del DCF y la necesidad de "
        "financiamiento externo.")
    figuras(("F08", "El capex absorbe la caja: flujo libre negativo esperado en 2026 y 2027"),
            ("F16", "Neto de remuneración en acciones, el flujo libre LTM es casi cero (USD miles de MM)"), ancho_cfa=Inches(2.35))
    h2("4.3 Liquidez y endeudamiento: análisis horizontal")
    par("**Meta ya financia parte del capex con deuda, aunque su balance sigue holgado** (Figura {F:F23}; Anexo, Tablas "
        "{T:horizontal} y {T:liquidez}). Sus bonos pasaron de USD 59.000 a 84.000 millones en 2026; la deuda total equivale "
        "a 1,1 veces el EBITDA (0,8 sin arrendamientos) y la cobertura de intereses bajó de 71,5 veces en 2025 a 28,6 en el "
        "LTM. La **liquidez** es menor: razón corriente de 2,60 a 1,90 y prueba ácida de 2,42 a 1,67. Los vencimientos son "
        "lejanos y la clasificación es AA- (S&P, perspectiva negativa) y Aa3 (Moody's). **Entre octubre y noviembre Meta "
        "levantó unos USD 68.000 millones:** preferentes convertibles al 6,50% por USD 14.375 millones (con la "
        "sobreasignación), venta a plazo de 46 millones de acciones a unos USD 623 (USD 28.654 millones, hasta el "
        "19-11-2027) y bonos por USD 15.000 millones y EUR 9.000 millones.")
    par("**Lo relevante es la velocidad del cambio.** Entre 2024 y el 3T26 la deuda financiera pasó de USD 29.535 a 83.669 "
        "millones y la caja y valores apenas subieron, de 77.815 a 82.449: Meta pasó de una caja neta de USD 48.280 "
        "millones a una deuda neta sin arrendamientos de USD 1.220 millones, y los intereses subieron de USD 715 a 2.778 "
        "millones. Hay que vigilar el rating.")
    figuras(("F23", "La deuda crece más rápido que la caja: deuda total / EBITDA de 0,3x a 1,1x"), ancho_cfa=Inches(2.3))
    h2("4.4 Ratios clave, drivers y proyecciones")
    par("**La calidad del ROE se debilita.** El ROE se mantiene cerca de 28% (27,6% en el LTM y 27,8% en 2025; Anexo, Tabla "
        "{T:dupont}), pero sostenido por el apalancamiento, que sube de 1,33 veces en 2021 a 1,68 en 2025 y 1,76 en el LTM, "
        "mientras la rotación de activos cae de 0,71 a 0,50 veces y el ROA de 16,5% (2025) a 15,7%. El margen neto LTM "
        "(31,1%) incluye efectos tributarios atípicos. Meta conserva el mayor margen y ROIC del grupo, pero necesita más "
        "capital por dólar vendido (Figura {F:F22}).")
    par("**Nuestro flujo libre queda bajo el del consenso porque restamos la remuneración en acciones.** Para 2027-2030 "
        "tomamos del consenso las ventas, el margen y el capex; para 2031-2035, una convergencia propia (capex a 24,15% de las ventas, depreciación a 17%; Anexo, Tabla {T:proyeccion}). El flujo "
        "libre a la firma es negativo en 2027-2028 y positivo desde 2029, y queda USD 16.000 a 30.000 millones por año bajo "
        "el del consenso (Anexo, Figura {F:F18}): tratamos la remuneración en acciones como costo (§4.2), "
        "mientras el flujo de consenso, como todo flujo operativo contable, la suma de vuelta.")


def valuacion():
    h1("5. Valuación")
    par("**Los dos métodos acotan el precio: el DCF lo deja abajo y los múltiplos arriba; ponderados 20/80, dan USD 656, "
        "dentro de la banda de Mantener.**")
    h2("5.1 Método y ponderación")
    par("**El flujo libre es impredecible; por eso pesa más el múltiplo.** Usamos un **DCF de flujo libre a la firma** en "
        "dos etapas (2027-2035 y perpetuidad), que mide si el ciclo de inversión crea valor, y **múltiplos comparables** "
        "(P/E forward), que reflejan cómo valora hoy el mercado negocios de economía similar. La regla del equipo es 50% DCF "
        "y 50% múltiplos si los flujos son predecibles, y 20/80 si son impredecibles. El flujo libre de Meta lo es (Anexo, "
        "Tabla {T:predictibilidad}): su variación anual tiene una desviación de 65 puntos porcentuales (18 en el flujo "
        "operativo), cayó en tres de cinco años y el consenso lo espera negativo en 2026, 2027 y 2028. Además, 86% del valor "
        "empresa del DCF está en el valor terminal (Figura {F:R09}).")
    par("**La literatura respalda combinar métodos.** Yee (2004, Financial Analysts Journal 60(4), pp. 23-28) recomienda "
        "pesos que reflejen la precisión de cada uno; Kaplan y Ruback (1995, Journal of Finance 50(4)) muestran que el DCF y "
        "los múltiplos son igual de precisos y se complementan, y Liu, Nissim y Thomas (2002, Journal of Accounting Research "
        "40(1), pp. 135-172), que el P/E sobre utilidades esperadas es el múltiplo más preciso. Con pesos por la inversa de "
        "la varianza, la ponderación sería 50/50 y el objetivo USD 617, también Mantener.")
    figuras(("R09", "86% del valor empresa del DCF está en el valor terminal (USD miles de MM)"),)
    h2("5.2 Supuestos y comparables")
    par("**La WACC es 10,35% y solo la prima de riesgo es supuesto del equipo.** El costo del patrimonio sigue el método "
        "estándar de la función WACC de Bloomberg: CAPM (tasa libre de riesgo + beta × prima de riesgo), ponderado por el "
        "valor de mercado del patrimonio y la deuda, con el costo de la deuda después de impuestos (Anexo, Tablas {T:wacc} y "
        "{T:fuentes}). Usamos sus insumos: bono del Tesoro a 10 años (4,94%), beta ajustada de cinco años (1,27) y costo de "
        "la deuda de 5,80%, que dan un costo del patrimonio de 10,64%. La prima de riesgo (4,5%) queda entre la implícita de "
        "Damodaran, 4,41% (mes previo) y 4,62% (01-12-2026). Impuestos 15,3%, crecimiento perpetuo 3,5% y retorno sobre "
        "capital nuevo 15%.")
    par("**Los comparables son Google, Microsoft y Reddit.** El criterio es cumplir al menos dos de tres condiciones "
        "(publicidad sobre 50% de los ingresos, escala global con infraestructura de IA propia y margen operacional sobre "
        "20%). Cumplen Google (tres de tres), Microsoft (escala y margen; su publicidad de búsqueda es solo 4,6% de los "
        "ingresos, sin LinkedIn ni Xbox) y Reddit (93,6% publicidad; margen en el límite); Amazon (9,6%), Pinterest y Snap "
        "cumplen una, y Trade Desk cumple dos pero no tiene múltiplos en nuestra base (Anexo, Tabla {T:seleccion}). La "
        "mediana del P/E forward es 18,3x, igual a la de Google, y el EV/EBITDA da un valor similar (USD 689 frente a 682). "
        "Descartamos la regresión P/E-crecimiento (cuatro empresas, R² de 0,59).")
    h2("5.3 Creación de valor: retorno frente al costo de capital")
    par("**El valor del DCF depende de que el capital nuevo rinda sobre la WACC** (Figura {F:F28}). El ROIC de Meta sobre "
        "capital invertido promedio (patrimonio + deuda financiera − caja) cayó de 55% en 2021 a 29% en el LTM, porque ese "
        "capital se triplicó (USD 77.000 a 274.000 millones); en el caso base baja a 18% en 2035, sobre la WACC de 10,35%. Lo "
        "que sostiene el valor es el retorno sobre el capital nuevo: 15,7% entre 2023 y el LTM y 15,1% según el consenso, "
        "unos 5 puntos sobre la WACC. Ese es el retorno que el ciclo de capex aún debe demostrar en flujo libre: si no rinde "
        "sobre la WACC (R1), la creación de valor se anula y el DCF cae USD 178.")
    figuras(("F28", "El retorno sobre el capital nuevo supera a la WACC; si el capex no rinde (R1), la creación de valor se anula"),)
    cerrar()                                     # bloque nuevo: la Figura de múltiplos queda junto a su texto
    h2("5.4 Del valor de la empresa al precio objetivo")
    par("El valor presente de los flujos es USD 1.298.811 millones: −23.410 del 4T26, −83.809 de 2027-2030, +293.266 de "
        "2031-2035 y +1.112.764 del valor terminal. Restamos la deuda neta sin arrendamientos (USD 1.220 millones) y las "
        "provisiones legales, que son pagos comprometidos fuera de los flujos proyectados (USD 19.881 millones), y dividimos "
        "por las 2.556 millones de acciones (clase A y B): el **valor DCF de hoy es USD 500 por acción**. No hay doble "
        "conteo de la remuneración en acciones: se resta en el flujo y usamos las acciones en circulación, no las diluidas. "
        "Llevado a 12 meses y restado el dividendo (USD 2,10): USD 551. Por múltiplos: 18,3 × 37,20 = USD 682. **Precio "
        "objetivo: 20% × 551 + 80% × 682 = USD 656.** Los instrumentos de oct-nov son casi neutros en el valor, pero sus 46 "
        "millones de acciones y el dividendo (USD 934 millones al año) bajan el BPA 2027 hasta 2,7% y el objetivo a USD 641 "
        "(+7,3%), también Mantener (Anexo, Tabla {T:sensibilidad}).")
    h2("5.5 Contraste con el mercado")
    par("**El mercado queda entre nuestros dos valores; el consenso paga por Meta el múltiplo de Microsoft.** El precio "
        "queda sobre nuestro DCF y bajo el valor por múltiplos (Figura {F:F05}). Al cierre, Meta cotiza a 16,2 veces el P/E "
        "y 10,4 el EV/EBITDA forward, bajo la mediana de Google, Microsoft y Reddit (18,3 y 12,1; Figura {F:X04}), pero sobre "
        "la de los seis pares de Bloomberg (Google, Amazon, Microsoft, Snap, Pinterest y Reddit: 15,1 y 8,5): el descuento depende del grupo elegido, y con un P/E sobre 19,4 veces el objetivo "
        "sería COMPRAR y bajo 13,4, VENDER. El objetivo de consenso (USD 843) equivale a 22,7 veces el BPA de 2027; como el "
        "BPA de consenso ya resta la remuneración en acciones, nuestra **conjetura** es que la diferencia es de múltiplo y no "
        "de flujo. El DCF inverso indica qué creer para justificar USD 597,60 solo con flujos, de a una variable: un capex "
        "23% bajo el consenso, un margen 4,4 puntos mayor, un WACC de 9,5% o un crecimiento perpetuo de 5,3% (Anexo, Tabla "
        "{T:dcf_inverso}).")
    figuras(("X04", "Meta cotiza bajo Google y Microsoft en P/E y EV/EBITDA (x, forward)"), ancho_cfa=Inches(2.1))
    h2("5.6 Sensibilidad")
    figuras(("F27", "El P/E de los comparables y el margen mueven el precio objetivo más que cualquier otro driver (USD)"),
            ("X02", "El objetivo queda entre USD 631 y 700 con WACC ±1 punto y g de 2,5% a 4,5% (USD)"), ancho_cfa=Inches(2.2))
    par("**El supuesto decisivo es el múltiplo de los comparables.** El P/E es el driver que más mueve el precio objetivo "
        "(±20%: USD 547-765), seguido del margen operacional (±3 puntos: USD 592-720); la prima de riesgo mueve solo USD 55 "
        "(el DCF pesa 20%) (Figura {F:F27}; Anexo, Tabla {T:sensibilidad}). El set de comparables también pesa: Google y "
        "Amazon darían USD 696 y Google y Microsoft USD 720 (Comprar); los cinco pares originales (sin Reddit) también dan USD 656, porque su mediana es el P/E de Google (18,3x). La Figura {F:X02} "
        "cruza la WACC (±1 punto) y g (2,5%-4,5%): el objetivo queda entre USD 631 y 700 y solo las dos celdas de borde "
        "punteado (WACC 9,3%) superan +15%; la estabilidad refleja el peso de 20% del DCF.")

def riesgos():
    h1("6. Riesgos de inversión")
    par("**Ningún riesgo por sí solo lleva a VENDER (USD 508), pero el principal, que el capex no rinda (R1), queda a USD 13 "
        "del umbral.** Medimos cada riesgo solo, como cambio del objetivo de USD 656 "
        "(Figura {F:F12}; Anexo, Tabla {T:riesgos}): R1, R0 y R2 bajan el objetivo entre USD 107 y 135 y los otros cinco, "
        "menos de USD 35 cada uno (Figura {F:X06}); no se suman efectos. Las probabilidades de la matriz son juicio del "
        "equipo; los riesgos sin cifra no están cuantificados. **Al alza**, el P/E de Microsoft (USD 784) o un capex 20% "
        "bajo el consenso (USD 675) acercarían el objetivo a COMPRAR (USD 687).")
    figuras(("F12", "Matriz de riesgo: probabilidad e impacto en el precio objetivo (R0-R7)"), ("X06", "R1, R0 y R2 bajan el objetivo USD 107-135; ninguno llega a VENDER (USD 508)"), ancho_cfa=Inches(2.45))
    h2("6.1 Político y regulatorio")
    par("**R7, autarquía y aranceles:** que EE. UU. se cierre y suba aranceles, con represalias, restricciones a los flujos "
        "de datos y menos demanda de anunciantes del exterior (56% de los ingresos). Lo medimos con capex +15% y crecimiento "
        "×0,90 (supuestos del equipo): objetivo USD 623 (−33), probabilidad baja. **Regulación de competencia, privacidad y "
        "menores:** DMA y GDPR en Europa (multas de EUR 798 y 200 millones, apeladas), la FTC y la protección de menores "
        "pueden limitar la segmentación; su costo entra por R3 y R6.")
    h2("6.2 Legal")
    par("**R3, costos legales recurrentes** (G&A sin cargos +USD 5.820 millones al año): USD 624. **R6, contingencias no "
        "provisionadas** (USD 5.300 millones del acuerdo con 52 fiscales y parte de la multa de USD 25.000 millones de Nuevo "
        "México, en apelación): USD 653, cota superior porque Meta ya provisionó un monto no revelado; la multa devenga 15% "
        "anual de interés (≈USD 3.750 millones al año) y podría exigir una fianza.")
    h2("6.3 Competitivo y tecnológico")
    par("**R2, margen estructural 5 puntos bajo el consenso** (costo de ingresos y depreciación): USD 549. Meta depende de "
        "Apple y Google y compite con TikTok y la IA. Las pérdidas de Reality Labs (§2) pesan más cuando FoA cae (Figura "
        "{F:F19}); a la mitad, el objetivo sube a USD 664.")
    figuras(("F19", "Reality Labs consume 19% del resultado operacional de FoA (USD miles de MM)"),)
    h2("6.4 Financiero y de mercado")
    par("**R1, el capex no rinde sobre el costo de capital (riesgo principal):** bajan el margen y el flujo libre y hay que "
        "financiarse. Con margen −5,8 puntos y retorno sobre capital nuevo igual a la WACC, el DCF cae USD 178 y el objetivo "
        "baja a USD 521 (−12,8%); VENDER llega con −6,5 puntos. Liquidez: el consenso espera flujo libre de −USD 93.453 "
        "millones hasta 2028; lo levantado en oct-nov (USD 68.000 millones) cubre el caso base y deja USD 23.000 millones por "
        "financiar en el adverso, con deuda de 1,0-1,2 veces el EBITDA (Anexo, Tabla {T:estres}). **R0, compresión del "
        "múltiplo:** 80% del objetivo depende del P/E de los comparables; −20% lo lleva a USD 547. **R4, más deuda y sin "
        "recompras** (beta 1,44, rating AA- con perspectiva negativa): USD 641. Sin cifra: tipo de cambio y tasas.")
    h2("6.5 Gobierno corporativo")
    par("**R5, control del fundador** (60,8% del voto; prima de 0,5 puntos en la WACC): USD 645, probabilidad baja.")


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
    figuras(("F18", "Nuestro flujo libre está bajo el del consenso (USD miles de MM)"))



def tablas_equipo():
    """Tablas cualitativas y de valoración (juicio del equipo y modelo), en el orden de ORDEN_TABLAS."""
    sys.path.insert(0, str(AQUI.parent / "valuacion"))
    import valor_meta
    V = valor_meta.precio_objetivo()
    P = valor_meta.pares()
    pr = V["pred"]

    def n(v, d=0):
        s_ = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return ("−" if v < 0 else "") + s_

    diferir("fuentes", "Fuentes primarias: documento, fecha y datos que respaldan",
            ["Documento", "Presentado", "Respalda (nota o página)"],
            [["10-K 2025 de Meta (acc. 0001628280-26-003942)", "29-01-2026", "Negocio, clientes (ninguno ≥10%), empleados y cobro (Item 1); riesgos (Item 1A, pp. 17-47); litigios (Item 3, pp. 51-57); ingresos por línea (R46)"],
             ["10-Q 3T26 (acc. 0001628280-26-066773)", "22-10-2026", "Balance (R2); bonos y vencimientos (R17, R53-54); Nota 8, p. 20: provisiones legales; Nota 10, pp. 21-28 (Nuevo México p. 22; fiscales p. 26); Nota 11, pp. 29-30: acciones y RSU; MD&A, pp. 47-48; acciones en portada (16-10-2026)"],
             ["10-Q 1T26 y 10-Q 3T25 (acc. 0001628280-26-028526 y -25-047240)", "30-04-2026 y 30-10-2025", "Beneficio tributario de USD 8.030 MM (Nota 10, p. 29; MD&A, p. 32) y cargo OBBBA de USD 15.930 MM (Nota 11, p. 29)"],
             ["Release 3T26, 8-K Anexo 99.1 (acc. 0001628280-26-066700)", "21-10-2026", "Cargo legal de USD 9.890 MM (p. 1 y 6); usuarios diarios, impresiones y precio por anuncio; guía de capex 2026"],
             ["Proxy DEF 14A 2026 (acc. 0001628280-26-025532) y 8-K de la junta (acc. 0001628280-26-039193)", "16-04-2026 y 27-05-2026", "Propiedad y voto (p. 64), directorio, remuneración; resultados de la votación"],
             ["424B5 (acc. 0001193125-26-436405 y -436410), 8-K (-438017, -450074, -458525 y 0001628280-26-075541) y FWP (-445646)", "28-10 a 23-11-2026", "Preferentes USD 14.375 MM al 6,50% (250 MM de depositarias y 37,5 MM de sobreasignación ejercida el 29-10); forward de 46 MM de acciones a USD 622,92; bonos de USD 15.000 MM y EUR 9.000 MM; venta continua clase C de ≈USD 60.000 MM postergada; S&P con perspectiva negativa"],
             ["10-K de Alphabet, Amazon, Reddit, Microsoft, Pinterest (acc. 0001506293-26-000021), Snap (-26-000013) y Trade Desk (-26-000014)", "2026", "Ingresos totales y publicitarios y margen de los comparables (Tablas de comparables y selección)"],
             ["Bloomberg, libro del equipo (META_Bloomberg_RC_VF)", "extracción 23-11-2026", "Estados financieros, consenso, múltiplos, insumos de la WACC y precios (la literatura de la sección 5.1 se cita en el texto)"],
             ["Método WACC de Bloomberg: Lei y Li (alojado por Bloomberg) y Cutler Center (Babson)", "—", "CAPM, beta 0,67/0,33, pesos de mercado, deuda después de impuestos (no es documentación oficial)"],
             ["Nasdaq y Damodaran", "01-12-2026", "Cierre de USD 597,60 del 23-11-2026 (Nasdaq, Historical Data); prima implícita de 4,62% (01-12-2026) y 4,41% (mes previo, sin fecha en el sitio)"],
             ["eMarketer, comunicado «Meta to Surpass Google in Digital Ad Revenues for First Time Ever»", "13-04-2026", "Ingresos publicitarios y cuotas 2026e, cifras netas (Figura {F:F21}; Tabla de comparables)"]],
            anchos=(6.4, 2.6, 8.6), tam=8, resaltar=(10,),
            nota="Las páginas son las impresas en cada documento cuando se pudieron leer; el resto se ubica por nota o página XBRL (R). Tipo de cambio: "
                 "BCE, 12-11-2026 (USD 1,1081 por euro).")
    diferir("decisiones", "Decisiones del equipo",
            ["ID", "Decisión", "Criterio adoptado", "Estado"],
            [["D08", "Fecha de los precios", "Cierre del lunes 23-11-2026: USD 597,60 (declarado)", "Definida"],
             ["D04", "Ponderación DCF / múltiplos", "Flujos impredecibles → 20% DCF y 80% múltiplos (predecibles: 50/50)", "Definida"],
             ["D09", "Comparables de valoración", "Google, Microsoft y Reddit: ≥2 de 3 criterios (Tabla de selección)", "Definida"],
             ["D02", "Tasa de descuento", "WACC del modelo (10,35%), sin métodos alternativos", "Definida; prima: Damodaran 4,41-4,62%"],
             ["D01", "Remuneración en acciones", "Costo de caja; acciones en circulación (sin doble conteo)", "Definida"],
             ["D05 / D06", "Puente de valor / acciones", "Sin arrendamientos; provisiones legales como deuda; 2.556 MM (10-Q)", "Definida"],
             ["D07", "3T26 e impuestos atípicos", "Reportado y ajustado; causas en los 10-Q", "Definida"],
             ["D11", "Preferentes, forward y bonos de oct-nov", "Neutros en el puente (caja = pasivo); sensibilidad en BPA 2027", "Definida"],
             ["D03", "Capex 2027-2030", "Consenso (2026 dentro de la guía); sin guía 2027", "Por aprobar"],
             ["D10", "Crecimiento perpetuo / RONIC", "3,5% y 15%; capex de largo plazo 24,15% de las ventas", "Por aprobar"]],
            anchos=(1.8, 4.2, 8.0, 3.6), tam=8, nota=None)
    diferir("conjeturas", "Conjeturas contrastables (no son hechos; efectos de a una, no aditivos; DCF base con SBC como costo)",
            ["ID", "Conjetura", "Postura", "Efecto", "Qué la refutaría"],
            [["C01", "La brecha con el consenso es de múltiplo: USD 843 = 22,7x el BPA 2027 (P/E de MSFT)", "En contra",
              "Obj. USD 784*", "P/E fwd de Meta > 20x sin alza del BPA"],
             ["C03", "El capex 2027-30 rendirá claramente sobre el WACC", "En contra", "+33 / −178", "Res. operacional 2027E < USD 90.000 MM"],
             ["C02", "El precio supone menos capex o más margen, no más crecimiento", "Neutral", "+98", "DCF a <5% del precio"],
             ["C06", "Margen de largo plazo 5 pp bajo consenso", "A favor", "−110", "Margen sin cargos ≥40% dos trimestres"],
             ["C04", "La baja es del múltiplo y puede revertir", "En contra", "+124*", "BPA 2027 cae >5% tras el 4T26"],
             ["C12", "El capex puede recortarse 20% (guía 2026 USD 135-145 mil MM; sin guía 2027)", "En contra", "+85", "Guía 2027 ≥ consenso"],
             ["C11", "El crecimiento superará al consenso en 15%", "En contra", "+75", "Un trimestre bajo consenso"],
             ["C08", "Más deuda y sin recompras elevan la beta", "A favor", "−69", "Flujo libre 2027E positivo"],
             ["C09", "El control del fundador justifica +0,5 pp de costo de capital", "A favor", "−50", "Sin descuento vs comparables"],
             ["C05", "Los costos legales siguen sobre su nivel histórico (G&A +USD 5.820 MM/año)", "A favor", "−21",
              "G&A trimestral sin cargos < USD 5.400 MM en 2027"],
             ["C07", "Reducir a la mitad la pérdida de RL agrega valor (guía 2027: ≈USD 15.000 MM, −20% vs LTM)", "En contra", "+35", "Pérdida trimestral ≥ USD 4.000 MM"],
             ["C10", "Contingencias no provisionadas de USD 30.300 MM se materializan", "A favor", "−12",
              "Fallo favorable en Nuevo México y sin pagos contingentes"]],
            anchos=(1.1, 6.6, 1.6, 1.9, 5.0), tam=8,
            nota="Efecto en USD por acción sobre el DCF de hoy (USD 500). *C01 es precio objetivo con 22,7x; C04 se mide contra el "
                 "precio (mediana propia de 19,6x). Postura respecto de la tesis «a USD 597,60 el precio no ofrece margen de "
                 "seguridad suficiente para comprar». Fuente: Meta_Datos_Graficos.xlsx, Modelo_DCF; 10-Q 3T26.")
    diferir("pestel", "PESTEL: el entorno favorece a los líderes digitales, con más regulación",
            ["Factor", "Qué ocurre", "Efecto en Meta"],
            [["Político", "Presión regulatoria sobre grandes plataformas en EE. UU. y la UE; situación de TikTok en EE. UU.", "Mixto: límites a adquisiciones; posible ganancia de audiencia"],
             ["Económico", "La inversión publicitaria sigue el ciclo; 56% de los ingresos fuera de EE. UU. y Canadá", "Ingresos sensibles al PIB y al dólar"],
             ["Social", "Más tiempo en video corto y mensajería; preocupación por menores y salud mental", "Uso alto; riesgo reputacional y legal"],
             ["Tecnológico", "IA generativa para segmentar y crear anuncios; cambios de privacidad en sistemas operativos", "Mejora el precio por anuncio; exige capex"],
             ["Ecológico", "Consumo de energía y agua de los centros de datos", "Costos y exigencias de reporte"],
             ["Legal", "10-Q 3T26, Nota 10: acuerdo con 52 fiscales (hasta USD 18.590 MM; ≈12.700 en cuotas por 10 años; 5.300 contingentes); Nuevo México: multa de 25.000 apelada; FTC antimonopolio: fallo favorable apelado; FTC, orden de consentimiento de 2020: audiencia del 12-11-2026, sin resolución al 06-12-2026; UE: multas de EUR 798 y 200 MM apeladas; DMA con costos de cumplimiento", "Multas y límites al uso de datos"]],
            anchos=(2.3, 9.0, 6.3), tam=8,
            nota="Fuente: 10-K 2025 de Meta (Item 1A, factores de riesgo); elaboración propia.")
    diferir("porter", "Cinco fuerzas de Porter: industria atractiva para quien tiene escala",
            ["Fuerza", "Intensidad", "Por qué"],
            [["Rivalidad entre competidores", "Alta", "Google, Amazon y ByteDance compiten por el mismo presupuesto; el anunciante mide retorno y cambia rápido"],
             ["Amenaza de nuevos entrantes", "Baja-media", "Efectos de red, datos propios y capex de IA son barreras; TikTok mostró que un formato nuevo puede entrar"],
             ["Poder de los compradores", "Baja", "Millones de anunciantes fragmentados que compran en una plataforma de autoservicio"],
             ["Poder de los proveedores", "Media-alta", "Apple y Google controlan sistemas operativos y tiendas; pocos proveedores de chips de IA"],
             ["Amenaza de sustitutos", "Media", "Televisión conectada, publicidad en tiendas en línea (retail media) y buscadores"]],
            anchos=(4.6, 2.2, 10.8), tam=8,
            nota="Cuota de las cuatro mayores: 70,1% (Meta 26,8%, Google 26,4%, Amazon 9,0%, ByteDance 7,9%; 2026e) "
                 "Fuente: eMarketer (13-04-2026), cifras netas; elaboración propia.")
    m, g, a = dict(P["META US Equity"]), P["GOOGL US Equity"], P["AMZN US Equity"]
    m["P/E fwd (x)"] = valor_meta.PRECIO / (626.42 / P["META US Equity"]["P/E fwd (x)"])          # al cierre del 23-11
    ebitda_fwd = P["META US Equity"]["EV actual (USD MM)"] / P["META US Equity"]["EV/EBITDA fwd (x)"]
    m["EV/EBITDA fwd (x)"] = (valor_meta.PRECIO * valor_meta.ACCIONES + 112095 + 2747 - 82449) / ebitda_fwd
    fila = lambda nombre, f, d=1: [nombre] + [n(f(x), d) for x in (m, g, a)] + ["n.d."]
    diferir("comparables", "Comparables: ratios clave y drivers de rentabilidad",
            ["", "Meta", "Google", "Amazon", "ByteDance"],
            [["Ingresos publicitarios 2026e (USD mil MM)", "243,5", "239,5", "82,1", "n.d."],
             ["Participación global 2026e (neta)", "26,8%", "26,4%", "9,0%", "7,9%"],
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
            nota="Bloomberg, hoja Pares (día de extracción); ingresos publicitarios y cuotas 2026e: eMarketer (13-04-2026), cifras netas. "
                 "ByteDance no cotiza. Drivers: 10-K 2025 de cada empresa.")
    diferir("seleccion", "Selección de comparables de valoración: criterio explícito (≥2 de 3)",
            ["Empresa", "Publicidad / ingresos", "Escala global", "Margen op. ≥20%", "Cumple", "P/E fwd", "EV/EBITDA fwd"],
            [["Google", "73% (10-K 2025)", "Sí", "Sí (32,0%)", "3/3", "18,3x", "12,1x"],
             ["Microsoft", "4,6% (solo búsqueda)", "Sí", "Sí (46,8%)", "2/3", "22,7x", "13,8x"],
             ["Reddit", "93,6% (10-K 2025)", "No", "Sí (20,1%)", "2/3", "11,9x", "7,2x"],
             ["Amazon", "9,6% (10-K 2025)", "Sí", "No (11,2%)", "1/3", "21,0x", "9,8x"],
             ["Pinterest", "Casi todo (10-K)", "No", "No (7,6%)", "1/3", "8,9x", "6,1x"],
             ["Snap", "87% (10-K 2025)", "No", "No (−9,0%)", "1/3", "7,6x", "5,9x"],
             ["Trade Desk", "Ad-tech (ingresos 2.896 MM)", "No", "Sí (20,3%)", "2/3", "n.d.", "n.d."],
             ["Mediana elegidos", "", "", "", "", "18,3x", "12,1x"],
             ["Valor por acción", "", "", "", "", "USD 682", "USD 689"]],
            anchos=(3.6, 3.6, 1.6, 2.2, 1.4, 1.5, 1.7), tam=8, resaltar=(8, 9),
            nota="Múltiplos de Bloomberg al 23-11-2026 (Pares y lista BLOOMBERG_PEERS). Publicidad / ingresos (10-K 2025): Alphabet 294.691 / 402.836, Amazon 68.635 / 716.924, Reddit 2.062 / 2.202; Microsoft: búsqueda 15.176 / 331.839 (FY jun-2026; sin LinkedIn ni Xbox).  Trade Desk cumple 2 de 3 (margen 20,3%), pero sus múltiplos no están extraídos. Sin Reddit, la mediana es 20,5x (USD 763).")
    diferir("vrio", "VRIO: la red de usuarios y los datos propios son la ventaja sostenible",
            ["Recurso o capacidad", "Valioso", "Raro", "Difícil de imitar", "Organizado", "Resultado", "Evidencia y límite"],
            [["Red de usuarios de Facebook, Instagram y WhatsApp", "Sí", "Sí", "Sí", "Sí", "Ventaja sostenible", "3.640 millones de usuarios diarios; crecimiento de 8% a 3%"],
             ["Datos propios e IA para ordenar contenido y anuncios", "Sí", "Sí", "Sí", "Sí", "Ventaja sostenible", "Precio +14% e impresiones +10% (3T26); depende de la señal de Apple y Google"],
             ["Capacidad financiera para invertir en IA", "Sí", "No", "—", "—", "Paridad", "Flujo operativo LTM USD 133.088 MM; capex USD 104.438 MM"],
             ["Talento e investigación en IA (modelos Llama)", "Sí", "No", "—", "—", "Paridad", "I+D (con RL): 28,5% de los ingresos en 2025"],
             ["Reality Labs (hardware de RV y RA)", "Incierto", "Sí", "No probado", "Sí", "Por demostrar", "0,9% de los ingresos; pérdida LTM USD 18.797 MM"],
             ["Control del fundador (horizonte largo)", "Sí", "Sí", "Sí", "Sí", "Ventaja con riesgo de gobierno", "60,8% del voto: sostiene apuestas largas y limita su corrección"]],
            anchos=(4.3, 1.2, 0.9, 1.4, 1.3, 2.1, 6.4), tam=8, nota="V: valioso; R: raro; I: difícil de imitar; O: organizado para explotarlo. Elaboración propia con datos de este informe.")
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
            anchos=(8.8, 8.8), tam=8, resaltar=(3,), nota="Elaboración propia con datos de Bloomberg y del 10-K 2025.")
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
                 "Zuckerberg tiene 99,8% de la clase B y prendó 12 MM de acciones clase B (≈2,1% del voto), al 01-04-2026.")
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
             ["Resultado: " + ("IMPREDECIBLE" if not pr["predecible"] else "PREDECIBLE"), "", "", "", "", "", ""]],
            anchos=[5.6] + [2.0] * 6, tam=8, resaltar=(8,),
            nota="Criterio del equipo: predecible si la desviación de la variación anual es < 25 pp, cae a lo más 1 año de 5 y no hay flujo negativo proyectado. Fuente: Bloomberg.")
    diferir("proyeccion", "Proyección base: el flujo libre recién es positivo desde 2029 (USD miles de millones)",
            ["", "2027E", "2028E", "2029E", "2030E", "2031E", "2032E", "2033E", "2034E", "2035E"],
            [["Ventas", "313,6", "375,3", "443,9", "505,8", "565,9", "621,2", "668,9", "706,3", "731,1"],
             ["Crecimiento", "—", "19,7%", "18,3%", "14,0%", "11,9%", "9,8%", "7,7%", "5,6%", "3,5%"],
             ["Margen operacional", "33,2%", "33,6%", "35,5%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%", "36,2%"],
             ["Capex", "218,9", "239,3", "230,4", "235,1", "237,7", "233,2", "221,3", "202,1", "176,6"],
             ["Flujo libre a la firma", "−77,0", "−53,3", "7,2", "40,8", "63,1", "88,5", "115,9", "144,2", "171,9"]],
            tam=8, anchos=[3.4] + [1.4] * 9,
            nota="2027-2030: consenso de Bloomberg (media); 2031-2035: convergencia del equipo (capex a 24,15% y D&A a 17% de las "
                 "ventas; tasa de impuestos 15,3%). Flujo con la remuneración en acciones como costo. " + FUENTE)
    diferir("wacc", "WACC con el método de Bloomberg (CAPM): 10,35%",
            ["Componente", "Valor", "Fuente o criterio"],
            [["Tasa libre de riesgo (UST 10 años)", "4,94%", "Bloomberg USGG10YR, 20-11-2026 (último dato antes del 23-11)"],
             ["Beta ajustada 5 años semanal vs S&P 500", "1,27", "Bloomberg BETA: 0,67 × beta bruta (1,40) + 0,33"],
             ["Prima de riesgo de mercado", "4,50%", "Equipo; Damodaran 4,62% (01-12) y 4,41% (mes previo)"],
             ["Costo del patrimonio (Ke)", "10,64%", "CAPM: 4,94% + 1,27 × 4,5%"],
             ["Costo de la deuda después de impuestos", "4,91%", "Bloomberg WACC (WACC_COST_DEBT) 5,80% × (1 − 15,3%)"],
             ["Peso de la deuda", "5,19%", "Valor de mercado: bonos 83.669 / (bonos + capitalización a USD 597,60)"],
             ["WACC", "10,35%", "Calculada en el modelo; sin métodos alternativos"],
             ["Crecimiento perpetuo nominal / RONIC", "3,5% / 15%", "Juicio del equipo; ROIC incremental 2023-LTM 15,7%"]],
            anchos=(6.5, 2.2, 8.9), resaltar=(7,))
    diferir("dcf_inverso", "DCF inverso: qué hay que creer para justificar USD 597,60 (una variable a la vez)",
            ["Variable", "Base", "Implícito en el precio", "Implícito en el objetivo de consenso (USD 843)"],
            [["WACC", "10,35%", "9,53%", "8,15%"], ["Margen operacional (todos los años)", "Consenso", "+4,4 pp", "+15,6 pp"],
             ["Capex 2027-2030 vs consenso", "1,00x", "0,77x", "—"], ["Crecimiento 2027-2030 vs consenso", "1,00x", "1,19x", "1,58x"],
             ["Crecimiento perpetuo", "3,5%", "5,3%", "—"], ["RONIC", "15%", "57%", "—"]],
            anchos=(5.5, 2.4, 3.6, 5.6), nota="Resuelto por bisección sobre el Modelo_DCF corregido. " + FUENTE)
    diferir("sensibilidad", "Sensibilidad del precio objetivo (20% DCF y 80% múltiplos): el set de comparables decide",
            ["Cambio (uno a la vez)", "Precio objetivo", "vs USD 597,60", "Recomendación"],
            [["Base (Google, Microsoft y Reddit; 20/80)", "USD 656", "+9,8%", "Mantener"],
             ["Prima de riesgo 3,5%", "USD 688", "+15,2%", "Comprar (límite)"],
             ["Prima de riesgo 5,5%", "USD 634", "+6,0%", "Mantener"],
             ["Escenario bajista del DCF", "USD 607", "+1,6%", "Mantener"],
             ["Escenario alcista del DCF", "USD 706", "+18,2%", "Comprar"],
             ["Comparables: Google y Amazon", "USD 696", "+16,4%", "Comprar"],
             ["Comparables: Google y Microsoft (sin Reddit)", "USD 720", "+20,5%", "Comprar"],
             ["Cinco pares originales (mediana: Google, 18,3x)", "USD 656", "+9,8%", "Mantener"],
             ["Preferentes y forward (BPA 2027 −2,7%)", "USD 641", "+7,3%", "Mantener"],
             ["P/E de comparables −20% (14,7x)", "USD 547", "−8,5%", "Mantener"],
             ["Ponderación 50/50 (o por inversa de varianza)", "USD 617", "+3,2%", "Mantener"],
             ["Solo DCF (100%)", "USD 551", "−7,8%", "Mantener"],
             ["Solo múltiplos (100%)", "USD 682", "+14,2%", "Mantener"]],
            anchos=(7, 3, 2.5, 3.5), resaltar=(1,),
            nota="Cifras por acción anteriores al dividendo de acciones clase C (equivale a un split 2:1; pospuesto por litigio, juicio desde el 19-04-2027). Bandas: Comprar sobre +15%, Vender bajo −15%; Comprar exige un P/E de comparables sobre 19,4x y Vender bajo 13,4x. "
                 "Escenario bajista: crecimiento ×0,85, margen −4 pp, capex ×1,10, RONIC 12%, g 3,0%; alcista: ×1,10, +3 pp, ×0,85, "
                 "20%, 3,5%. " + FUENTE)
    diferir("riesgos", "Riesgos priorizados: transmisión, impacto y mitigación",
            ["Riesgo", "Cómo se transmite", "Prob.", "Efecto DCF / P. obj.", "Mitigación y exposición remanente"],
            [["**R1 (principal)** El capex no rinde sobre el WACC, baja el flujo y sube la deuda", "Margen −5,8 pp, BPA −17,5%; flujo libre de −USD 93.453 MM hasta 2028; necesidad de USD 59.000-89.000 MM", "Media",
              "−178 / USD 521", "Caja USD 82.449 MM y USD 68.000 MM levantados en oct-nov. Persiste: dependencia del mercado y rating"],
             ["R0 Compresión del múltiplo de comparables (−20%)", "80% del objetivo depende del P/E de comparables", "Media", "— / USD 547",
              "Ninguna propia: depende del mercado. Persiste completa"],
             ["R2 Margen estructural 5 pp bajo consenso", "Costo de ingresos y D&A crecientes; baja el BPA", "Media", "−110 / USD 549",
              "Eficiencia en IA y precio por anuncio. Persiste: depreciación comprometida"],
             ["R4 Más deuda y sin recompras (beta 1,44)", "Flujo negativo 2026-28: mayor riesgo percibido", "Media", "−69 / USD 641",
              "Rating AA- (perspectiva negativa), bonos sin restricciones, 88% vence después de 2030"],
             ["R5 Gobierno: control del fundador", "60,8% del voto; prima de 0,5 pp", "Baja", "−50 / USD 645",
              "Directorio con 11 independientes. Persiste: control"],
             ["R3 Costos legales recurrentes", "G&A sin cargos +USD 5.820 MM al año; baja el BPA 5%", "Media", "−21 / USD 624", "Provisiones de USD 19.881 MM ya restadas"],
             ["R7 Autarquía y aranceles (político)", "Capex +15% y crecimiento ×0,90", "Baja", "−106 / USD 623",
              "Ninguna propia; supuestos del equipo. Persiste completa"],
             ["R6 Contingencias no provisionadas", "USD 5.300 MM contingentes + parte no provisionada de la multa de USD 25.000 MM (apelación)", "Media", "−12 / USD 653",
              "Apelación; cota superior (posible doble conteo con los 19.881)"]],
            anchos=(3.8, 3.9, 1.3, 2.6, 6.0), tam=8,
            nota="Mitigaciones: juicio del equipo; el 10-K 2025 solo declara diálogo con reguladores por el DMA y el GDPR (pp. 17 y 40). " + FUENTE)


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
            nota="Negativo = caja neta. Fuente: Bloomberg, "
                 "EEFF_Anual y EEFF_Trim; elaboración propia.")

    # análisis horizontal de deuda y liquidez (saldos a fin de año y 3T26; flujos FY y LTM)
    g = lambda k, ltm=False: A[k] + [T[k][1 if ltm else 0]]
    caja2 = [x + y for x, y in zip(g("Caja y equivalentes"), g("Inversiones de corto plazo"))]
    arr = [x + y for x, y in zip(g("Arrendamiento operativo — corto plazo"), g("Arrendamiento operativo — largo plazo"))]
    dtot = g("Deuda total (Bloomberg)")
    dfin = [d - r for d, r in zip(dtot, arr)]
    dfin[-1] += 2747                       # 3T26: bonos corrientes que Bloomberg omite (10-Q 3T26, R53)
    dtot = list(dtot); dtot[-1] += 2747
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
                 "intereses. Activos, pasivos corrientes y vencimientos: Tabla de liquidez. Fuente: Bloomberg, EEFF_Anual y EEFF_Trim; "
                 "elaboración propia.")
    diferir("liquidez", "Liquidez al 3T26: holgada, pero menor que a fines de 2025",
            ["USD millones", "31-12-2025", "30-09-2026"],
            [["Caja y equivalentes", "35.873", "11.222"], ["Valores negociables", "45.719", "71.227"],
             ["Cuentas por cobrar", "19.769", "22.716"], ["Activo corriente", "108.722", "119.900"],
             ["Cuentas por pagar", "8.894", "19.097"], ["Gastos devengados y otros (incl. provisiones legales)", "30.729", "41.392"],
             ["Pasivo corriente", "41.836", "63.011"], ["Capital de trabajo", "66.886", "56.889"],
             ["Razón corriente (x)", "2,60", "1,90"], ["Prueba ácida (x)", "2,42", "1,67"], ["Razón de caja (x)", "1,95", "1,31"],
             ["Vencimientos de bonos 2027 / 2028 / 2029 / 2030 / después", "", "2.750 / 1.500 / 1.000 / 5.000 / 73.750"]],
            anchos=(8.2, 3.2, 5.2), tam=8, resaltar=(9, 10),
            nota="Fuente: 10-Q 3T26 (accesión 0001628280-26-066773, 22-10-2026), balance (R2) y nota de deuda (R53-R54). Prueba ácida = "
                 "(caja + valores + cuentas por cobrar) / pasivo corriente.")
    sys.path.insert(0, str(AQUI.parent / "valuacion"))
    import riesgo_capex
    R = riesgo_capex.calcular()
    L_ = R["liq"]
    diferir("estres", "Prueba de liquidez 4T26-2028: lo levantado en oct-nov cubre el caso base (USD millones)",
            ["", "Base", "Adverso (cota superior)"],
            [["Caja y valores al 30-09-2026", n(R["caja"]), n(R["caja"])],
             ["Flujo libre de consenso 4T26-2028 (−19.266; −50.587; −23.600)", n(R["fcf_acum"]), n(R["fcf_acum"])],
             ["Dividendos (5.398 al año), vencimientos 2027-28 (4.250) y provisiones legales cp (11.577)", n(-(R["div"] + R["venc"] + R["legal"])), n(-(R["div"] + R["venc"] + R["legal"]))],
             ["Multa de Nuevo México y contingentes (completos; parte ya está provisionada)", "0", n(-(R["nm"] + R["contingente"]))],
             ["Caja al cierre de 2028 sin lo levantado en oct-nov", n(L_["base"]["caja_sin_fin"]), n(L_["adverso"]["caja_sin_fin"])],
             ["Preferentes al 6,50% (287,5 MM × USD 50, neto de comisiones) menos dividendos 2027-28", n(R["preferentes_neto"] - 2 * R["div_pref"]), n(R["preferentes_neto"] - 2 * R["div_pref"])],
             ["Venta a plazo de 46 MM de acciones a ≈USD 622,92 (liquida a más tardar el 19-11-2027)", n(R["forward_monto"]), n(R["forward_monto"])],
             ["Bonos de noviembre: USD 15.000 MM y EUR 9.000 MM (BCE: 1,1081)", n(R["bonos_nov"]), n(R["bonos_nov"])],
                          ["Caja al cierre de 2028 con lo levantado", n(L_["base"]["caja_final"]), n(L_["adverso"]["caja_final"])],
             ["Financiamiento adicional para mantener USD 20.000 MM de caja: sin / con lo levantado",
              n(L_["base"]["deuda_nueva_sin_fin"]) + " / " + n(L_["base"]["deuda_nueva"]),
              n(L_["adverso"]["deuda_nueva_sin_fin"]) + " / " + n(L_["adverso"]["deuda_nueva"])],
             ["Deuda financiera resultante (incluye bonos de noviembre)", n(L_["base"]["deuda_total"]), n(L_["adverso"]["deuda_total"])],
             ["Deuda / EBITDA LTM: sin / con las preferentes (hoy 0,8x)",
              n(L_["base"]["x_ebitda"], 2) + "x / " + n(L_["base"]["x_ebitda_con_pref"], 2) + "x",
              n(L_["adverso"]["x_ebitda"], 2) + "x / " + n(L_["adverso"]["x_ebitda_con_pref"], 2) + "x"]],
            anchos=(9.6, 3.4, 4.6), tam=8, resaltar=(10, 12),
            nota="Supuestos del equipo: sin recompras, dividendo constante, caja mínima de USD 20.000 MM, EBITDA constante. Verificado: "
                 "preferentes USD 14.375 MM (con sobreasignación), forward de 46 MM de acciones, "
                 "bonos (euros al tipo del BCE del 12-11-2026). No incluye la venta continua de acciones clase C (≈USD 60.000 MM, "
                 "postergada) ni compromisos no cancelables (USD 454.520 MM; 121.410 en 2027, en parte en el capex de consenso; 10-Q Nota 10). "
                 "Cálculo: meta/valuacion/riesgo_capex.py.")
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
            anchos=[5.6] + [2.0] * 6, tam=8, resaltar=(4,),
            nota="Saldos de cierre. La utilidad LTM incluye beneficios tributarios atípicos (tasa efectiva 4,6%). Fuente: Bloomberg; elaboración propia.")


def main(salida=SALIDA):
    base()
    pie_pagina()
    portada()
    resumen(); negocio(); industria(); financiero(); valuacion(); riesgos(); anexos()
    doc.save(salida)
    print("guardado", salida, "·", nfig[0], "figuras ·", ntab[0], "tablas")


if __name__ == "__main__":
    main(*[a for a in sys.argv[1:2] if not a.startswith("--")])
