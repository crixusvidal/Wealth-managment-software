"""Arma el borrador del informe de Meta (Word) con el formato de la pauta del curso.

Pauta: Times New Roman 12, interlineado 1,5, márgenes 2,5 cm, 10 páginas de contenido + 5 de anexos; portada con
universidad, título, asignatura, semestre, estudiantes, profesor, ayudante, fecha y rúbrica.

Cifras: modelos/Meta_Datos_Graficos.xlsx (hojas Fig_*, Res_*, Precio_Objetivo), valuacion/valor_meta.py y los 10-K citados.
Entregables: informe/vigente/ (versión actual) e informe/anterior/ (penúltima).
Lo pendiente va en amarillo entre [[...]]; **texto** sale en negrita.

Dos formatos con el mismo contenido:
  python3 armar_borrador.py           → formato de la pauta (Times 12, 1,5)          Meta_Informe_Borrador_v1.docx
  python3 armar_borrador.py --cfa     → formato CFA: texto 60% a la izquierda y
                                        gráficos 40% a la derecha, junto a su cita   vigente/Meta_Informe_CFA_v4.docx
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
SALIDA = AQUI / "vigente" / ("Meta_Informe_CFA_v4.docx" if CFA else "Meta_Informe_Pauta_v4.docx")
IZQ, DER = Cm(11.3), Cm(7.29)          # CFA: columna de texto (~60%) y de gráficos (~40%) sobre 18,59 cm útiles
ANCHO_FIG_CFA = Inches(2.5)
AZUL = RGBColor(0x00, 0x64, 0xE0)
FUENTE = "Fuente: Bloomberg; precios al lunes 23-11-2026; elaboración propia. USD nominales."
REGLA_FECHA = ("Regla de fechas: todos los precios, capitalizaciones y múltiplos están al lunes 23-11-2026. La tasa del "
               "Tesoro y las betas usan el último dato disponible (viernes 20-11-2026) y los estados financieros llegan al "
               "3T26 (30-09-2026). El DCF descuenta desde el 20-11-2026; llevarlo al 23-11 cambia el valor en menos de 0,1% "
               "(USD 0,4 por acción), por lo que no se ajusta.")

doc = Document()
nfig = [0]
ntab = [0]
# Tablas: todas van en Anexos, numeradas en el orden de su primera cita en el texto ({T:clave} en el texto).
ORDEN_TABLAS = ["decisiones", "fuentes", "conjeturas", "pestel", "porter", "comparables", "vrio", "foda", "gobierno",
                "resultados", "flujo", "horizontal", "liquidez", "dupont", "proyeccion", "predictibilidad",
                "wacc", "seleccion", "sensibilidad", "dcf_inverso", "riesgos", "estres"]
TNUM = {k: i + 1 for i, k in enumerate(ORDEN_TABLAS)}
PEND = {}
LIBRO_BBG = AQUI.parent / "modelos" / "META_Bloomberg_RC_VF.xlsx"
FNUM = {k: i + 1 for i, k in enumerate(['F01', 'F05', 'F21', 'F24', 'F04', 'F22', 'F26', 'F13', 'F07', 'F03', 'F25', 'F08', 'F16', 'F23', 'R09', 'F28', 'F27', 'F12', 'F19', 'F18'])}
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


def figuras(*pares):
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
            q.add_run().add_picture(str(FIGS / f"{archivo}.png"), width=ANCHO_FIG_CFA)
            q = der.add_paragraph(); q.paragraph_format.line_spacing = 1.0
            runs(q, FUENTE, tam=7)
        return nfig[0]
    ancho = (Inches(2.55) if CFA else Inches(3.0)) if len(pares) == 2 else Inches(3.4)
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
    rr = h.add_run("Meta Platforms, Inc. (META US) · Análisis fundamental · " + ("BORRADOR v4 (formato CFA)" if CFA else "BORRADOR v4"))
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
             ("Objetivo de consenso", "USD 843 (+34,5%)"), ("Compra / mantener / venta", "73 / 6 / 1"),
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
    par("**Recomendamos MANTENER Meta Platforms (META US) con un precio objetivo a 12 meses de USD 656, 9,8% sobre el "
        "cierre de USD 597,60 del lunes 23-11-2026**, fecha a la que ajustamos todos los precios del informe (regla del "
        "equipo; Anexo, Tabla {T:decisiones}). El horizonte es de 12 meses, al 23-11-2027. El precio objetivo pondera 20% "
        "nuestro DCF de flujo libre a la firma llevado a 12 meses (USD 551) y 80% el P/E forward mediano de los comparables "
        "Google, Microsoft y Reddit (18,3x) aplicado a la utilidad por acción de consenso de 2027 (USD 682). Usamos 20/80 "
        "porque el flujo libre de Meta es impredecible: cayó en tres de los últimos cinco años y el consenso lo espera "
        "negativo entre 2026 y 2028. Con bandas de ±15%, un alza de 9,8% queda en la zona de Mantener (Figura {F:F01}; fuentes primarias en Anexo, Tabla {T:fuentes}).")
    figuras(("F01", "El precio objetivo (USD 656) queda 9,8% sobre el precio"),
            ("F05", "El objetivo queda entre el DCF y los múltiplos; el consenso queda muy arriba"))
    par("**Escenarios de la Figura {F:F01}** (cambian cinco supuestos del DCF a la vez frente a la base de USD 500): el bajista "
        "(USD 279) aplica crecimiento del consenso ×0,85, margen −4 pp, capex +10%, retorno sobre capital nuevo de 12% y "
        "crecimiento perpetuo de 3,0%; el alcista (USD 727), ×1,10, +3 pp, capex −15%, 20% y 3,5%. Sin probabilidades asignadas.")
    par("**Tesis.** Meta es líder del mercado publicitario mundial (26,8% de participación estimada para 2026, a la par de "
        "Google) y su negocio es más rentable que el de sus comparables: margen operacional de 41,4% y ROIC de 24,0% en "
        "2025. Aun así transa a 16,2 veces la utilidad esperada, bajo las 18,3 veces de sus comparables, porque el ciclo de "
        "inversión en IA consume la caja (capex LTM de USD 104.438 millones; USD 218.930 millones esperados para 2027) y "
        "porque enfrenta una exposición legal creciente: en el 3T26 registró un cargo de USD 9.890 millones por el acuerdo "
        "con 52 fiscales estatales y en octubre un tribunal de Nuevo México le impuso una multa de USD 25.000 millones, que "
        "apelará. Entre octubre y noviembre levantó USD 66.000 millones con preferentes, acciones a plazo y bonos (§4.3). **Compartimos** con el mercado la calidad del negocio; **cuestionamos** el precio "
        "objetivo de consenso de USD 843 (+41%), que equivale a 22,7 veces la utilidad de 2027, el múltiplo de Microsoft y no "
        "el de Google.")
    par("**Dos métodos, una misma conclusión.** El DCF a 12 meses (USD 551, −7,8%) y los múltiplos (USD 682, +14,2%) "
        "quedan, cada uno por separado, dentro de la banda de Mantener. El DCF marca el piso: con supuestos de consenso y la "
        "remuneración en acciones como costo, el ciclo de capex no crea valor suficiente para justificar el precio. Los "
        "múltiplos marcan el techo: Meta debería transar al menos como Google. Que ambos coincidan en la recomendación es el "
        "argumento central de la tesis (Figura {F:F05}; Anexo, Tabla {T:decisiones}).")
    par("**Qué acercaría la acción al precio objetivo** (cada uno es una conjetura contrastable, no un hecho; "
        "Anexo, Tabla {T:conjeturas}):")
    vinetas(["Resultados del 4T26 (28-01-2027) con guía de capex 2027 bajo el consenso: un recorte de 20% sin perder "
             "crecimiento subiría el precio objetivo a USD 675.",
             "Que no se repitan cargos legales como el del 3T26: sin él, el margen operacional del trimestre habría sido 35,4% y no 20,1%.",
             "Cierre del descuento frente a sus comparables: el P/E forward de Meta cayó de 19,6x a 16,2x en 12 meses "
             "mientras la utilidad esperada subía."])
    par("**Qué nos haría revisar la recomendación:** como 80% del valor viene de los múltiplos, pasaríamos a COMPRAR si el "
        "P/E forward mediano de los comparables sube sobre 19,4x (hoy 18,3x), por ejemplo si se usan solo Google y "
        "Microsoft (USD 720), y a VENDER si cae bajo 13,4x. Si la prima de riesgo validada fuera 3,5%, el objetivo subiría "
        "a USD 688 (+15,2%, en el límite de Comprar).")

def industria():
    h1("2. Industria y posicionamiento competitivo")
    par("Seguimos un enfoque **top-down**: primero el entorno (PESTEL), luego la estructura de la industria (Porter y "
        "participación de mercado) y al final la posición de Meta frente a sus comparables. Comparamos cuatro empresas: "
        "Meta, Google (Alphabet), Amazon y ByteDance (TikTok y Douyin). ByteDance no cotiza en bolsa y no publica estados "
        "financieros auditados, por lo que solo entra en la participación de mercado.")
    h2("2.1 Entorno (PESTEL)")
    par("El entorno favorece a los grandes actores digitales, pero con más regulación (Anexo, Tabla {T:pestel}). Lo **político "
        "y legal** pesa más: leyes de competencia y de mercados digitales en EE. UU. y Europa, normas de privacidad y protección "
        "de menores, y la situación regulatoria de TikTok en EE. UU. (Anexo, Tabla {T:pestel}) [[estado de TikTok no verificado]]. Lo **económico** liga la inversión publicitaria al ciclo y al dólar (56% de los "
        "ingresos de Meta viene de fuera de EE. UU. y Canadá). Lo **tecnológico** es el principal motor: la IA mejora la "
        "segmentación y la medición de anuncios, pero exige inversiones en centros de datos que también elevan el consumo de "
        "energía (factor **ecológico**).")
    h2("2.2 Tamaño, estructura y crecimiento")
    par("Para 2026 se estiman ingresos publicitarios netos de USD 243,5 mil millones para Meta, USD 239,5 mil millones para "
        "Google y USD 82,1 mil millones para Amazon, con participaciones globales de 26,8%, 26,4% y 9,0%; ByteDance tendría "
        "7,9% (TikTok 4,8% y Douyin 3,1%) (Figura {F:F21}) [[fuente oficial de estas cifras: no verificada]]. Las cifras "
        "implican un mercado cercano a USD 910 mil millones. Las cuatro empresas concentran 70,1% del mercado y el índice "
        "Herfindahl de ese grupo es de unos 1.560 puntos, una industria moderadamente concentrada y dominada por dos líderes. "
        "Entre los tres comparables que cotizan, la participación de Meta en los ingresos publicitarios subió de 32% en "
        "2019 a 35% en 2025 y la de Amazon de 6% a 12%, mientras la de Google bajó de 62% a 53% (Figura {F:F24}). En índice, los ingresos publicitarios del grupo pasaron de 39 en 2019 a 100 en 2025. Si cada una mantuviera su crecimiento anual de 2023-2025 (Meta 21,9%, Google 11,3% y Amazon 21,0%), en "
        "2030 el índice llegaría a 216 y Meta tendría 44% del grupo, Google 42% y Amazon 15%; es una proyección del equipo, "
        "no un dato. Estas cifras son "
        "brutas (Google incluye lo que paga a los sitios de su red), por eso difieren de las participaciones netas de la "
        "Figura {F:F21}. "
        "El consenso espera que Meta crezca 27,8% en 2026 y 22,1% en 2027, sobre Amazon (15,6% y 15,8%) (Figura {F:F04}) "
        "[[revisar Google: el salto de 7,8% a 31,3% puede ser un efecto de la extracción]].")
    figuras(("F21", "Meta y Google concentran 53% del mercado publicitario global (participación 2026e)"),
            ("F24", "Ingresos publicitarios de los comparables (total 2025 = 100): el grupo se duplica a 2030E y Meta llega a 44%"),
            ("F04", "Meta crecería 27,8% en 2026, sobre Amazon y Google (crecimiento de ventas, %)"))
    h2("2.3 Fuerzas competitivas (Porter)")
    par("La industria es atractiva para quien tiene escala (Anexo, Tabla {T:porter}). La **rivalidad es alta**: los "
        "anunciantes mueven presupuesto entre plataformas según el retorno medido. La **amenaza de entrada es baja a media**: "
        "los efectos de red y los datos propios son barreras altas, aunque TikTok mostró que un formato nuevo puede ganar "
        "audiencia rápido. El **poder de los compradores es bajo**, porque millones de anunciantes compran en una plataforma de autoservicio; el de "
        "los **proveedores es medio-alto**: los dueños de los sistemas operativos móviles (Apple y Google) controlan la señal "
        "de datos y la distribución, y pocos fabricantes proveen los chips de IA. Los **sustitutos** (televisión conectada, "
        "publicidad en tiendas en línea) son una amenaza media.")
    h2("2.4 Comparables y drivers de rentabilidad")
    par("Meta tiene el mayor margen operacional (41,4%) y el mayor ROIC (24,0%) del grupo, y casi no tiene deuda neta "
        "(0,03 veces el EBITDA), pero es la que más invierte: su capex equivale a 35% de las ventas, frente a 23% en Google y "
        "18% en Amazon (Figura {F:F22}; Anexo, Tabla {T:comparables}). Los drivers de rentabilidad difieren: en **Meta**, el precio "
        "por anuncio y las impresiones en sus aplicaciones, con un costo casi fijo por usuario; en **Google**, la publicidad "
        "en el buscador y YouTube, más el crecimiento de Google Cloud; en **Amazon**, la nube (AWS) y la publicidad dentro de su "
        "tienda, que se suman a un comercio minorista de margen bajo; en **ByteDance**, el video corto y el comercio dentro "
        "de la aplicación. **Conclusión:** con crecimiento y "
        "rentabilidad sobre sus comparables, Meta está en condiciones de **mantener o ganar participación**; el riesgo está "
        "en el costo de sostenerla (capex), no en la demanda.")
    figuras(("F22", "Meta lidera en margen y ROIC, pero invierte más y transa con descuento en P/E"),
            ("F26", "Meta es la menos diversificada: 98% de sus ingresos de 2025 viene de publicidad"))
    par("**Diversificación.** Meta es la menos diversificada del grupo: la publicidad fue 97,6% de sus ingresos de 2025, "
        "frente a 73,1% en Alphabet (buscador 55,7%, Google Cloud 14,6%, suscripciones y dispositivos 11,9%) y 9,6% en "
        "Amazon (tiendas en línea 37,6%, servicios a vendedores 24,0%, AWS 18,0%) (Figura {F:F26}). "
        "Con el índice Herfindahl de sus líneas de ingreso, Meta equivale a 1,0 negocios, Alphabet a 2,8 y Amazon a 4,1. "
        "La concentración explica parte del descuento: un shock publicitario afecta casi todos los ingresos de Meta.")


def negocio():
    h1("3. Descripción del negocio")
    par("Meta reporta dos segmentos. **Family of Apps** (FoA: Facebook, Instagram, Messenger, Meta AI, "
        "Threads y WhatsApp) conecta personas y comunidades, descubre contenido y ayuda a crecer a los negocios; casi todos sus "
        "ingresos vienen de la venta de publicidad. **Reality Labs** (RL) vende Quest, la tienda Horizon y gafas con IA. Ningún "
        "cliente representó 10% o más de los ingresos ni de las cuentas por cobrar. Al 31-12-2025 tenía 78.865 empleados.")
    par("En los últimos doce meses (LTM, 4T25-3T26) Meta ingresó USD 241.606 millones, 27,5% más que el periodo previo. "
        "**La publicidad aporta 97,5%**; otros ingresos de FoA (mensajería de negocios, pagos) pesan 1,6% y crecen 65%, y RL "
        "solo 0,9% (Figura {F:F26}). FoA generó USD 98.177 millones de resultado operacional LTM y RL perdió USD 18.797 millones, "
        "19% de lo que gana FoA (Anexo, Figura {F:F19}). EE. UU. y Canadá concentran 44% de los ingresos y crecen 32%; Europa aporta "
        "23%, Asia-Pacífico 19% y el resto del mundo 14% (Figura {F:F13}). ")
    figuras(("F13", "EE. UU. y Canadá aportan 44% de los ingresos y crecen 32% (USD miles de MM)"),)
    par("**Cómo cobra y qué determina el margen.** Vende publicidad con una plataforma de autoservicio y una fuerza de "
        "ventas, y cobra por impresiones entregadas o por acciones, como los clics; el ingreso depende de las impresiones y del precio por "
        "anuncio, que en el 3T26 subieron 10% y 14%, con 3.640 millones de usuarios diarios (+3%). Los "
        "costos principales son el costo de ingresos (centros de datos y depreciación; 20,7% de las ventas en el 3T26), "
        "investigación y desarrollo (31%, incluida RL), ventas y marketing (5%) y gastos generales (que incluyen costos "
        "legales). El margen depende del precio por anuncio, de la depreciación que dejará el capex (ya 4,2 veces la "
        "depreciación) y de las pérdidas de RL.")
    h2("3.1 Recursos y posición estratégica (VRIO y FODA)")
    par("Según el análisis VRIO (Anexo, Tabla {T:vrio}), la ventaja sostenible de Meta descansa en dos recursos: la red de "
        "usuarios de sus aplicaciones y los datos propios con que su IA ordena contenido y anuncios. Ambos son valiosos, raros, "
        "difíciles de imitar y bien explotados. La capacidad financiera y el talento en IA solo dan paridad (Google, Amazon y "
        "Microsoft también los tienen) y Reality Labs aún no demuestra valor. El FODA (Anexo, Tabla {T:foda}) resume la "
        "tensión central: **fortalezas** de escala y rentabilidad frente a la **debilidad** de depender 97,5% de la publicidad, "
        "con **oportunidades** en mensajería e IA y **amenazas** regulatorias y competitivas.")
    h2("3.2 Gerencia y directorio")
    par("Mark Zuckerberg, fundador, es presidente del directorio desde 2012 y CEO desde 2004. Controla 60,8% del poder de "
        "voto a través de 99,8% de las acciones clase B (10 votos por acción), por lo que Meta es una «controlled company» "
        "según las reglas de Nasdaq (Anexo, Tabla {T:gobierno}). El equipo ejecutivo es estable: Olivan "
        "(COO), Li (CFO) y Bosworth (CTO) desde 2022, Cox (CPO) desde 2020; en 2026 se sumaron Dina Powell McCormick "
        "(presidenta y vicepresidenta del directorio) y C.J. Mahoney (director legal). El directorio tiene 12 miembros, 11 "
        "independientes, y Robert Kimmitt es el director líder. En la junta del 27-05-2026 se eligieron los 12 nominados y se "
        "rechazó la propuesta sobre la estructura dual (1.313 millones de votos a favor y 3.648 millones en contra).")
    par("**Evaluación.** El control del fundador permite sostener apuestas de largo plazo, como el capex en IA y Reality Labs, "
        "pero limita la capacidad de los accionistas minoritarios de corregirlas: es la base de la conjetura C09. La "
        "remuneración del CEO (USD 25,1 millones en 2025) es casi toda seguridad personal; la de los demás ejecutivos (USD "
        "20-25 millones) es mayoritariamente en acciones, lo que alinea incentivos pero suma a la que restamos del flujo. El "
        "voto consultivo obtuvo cerca de 89%. No hay 8-K Item 5.02 posteriores al 16-04-2026.")


def financiero():
    h1("4. Análisis financiero")
    h2("4.1 Ingresos, márgenes y utilidad")
    par("Los ingresos pasaron de USD 70.697 millones en 2019 a USD 241.606 millones en el LTM, 3,4 veces. El margen "
        "operacional cayó a 24,8% en 2022 (caída de la publicidad y fuerte gasto en RL), se recuperó hasta 42,2% en 2024 y "
        "41,4% en 2025, y bajó a 32,9% en el LTM (Figura {F:F07}; estado de resultados en Anexo, Tabla {T:resultados}). La caída se "
        "concentra en los dos últimos trimestres: el margen del 3T26 fue 20,1%, frente a 40,1% un año antes (Figura {F:F03}).")
    figuras(("F07", "Los ingresos se multiplican por 3,4 desde 2019; el margen LTM cae a 32,9%"),
            ("F03", "El margen cae a 20,1% en el 3T26: el G&A sube a 23% de las ventas (%)"),
            ("F25", "El margen bruto se mantiene cerca de 81%; la caída está bajo la utilidad bruta"))
    par("**Márgenes.** El margen bruto se mantiene estable, entre 78% y 82% desde 2019 (81% en el LTM), por lo que el "
        "deterioro no viene del precio de los anuncios sino de los gastos operativos y la depreciación: el margen EBITDA bajó "
        "de 52% en 2025 a 43% en el LTM y el operacional de 41% a 33%, o 37% sin el cargo legal del 3T26 (Figura {F:F25}).")
    par("**Recurrente versus extraordinario.** Separamos tres partidas discretas identificadas en los 10-Q. (i) El G&A del "
        "3T26 (USD 14.857 millones) incluye un cargo de USD 9.890 millones (11.890 en nueve meses) por el acuerdo de agosto de 2026 con 52 fiscales "
        "estatales de EE. UU. por litigios de salud mental adolescente, que prevé pagos de hasta USD 18.590 millones. Sin el cargo, el resultado operacional del 3T26 habría sido USD 22.880 "
        "millones (margen de 35,4% frente a 20,1%) y la tasa efectiva 17%. Tratamos el monto como extraordinario, pero no la "
        "exposición: quedan USD 5.300 millones contingentes no provisionados y una multa de USD 25.000 millones del caso de "
        "Nuevo México, ordenada el 21-10-2026 y en apelación, que llevamos a riesgos; las provisiones "
        "legales ya registradas (USD 19.881 millones) se restan como deuda en la valuación. (ii) En el 3T25 "
        "Meta registró un cargo tributario de USD 15.930 millones por la ley OBBBA. (iii) En el "
        "1T26 registró un beneficio de USD 8.030 millones por el alivio del impuesto mínimo corporativo; sin él su tasa habría "
        "sido 14%. Ambos efectos tributarios son no recurrentes: sin ellos, el "
        "promedio de cinco años de la tasa efectiva es 15,3% y no 19,0% (la empresa espera 15-17% en el 4T26). La parte estructural del deterioro del margen es el "
        "costo de ingresos, que subió de 18,0% a 20,7% de las ventas por la mayor depreciación.")
    h2("4.2 Generación de caja")
    par("El flujo operativo LTM fue USD 133.088 millones, pero el capex se triplicó, de USD 37.256 millones en 2024 a "
        "USD 104.438 millones, y el flujo libre bajó a USD 28.650 millones. El consenso proyecta capex de USD 139.369 millones "
        "en 2026 y USD 218.930 millones en 2027, con flujo libre negativo en ambos años (Figura {F:F08}; Anexo, Tabla {T:flujo}). El de 2026 está dentro de la guía de la "
        "empresa (USD 135.000-145.000 millones), que no entrega cifra para 2027. La **remuneración en acciones** (stock-based compensation, SBC) es el pago a empleados con acciones de "
        "Meta, principalmente unidades de acciones restringidas (RSU) que se entregan a lo largo de varios años. No usa caja, "
        "pero tiene un costo económico: diluye a los accionistas o exige recomprar acciones para compensarla. En el LTM sumó "
        "USD 26.943 millones (11% de las ventas) y al 3T26 quedaban 134 millones de RSU sin consolidar, con USD 75.590 "
        "millones de costo por reconocer en unos tres años. Si se trata como costo, el flujo libre LTM "
        "queda en USD 1.707 "
        "millones (Figura {F:F16}). Meta redujo las recompras de USD 44.648 millones en 2025 a USD 17.040 millones en el LTM.")
    figuras(("F08", "El capex absorbe la caja: flujo libre negativo esperado en 2026 y 2027"),
            ("F16", "Neto de remuneración en acciones, el flujo libre LTM es casi cero (USD miles de MM)"))
    h2("4.3 Liquidez y endeudamiento: análisis horizontal")
    par("El análisis horizontal (Figura {F:F23}; Anexo, Tablas {T:horizontal} y {T:liquidez}) muestra que Meta "
        "financia parte del capex con deuda: sus bonos pasaron de USD 59.000 millones a fines de 2025 a USD 84.000 millones "
        "al 3T26 (emisión de USD 25.000 millones en mayo de 2026). Con caja y valores de USD 82.449 "
        "millones, la deuda neta sin arrendamientos es USD 1.220 millones; la deuda total con arrendamientos equivale a 1,1 "
        "veces el EBITDA (0,8 sin ellos) y la cobertura de intereses bajó de 104,8 a 28,6 veces. La **liquidez** sigue "
        "holgada, aunque menor: razón corriente de 2,60 a 1,90 veces, prueba ácida de 2,42 a 1,67 y capital de trabajo de USD "
        "66.886 a 56.889 millones, en parte por USD 11.577 millones de provisiones legales de corto plazo. Los vencimientos son "
        "lejanos (USD 10.250 millones entre 2027 y 2030, cubiertos 8,0 veces por la caja; 88% vence después de 2030) y la "
        "clasificación es AA- (S&P, perspectiva negativa) y Aa3 (Moody's). **Entre octubre y noviembre de 2026 "
        "Meta levantó unos USD 66.000 millones:** acciones preferentes convertibles obligatorias al 6,50% por USD 12.500 "
        "millones, la venta a plazo de 46 millones de acciones clase A a unos USD 623 (USD 28.654 millones, a liquidar a más "
        "tardar el 19-11-2027) y bonos por USD 15.000 millones y EUR 9.000 millones. No recompró acciones en 2026.")
    figuras(("F23", "La deuda crece más rápido que la caja: deuda total / EBITDA de 0,3x a 1,1x"),)
    h2("4.4 Ratios clave y drivers de la rentabilidad")
    par("La descomposición DuPont (Anexo, Tabla {T:dupont}) muestra que el ROE se mantiene cerca de 28% (31,5% en 2021, "
        "27,8% en 2025 y 27,6% en el LTM) por razones distintas a las del pasado: el margen neto se mantiene en torno a 30%, "
        "pero la rotación de activos cae de 0,71 a 0,51 veces porque los activos fijos crecen más rápido que las ventas, y lo "
        "compensa un mayor apalancamiento (activos sobre patrimonio de 1,33 a 1,76 veces). Frente a sus comparables, Meta "
        "conserva el mayor margen y ROIC, pero es la que más capital necesita por dólar vendido (Figura {F:F22}).")
    h2("4.5 Proyecciones")
    par("Para 2027-2030 usamos el consenso de ventas, resultado operacional y capex; para 2031-2035, una convergencia propia: "
        "el crecimiento converge al perpetuo, el capex converge a 24,15% de las ventas y la depreciación a 17%, de modo que la "
        "reinversión neta de 2035 (23,3% del NOPAT) sea coherente con el valor terminal (g / RONIC = 3,5% / 15%). La variación de "
        "capital de trabajo se supone cero y la remuneración en acciones se trata como costo de caja (Anexo, Tabla "
        "{T:proyeccion}). El flujo libre a la firma es negativo en 2027 y 2028 y positivo desde 2029; con el mismo resultado "
        "operacional y capex, nuestro flujo queda unos USD 16.000 a 30.000 millones por año bajo el del consenso (Anexo, "
        "Figura {F:F18}).")


def valuacion():
    h1("5. Valuación")
    h2("5.1 Método y ponderación")
    par("Usamos dos métodos: un **DCF de flujo libre a la firma** en dos etapas (2027-2035 y perpetuidad), que mide si el "
        "ciclo de inversión crea valor, y **múltiplos comparables** (P/E forward), que reflejan cómo el mercado valora hoy "
        "negocios de economía similar. La ponderación sigue una regla del equipo: si los flujos son predecibles, 50% DCF y "
        "50% múltiplos; si son impredecibles, 20% DCF y 80% múltiplos. El flujo libre de Meta es **impredecible** (Anexo, "
        "Tabla {T:predictibilidad}): su variación anual tiene una desviación de 65 puntos porcentuales (18 en el flujo "
        "operativo), cayó en tres de cinco años y el consenso lo espera negativo en 2026, 2027 y 2028. Además, 86% del valor "
        "empresa del DCF está en el valor terminal (Figura {F:R09}). Por eso ponderamos 20/80.")
    par("**Respaldo de la ponderación.** La literatura recomienda combinar métodos, con pesos que reflejen la precisión de "
        "cada uno (Yee, 2004, Financial Analysts Journal 60(4), pp. 23-28); el DCF y los múltiplos son igual de precisos y se "
        "complementan (Kaplan y Ruback, 1995, Journal of Finance 50(4)), y el P/E sobre utilidades esperadas es el múltiplo "
        "más preciso (Liu, Nissim y Thomas, 2002, Journal of Accounting Research 40(1), pp. 135-172). Por eso usamos el P/E "
        "forward y menos peso al DCF, el método más incierto aquí. Con pesos por la inversa de la varianza, la ponderación "
        "sería 50/50 y el objetivo USD 617, también Mantener.")
    figuras(("R09", "86% del valor empresa del DCF está en el valor terminal (USD miles de MM)"),)
    h2("5.2 Supuestos y comparables")
    par("**WACC.** Como Meta es una empresa de EE. UU., su costo del patrimonio se calcula de la forma estándar, que es la de "
        "la función WACC de Bloomberg: CAPM (tasa libre de riesgo + beta × prima de riesgo), ponderado por el valor de mercado "
        "del patrimonio y la deuda, con el costo de la deuda después de impuestos (Anexo, Tablas {T:wacc} y {T:fuentes}). "
        "Usamos sus insumos: bono del Tesoro a 10 años (4,94%), beta ajustada de cinco años (1,27; Bloomberg ajusta la beta "
        "bruta con 0,67 × beta + 0,33) y costo de la deuda de 5,80%. Resultan un costo del patrimonio de 10,64% y una WACC de "
        "10,35%, sin métodos alternativos. Solo la prima de riesgo (4,5%) es del equipo y queda entre la implícita de Damodaran, 4,41% (01-11-2026) y 4,62% "
        "(01-12-2026) [[contrastar con Bloomberg]]; tampoco se ha comparado con la pantalla WACC de Bloomberg [[comparar]]. Impuestos 15,3%, crecimiento "
        "perpetuo 3,5% y retorno sobre capital nuevo 15%.")
    par("**Comparables.** Elegimos con un criterio explícito: cumplir al menos dos de tres condiciones (publicidad sobre 50% "
        "de los ingresos, escala global con infraestructura de IA propia y margen operacional sobre 20%). Cumplen Google "
        "(tres de tres), Microsoft (escala y margen; su publicidad de búsqueda es solo 4,6% de los ingresos, sin LinkedIn ni "
        "Xbox) y Reddit (93,6% publicidad; margen en el límite); Amazon (9,6%), Pinterest y Snap cumplen una, y Trade Desk cumple dos pero no "
        "tiene múltiplos en nuestra base (Anexo, Tabla {T:seleccion}). La mediana del P/E forward es "
        "18,3x, igual a la de Google, y el EV/EBITDA da un valor similar (USD 689 frente a 682). Descartamos la regresión del "
        "P/E contra el crecimiento (cuatro empresas, R² de 0,59: extrapolaría).")
    h2("5.3 Creación de valor: retorno frente al costo de capital")
    par("El DCF solo crea valor si el capital nuevo rinde más que la WACC (Figura {F:F28}). El ROIC de Meta sobre capital "
        "invertido promedio (patrimonio + deuda financiera − caja) cayó de 55% en 2021 a 29% en el LTM, porque ese capital se "
        "triplicó (USD 77.000 a 274.000 millones); en el caso base baja a 18% en 2035, sobre la WACC de 10,3%. Lo que sostiene "
        "el valor es el retorno sobre el capital nuevo: 15,7% entre 2023 y el LTM y 15,1% según el consenso, unos 5 puntos "
        "sobre la WACC. Si el capex no rinde sobre la WACC (R1), la creación de valor se anula y el DCF cae USD 178.")
    figuras(("F28", "El retorno sobre el capital nuevo supera a la WACC; si el capex no rinde (R1), la creación de valor se anula"),)
    h2("5.4 Del valor de la empresa al precio objetivo")
    par("El valor presente de los flujos es USD 1.298.811 millones: −23.410 del 4T26, −83.809 de 2027-2030, +293.266 de "
        "2031-2035 y +1.112.764 del valor terminal. Restamos la deuda neta sin arrendamientos (USD 1.220 millones) y las "
        "provisiones legales, que son pagos comprometidos fuera de los flujos proyectados (USD 19.881 millones), y dividimos "
        "por las 2.556 millones de acciones (clase A y B): el **valor DCF de hoy es USD 500 por acción**. "
        "No hay doble conteo de la remuneración en acciones: se resta en el flujo y usamos las acciones en circulación, no "
        "las diluidas, porque el costo de las 134 millones de RSU sin consolidar ya está en los flujos futuros. Llevado a 12 meses y restado el dividendo (USD 2,10): USD 551. Por múltiplos: "
        "18,3 × 37,20 = USD 682. **Precio objetivo: 20% × 551 + 80% × 682 = USD 656.** Los instrumentos de oct-nov son casi neutros en el valor, pero sus 46 millones de acciones y el dividendo (USD 813 millones al año) bajan el BPA 2027 hasta 2,6% y el objetivo a USD 642 (+7,4%), también Mantener (Anexo, Tabla {T:sensibilidad}).  ")
    h2("5.5 Contraste con el mercado")
    par("El precio de mercado queda sobre nuestro DCF y bajo el valor por múltiplos (Figura {F:F05}). El objetivo de consenso "
        "(USD 843) equivale a 22,7 veces el BPA de 2027; como el BPA de consenso ya resta la remuneración en acciones  nuestra **conjetura** es que la "
        "diferencia es de múltiplo y no de flujo: el consenso paga por Meta lo que el mercado paga por Microsoft. El DCF inverso indica qué creer para justificar USD 597,60 solo con flujos, de a una variable: un capex 23% bajo el consenso, un margen 4,4 puntos mayor, un WACC de 9,5% o un crecimiento perpetuo de 5,3% (Anexo, Tabla {T:dcf_inverso}). Meta transa a 16,2x utilidad esperada y 10,4x EV/EBITDA, frente a 18,3x y 12,1x de sus comparables.")
    h2("5.6 Sensibilidad")
    figuras(("F27", "El P/E de los comparables y el margen mueven el precio objetivo más que cualquier otro driver (USD)"),)
    par("El P/E de los comparables es el driver que más mueve el precio objetivo (±20%: USD 547-765), seguido del margen "
        "operacional (±3 puntos: USD 592-720); la prima de riesgo mueve solo USD 55 (el DCF pesa 20%) (Figura {F:F27}; "
        "Anexo, Tabla {T:sensibilidad}). El supuesto decisivo es el set de comparables: Google y Amazon darían USD 696 y "
        "Google y Microsoft USD 720 (Comprar); los cinco pares originales, USD 656.")

def riesgos():
    h1("6. Riesgos de inversión")
    par("Cada riesgo se mide como cambio del precio objetivo (Anexo, Tabla {T:riesgos}; Figura {F:F12}; [[probabilidades por validar]]).")
    figuras(("F12", "Los riesgos de retorno del capex y de margen combinan mayor impacto y probabilidad"),)
    par("**El riesgo principal (R1) es una cadena:** el capex de 2027-2030 no rinde sobre el costo de capital, bajan el "
        "margen y el flujo libre, y hay que financiarse. (i) **Valor:** con margen −5,8 puntos y retorno sobre capital "
        "nuevo igual a la WACC, el DCF cae USD 178 y, con el BPA 2027 −17,5%, el objetivo baja a USD 521 (−12,8%); VENDER llega "
        "con −6,5 puntos. (ii) **Liquidez:** el consenso espera flujo libre de −USD 93.453 millones hasta 2028; "
        "mantener USD 20.000 millones de caja exigiría USD 59.000-89.000 millones (sin y con la multa de Nuevo México); lo levantado en oct-nov cubre el caso base y deja USD 25.000 millones por financiar en el adverso; la deuda "
        "sube de 0,8 a 1,0-1,2 veces el EBITDA (Anexo, Tabla {T:estres}). **Al alza:** múltiplo de Microsoft (USD 784) o capex −20% (USD 675).")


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
             ["424B5 (acc. 0001193125-26-436405 y -436410), 8-K (-438017, -450074, -458525 y 0001628280-26-075541) y FWP (-445646)", "28-10 a 23-11-2026", "Preferentes USD 12.500 MM al 6,50%; forward de 46 MM de acciones a USD 622,92; bonos de USD 15.000 MM y EUR 9.000 MM; venta continua clase C de ≈USD 60.000 MM postergada; S&P con perspectiva negativa"],
             ["10-K de Alphabet, Amazon, Reddit, Microsoft, Pinterest (acc. 0001506293-26-000021), Snap (-26-000013) y Trade Desk (-26-000014)", "2026", "Ingresos totales y publicitarios y margen de los comparables (Tablas de comparables y selección)"],
             ["Bloomberg, libro del equipo (META_Bloomberg_RC_VF)", "extracción 23-11-2026", "Estados financieros, consenso, múltiplos, insumos de la WACC y precios (la literatura de la sección 5.1 se cita en el texto)"],
             ["Método WACC de Bloomberg: Lei y Li (alojado por Bloomberg) y Cutler Center (Babson)", "—", "CAPM, beta 0,67/0,33, pesos de mercado, deuda después de impuestos (no es documentación oficial)"],
             ["Nasdaq y Damodaran", "01-12-2026", "Cierre de USD 597,60 del 23-11-2026 (Nasdaq, Historical Data); prima implícita de 4,41% (01-11) y 4,62% (01-12-2026)"],
             ["Sin fuente verificada", "—", "Cuotas publicitarias 2026e (datos del equipo, cifras netas; no hay fuente oficial); ejercicio de la sobreasignación de las preferentes (no consta)"]],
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
            anchos=(1.8, 4.2, 8.0, 3.6), tam=8.5, nota=None)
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
             ["Legal", "10-Q 3T26, Nota 10: acuerdo con 52 fiscales (hasta USD 18.590 MM; ≈12.700 en cuotas por 10 años; 5.300 contingentes); Nuevo México: multa de 25.000 apelada; FTC antimonopolio: fallo favorable apelado; FTC, orden de consentimiento de 2020: audiencia del 12-11-2026 sin resultado verificado; UE: multas de EUR 798 y 200 MM apeladas; DMA con costos de cumplimiento", "Multas y límites al uso de datos"]],
            anchos=(2.3, 9.0, 6.3), tam=8.5,
            nota="Fuente: 10-K 2025 de Meta (Item 1A, factores de riesgo); elaboración propia.")
    diferir("porter", "Cinco fuerzas de Porter: industria atractiva para quien tiene escala",
            ["Fuerza", "Intensidad", "Por qué"],
            [["Rivalidad entre competidores", "Alta", "Google, Amazon y ByteDance compiten por el mismo presupuesto; el anunciante mide retorno y cambia rápido"],
             ["Amenaza de nuevos entrantes", "Baja-media", "Efectos de red, datos propios y capex de IA son barreras; TikTok mostró que un formato nuevo puede entrar"],
             ["Poder de los compradores", "Baja", "Millones de anunciantes fragmentados que compran en una plataforma de autoservicio"],
             ["Poder de los proveedores", "Media-alta", "Apple y Google controlan sistemas operativos y tiendas; pocos proveedores de chips de IA"],
             ["Amenaza de sustitutos", "Media", "Televisión conectada, publicidad en tiendas en línea (retail media) y buscadores"]],
            anchos=(4.6, 2.2, 10.8), tam=8.5,
            nota="Cuota de las cuatro mayores: 70,1% (Meta 26,8%, Google 26,4%, Amazon 9,0%, ByteDance 7,9%; 2026e) "
                 "[[fuente de las cuotas]]. Elaboración propia.")
    m, g, a = dict(P["META US Equity"]), P["GOOGL US Equity"], P["AMZN US Equity"]
    m["P/E fwd (x)"] = valor_meta.PRECIO / (626.42 / P["META US Equity"]["P/E fwd (x)"])          # al cierre del 23-11
    ebitda_fwd = P["META US Equity"]["EV actual (USD MM)"] / P["META US Equity"]["EV/EBITDA fwd (x)"]
    m["EV/EBITDA fwd (x)"] = (valor_meta.PRECIO * valor_meta.ACCIONES + 112095 + 2747 - 82449) / ebitda_fwd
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
                 "Zuckerberg tiene 99,8% de la clase B y prendó 12 MM de acciones clase B (≈2,1% del voto). [[cambios posteriores a abril de 2026: no verificados]].")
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
            tam=8.5, anchos=[3.4] + [1.4] * 9,
            nota="2027-2030: consenso de Bloomberg (media); 2031-2035: convergencia del equipo (capex a 24,15% y D&A a 17% de las "
                 "ventas; tasa de impuestos 15,3%). Flujo con la remuneración en acciones como costo. " + FUENTE)
    diferir("wacc", "WACC con el método de Bloomberg (CAPM): 10,35%",
            ["Componente", "Valor", "Fuente o criterio"],
            [["Tasa libre de riesgo (UST 10 años)", "4,94%", "Bloomberg USGG10YR, 20-11-2026 (último dato antes del 23-11)"],
             ["Beta ajustada 5 años semanal vs S&P 500", "1,27", "Bloomberg BETA: 0,67 × beta bruta (1,40) + 0,33"],
             ["Prima de riesgo de mercado", "4,50%", "Equipo; Damodaran 4,41% (01-11) y 4,62% (01-12)"],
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
             ["Cinco pares originales", "USD 656", "+9,8%", "Mantener"],
             ["Preferentes y forward (BPA 2027 −2,6%)", "USD 642", "+7,4%", "Mantener"],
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
            [["**R1 (principal)** El capex no rinde sobre el WACC, baja el flujo y sube la deuda", "Margen −5,8 pp y BPA −17,5%; flujo libre de −USD 93.453 MM hasta 2028; necesidad de USD 59.000-89.000 MM, que en el caso base cubren los USD 66.000 MM levantados en oct-nov", "Media",
              "−178 / USD 521", "Guía de capex 2026 de USD 135-145 mil MM, sin guía 2027 [[verificar]]; caja USD 82.449 MM, bonos sin restricciones, USD 66.000 MM levantados. Persiste: dependencia del mercado y rating AA- con perspectiva negativa"],
             ["R0 Compresión del múltiplo de comparables (−20%)", "80% del objetivo depende del P/E de comparables", "Media", "— / USD 547",
              "Ninguna propia: depende del mercado. Persiste completa"],
             ["R2 Margen estructural 5 pp bajo consenso", "Costo de ingresos y D&A crecientes; baja el BPA", "Media", "−110 / USD 549",
              "Eficiencia en IA y precio por anuncio. Persiste: depreciación comprometida"],
             ["R4 Más deuda y sin recompras (beta 1,44)", "Flujo negativo 2026-28: mayor riesgo percibido", "Media", "−69 / USD 641",
              "Rating AA- (perspectiva negativa), bonos sin restricciones, 88% vence después de 2030"],
             ["R5 Gobierno: control del fundador", "60,8% del voto; prima de 0,5 pp", "Baja", "−50 / USD 645",
              "Directorio con 11 independientes. Persiste: control"],
             ["R3 Costos legales recurrentes", "G&A sin cargos +USD 5.820 MM al año; baja el BPA 5%", "Media", "−21 / USD 624", "Provisiones de USD 19.881 MM ya restadas"],
             ["R6 Contingencias no provisionadas", "USD 5.300 MM contingentes + parte no provisionada de la multa de USD 25.000 MM (apelación)", "Media", "−12 / USD 653",
              "Apelación. cota superior: ya hay una provisión no revelada (posible doble conteo con los USD 19.881 MM)"]],
            anchos=(3.8, 3.9, 1.3, 2.6, 6.0), tam=8.5,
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
            nota="Negativo = caja neta. [[Faltan activos y pasivos corrientes: el libro no los trae.]] Fuente: Bloomberg, "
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
             ["Preferentes al 6,50% (250 MM × USD 50, neto de comisiones) menos dividendos 2027-28", n(R["preferentes_neto"] - 2 * R["div_pref"]), n(R["preferentes_neto"] - 2 * R["div_pref"])],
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
                 "preferentes USD 12.500 MM (sin sobreasignación), forward de 46 MM de acciones, "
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
            anchos=[5.6] + [2.0] * 6, tam=8.5, resaltar=(4,),
            nota="Saldos de cierre. La utilidad LTM incluye beneficios tributarios atípicos (tasa efectiva 4,6%). Fuente: Bloomberg; elaboración propia.")


def main(salida=SALIDA):
    base()
    pie_pagina()
    portada()
    resumen(); industria(); negocio(); financiero(); valuacion(); riesgos(); anexos()
    doc.save(salida)
    print("guardado", salida, "·", nfig[0], "figuras ·", ntab[0], "tablas")


if __name__ == "__main__":
    main(*[a for a in sys.argv[1:2] if not a.startswith("--")])
