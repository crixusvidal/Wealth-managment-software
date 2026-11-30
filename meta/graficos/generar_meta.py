"""Genera los gráficos de Meta desde el libro de datos (hojas Fig_NN_tema; ver meta/README.md para la convención).

Uso (desde meta/graficos/):
    python3 generar_meta.py ../modelos/Meta_Datos_Graficos.xlsx [carpeta_salida] [--solo NN[,NN...]]
Salida: <carpeta>/{es,en}_FigNN_tema.png y {es,en}_FigNN_tema_titulado.png (con título y fuente, para compartir).
"""
import datetime as dt
import re
import sys
from pathlib import Path

import openpyxl
import matplotlib

matplotlib.use("Agg")

import plantillas as P
from estilo_meta import FIGS, guardar, titulado

TIPOS = [("barras_linea", r"barras? y l[ií]nea|combinad|bar.*line"), ("cascada", r"cascada|waterfall"),
         ("football", r"football|rango de valor"), ("tornado", r"tornado"), ("histograma", r"histograma|histogram"),
         ("mapa_calor", r"calor|heat|matriz de sensib"), ("lineas", r"l[ií]nea|line|base 100"), ("barras", r"barra|bar|columna|column")]
FICHA = {"tipo": r"^tipo", "titulo_en": r"^t[ií]tulo.*\ben\b", "titulo_es": r"^t[ií]tulo.*\bes\b", "nota_en": r"^nota.*\ben\b",
         "nota_es": r"^nota.*\bes\b", "precio": r"^precio actual|^current price", "objetivo": r"^precio objetivo|^target price",
         "base": r"^caso base|^base case", "unidad": r"^unidad|^unit"}


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def leer_hoja(ws):
    filas = [[c for c in r] for r in ws.iter_rows(values_only=True)]
    ficha = {}
    for r in filas:
        a = r[0] if r else None
        if isinstance(a, str):
            for k, rx in FICHA.items():
                if re.search(rx, a.strip(), re.I) and len(r) > 1 and r[1] is not None:
                    ficha.setdefault(k, r[1])
    es_ficha = lambda r: isinstance(r[0] if r else None, str) and (any(re.search(rx, r[0].strip(), re.I) for rx in FICHA.values())
                                                                     or re.match(r"^(t[ií]tulo|nota|series|ejes|anotac|d[oó]nde|se cita|ojo)", r[0].strip(), re.I))
    # tabla: primera fila de encabezado (>= 1 texto, no es ficha) seguida de una fila con números
    for i in range(len(filas) - 1):
        enc, sig = filas[i], filas[i + 1]
        if es_ficha(enc) or es_ficha(sig):
            continue
        if sum(isinstance(x, str) for x in enc) >= 1 and sum(_num(x) for x in sig) >= 1:
            j = i + 1
            datos = []
            while j < len(filas) and any(x is not None for x in filas[j]) and not es_ficha(filas[j]):
                datos.append(filas[j]); j += 1
            cols = [k for k, h in enumerate(enc) if h is not None and not re.search(r"origen|source|celda|fuente", str(h), re.I)]
            return ficha, [enc[k] for k in cols], [[d[k] if k < len(d) else None for k in cols] for d in datos]
    raise ValueError("no se encontró la tabla de datos")


def detectar_tipo(texto):
    for nombre, rx in TIPOS:
        if re.search(rx, str(texto), re.I):
            return nombre
    raise ValueError(f"tipo de gráfico no reconocido: {texto!r}")


def construir(tipo, ficha, enc, datos, lang):
    col = lambda k: [d[k] for d in datos]
    cats = [str(x) if not isinstance(x, (dt.date, dt.datetime)) else x for x in col(0)]
    precio, objetivo, base = ficha.get("precio"), ficha.get("objetivo"), ficha.get("base")
    if tipo == "barras":
        s = {str(enc[k]): col(k) for k in range(1, len(enc))}
        dest = next((c for c in cats if re.match(r"^meta", str(c), re.I)), None) if len(s) == 1 else None
        return P.barras(cats, s, lang, destacar=dest, horizontal=len(cats) > 6 or max(len(str(c)) for c in cats) > 10)
    if tipo == "lineas":
        s = {str(enc[k]): [None if v is None else float(v) for v in col(k)] for k in range(1, len(enc))}
        base100 = "base 100" in str(ficha.get("tipo", "")).lower()
        return P.lineas(cats, s, lang, base100=base100)
    if tipo == "barras_linea":
        return P.barras_linea(cats, col(1), col(2), str(enc[1]), str(enc[2]), lang)
    if tipo == "cascada":
        return P.cascada(cats, [float(v) for v in col(1)], lang, precio=float(precio) if precio else None,
                         etiqueta_precio=f"{'Precio' if lang == 'es' else 'Price'} {P.num(float(precio), lang)}" if precio else "")
    if tipo == "football":
        pts = col(3) if len(enc) > 3 else [None] * len(datos)
        return P.football([(c, float(a), float(b), (None if p is None else float(p))) for c, a, b, p in zip(cats, col(1), col(2), pts)], lang,
                          precio=float(precio) if precio else None, objetivo=float(objetivo) if objetivo else None,
                          etiqueta_precio=f"{'Precio actual' if lang == 'es' else 'Current price'} {P.num(float(precio), lang)}" if precio else "",
                          etiqueta_objetivo=f"{'Objetivo' if lang == 'es' else 'Target'} {P.num(float(objetivo), lang)}" if objetivo else "")
    if tipo == "tornado":
        return P.tornado([(c, float(a), float(b)) for c, a, b in zip(cats, col(1), col(2))], float(base), lang,
                         etiqueta_bajo=str(enc[1]), etiqueta_alto=str(enc[2]))
    if tipo == "histograma":
        v = [float(x) for x in col(0) if _num(x)]
        refs = []
        if objetivo: refs.append((float(objetivo), f"{'Objetivo' if lang == 'es' else 'Target'} {P.num(float(objetivo), lang)}", "objetivo"))
        if precio: refs.append((float(precio), f"{'Precio' if lang == 'es' else 'Price'} {P.num(float(precio), lang)}", "precio"))
        return P.histograma(v, lang, refs, etiqueta_x=str(ficha.get("unidad", enc[0])))
    if tipo == "mapa_calor":
        m = [[float(x) for x in d[1:]] for d in datos]
        i0 = int(ficha["base_fila"]) if "base_fila" in ficha else None
        return P.mapa_calor(cats, [str(h) for h in enc[1:]], m, lang)
    raise ValueError(tipo)


def main(libro, salida=FIGS, solo=None):
    wb = openpyxl.load_workbook(libro, data_only=True)
    n = 0
    for ws in wb:
        m = re.match(r"^Fig_(\d+)_?(.*)$", ws.title)
        if not m or (solo and m.group(1) not in solo):
            continue
        num_f, tema = m.group(1), re.sub(r"\W+", "_", m.group(2)).strip("_").lower() or "figura"
        try:
            ficha, enc, datos = leer_hoja(ws)
            tipo = detectar_tipo(ficha.get("tipo", ""))
            for lang in ("es", "en"):
                fig = construir(tipo, ficha, enc, datos, lang)
                png = Path(salida) / f"{lang}_Fig{num_f}_{tema}.png"
                guardar(fig, png)
                tit = ficha.get(f"titulo_{lang}") or ws.title
                nota = ficha.get(f"nota_{lang}")
                titulado(png, str(tit), [str(nota)] if nota else [], png.with_name(png.stem + "_titulado.png"))
            print("ok", ws.title, tipo); n += 1
        except Exception as e:
            print("ERROR", ws.title, "→", e)
    print(n, "figuras generadas en", salida)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    solo = None
    if "--solo" in sys.argv:
        solo = set(sys.argv[sys.argv.index("--solo") + 1].split(","))
        args = [a for a in args if a not in solo and a != ",".join(solo)]
    if not args:
        sys.exit(__doc__)
    main(args[0], Path(args[1]) if len(args) > 1 else FIGS, solo)
