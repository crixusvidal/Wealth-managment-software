"""Plantillas de gráficos de Meta: reciben datos ya listos (listas/diccionarios) y devuelven una figura de matplotlib.

Todas siguen las reglas del proyecto: sin título ni fuente dentro de la figura (van en el documento), etiquetas directas
en vez de leyenda cuando es posible, Meta siempre en AZUL y paleta limitada (ver estilo_meta.py).
`lang` ('es' | 'en') solo afecta el formato de los números.
"""
import numpy as np
from matplotlib.colors import to_rgb
from matplotlib.patches import Rectangle

from estilo_meta import (AZUL, AZUL_OSCURO, BLANCO, GRILLA, NEGRO, TINTA_SECUNDARIA, ANCHO, ejes, figura, limpiar, num, pct,
                         serie, tinte)


def _dec(valores):
    m = max(abs(v) for v in valores if v is not None) if valores else 0
    return 0 if m >= 100 else 1 if m >= 10 else 2


def barras(categorias, series, lang="en", destacar=None, horizontal=False, formato=None, alto=2.0, ancho=ANCHO, unidad=""):
    """Barras agrupadas. series: {nombre: [valores]}. destacar: categoría que va en AZUL (el resto en NEGRO/AZUL_OSCURO)."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.14 if horizontal else 0.10, 0.14, 0.82, 0.78))
    n = len(series)
    pos = np.arange(len(categorias))
    w = 0.7 / n
    allv = [v for vs in series.values() for v in vs if v is not None]
    d = _dec(allv)
    f = formato or (lambda v: num(v, lang, d))
    for k, (nombre, vs) in enumerate(series.items()):
        color = serie(k)[0] if n > 1 else AZUL
        off = (k - (n - 1) / 2) * w
        cols = [color] * len(vs)
        if destacar is not None and n == 1:
            cols = [AZUL if c == destacar else NEGRO for c in categorias]
        if horizontal:
            ax.barh(pos + off, vs, height=w * 0.9, color=cols, edgecolor=BLANCO, linewidth=0.3, zorder=3)
            for p, v in zip(pos + off, vs):
                ax.text(v + (max(allv) * 0.015), p, f(v), va="center", fontsize=4.4, color=NEGRO)
        else:
            ax.bar(pos + off, vs, width=w * 0.9, color=cols, edgecolor=BLANCO, linewidth=0.3, zorder=3)
            for p, v in zip(pos + off, vs):
                ax.text(p, v + (max(allv) * 0.015 if v >= 0 else -max(allv) * 0.05), f(v), ha="center", fontsize=4.2, color=NEGRO)
    if horizontal:
        ax.set_yticks(pos, categorias); ax.invert_yaxis(); limpiar(ax, "x")
        ax.set_xlim(0, max(allv) * 1.15)
    else:
        ax.set_xticks(pos, categorias); ax.set_ylim(min(0, min(allv) * 1.2), max(allv) * 1.15)
    ax.tick_params(labelsize=4.4)
    if n > 1:
        x = 0.12
        for k, nombre in enumerate(series):                 # leyenda: cada entrada a continuación de la anterior
            fig.text(x, 0.965, "■ " + nombre, fontsize=4.4, color=serie(k)[0], va="center", fontweight="bold")
            x += 0.07 + len(nombre) * 0.036 / ancho
    if unidad:
        ax.set_ylabel(unidad, fontsize=4.2, color=TINTA_SECUNDARIA)
    return fig


def lineas(fechas, series, lang="en", base100=False, hitos=None, alto=2.0, ancho=ANCHO, formato_x="%b-%y"):
    """Líneas en el tiempo. series: {nombre: [valores]}; la primera (Meta) va más gruesa. hitos: [(fecha, texto)] sobre la 1ª serie."""
    import matplotlib.dates as mdates
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.09, 0.14, 0.70, 0.76))
    finales = []
    for k, (nombre, vs) in enumerate(series.items()):
        col, ls, mk = serie(k)
        ys = np.array([np.nan if v is None else v for v in vs], dtype=float)
        if base100:
            ys = ys / ys[~np.isnan(ys)][0] * 100
        ax.plot(fechas, ys, color=col, linestyle=ls, linewidth=1.5 if k == 0 else 0.8, zorder=4 if k == 0 else 3)
        finales.append([ys[~np.isnan(ys)][-1], nombre, col])
    lo, hi = ax.get_ylim()
    sep = (hi - lo) * 0.075
    pos = sorted(finales, key=lambda f: f[0])
    for i in range(1, len(pos)):                      # separa etiquetas que se tocan
        if pos[i][0] - pos[i - 1][0] < sep:
            pos[i].append(pos[i - 1][-1] + sep if len(pos[i - 1]) > 3 else pos[i - 1][0] + sep)
        else:
            pos[i].append(pos[i][0])
    if len(pos[0]) == 3:
        pos[0].append(pos[0][0])
    for v, nombre, col, y in [(p[0], p[1], p[2], p[3]) for p in pos]:
        ax.text(fechas[-1], y, f"  {nombre} {num(v, lang, 0 if base100 else _dec([v]))}", fontsize=4.2, color=col, va="center",
                fontweight="bold", clip_on=False)
    if base100:
        ax.axhline(100, color=TINTA_SECUNDARIA, linewidth=0.5, linestyle=(0, (2, 2)), zorder=1)
    for f, t in (hitos or []):
        i = min(range(len(fechas)), key=lambda j: abs((fechas[j] - f).days))
        y0 = list(series.values())[0][i]
        if base100:
            y0 = y0 / [v for v in list(series.values())[0] if v is not None][0] * 100
        ax.scatter([fechas[i]], [y0], s=9, facecolor=BLANCO, edgecolor=NEGRO, linewidth=0.7, zorder=6)
        ax.annotate(t, (fechas[i], y0), xytext=(6, 10), textcoords="offset points", fontsize=3.8, color=NEGRO,
                    arrowprops=dict(arrowstyle="-", color=TINTA_SECUNDARIA, linewidth=0.4))
    loc = mdates.AutoDateLocator(minticks=3, maxticks=5)
    ax.xaxis.set_major_locator(loc)
    ax.xaxis.set_major_formatter(mdates.DateFormatter(formato_x))
    ax.margins(x=0.01)
    return fig


def barras_linea(categorias, barras_vals, linea_vals, nombre_barras, nombre_linea, lang="en", alto=2.0, ancho=ANCHO, pct_linea=True):
    """Barras (eje izquierdo, AZUL) + línea (eje derecho, NEGRO). Típico: ingresos y margen operacional."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.10, 0.14, 0.80, 0.74))
    pos = np.arange(len(categorias))
    ax.bar(pos, barras_vals, width=0.62, color=AZUL, edgecolor=BLANCO, linewidth=0.3, zorder=3)
    d = _dec(barras_vals)
    for p, v in zip(pos, barras_vals):
        ax.text(p, v + max(barras_vals) * 0.015, num(v, lang, d), ha="center", fontsize=4.0, color=NEGRO)
    ax.set_xticks(pos, categorias); ax.set_ylim(0, max(barras_vals) * 1.35)
    ax2 = ax.twinx()
    limpiar(ax2, None)
    ax2.plot(pos, linea_vals, color=NEGRO, linewidth=1.0, marker="o", markersize=2.6, markeredgecolor=BLANCO, markeredgewidth=0.4, zorder=5)
    lo, hi = min(linea_vals), max(linea_vals)
    ax2.set_ylim(lo - (hi - lo) * 1.6, hi + (hi - lo) * 0.35)
    for p, v in zip(pos, linea_vals):
        ax2.text(p, v + (hi - lo) * 0.12, pct(v, lang) if pct_linea else num(v, lang, 1), ha="center", fontsize=4.0, color=NEGRO, fontweight="bold")
    ax2.set_yticks([])
    fig.text(0.12, 0.965, "■ " + nombre_barras, fontsize=4.4, color=AZUL, fontweight="bold", va="center")
    fig.text(0.50, 0.965, "● " + nombre_linea, fontsize=4.4, color=NEGRO, fontweight="bold", va="center")
    return fig


def cascada(pasos, valores, lang="en", precio=None, etiqueta_precio="", alto=2.1, ancho=ANCHO):
    """Cascada. pasos y valores: el primero es el punto de partida, el último el total, los del medio son variaciones.
    Alzas en AZUL, bajas en NEGRO, inicio en AZUL_OSCURO, total en NEGRO. precio: línea de referencia horizontal."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.12, 0.22, 0.85, 0.68))
    n = len(pasos)
    acum = [valores[0]]
    for v in valores[1:-1]:
        acum.append(acum[-1] + v)
    ax.bar(0, valores[0], width=0.62, color=AZUL_OSCURO, linewidth=0, zorder=3)
    ax.text(0, valores[0], num(valores[0], lang), ha="center", va="bottom", fontsize=4.6, fontweight="bold", color=AZUL_OSCURO)
    for k in range(1, n - 1):
        d = valores[k]
        ax.bar(k, d, bottom=acum[k - 1], width=0.62, color=AZUL if d >= 0 else NEGRO, linewidth=0, zorder=3)
        ax.plot([k - 0.69, k - 0.31], [acum[k - 1]] * 2, color=TINTA_SECUNDARIA, linewidth=0.3)
        ax.text(k, max(acum[k], acum[k - 1]), ("+" if d >= 0 else "−") + num(abs(d), lang, _dec([d])), ha="center", va="bottom", fontsize=4.4, color=NEGRO)
    ax.bar(n - 1, valores[-1], width=0.62, color=NEGRO, linewidth=0, zorder=3)
    ax.text(n - 1, valores[-1], num(valores[-1], lang), ha="center", va="bottom", fontsize=4.6, fontweight="bold", color=NEGRO)
    if precio is not None:
        ax.axhline(precio, color=NEGRO, linewidth=0.8, linestyle=(0, (4, 2)), zorder=4)
        ax.text(-0.45, precio, etiqueta_precio, ha="left", va="bottom", fontsize=4.4, fontweight="bold", color=NEGRO)
    ax.set_xticks(range(n), pasos, fontsize=4.0, linespacing=1.05)
    top = max(max(acum), valores[-1], precio or 0)
    ax.set_ylim(0, top * 1.12)
    return fig


def football(filas, lang="en", precio=None, objetivo=None, alto=2.1, ancho=ANCHO, etiqueta_precio="", etiqueta_objetivo=""):
    """Football field. filas: [(etiqueta, bajo, alto, punto|None)]. Las dos primeras filas (DCF) en AZUL, el resto AZUL_OSCURO/tinte."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.34, 0.14, 0.62, 0.78))
    n = len(filas)
    for k, (et, lo, hi, pt) in enumerate(filas):
        y = n - 1 - k
        col = AZUL if k == 0 else AZUL_OSCURO if k == 1 else tinte(AZUL, 0.45)
        ax.barh(y, hi - lo, left=lo, height=0.5, color=col, zorder=3)
        ax.text(lo, y, num(lo, lang) + " ", ha="right", va="center", fontsize=4.0, color=TINTA_SECUNDARIA)
        ax.text(hi, y, " " + num(hi, lang), ha="left", va="center", fontsize=4.0, color=TINTA_SECUNDARIA)
        if pt is not None:
            ax.scatter([pt], [y], s=10, facecolor=BLANCO, edgecolor=NEGRO, linewidth=0.8, zorder=5)
        ax.text(ax.get_xlim()[0], y, "", fontsize=1)
    ax.set_yticks(range(n), [f[0] for f in filas][::-1], fontsize=4.4)
    limpiar(ax, "x")
    if precio is not None:
        ax.axvline(precio, color=NEGRO, linewidth=0.9, linestyle=(0, (4, 2)), zorder=4)
        ax.text(precio, n - 0.35, etiqueta_precio, ha="center", fontsize=4.2, fontweight="bold", color=NEGRO)
    if objetivo is not None:
        ax.axvline(objetivo, color=AZUL, linewidth=1.2, zorder=4)
        ax.text(objetivo, -0.75, etiqueta_objetivo, ha="center", fontsize=4.2, fontweight="bold", color=AZUL)
    xmin = min(f[1] for f in filas); xmax = max(f[2] for f in filas); r = xmax - xmin
    ax.set_xlim(xmin - 0.12 * r, xmax + 0.12 * r)
    ax.set_ylim(-0.9, n - 0.1)
    return fig


def tornado(filas, base, lang="en", alto=2.0, ancho=ANCHO, etiqueta_bajo="", etiqueta_alto=""):
    """Tornado. filas: [(etiqueta, valor_bajo, valor_alto)] ordenadas de mayor a menor rango; base: valor del caso base."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.30, 0.12, 0.66, 0.76))
    n = len(filas)
    for k, (et, lo, hi) in enumerate(filas):
        y = n - 1 - k
        ax.barh(y, lo - base, left=base, height=0.6, color=NEGRO, zorder=3)
        ax.barh(y, hi - base, left=base, height=0.6, color=AZUL, zorder=3)
        ax.text(min(lo, hi) - 0.005 * abs(base), y, num(min(lo, hi), lang), ha="right", va="center", fontsize=4.0, color=NEGRO)
        ax.text(max(lo, hi) + 0.005 * abs(base), y, num(max(lo, hi), lang), ha="left", va="center", fontsize=4.0, color=NEGRO)
    ax.axvline(base, color=NEGRO, linewidth=0.7, zorder=4)
    xmin = min(min(f[1], f[2]) for f in filas); xmax = max(max(f[1], f[2]) for f in filas); r = xmax - xmin
    ax.set_xlim(xmin - 0.14 * r, xmax + 0.14 * r)
    ax.set_yticks(range(n), [f[0] for f in filas][::-1], fontsize=4.4)
    limpiar(ax, "x")
    fig.text(0.30, 0.965, "■ " + etiqueta_bajo, fontsize=4.4, color=NEGRO, fontweight="bold", va="center")
    fig.text(0.62, 0.965, "■ " + etiqueta_alto, fontsize=4.4, color=AZUL, fontweight="bold", va="center")
    return fig


def histograma(valores, lang="en", referencias=(), bins=40, alto=2.0, ancho=ANCHO, etiqueta_x=""):
    """Histograma en % de simulaciones. referencias: [(valor, texto, 'objetivo'|'precio')]. Barras AZUL; líneas NEGRO (precio) o AZUL_OSCURO."""
    fig = figura(alto, ancho)
    ax = ejes(fig, (0.12, 0.18, 0.84, 0.68))
    v = np.asarray(valores, dtype=float)
    ax.hist(v, bins=bins, weights=np.ones_like(v) * 100 / len(v), color=AZUL, edgecolor=BLANCO, linewidth=0.3, zorder=3)
    top = ax.get_ylim()[1]
    for val, txt, tipo in referencias:
        ax.axvline(val, color=NEGRO if tipo == "precio" else AZUL_OSCURO, linewidth=0.9, linestyle=(0, (4, 2)), zorder=4)
        ax.text(val, top * (1.08 if tipo == "precio" else 1.0), " " + txt, fontsize=4.2, fontweight="bold",
                color=NEGRO if tipo == "precio" else AZUL_OSCURO, va="bottom", clip_on=False,
                bbox=dict(facecolor="white", edgecolor="none", pad=0.6))
    ax.set_xlabel(etiqueta_x, fontsize=4.2, color=TINTA_SECUNDARIA, labelpad=2)
    ax.set_ylabel("%", fontsize=4.2, color=TINTA_SECUNDARIA)
    return fig


def mapa_calor(filas, columnas, matriz, lang="en", base=None, alto=1.9, ancho=ANCHO, dec=0):
    """Matriz de sensibilidad. Celdas de tinte claro de AZUL (valor bajo) a AZUL_OSCURO (valor alto), texto con contraste. base: (i, j) de la celda base."""
    fig = figura(alto, ancho)
    ax = fig.add_axes([0.14, 0.10, 0.82, 0.74])
    m = np.asarray(matriz, dtype=float)
    lo, hi = m.min(), m.max()
    for i in range(m.shape[0]):
        for j in range(m.shape[1]):
            t = (m[i, j] - lo) / (hi - lo + 1e-12)
            col = tuple(a_ + (b_ - a_) * t for a_, b_ in zip(tinte(AZUL, 0.18), to_rgb(AZUL_OSCURO)))
            ax.add_patch(Rectangle((j, m.shape[0] - 1 - i), 1, 1, facecolor=col, edgecolor=BLANCO, linewidth=0.8))
            lum = 0.299 * col[0] + 0.587 * col[1] + 0.114 * col[2]
            ax.text(j + 0.5, m.shape[0] - 1 - i + 0.5, num(m[i, j], lang, dec), ha="center", va="center", fontsize=4.4,
                    color=NEGRO if lum > 0.55 else BLANCO, fontweight="bold" if base == (i, j) else "normal")
    if base is not None:
        ax.add_patch(Rectangle((base[1], m.shape[0] - 1 - base[0]), 1, 1, fill=False, edgecolor=NEGRO, linewidth=1.4, zorder=5))
    ax.set_xlim(0, m.shape[1]); ax.set_ylim(0, m.shape[0])
    ax.set_xticks(np.arange(m.shape[1]) + 0.5, columnas, fontsize=4.2)
    ax.set_yticks(np.arange(m.shape[0]) + 0.5, list(filas)[::-1], fontsize=4.2)
    ax.xaxis.tick_top()
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(length=0, colors=TINTA_SECUNDARIA)
    return fig
