"""Figuras del borrador del informe de Meta (formato de la pauta: una columna, Times 12) desde Meta_Datos_Graficos.xlsx.

Cada figura lee la tabla de su hoja (entre «1. TABLA DE DATOS» y «2. FICHA») y elige la plantilla explícitamente,
sin depender de la detección automática de generar_meta.py. Solo español (S34). Paleta de estilo_meta.py.

Uso: python3 figuras_borrador.py [libro.xlsx] [carpeta_salida]
Las figuras se dibujan a 2,3 in de ancho y se insertan en el Word a ~3,2 in: el texto queda en ~6 pt o más.
"""
import sys
from pathlib import Path

import statistics as st
import numpy as np
from matplotlib.patches import Rectangle
import openpyxl

from estilo_meta import (AZUL, AZUL_OSCURO, BLANCO, NEGRO, TINTA_SECUNDARIA, ejes, figura, guardar, limpiar, num, pct,
                         tinte)
from plantillas import barras, barras_linea, cascada, football, mapa_calor, tornado
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "valuacion"))
import valor_meta  # noqa: E402

V = valor_meta.precio_objetivo()          # precio objetivo con las reglas del equipo (20/80, GOOGL y AMZN)

RAIZ = Path(__file__).resolve().parents[1]
LIBRO = RAIZ / "modelos" / "Meta_Datos_Graficos.xlsx"
SALIDA = RAIZ / "informe" / "figuras"
A = 2.3            # ancho de dibujo (in)
L = "es"


def tabla(wb, hoja):
    """Encabezados y filas de datos de la hoja, sin columnas de origen."""
    filas = list(wb[hoja].iter_rows(values_only=True))
    i0 = next(i for i, r in enumerate(filas) if r[0] == "1. TABLA DE DATOS") + 1
    i1 = next(i for i, r in enumerate(filas) if r[0] == "2. FICHA")
    enc = filas[i0]
    cols = [k for k, h in enumerate(enc) if h is not None and h != "Origen"]
    datos = [[r[k] for k in cols] for r in filas[i0 + 1:i1] if r[0] is not None]
    return [enc[k] for k in cols], datos


def izq(fig, x, derecha=0.96):
    """Corre el borde izquierdo de los ejes para que quepan las etiquetas de categoría."""
    for ax in fig.axes:
        b = ax.get_position()
        ax.set_position([x, b.y0, derecha - x, b.height])
    return fig


def mm(v):
    """USD MM → miles de millones con una decimal."""
    return v / 1000


def f01(wb):
    _, d = tabla(wb, "Fig_01_escenarios")
    v = {r[0]: r[1] for r in d}
    cats = ["Bajista", "Base", "Alcista", "Objetivo 12m"]
    vals = [v["Bajista"], v["Base"], v["Alcista"], V["objetivo"]]
    fig = barras(cats, {"USD/acción": vals}, L, horizontal=True, alto=1.75, ancho=A)
    ax = fig.axes[0]
    for p in ax.patches:
        p.set_color(tinte(AZUL, 0.45))
    ax.patches[1].set_color(AZUL_OSCURO)
    ax.patches[3].set_color(AZUL)
    precio, cons = v["Precio de mercado"], v["Precio objetivo consenso 12m"]
    ax.set_xlim(0, cons * 1.12)
    for x, t, ls, ha in ((precio, f"Precio {num(precio, L)} ", (0, (4, 2)), "right"),
                         (cons, f" Consenso {num(cons, L)}", (0, (1, 1.5)), "center")):
        ax.axvline(x, color=NEGRO, linewidth=0.8, linestyle=ls, zorder=4)
        ax.text(x, -0.75, t, ha=ha, fontsize=4.2, fontweight="bold", color=NEGRO)
    ax.set_ylim(3.6, -0.95)
    return izq(fig, 0.22)


def f02(wb):
    _, d = tabla(wb, "Fig_02_mix_ingresos")
    d = [r for r in d if r[0] != "Total"]
    etiq = {"Publicidad": "Publicidad", "Otros ingresos FoA": "Otros (FoA)", "Reality Labs": "Reality Labs"}
    fmt = {round(mm(r[1]), 6): f"{num(mm(r[1]), L, 1)} ({pct(r[2], L)}; {'+' if r[3] >= 0 else ''}{pct(r[3], L, 0)} a/a)" for r in d}
    fig = barras([etiq[r[0]] for r in d], {"Ingresos LTM": [mm(r[1]) for r in d]}, L, horizontal=True, alto=1.15, ancho=A,
                 formato=lambda x: fmt[round(x, 6)])
    ax = fig.axes[0]
    for p in ax.patches[1:]:
        p.set_color(NEGRO)
    ax.set_xlim(0, mm(d[0][1]) * 1.75)
    ax.set_xticks([])
    return izq(fig, 0.22)


def f03(wb):
    enc, d = tabla(wb, "Fig_03_costos_trimestrales")
    nombres = ["Costo de ingresos", "I+D", "Ventas y marketing", "G&A", "Margen operacional"]
    colores = [tinte(AZUL_OSCURO, 0.25), tinte(AZUL_OSCURO, 0.5), tinte(AZUL_OSCURO, 0.75), NEGRO, AZUL]
    fig = figura(1.9, A)
    ax = ejes(fig, (0.08, 0.13, 0.62, 0.80))
    pos = np.arange(len(d))
    base = np.zeros(len(d))
    for k, (n, c) in enumerate(zip(nombres, colores)):
        v = np.array([r[k + 1] for r in d]) * 100
        ax.bar(pos, v, bottom=base, width=0.7, color=c, edgecolor=BLANCO, linewidth=0.3, zorder=3)
        if k in (3, 4):
            for p, b, x in zip(pos, base, v):
                if x > 4:
                    ax.text(p, b + x / 2, num(x, L, 0), ha="center", va="center", fontsize=3.8, color=BLANCO, fontweight="bold")
        ax.text(len(d) - 0.55, base[-1] + v[-1] / 2, " " + n, va="center", fontsize=4.0, color=NEGRO if k != 4 else AZUL,
                fontweight="bold" if k >= 3 else "normal")
        base += v
    ax.set_xticks(pos, [r[0] for r in d], fontsize=4.0)
    ax.set_ylim(0, 100); ax.set_xlim(-0.5, len(d) - 0.5)
    ax.set_ylabel("% de las ventas", fontsize=4.2, color=TINTA_SECUNDARIA)
    return fig


def f04(wb):
    _, d = tabla(wb, "Fig_04_crecimiento_pares")
    d = [r for r in d if r[0] in ("META", "GOOGL", "AMZN")]
    fig = barras([r[0] for r in d], {"2026E": [r[1] * 100 for r in d], "2027E": [r[2] * 100 for r in d]}, L, alto=1.45, ancho=A,
                 formato=lambda x: num(x, L, 0))
    ax = fig.axes[0]
    ax.set_yticks([]); ax.grid(False)
    ax.text(-0.45, ax.get_ylim()[1] * 0.97, "Crecimiento de ventas, %", fontsize=4.0, color=TINTA_SECUNDARIA, va="top")
    ax.text(2.45, ax.get_ylim()[1] * 0.97, "ByteDance: no cotiza (n.d.)", fontsize=3.8, color=TINTA_SECUNDARIA, va="top", ha="right")
    return fig


def f05(wb):
    _, d = tabla(wb, "Fig_05_football_field")
    orden = ["DCF escenarios", "DCF WACC ±1 pp", "DCF: SBC costo vs sumada", "P/E fwd pares (P25-P75)",
             "EV/EBITDA fwd pares (P25-P75)", "P/E fwd propio 5 años (P25-P75)", "Precio objetivo consenso (12m)",
             "Rango 52 semanas (cierres)"]
    nombres = {"DCF escenarios": "DCF: escenarios", "DCF WACC ±1 pp": "DCF: WACC ±1 pp", "DCF: SBC costo vs sumada": "DCF: SBC costo / sumada",
               "P/E fwd pares (P25-P75)": "P/E pares (P25-P75)", "EV/EBITDA fwd pares (P25-P75)": "EV/EBITDA pares (P25-P75)",
               "P/E fwd propio 5 años (P25-P75)": "P/E propio 5 años", "Precio objetivo consenso (12m)": "Objetivo consenso",
               "Rango 52 semanas (cierres)": "Rango 52 semanas"}
    v = {r[0]: r for r in d}
    p = valor_meta.pares(); acc, bpa = valor_meta.ACCIONES, V["bpa"]
    dn = 112095 + 2747 - 82449 + 19881          # puente EV → acción: deuda con arrendamientos y bonos corrientes − caja + provisiones legales
    ebitda_fwd = p["META US Equity"]["EV actual (USD MM)"] / p["META US Equity"]["EV/EBITDA fwd (x)"]
    ev = sorted((p[t]["EV/EBITDA fwd (x)"] * ebitda_fwd - dn) / acc for t in valor_meta.COMPARABLES)
    pe = sorted(x * bpa for x in V["pe"].values())
    v["P/E fwd pares (P25-P75)"] = [None, pe[0], V["mult"], pe[-1]]
    v["EV/EBITDA fwd pares (P25-P75)"] = [None, ev[0], sum(ev) / 2, ev[1]]
    import statistics as st_
    v["EV/EBITDA fwd pares (P25-P75)"] = [None, ev[0], (st_.median([p[t]["EV/EBITDA fwd (x)"] for t in valor_meta.COMPARABLES]) * ebitda_fwd - dn) / acc, ev[-1]]
    nombres["P/E fwd pares (P25-P75)"] = "P/E comparables"
    nombres["EV/EBITDA fwd pares (P25-P75)"] = "EV/EBITDA comparables"
    mer = {r[0]: r[1] for r in valor_meta._bbg()["Mercado"].iter_rows(values_only=True) if r[0]}
    v["Rango 52 semanas (cierres)"] = [None, mer["Mínimo 52 semanas (BDP)"], None, mer["Máximo 52 semanas (BDP)"]]  # al 23-11-2026
    nombres["Rango 52 semanas (cierres)"] = "Rango 52 sem. (23-11-26)"
    filas = [(nombres[k], v[k][1], v[k][3], v[k][2] if k != "Rango 52 semanas (cierres)" else None) for k in orden]
    fig = football(filas, L, precio=valor_meta.PRECIO, objetivo=V["objetivo"], alto=1.75, ancho=A,
                    etiqueta_precio=f"Precio {num(valor_meta.PRECIO, L)}", etiqueta_objetivo=f"Objetivo {num(V['objetivo'], L)}")
    return izq(fig, 0.40, 0.95)


def f06(wb):
    enc, d = tabla(wb, "Fig_06_sensibilidad")
    cols = [h.split(" [")[0] for h in enc[1:]]
    return izq(mapa_calor([r[0] for r in d], cols, [r[1:] for r in d], L, base=(2, 2), alto=1.55, ancho=A), 0.22, 0.97)


def f07(wb):
    _, d = tabla(wb, "Fig_07_ingresos_margen")
    fig = barras_linea([r[0].replace("LTM 3T26", "LTM") for r in d], [mm(r[1]) for r in d], [r[2] for r in d],
                       "Ingresos, USD miles de MM", "Margen operacional", L, alto=1.85, ancho=A)
    ax, ax2 = fig.axes
    ax.set_ylim(0, max(mm(r[1]) for r in d) * 1.9)       # barras en la mitad baja, línea arriba
    lo, hi = min(r[2] for r in d), max(r[2] for r in d)
    ax2.set_ylim(lo - (hi - lo) * 1.3, hi + (hi - lo) * 0.3)
    fig.texts[1].set_x(0.62)
    ax.set_yticks([])
    return fig


def f08(wb):
    _, d = tabla(wb, "Fig_08_flujo_capex")
    cats = [r[0].replace("LTM 3T26", "LTM") for r in d]
    cfo = [mm(r[1]) if r[1] else None for r in d]
    capex = [mm(r[2]) for r in d]
    fcf = [mm(r[3]) for r in d]
    fig = figura(1.85, A)
    ax = ejes(fig, (0.10, 0.13, 0.86, 0.76))
    pos = np.arange(len(d))
    ax.axvspan(5.5, 7.5, color=tinte(AZUL, 0.08), zorder=0)
    ax.text(6.5, 228, "Consenso", ha="center", fontsize=4.0, color=TINTA_SECUNDARIA)
    ax.bar(pos[:6] - 0.18, cfo[:6], width=0.34, color=tinte(AZUL, 0.45), zorder=3)
    ax.bar(pos - (np.arange(len(d)) < 6) * -0.18, capex, width=0.34, color=AZUL_OSCURO, zorder=3)
    ax.plot(pos, fcf, color=NEGRO, linewidth=1.0, marker="o", markersize=2.6, markeredgecolor=BLANCO, markeredgewidth=0.4, zorder=5)
    for p, v in zip(pos, fcf):
        ax.text(p, v - 17 if v < 30 else v + 8, num(v, L, 0), ha="center", fontsize=3.9, color=NEGRO, fontweight="bold")
    ax.axhline(0, color=NEGRO, linewidth=0.4)
    ax.set_xticks(pos, cats, fontsize=4.0)
    ax.set_ylim(-75, 240)
    for k, (t, c) in enumerate((("■ Flujo operativo", tinte(AZUL, 0.45)), ("■ Capex", AZUL_OSCURO), ("● Flujo libre", NEGRO))):
        fig.text(0.10 + k * 0.29, 0.955, t, fontsize=4.3, color=c, fontweight="bold", va="center")
    ax.text(-0.5, 232, "USD miles de MM", fontsize=4.0, color=TINTA_SECUNDARIA)
    return fig


def f11(wb):
    _, d = tabla(wb, "Fig_11_tornado")
    corto = {"Prima de riesgo ±1 pp": "Prima de riesgo ±1 pp", "Beta 1,44 / 1,09": "Beta 1,44 / 1,09",
             "Crecimiento consenso ×0,85 / ×1,15": "Crecimiento ×0,85/×1,15", "Capex 2027-30 ∓15%": "Capex 2027-30 ∓15%",
             "Margen operacional ±3 pp": "Margen ±3 pp", "RONIC 11% / 25%": "RONIC 11% / 25%",
             "Crecimiento perpetuo ∓1 pp": "g perpetuo ∓1 pp", "Tasa de impuestos 18% / 13%": "Impuestos 18% / 13%"}
    filas = [(corto.get(r[0], r[0]), r[1], r[2]) for r in d]
    fig = tornado(filas, V["dcf"], L, alto=1.7, ancho=A, etiqueta_bajo="Desfavorable", etiqueta_alto="Favorable")
    ax = fig.axes[0]
    ax.axvline(valor_meta.PRECIO, color=NEGRO, linewidth=0.8, linestyle=(0, (4, 2)), zorder=4)
    ax.text(valor_meta.PRECIO, -1.0, f"Precio {num(valor_meta.PRECIO, L)}", ha="center", fontsize=4.0, fontweight="bold", color=NEGRO)
    ax.text(V["dcf"], -1.0, f"Base {num(V['dcf'], L)}", ha="center", fontsize=4.0, fontweight="bold", color=NEGRO)
    xs = [x for f in filas for x in f[1:]] + [valor_meta.PRECIO]
    ax.set_xlim(min(xs) * 0.93, max(xs) * 1.05)
    ax.set_ylim(-1.3, len(filas) - 0.4)
    return izq(fig, 0.37)


def f12(wb):
    """Matriz de riesgo 3×3: probabilidad (juicio del equipo, S37) × impacto en el precio objetivo (USD/acción)."""
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "valuacion"))
    import riesgo_capex
    R = riesgo_capex.sensibilidades_po()["riesgos"]
    prob = {"R0": 2, "R1": 2, "R2": 2, "R3": 2, "R4": 2, "R5": 1, "R6": 2, "R7": 1}
    banda = lambda d: 0 if abs(d) < 25 else 1 if abs(d) < 75 else 2
    H = A + 0.50                                              # matriz cuadrada arriba, leyenda abajo
    fig = figura(H, A)
    lado = 0.76 * A                                           # lado del cuadrado (in)
    ax = fig.add_axes([0.19, 1 - (lado + 0.08) / H, lado / A, lado / H])
    for pr in range(3):
        for im in range(3):
            sc = pr + im
            ax.add_patch(Rectangle((im, pr), 1, 1, facecolor=tinte(AZUL, 0.10 + 0.15 * sc), edgecolor=BLANCO, linewidth=1.0))
    celdas = {}
    for k, v in R.items():
        celdas.setdefault((prob[k] - 1, banda(v["delta_po"])), []).append(k)
    for (pr, im), ks in celdas.items():
        ks.sort(key=lambda k: -abs(R[k]["delta_po"]))
        for n_, k in enumerate(ks):
            x = im + 0.5 + (n_ - (len(ks) - 1) / 2) * 0.30
            col = AZUL_OSCURO if k == "R1" else NEGRO
            ax.scatter([x], [pr + 0.5], s=70, color=BLANCO, edgecolor=col, linewidth=0.9, zorder=4)
            ax.text(x, pr + 0.5, k, ha="center", va="center", fontsize=4.3, fontweight="bold", color=col, zorder=5)
    ax.set_xlim(0, 3); ax.set_ylim(0, 3)
    ax.set_xticks([0.5, 1.5, 2.5], ["Bajo\n< USD 25", "Medio\nUSD 25-75", "Alto\n> USD 75"], fontsize=3.9)
    ax.set_yticks([0.5, 1.5, 2.5], ["Baja", "Media", "Alta"], fontsize=4.2)
    ax.set_xlabel("Impacto en el precio objetivo (USD 656)", fontsize=4.0, color=TINTA_SECUNDARIA, labelpad=1)
    ax.set_ylabel("Probabilidad", fontsize=4.1, color=TINTA_SECUNDARIA)
    for sp in ax.spines.values():
        sp.set_visible(False)
    ax.tick_params(length=0, colors=TINTA_SECUNDARIA)
    nombres = {"R0": "P/E comparables −20%", "R1": "Capex sin retorno (cadena)", "R2": "Margen −5 pp",
               "R3": "Costos legales", "R4": "Beta 1,44", "R5": "Gobierno +0,5 pp", "R6": "Contingencias", "R7": "Autarquía y aranceles"}
    for n_, k in enumerate(nombres):
        col, fila = divmod(n_, 4)
        fig.text(0.04 + col * 0.52, (0.30 - fila * 0.105) / H, f"{k} {nombres[k]}: USD {num(R[k]['delta_po'], L, 0)}", fontsize=3.5, color=NEGRO if k != "R1" else AZUL_OSCURO,
                 fontweight="bold" if k == "R1" else "normal", va="center")
    return fig


def f27(wb):
    """Tornado del precio objetivo: cuánto mueve cada driver el objetivo (20% DCF + 80% múltiplos)."""
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "valuacion"))
    import riesgo_capex
    S = riesgo_capex.sensibilidades_po()
    corto = {"P/E de comparables ±20%": "P/E comparables ±20%", "Margen operacional ±3 pp": "Margen op. ±3 pp", "Peso del DCF 50% / 0%": "Peso DCF 50% / 0%",
             "Crecimiento ×0,85 / ×1,15": "Crecim. ×0,85 / ×1,15", "Prima de riesgo +1 / −1 pp": "Prima riesgo ±1 pp", "Capex 2027-30 +15% / −15%": "Capex ±15%"}
    filas = [(corto.get(n_, n_), min(a, b), max(a, b)) for n_, a, b in S["casos"]]
    fig = tornado(filas, S["base"], L, alto=1.95, ancho=A, etiqueta_bajo="Desfavorable", etiqueta_alto="Favorable")
    ax = fig.axes[0]
    ax.axvline(valor_meta.PRECIO, color=NEGRO, linewidth=0.8, linestyle=(0, (4, 2)), zorder=2)
    ax.text(valor_meta.PRECIO, -1.0, f"Precio {num(valor_meta.PRECIO, L)}", ha="right", fontsize=4.0, fontweight="bold", color=NEGRO)
    ax.text(S["base"], -1.0, f" Objetivo {num(S['base'], L)}", ha="left", fontsize=4.0, fontweight="bold", color=AZUL_OSCURO)
    ax.set_xlim(500, 810); ax.set_ylim(-1.3, len(filas) - 0.4)
    return izq(fig, 0.34)


def f28(wb):
    """Creación de valor: ROIC (capital promedio) y retorno sobre capital nuevo frente al WACC."""
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "valuacion"))
    import riesgo_capex
    C = riesgo_capex.creacion_de_valor()
    w = C["wacc"] * 100
    fig = figura(2.55, A)
    ax = ejes(fig, (0.11, 0.57, 0.66, 0.35))
    h = [x * 100 for x in C["roic_hist"]]; pb = [x * 100 for x in C["roic_base"]]; p1 = [x * 100 for x in C["roic_r1"]]
    xh = np.arange(len(h)); xp = np.arange(len(h), len(h) + len(pb))
    ax.fill_between(np.r_[xh, xp], np.r_[h, pb], w, color=tinte(AZUL, 0.22), zorder=1)
    ax.plot(xh, h, color=AZUL, linewidth=1.2, marker="o", markersize=2.2, zorder=4)
    ax.plot(np.r_[xh[-1], xp], np.r_[h[-1], pb], color=AZUL, linewidth=1.0, linestyle=(0, (3, 1.5)), zorder=4)
    ax.plot(np.r_[xh[-1], xp], np.r_[h[-1], p1], color=NEGRO, linewidth=0.9, linestyle=(0, (1, 1.2)), zorder=4)
    ax.axhline(w, color=NEGRO, linewidth=0.8, zorder=3)
    ax.text(0, w - 2.2, f"WACC {num(w, L, 1)}%", fontsize=4.0, fontweight="bold", color=NEGRO, va="top")
    ax.text(xp[-1] + 0.3, pb[-1], f"Base {num(pb[-1], L, 0)}%", fontsize=3.8, color=AZUL, fontweight="bold", va="center", clip_on=False)
    ax.text(xp[-1] + 0.3, p1[-1] - 1.5, f"R1 {num(p1[-1], L, 0)}%", fontsize=3.8, color=NEGRO, fontweight="bold", va="center", clip_on=False)
    ax.axvline(len(h) - 0.5, color=TINTA_SECUNDARIA, linewidth=0.5, linestyle=(0, (2, 2)))
    etiquetas = C["anios_hist"] + [f"'{a[2:]}E" for a in C["anios_proy"]]
    ax.set_xticks(np.arange(len(etiquetas))[::2], [etiquetas[i] if i < len(h) else etiquetas[i] for i in range(0, len(etiquetas), 2)], fontsize=3.5)
    ax.set_ylim(0, 62); ax.set_xlim(-0.3, len(etiquetas) - 0.2)
    ax.set_title("ROIC sobre capital invertido promedio, %", fontsize=4.2, loc="left", fontweight="bold", color=NEGRO, pad=2)
    ax2 = ejes(fig, (0.11, 0.09, 0.66, 0.30))
    limpiar(ax2, None)
    nombres = [a for a, _ in C["ronic"]]; vals = [v * 100 for _, v in C["ronic"]]
    cols = [NEGRO if abs(v - w) < 0.01 else AZUL for v in vals]
    ax2.bar(range(len(vals)), vals, width=0.62, color=cols, zorder=3)
    ax2.axhline(w, color=NEGRO, linewidth=0.8, linestyle=(0, (4, 2)), zorder=4)
    for i, v in enumerate(vals):
        ax2.text(i, v + 0.8, f"{num(v, L, 1)}%" + (f"\n+{num(v - w, L, 1)} pp" if v - w > 0.05 else "\nsin valor"), ha="center", fontsize=3.6, fontweight="bold",
                 color=NEGRO, linespacing=0.95)
    ax2.set_xticks(range(len(vals)), nombres, fontsize=3.4, linespacing=0.95)
    ax2.set_ylim(0, 31); ax2.set_yticks([])
    ax2.set_title("Retorno sobre capital nuevo (RONIC) frente al WACC", fontsize=4.2, loc="left", fontweight="bold", color=NEGRO, pad=2)
    return fig


# ---------------------------------------------------------------- anexos
def f13(wb):
    _, d = tabla(wb, "Fig_13_geografia")
    fig = barras([r[0] for r in d], {"Ingresos": [mm(r[1]) for r in d]}, L, horizontal=True, alto=1.3, ancho=A,
                 formato=lambda x: num(x, L, 1))
    ax = fig.axes[0]
    for p in ax.patches[1:]:
        p.set_color(AZUL_OSCURO)
    ax.set_xlim(0, mm(d[0][1]) * 1.6); ax.set_xticks([])
    ax.set_xlim(0, mm(d[0][1]) * 1.95)
    for k, r in enumerate(d):
        ax.text(mm(d[0][1]) * 1.94, k, f"{pct(r[2], L, 0)} · +{pct(r[3], L, 0)} a/a", ha="right", va="center", fontsize=4.0,
                color=TINTA_SECUNDARIA)
    return izq(fig, 0.27)


def f14(wb):
    _, d = tabla(wb, "Fig_14_rentabilidad_pares")
    fig = figura(1.7, A)
    ax = ejes(fig, (0.12, 0.15, 0.84, 0.80))
    limpiar(ax, "both")
    for r in d:
        meta = r[0] == "META"
        ax.scatter([r[1]], [r[2]], s=18 if meta else 10, color=AZUL if meta else NEGRO, edgecolor=BLANCO, linewidth=0.4, zorder=4)
        ax.text(r[1] + 1.5, r[2] + (1.5 if r[0] != "MSFT" else -2.5), r[0], fontsize=4.0, color=AZUL if meta else NEGRO,
                fontweight="bold" if meta else "normal")
    ax.axhline(11.26, color=TINTA_SECUNDARIA, linewidth=0.5, linestyle=(0, (2, 2)))
    ax.text(-12, 12.3, "Mediana pares ROIC 11%", fontsize=3.8, color=TINTA_SECUNDARIA)
    ax.set_xlabel("Margen operacional, % (último FY)", fontsize=4.2, color=TINTA_SECUNDARIA)
    ax.set_ylabel("ROIC, %", fontsize=4.2, color=TINTA_SECUNDARIA)
    ax.set_xlim(-14, 56); ax.set_ylim(-6, 30)
    return fig


def f15(wb):
    _, d = tabla(wb, "Fig_15_multiplos_pares")
    fig = barras([r[0].replace("Mediana pares", "Mediana") for r in d], {"P/E forward": [r[1] for r in d],
                 "EV/EBITDA forward": [r[2] for r in d]}, L, horizontal=True, alto=1.9, ancho=A, formato=lambda x: num(x, L, 1))
    return fig


def f16(wb):
    _, d = tabla(wb, "Fig_16_sbc")
    return barras([r[0].replace("LTM 3T26", "LTM") for r in d], {"Flujo libre reportado": [mm(r[1]) for r in d],
                  "Neto de SBC": [mm(r[3]) for r in d]}, L, alto=1.6, ancho=A, formato=lambda x: num(x, L, 1))


def f18(wb):
    _, d = tabla(wb, "Fig_18_flujos_vs_consenso")
    return barras([str(r[0]) for r in d], {"Equipo (SBC como costo)": [mm(r[1]) for r in d],
                  "Consenso": [mm(r[2]) for r in d]}, L, alto=1.6, ancho=A, formato=lambda x: num(x, L, 0))


def f19(wb):
    _, d = tabla(wb, "Fig_19_reality_labs")
    d = [r for r in d if r[0] != "LTM"]
    fig = figura(1.7, A)
    ax = ejes(fig, (0.10, 0.12, 0.86, 0.78))
    pos = np.arange(len(d))
    ax.bar(pos, [mm(r[1]) for r in d], width=0.6, color=AZUL, zorder=3)
    ax.bar(pos, [mm(r[2]) for r in d], width=0.6, color=NEGRO, zorder=3)
    for p, r in zip(pos, d):
        ax.text(p, mm(r[1]) + 0.6, num(mm(r[1]), L, 1), ha="center", fontsize=3.8, color=NEGRO)
        ax.text(p, mm(r[2]) - 2.4, num(mm(r[2]), L, 1), ha="center", fontsize=3.8, color=NEGRO)
    ax.axhline(0, color=NEGRO, linewidth=0.4)
    ax.set_xticks(pos, [r[0] for r in d], fontsize=4.0)
    ax.set_ylim(-9, 36)
    fig.text(0.10, 0.955, "■ Family of Apps", fontsize=4.3, color=AZUL, fontweight="bold", va="center")
    fig.text(0.45, 0.955, "■ Reality Labs", fontsize=4.3, color=NEGRO, fontweight="bold", va="center")
    ax.set_ylabel("Resultado operacional, USD miles de MM", fontsize=4.0, color=TINTA_SECUNDARIA)
    return fig


def r09(wb):
    _, d = tabla(wb, "Res_09_composicion_dcf")
    nombres = {"4T26": "4T26", "2027-2030": "2027-30", "2031-2035": "2031-35", "Terminal": "Valor terminal"}
    fmt = {round(mm(r[1]), 6): f"{num(mm(r[1]), L, 0)} ({pct(r[2], L, 0)})" for r in d}
    fig = barras([nombres[r[0]] for r in d], {"VP": [mm(r[1]) for r in d]}, L, destacar="Valor terminal", alto=1.6, ancho=A,
                 formato=lambda x: fmt[round(x, 6)])
    ax = fig.axes[0]
    ax.axhline(0, color=NEGRO, linewidth=0.4)
    ax.set_ylim(-260, 1200)
    ax.set_ylabel("Valor presente, USD miles de MM", fontsize=4.0, color=TINTA_SECUNDARIA)
    return fig


def f21(wb):
    """Cuotas del mercado publicitario global 2026e (datos entregados por el equipo)."""
    d = [("Meta", 243.5, 26.8), ("Google", 239.5, 26.4), ("Amazon", 82.1, 9.0), ("ByteDance", None, 7.9), ("Resto", None, 29.9)]
    fig = barras([r[0] for r in d], {"Participación": [r[2] for r in d]}, L, horizontal=True, alto=1.45, ancho=A,
                 formato=lambda x: f"{num(x, L, 1)}%")
    ax = fig.axes[0]
    cols = [AZUL, NEGRO, NEGRO, NEGRO, tinte(AZUL_OSCURO, 0.3)]
    for p_, c in zip(ax.patches, cols):
        p_.set_color(c)
    ax.set_xlim(0, 62); ax.set_xticks([])
    for k, r in enumerate(d):
        if r[1]:
            ax.text(61.5, k, f"USD {num(r[1], L, 1)} mil MM", ha="right", va="center", fontsize=4.0, color=TINTA_SECUNDARIA)
    ax.text(61.5, 3, "TikTok 4,8% + Douyin 3,1%", ha="right", va="center", fontsize=3.8, color=TINTA_SECUNDARIA)
    return izq(fig, 0.22)


def f22(wb):
    """Panel de ratios clave: Meta frente a Google y Amazon (Bloomberg, Pares)."""
    p = valor_meta.pares()
    meta = dict(p["META US Equity"])                         # múltiplos de Meta al cierre del 23-11-2026 (regla D08)
    ebitda_fwd = meta["EV actual (USD MM)"] / meta["EV/EBITDA fwd (x)"]
    meta["P/E fwd (x)"] = valor_meta.PRECIO / (626.42 / meta["P/E fwd (x)"])
    meta["EV/EBITDA fwd (x)"] = (valor_meta.PRECIO * valor_meta.ACCIONES + 112095 + 2747 - 82449) / ebitda_fwd
    p["META US Equity"] = meta
    emp = [("META US Equity", "Meta"), ("GOOGL US Equity", "Google"), ("AMZN US Equity", "Amazon")]
    paneles = [("Margen operacional, %", lambda r: r["Margen operacional (%)"], 0),
               ("ROIC, %", lambda r: r["ROIC (%)"], 0),
               ("Capex / ventas, %", lambda r: r["Capex / ventas (%)"] * 100, 0),
               ("Deuda neta / EBITDA, x", lambda r: r["Deuda neta / EBITDA (x)"], 2),
               ("P/E forward, x", lambda r: r["P/E fwd (x)"], 1),
               ("EV/EBITDA forward, x", lambda r: r["EV/EBITDA fwd (x)"], 1)]
    fig = figura(2.3, A)
    for k, (tit, fn, dec) in enumerate(paneles):
        fila_, col = divmod(k, 2)
        ax = fig.add_axes([0.04 + col * 0.50, 0.70 - fila_ * 0.32, 0.43, 0.20])
        limpiar(ax, None)
        vals = [fn(p[t]) for t, _ in emp]
        ax.bar(range(3), vals, width=0.62, color=[AZUL, NEGRO, AZUL_OSCURO], zorder=3)
        lo, hi = min(0, min(vals)), max(vals)
        for i, v_ in enumerate(vals):
            ax.text(i, v_ + (hi - lo) * 0.04 if v_ >= 0 else v_ - (hi - lo) * 0.16, num(v_, L, dec), ha="center", fontsize=3.9, color=NEGRO)
        ax.axhline(0, color=NEGRO, linewidth=0.3)
        ax.set_ylim(lo - (hi - lo) * 0.2 if lo < 0 else 0, hi * 1.25)
        ax.set_yticks([]); ax.set_xticks(range(3), [n for _, n in emp], fontsize=3.9)
        ax.set_title(tit, fontsize=4.3, color=NEGRO, fontweight="bold", loc="left", pad=2)
    return fig


def f23(wb):
    """Análisis horizontal de deuda y liquidez de Meta: caja, deuda financiera y arrendamientos (USD miles de MM)."""
    bbg = valor_meta._bbg()

    def h(nombre, cols):
        f = list(bbg[nombre].iter_rows(values_only=True))
        i0 = next(i for i, r in enumerate(f) if r[0] == "Concepto")
        idx = [f[i0].index(c) for c in cols]
        return {r[0]: [r[i] for i in idx] for r in f[i0 + 1:] if r[0]}
    A_ = h("EEFF_Anual", ["FY 2021", "FY 2022", "FY 2023", "FY 2024", "FY 2025"]); T_ = h("EEFF_Trim", ["Q3 2026"])
    g = lambda k: A_[k] + T_[k]
    caja = [a + b for a, b in zip(g("Caja y equivalentes"), g("Inversiones de corto plazo"))]
    arr = [a + b for a, b in zip(g("Arrendamiento operativo — corto plazo"), g("Arrendamiento operativo — largo plazo"))]
    deuda = [d - a for d, a in zip(g("Deuda total (Bloomberg)"), arr)]
    eb = A_["EBITDA (Bloomberg)"] + [104300]
    cats = ["2021", "2022", "2023", "2024", "2025", "3T26"]
    fig = figura(1.8, A)
    ax = ejes(fig, (0.08, 0.13, 0.90, 0.74))
    pos = np.arange(6)
    ax.bar(pos - 0.18, [mm(x) for x in caja], width=0.34, color=AZUL, zorder=3)
    ax.bar(pos + 0.18, [mm(x) for x in deuda], width=0.34, color=NEGRO, zorder=3)
    ax.bar(pos + 0.18, [mm(x) for x in arr], bottom=[mm(x) for x in deuda], width=0.34, color=tinte(AZUL_OSCURO, 0.4), zorder=3)
    for i in range(6):
        tot = mm(deuda[i] + arr[i])
        ax.text(pos[i] + 0.18, tot + 2, f"{num((deuda[i] + arr[i]) / eb[i], L, 1)}x", ha="center", fontsize=3.8, color=NEGRO, fontweight="bold")
        ax.text(pos[i] - 0.18, mm(caja[i]) + 2, num(mm(caja[i]), L, 0), ha="center", fontsize=3.8, color=AZUL)
    ax.set_xticks(pos, cats, fontsize=4.0); ax.set_ylim(0, 128)
    for k, (t, c) in enumerate((("■ Caja e inv. CP", AZUL), ("■ Deuda financiera", NEGRO), ("■ Arrendamientos", tinte(AZUL_OSCURO, 0.4)))):
        fig.text(0.08 + k * 0.29, 0.955, t, fontsize=4.2, color=c, fontweight="bold", va="center")
    ax.text(-0.5, 122, "USD miles de MM · sobre la deuda: deuda total / EBITDA", fontsize=3.8, color=TINTA_SECUNDARIA)
    return fig


def f24(wb):
    """Participación evolutiva (área apilada al 100%) de los ingresos publicitarios de Meta, Google y Amazon.
    Real 2019-2025 (10-K, modelos/datos_10k/ingresos_publicitarios.csv) y proyección 2026E-2030E con la CAGR 2023-2025 de cada
    empresa (ESTIMACIÓN DEL EQUIPO). No usa la tabla 2026e del equipo porque es neta de costos de adquisición de tráfico."""
    import csv
    ruta = RAIZ / "modelos" / "datos_10k" / "ingresos_publicitarios.csv"
    filas = [r for r in csv.DictReader(open(ruta, encoding="utf-8")) if not r["anio"].startswith("#")]
    emp = ["Meta", "Google", "Amazon"]
    anios = [int(r["anio"]) for r in filas]
    v = {e: [float(r[e]) for r in filas] for e in emp}
    ult = anios[-1]
    i23, i25 = anios.index(2023), anios.index(2025)
    for e in emp:
        g = (v[e][i25] / v[e][i23]) ** 0.5 - 1
        for k in range(1, 6):
            v[e].append(v[e][i25] * (1 + g) ** k)
    anios = anios + list(range(ult + 1, ult + 6))
    tot = [sum(v[e][i] for e in emp) for i in range(len(anios))]
    i25 = anios.index(2025)
    idx = {e: [v[e][i] / tot[i25] * 100 for i in range(len(anios))] for e in emp}   # total 2025 = 100
    sh = {e: [v[e][i] / tot[i] * 100 for i in range(len(anios))] for e in emp}
    itot = [t / tot[i25] * 100 for t in tot]
    fig = figura(1.7, A)
    ax = ejes(fig, (0.12, 0.12, 0.63, 0.78))
    cols = {"Meta": AZUL, "Google": NEGRO, "Amazon": tinte(AZUL_OSCURO, 0.45)}
    ax.stackplot(anios, [idx[e] for e in emp], colors=[cols[e] for e in emp], edgecolor=BLANCO, linewidth=0.4, zorder=3)
    ax.axvspan(2025, anios[-1], facecolor="none", hatch="////", edgecolor=(1, 1, 1, 0.45), linewidth=0, zorder=4)
    ax.axvline(2025, color=NEGRO, linewidth=0.6, linestyle=(0, (3, 2)), zorder=5)
    ax.axhline(100, color=TINTA_SECUNDARIA, linewidth=0.5, linestyle=(0, (2, 2)), zorder=5)
    top = itot[-1] * 1.12
    ax.text(2024.85, top * 0.985, "← Real (10-K)", fontsize=3.8, color=TINTA_SECUNDARIA, ha="right", va="top")
    ax.text(2025.15, top * 0.985, "Proyección →", fontsize=3.8, color=TINTA_SECUNDARIA, va="top")
    for i in (0, i25, len(anios) - 1):                       # índice total sobre la pila
        ax.text(anios[i], itot[i] + top * 0.02, num(itot[i], L, 0), ha="center" if 0 < i < len(anios) - 1 else ("left" if i == 0 else "right"),
                fontsize=4.2, fontweight="bold", color=NEGRO, zorder=6)
    acum = [0.0] * len(anios)
    for e in emp:                                            # participación dentro de cada banda (2025) y al final (2030E)
        mid = [a_ + x / 2 for a_, x in zip(acum, idx[e])]
        tc = BLANCO if e != "Amazon" else NEGRO
        ax.text(2025 - 0.15, mid[i25], num(sh[e][i25], L, 0) + "%", fontsize=3.9, color=tc, fontweight="bold",
                ha="right", va="center", zorder=6)
        ax.text(anios[-1] + 0.3, mid[-1], f"{e}\n{num(sh[e][-1], L, 0)}% en 2030E", fontsize=4.0, fontweight="bold", va="center",
                color=cols[e] if e != "Amazon" else AZUL_OSCURO, clip_on=False, linespacing=1.0)
        acum = [a_ + x for a_, x in zip(acum, idx[e])]
    ax.set_xlim(anios[0], anios[-1]); ax.set_ylim(0, top)
    ax.set_xticks(anios, [f"'{a % 100:02d}" if a <= 2025 else f"'{a % 100:02d}E" for a in anios], fontsize=3.8)
    ax.set_ylabel("Índice (total 2025 = 100)", fontsize=3.9, color=TINTA_SECUNDARIA)
    return fig


def f25(wb):
    """Evolución de márgenes de Meta (bruto, EBITDA, operacional, neto), FY2019-FY2025 y LTM 3T26 (Bloomberg)."""
    bbg = valor_meta._bbg()

    def h(nombre, cols):
        f = list(bbg[nombre].iter_rows(values_only=True))
        i0 = next(i for i, r in enumerate(f) if r[0] == "Concepto")
        idx = [f[i0].index(c) for c in cols]
        return {r[0]: [r[i] for i in idx] for r in f[i0 + 1:] if r[0]}
    anios = [f"FY {a}" for a in range(2019, 2026)]
    A_ = h("EEFF_Anual", anios); T_ = h("EEFF_Trim", ["LTM"])
    g = lambda k: A_[k] + T_[k]
    ven = g("Ingresos")
    series = [("Margen bruto", g("Utilidad bruta"), NEGRO, "-", "s"),
              ("Margen EBITDA", g("EBITDA (Bloomberg)"), AZUL_OSCURO, "--", "^"),
              ("Margen operacional", g("Resultado operacional"), AZUL, "-", "o"),
              ("Margen neto", g("Utilidad neta"), tinte(AZUL_OSCURO, 0.55), "-", "D")]
    cats = [str(a) for a in range(2019, 2026)] + ["LTM"]
    fig = figura(1.9, A)
    ax = ejes(fig, (0.11, 0.12, 0.66, 0.80))
    x = np.arange(len(cats))
    desp = {"Margen neto": -3.2, "Margen operacional": 1.6}
    for nombre, num_, col, ls, mk in series:
        y = [a / b * 100 for a, b in zip(num_, ven)]
        ax.plot(x, y, color=col, linestyle=ls, marker=mk, markersize=2.4, linewidth=1.1 if "operacional" in nombre else 0.8, zorder=4)
        ax.text(x[-1] + 0.25, y[-1] + desp.get(nombre, 0), f"{nombre.replace('Margen ', '').capitalize().replace('Ebitda', 'EBITDA')} {num(y[-1], L, 0)}%", fontsize=4.0,
                color=col if col != tinte(AZUL_OSCURO, 0.55) else AZUL_OSCURO, va="center", fontweight="bold", clip_on=False)
    adj = (79380 + 9890) / 241606 * 100                       # LTM sin el cargo legal del 3T26 (release 3T26, p. 1)
    ax.scatter([x[-1]], [adj], s=14, facecolor=BLANCO, edgecolor=AZUL, linewidth=0.8, zorder=5)
    ax.annotate(f"Operacional sin cargo legal {num(adj, L, 0)}%", (x[-1], adj), xytext=(-78, 34), textcoords="offset points", fontsize=3.8,
                color=AZUL, arrowprops=dict(arrowstyle="-", color=AZUL, linewidth=0.4))
    ax.set_xticks(x, cats, fontsize=4.0); ax.set_ylim(15, 90); ax.set_xlim(-0.3, len(cats) - 0.7)
    ax.set_ylabel("% de los ingresos", fontsize=4.0, color=TINTA_SECUNDARIA)
    return fig


def f26(wb):
    """Mezcla de ingresos 2025 (100%) de Meta, Google y Amazon: publicidad en azul, resto en negro (10-K 2025)."""
    import csv
    filas = [r for r in csv.DictReader(open(RAIZ / "modelos" / "datos_10k" / "mezcla_ingresos_2025.csv", encoding="utf-8"))
             if not r["empresa"].startswith("#")]
    emp = ["Meta", "Google", "Amazon"]
    fig = figura(1.55, A)
    ax = ejes(fig, (0.15, 0.10, 0.80, 0.80))
    limpiar(ax, "x")
    for k, e in enumerate(emp):
        v = [(r["linea"], float(r["usd_mm"]), int(r["publicidad"])) for r in filas if r["empresa"] == e]
        v.sort(key=lambda t: (-t[2], -t[1]))
        tot = sum(a for _, a, _ in v); hhi = sum((a / tot * 100) ** 2 for _, a, _ in v)
        left, ia, io = 0, 0, 0
        for nombre, a, pub in v:
            w = a / tot * 100
            col = [AZUL, AZUL_OSCURO, tinte(AZUL, 0.5)][ia % 3] if pub else [NEGRO, TINTA_SECUNDARIA, tinte(NEGRO, 0.35), tinte(NEGRO, 0.2)][io % 4]
            ia += pub; io += 1 - pub
            ax.barh(k, w, left=left, height=0.55, color=col, edgecolor=BLANCO, linewidth=0.4, zorder=3)
            corto = {"Publicidad": "Publicidad" if w > 30 else "Pub.", "Buscador y otros": "Buscador", "YouTube (anuncios)": "YouTube",
                     "Suscripciones y dispositivos": "Suscr.", "Google Cloud": "Cloud", "Tiendas en línea": "Tiendas en línea",
                     "Servicios a vendedores": "Vendedores", "AWS": "AWS"}.get(nombre, nombre)
            if w >= 9:
                ax.text(left + w / 2, k, f"{corto}\n{num(w, L, 0)}%", ha="center", va="center", fontsize=3.4, color=BLANCO,
                        linespacing=0.95, zorder=4)
            left += w
        ads = sum(a for _, a, p in v if p) / tot * 100
        ax.text(0, k - 0.42, f"Publicidad {num(ads, L, 0)}% · equivale a {num(10000 / hhi, L, 1)} negocios", fontsize=3.7,
                color=TINTA_SECUNDARIA, va="center")
    ax.set_yticks(range(3), emp, fontsize=4.4); ax.invert_yaxis(); ax.set_xlim(0, 100); ax.set_ylim(2.6, -0.65)
    ax.set_xticks([0, 25, 50, 75, 100], ["0%", "25%", "50%", "75%", "100%"], fontsize=3.8)
    return fig



# ---------------------------------------------------------------- figuras compactas X01-X05 (versión de columna de las 16:9 de figuras_extra.py)
def x01(wb):
    """Puente del margen operativo FY2025 (% de los ingresos): 10-K 2025."""
    ing, mo = 200966, 83276
    costos = [("Costo de\nventas", "Infraes-\ntructura", 36175), ("I+D", "Tecnología\ne IA", 57372),
              ("Marketing\ny ventas", "Ventas y\nservicio", 11991), ("G&A", "Soporte\ncorporativo", 12152)]
    assert ing - sum(c[2] for c in costos) == mo
    fig = figura(1.9, A)
    ax = ejes(fig, (0.10, 0.30, 0.88, 0.62))
    limpiar(ax, None)
    barras = [("Ingresos", "Total", 0, 100.0, AZUL, 1.0, "100,0%")]
    tope = 100.0
    for nom, esl, v in costos:
        pc = v / ing * 100
        barras.append((nom, esl, tope - pc, tope, NEGRO, 0.85, "−" + num(pc, L, 1) + "%"))
        tope -= pc
    barras.append(("Margen\noperativo", "USD 83.276\nMM", 0, mo / ing * 100, AZUL, 1.0, num(mo / ing * 100, L, 1) + "%"))
    for i, (nom, esl, b, t, col, al, lab) in enumerate(barras):
        ax.bar(i, t - b, bottom=b, width=0.66, color=col, alpha=al, zorder=3, linewidth=0)
        ax.text(i, t + 2.5, lab, ha="center", va="bottom", fontsize=4.4, fontweight="bold", color=NEGRO)
        if i < len(barras) - 1:
            ax.plot([i + 0.33, i + 0.67], [b if col == NEGRO else t] * 2, color=TINTA_SECUNDARIA, lw=0.4, ls=":", zorder=2)
        fig.text(0.10 + 0.88 * (i + 0.5) / len(barras), 0.245, nom, ha="center", va="top", fontsize=3.7, fontweight="bold", color=NEGRO)
        fig.text(0.10 + 0.88 * (i + 0.5) / len(barras), 0.135, esl, ha="center", va="top", fontsize=3.1, color=TINTA_SECUNDARIA)
    ax.set_ylim(0, 118); ax.set_xlim(-0.5, len(barras) - 0.5); ax.set_xticks([])
    ax.set_yticks([0, 50, 100], ["0%", "50%", "100%"], fontsize=3.8)
    ax.axhline(0, color=NEGRO, lw=0.4)
    return fig


def x02(wb):
    """Precio objetivo (USD) según WACC y crecimiento terminal g; 20% DCF a 12 meses + 80% P/E."""
    from dataclasses import replace
    import dcf_meta
    from riesgo_capex import _base
    _, _, F, _ = _base()
    w0 = dcf_meta.wacc(F)
    waccs = [w0 + d for d in (-0.01, -0.005, 0, 0.005, 0.01)]
    gs = [0.025, 0.030, 0.035, 0.040, 0.045]
    M = np.zeros((5, 5))
    for i, g in enumerate(gs):
        for j, w in enumerate(waccs):
            r = dcf_meta.valorar(replace(F, g=g, wacc_fijo=w))
            M[i, j] = 0.2 * (r["ps"] * (1 + V["ke"] + (w - w0)) - V["div"]) + 0.8 * V["mult"]
    P = valor_meta.PRECIO
    fig = figura(1.85, A)
    ax = fig.add_axes([0.19, 0.20, 0.78, 0.68])
    from matplotlib.colors import LinearSegmentedColormap
    cm = LinearSegmentedColormap.from_list("m", [tinte(AZUL, 0.12), tinte(AZUL, 0.55), AZUL_OSCURO])
    ax.imshow(M, cmap=cm, aspect="auto", vmin=M.min() - 8, vmax=M.max() + 4)
    for i in range(5):
        for j in range(5):
            f = (M[i, j] - M.min()) / (M.max() - M.min())
            ax.text(j, i, num(M[i, j], L, 0), ha="center", va="center", fontsize=4.6, color=BLANCO if f > 0.55 else NEGRO,
                    fontweight="bold" if (i, j) == (2, 2) else "normal")
            if M[i, j] / P - 1 > 0.15:
                ax.add_patch(Rectangle((j - .5, i - .5), 1, 1, fill=False, ec=NEGRO, lw=0.5, ls=":"))
    ax.add_patch(Rectangle((1.5, 1.5), 1, 1, fill=False, ec=NEGRO, lw=1.0))
    ax.set_xticks(range(5), [num(w * 100, L, 1) + "%" for w in waccs], fontsize=4.2)
    ax.set_yticks(range(5), [num(g * 100, L, 1) + "%" for g in gs], fontsize=4.2)
    ax.set_xlabel("WACC", fontsize=4.4, labelpad=1.5)
    ax.set_ylabel("Crecimiento terminal g", fontsize=4.4, labelpad=1.5)
    for s_ in ax.spines.values():
        s_.set_visible(False)
    ax.tick_params(length=0, pad=1.5)
    return fig


def x04(wb):
    """P/E y EV/EBITDA forward: Meta (al cierre, como F22) frente a los comparables."""
    p = valor_meta.pares()
    meta = dict(p["META US Equity"])
    ebitda_fwd = meta["EV actual (USD MM)"] / meta["EV/EBITDA fwd (x)"]
    meta["P/E fwd (x)"] = valor_meta.PRECIO / (626.42 / meta["P/E fwd (x)"])
    meta["EV/EBITDA fwd (x)"] = (valor_meta.PRECIO * valor_meta.ACCIONES + 112095 + 2747 - 82449) / ebitda_fwd
    p["META US Equity"] = meta
    usados = ["GOOGL US Equity", "MSFT US Equity", "RDDT US Equity"]
    orden = ["META US Equity", "MSFT US Equity", "AMZN US Equity", "GOOGL US Equity", "RDDT US Equity", "PINS US Equity", "SNAP US Equity"]
    fig = figura(1.75, A)
    for k, (campo, tit) in enumerate((("P/E fwd (x)", "P/E forward"), ("EV/EBITDA fwd (x)", "EV/EBITDA forward"))):
        ax = fig.add_axes([0.17 + k * 0.42, 0.08, 0.36, 0.76])
        limpiar(ax, None)
        vals = [p[t][campo] for t in orden]
        y = np.arange(len(orden))[::-1]
        cols = [AZUL if t.startswith("META") else NEGRO if t in usados else tinte(NEGRO, 0.3) for t in orden]
        ax.barh(y, vals, 0.62, color=cols, zorder=3)
        for yi, v_ in zip(y, vals):
            ax.text(v_ + 0.4, yi, num(v_, L, 1), va="center", fontsize=3.8, color=NEGRO, zorder=5, bbox=dict(fc="white", ec="none", pad=0.4))
        med = st.median([p[t][campo] for t in usados])
        ax.axvline(med, color=TINTA_SECUNDARIA, lw=0.5, ls="--", zorder=2)
        ax.set_xlim(0, max(vals) * 1.25); ax.set_xticks([])
        ax.set_yticks(y, [t.split()[0] for t in orden] if k == 0 else [""] * len(orden), fontsize=4.2)
        fig.text(0.17 + k * 0.42, 0.93, tit, fontsize=4.6, fontweight="bold", color=NEGRO)
        fig.text(0.17 + k * 0.42 + 0.36, 0.045, "mediana " + num(med, L, 1) + "x", fontsize=3.4, color=TINTA_SECUNDARIA, ha="right")
    return fig


def x05(wb):
    """Crecimiento del ingreso = (1 + impresiones) × (1 + precio) − 1, con el consenso y el 3T26."""
    fig = figura(1.7, A)
    ax = fig.add_axes([0.13, 0.17, 0.83, 0.78])
    from matplotlib.colors import LinearSegmentedColormap
    cm = LinearSegmentedColormap.from_list("m", [tinte(AZUL, 0.1), tinte(AZUL, 0.6), AZUL_OSCURO])
    xs = np.linspace(0, 20, 120)
    xx, yy = np.meshgrid(xs, np.linspace(0, 20, 120))
    ax.imshow((1 + xx / 100) * (1 + yy / 100) * 100 - 100, extent=(0, 20, 0, 20), origin="lower", cmap=cm, aspect="auto")
    ax.plot(xs, (1.221 / (1 + xs / 100) - 1) * 100, color=NEGRO, lw=0.8, ls="--")
    ax.plot(xs, (1.278 / (1 + xs / 100) - 1) * 100, color=NEGRO, lw=0.8)
    ax.set_xlim(0, 20); ax.set_ylim(0, 20)
    ax.plot(10, 14, marker="o", ms=3.2, mfc=BLANCO, mec=NEGRO, mew=0.8, zorder=4)
    ax.text(10.9, 17.0, "3T26: impresiones +10%,\nprecio +14% (≈ +25%)", fontsize=3.6, color=BLANCO, fontweight="bold", va="bottom")
    ax.text(13.2, 11.2, "Consenso 2026: +27,8%", fontsize=3.6, color=BLANCO, fontweight="bold", rotation=-24)
    ax.text(0.8, 1.0, "Consenso 2027: +22,1% (punteada)", fontsize=3.6, color=NEGRO, fontweight="bold")
    ax.set_xticks([0, 5, 10, 15, 20], ["0", "5", "10", "15", "20"], fontsize=4.0)
    ax.set_yticks([0, 5, 10, 15, 20], ["0", "5", "10", "15", "20"], fontsize=4.0)
    ax.set_xlabel("Impresiones de anuncios, crecimiento %", fontsize=4.2, labelpad=1.5)
    ax.set_ylabel("Precio por anuncio, crecimiento %", fontsize=4.2, labelpad=1.5)
    for s_ in ax.spines.values():
        s_.set_visible(False)
    ax.tick_params(length=0, pad=1.5)
    return fig



def x06(wb):
    """Precio objetivo (USD) si se materializa cada riesgo, medido solo (riesgo_capex.py)."""
    from riesgo_capex import sensibilidades_po
    r = sensibilidades_po()
    base, P = r["base"], r["precio"]
    nom = {"R0": "P/E comparables −20%", "R1": "Capex sin retorno", "R2": "Margen −5 pp", "R3": "Costos legales", "R4": "Más deuda (beta)",
           "R5": "Control fundador", "R6": "Contingencias", "R7": "Autarquía/aranceles"}
    datos = sorted(((k, r["riesgos"][k]["po"]) for k in nom), key=lambda x: x[1])
    fig = figura(1.9, A)
    ax = fig.add_axes([0.34, 0.10, 0.62, 0.78])
    limpiar(ax, None)
    y = np.arange(len(datos))[::-1]
    for yi, (k, po) in zip(y, datos):
        ax.barh(yi, po - base, left=base, height=0.62, color=AZUL if k == datos[0][0] else NEGRO, zorder=3)
        ax.text(po - 3, yi, num(po, L, 0), ha="right", va="center", fontsize=3.9, color=NEGRO, fontweight="bold")
    for xv, txt, col in ((base, "Base 656", NEGRO), (P, "Cierre 598", AZUL_OSCURO), (P * 0.85, "VENDER 508", TINTA_SECUNDARIA)):
        ax.axvline(xv, color=col, lw=0.6, ls="-" if xv == base else "--", zorder=2)
        ax.text(xv, len(datos) - 0.3, txt, ha="center", va="bottom", fontsize=3.5, color=col, fontweight="bold")
    ax.set_xlim(470, 665); ax.set_ylim(-0.6, len(datos) + 0.2)
    ax.set_yticks(y, [f"{k} {nom[k]}" for k, _ in datos], fontsize=3.8)
    ax.set_xticks([500, 550, 600, 650], ["500", "550", "600", "650"], fontsize=3.8)
    return fig


def x07(wb):
    """DAP trimestral (3T24-3T26) y crecimiento anual de impresiones y precio por anuncio (8-K de Meta)."""
    dap = [("3T24", 3.29, 5, 7, 11), ("4T24", 3.35, 5, 6, 14), ("1T25", 3.43, 6, 5, 10), ("2T25", 3.48, 6, 11, 9), ("3T25", 3.54, 8, 14, 10),
           ("4T25", 3.58, 7, 18, 6), ("1T26", 3.56, 4, 19, 12), ("2T26", 3.60, 3, 14, 12), ("3T26", 3.64, 3, 10, 14)]
    x = np.arange(9)
    fig = figura(1.9, A)
    a1 = fig.add_axes([0.04, 0.56, 0.94, 0.28])
    limpiar(a1, None)
    a1.bar(x, [d[1] for d in dap], 0.64, color=AZUL, zorder=3)
    for xi, d in zip(x, dap):
        a1.text(xi, d[1] + 0.025, f"{num(d[1], L, 2)}\n+{d[2]}%", ha="center", va="bottom", fontsize=3.4, color=NEGRO)
    a1.set_ylim(3.0, 3.95); a1.set_xticks(x, [""] * 9); a1.set_yticks([])
    a1.axhline(3.0, color=NEGRO, lw=0.3)
    fig.text(0.04, 0.95, "DAP, miles de millones (variación anual)", fontsize=4.2, fontweight="bold", color=NEGRO, va="center")
    a2 = fig.add_axes([0.04, 0.12, 0.94, 0.26])
    limpiar(a2, None)
    a2.bar(x - 0.17, [d[3] for d in dap], 0.32, color=AZUL, zorder=3)
    a2.bar(x + 0.17, [d[4] for d in dap], 0.32, color=NEGRO, zorder=3)
    for xi, d in zip(x, dap):
        a2.text(xi - 0.17, d[3] + 0.6, str(d[3]), ha="center", fontsize=3.4, color=NEGRO)
        a2.text(xi + 0.17, d[4] + 0.6, str(d[4]), ha="center", fontsize=3.4, color=NEGRO)
    a2.set_ylim(0, 24); a2.set_xticks(x, [d[0] for d in dap], fontsize=3.5); a2.set_yticks([])
    a2.axhline(0, color=NEGRO, lw=0.3)
    fig.text(0.04, 0.46, "■ Impresiones", fontsize=4.0, fontweight="bold", color=AZUL, va="center")
    fig.text(0.31, 0.46, "■ Precio por anuncio", fontsize=4.0, fontweight="bold", color=NEGRO, va="center")
    fig.text(0.65, 0.46, "(variación anual, %)", fontsize=3.6, color=TINTA_SECUNDARIA, va="center")
    return fig


FIGURAS = {"F01": f01, "F02": f02, "F03": f03, "F04": f04, "F05": f05, "F06": f06, "F07": f07, "F08": f08, "F11": f11,
           "F12": f12, "F13": f13, "F16": f16, "F18": f18, "F19": f19, "R09": r09, "F21": f21, "F22": f22, "F23": f23, "F24": f24, "F25": f25, "F26": f26, "F27": f27, "F28": f28, "X01": x01, "X02": x02, "X04": x04, "X05": x05, "X06": x06, "X07": x07}


def main(libro=LIBRO, salida=SALIDA):
    wb = openpyxl.load_workbook(libro, data_only=True)
    Path(salida).mkdir(parents=True, exist_ok=True)
    for cod, fn in FIGURAS.items():
        try:
            guardar(fn(wb), Path(salida) / f"{cod}.png")
        except FileNotFoundError as e:                       # p. ej. F24 sin modelos/datos_10k/ingresos_publicitarios.csv
            print("omitida", cod, "→", e.filename)
            continue
        print("ok", cod)


if __name__ == "__main__":
    main(*(sys.argv[1:3]))
