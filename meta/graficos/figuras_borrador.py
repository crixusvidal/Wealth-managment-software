"""Figuras del borrador del informe de Meta (formato de la pauta: una columna, Times 12) desde Meta_Datos_Graficos.xlsx.

Cada figura lee la tabla de su hoja (entre «1. TABLA DE DATOS» y «2. FICHA») y elige la plantilla explícitamente,
sin depender de la detección automática de generar_meta.py. Solo español (S34). Paleta de estilo_meta.py.

Uso: python3 figuras_borrador.py [libro.xlsx] [carpeta_salida]
Las figuras se dibujan a 2,3 in de ancho y se insertan en el Word a ~3,2 in: el texto queda en ~6 pt o más.
"""
import sys
from pathlib import Path

import numpy as np
import openpyxl

from estilo_meta import (AZUL, AZUL_OSCURO, BLANCO, NEGRO, TINTA_SECUNDARIA, ejes, figura, guardar, limpiar, num, pct,
                         tinte)
from plantillas import barras, barras_linea, cascada, football, mapa_calor, tornado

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
    vals = [v["Bajista"], v["Base"], v["Alcista"], v["Precio objetivo equipo 12m"]]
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
    fig = barras([r[0] for r in d], {"2026E": [r[1] * 100 for r in d], "2027E": [r[2] * 100 for r in d]}, L, alto=1.7, ancho=A,
                 formato=lambda x: num(x, L, 0))
    ax = fig.axes[0]
    ax.set_yticks([]); ax.grid(False)
    ax.text(-0.45, ax.get_ylim()[1] * 0.97, "Crecimiento de ventas, %", fontsize=4.0, color=TINTA_SECUNDARIA, va="top")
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
    filas = [(nombres[k], v[k][1], v[k][3], v[k][2] if k != "Rango 52 semanas (cierres)" else None) for k in orden]
    fig = football(filas, L, precio=626.42, objetivo=601.83, alto=2.0, ancho=A,
                    etiqueta_precio="Precio 626", etiqueta_objetivo="Objetivo 602")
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
             "Crecimiento perpetuo ∓1 pp": "g perpetuo ∓1 pp", "Tasa de impuestos 22% / 16%": "Impuestos 22% / 16%"}
    filas = [(corto.get(r[0], r[0]), r[1], r[2]) for r in d]
    fig = tornado(filas, 473.12, L, alto=1.95, ancho=A, etiqueta_bajo="Desfavorable", etiqueta_alto="Favorable")
    ax = fig.axes[0]
    ax.axvline(626.42, color=NEGRO, linewidth=0.8, linestyle=(0, (4, 2)), zorder=4)
    ax.text(626.42, -1.0, "Precio 626", ha="center", fontsize=4.0, fontweight="bold", color=NEGRO)
    ax.text(473.12, -1.0, "Base 473", ha="center", fontsize=4.0, fontweight="bold", color=NEGRO)
    ax.set_xlim(330, 680)
    ax.set_ylim(-1.3, len(filas) - 0.4)
    return izq(fig, 0.37)


def f12(wb):
    _, d = tabla(wb, "Fig_12_matriz_riesgos")
    fig = figura(1.75, A)
    ax = ejes(fig, (0.12, 0.15, 0.84, 0.80))
    limpiar(ax, "both")
    ax.axvspan(1.5, 3.3, ymin=0.5, color=tinte(AZUL, 0.08), zorder=0)
    vistos = {}
    for r in d:
        cod = r[0].split()[0]
        x, y = r[1], abs(r[2])
        k = vistos.get(x, 0); vistos[x] = k + 1
        ax.scatter([x], [y], s=16, color=AZUL if y > 90 else NEGRO, edgecolor=BLANCO, linewidth=0.4, zorder=4)
        dy = 9 if cod == "R5" else 0
        ax.text(x + (0 if dy else 0.07), y + dy, f"{cod} {r[0].split(' ', 1)[1]}", fontsize=3.7, va="center", color=NEGRO,
                ha="left" if not dy else "left")
    ax.set_xlim(0.7, 3.3); ax.set_ylim(0, 190)
    ax.set_xticks([1, 2, 3], ["Baja", "Media", "Alta"], fontsize=4.2)
    ax.set_xlabel("Probabilidad (juicio del equipo)", fontsize=4.2, color=TINTA_SECUNDARIA)
    ax.set_ylabel("Impacto, USD/acción", fontsize=4.2, color=TINTA_SECUNDARIA)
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


FIGURAS = {"F01": f01, "F02": f02, "F03": f03, "F04": f04, "F05": f05, "F06": f06, "F07": f07, "F08": f08, "F11": f11,
           "F12": f12, "F13": f13, "F14": f14, "F15": f15, "F16": f16, "F18": f18, "F19": f19, "R09": r09}


def main(libro=LIBRO, salida=SALIDA):
    wb = openpyxl.load_workbook(libro, data_only=True)
    Path(salida).mkdir(parents=True, exist_ok=True)
    for cod, fn in FIGURAS.items():
        guardar(fn(wb), Path(salida) / f"{cod}.png")
        print("ok", cod)


if __name__ == "__main__":
    main(*(sys.argv[1:3]))
