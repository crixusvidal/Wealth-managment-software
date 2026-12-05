"""Figuras 16:9 extra del informe de Meta (cascada de margen, mapa de calor del PO, Reality Labs, múltiplos, drivers).

Salida: meta/informe/figuras/extra/*.png (400 dpi). Todo en español. Datos: 10-K FY2025 (cascada), Meta_Datos_Graficos.xlsx,
Meta_Bloomberg (pares) y dcf_meta/valor_meta (valuación). Uso: python3 figuras_extra.py
"""
import statistics as st
import sys
from dataclasses import replace
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from matplotlib.colors import LinearSegmentedColormap

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "valuacion"))
import dcf_meta  # noqa: E402
import valor_meta  # noqa: E402
from estilo_meta import AZUL, AZUL_OSCURO, NEGRO, TINTA_SECUNDARIA, num, tinte  # noqa: E402

RAIZ = Path(__file__).resolve().parents[1]
SALIDA = RAIZ / "informe" / "figuras" / "extra"
W, H = 10.0, 5.625
GRIS = "#8c8c8c"
GRIS_T = "#6b6b6b"
ROJO = "#c0392b"
plt.rcParams.update({"font.family": "DejaVu Sans", "figure.facecolor": "white", "axes.facecolor": "white"})


def lienzo():
    fig = plt.figure(figsize=(W, H))
    return fig


def cabecera(fig, titulo, sub, fuente, y_sub=0.885):
    fuente = fuente.replace("\n", "\n")
    fig.text(0.05, 0.945, titulo, fontsize=14.5, fontweight="bold", va="center")
    fig.text(0.05, y_sub, sub, fontsize=10.5, color=GRIS_T, va="center")
    fig.text(0.05, 0.035, fuente, fontsize=7.5, color=GRIS_T, va="center")


def guardar(fig, nombre):
    SALIDA.mkdir(parents=True, exist_ok=True)
    fig.savefig(SALIDA / nombre, dpi=400)
    plt.close(fig)
    print("ok", nombre)


def limpio(ax, y=True):
    for s in ("top", "right", "left" if not y else "bottom"):
        ax.spines[s].set_visible(False)
    ax.tick_params(length=0)


# ---------------------------------------------------------------- 1. cascada de margen operativo FY2025
def cascada_margen(meta=True):
    ing = 200966
    costos = [("Costo de ventas", "Infraestructura", 36175), ("I+D", "Tecnología e IA", 57372),
              ("Marketing y ventas", "Ventas y servicio", 11991), ("G&A", "Soporte corporativo", 12152)]
    mo = 83276
    calc = ing - sum(c[2] for c in costos)
    if calc != mo:
        raise SystemExit(f"NO CUADRA: ingresos − costos = {calc:,} ≠ {mo:,}")
    p = lambda x: x / ing * 100
    TOT, COS, ALF = (AZUL, NEGRO, 0.85) if meta else (GRIS, ROJO, 0.55)
    fmt = lambda x, signo="": signo + num(x, "es", 1) + "%"
    fig = lienzo()
    cabecera(fig, "De cada US$ 1 de ingreso, Meta retuvo 41¢ como margen operativo en 2025",
             "Puente de margen FY2025 · % de los ingresos (US$ 200.966 mm = 100%)",
             "Fuente: Meta Platforms, Formulario 10-K FY2025 y comunicado de resultados Q4 2025. Cifras en US$ millones.")
    ax = fig.add_axes([0.07, 0.25, 0.90, 0.56])
    fondo, tope = [], 100.0
    barras = [("Ingresos", "Total", 0, 100.0, TOT, 1.0, fmt(100.0))]
    for nom, eslabon, v in costos:
        barras.append((nom, eslabon, tope - p(v), tope, COS, ALF, fmt(p(v), "−")))
        tope -= p(v)
    barras.append(("Margen operativo", "US$ 83.276 mm", 0, p(mo), TOT, 1.0, fmt(p(mo))))
    for i, (nom, esl, b, t, col, al, lab) in enumerate(barras):
        ax.bar(i, t - b, bottom=b, width=0.62, color=col, alpha=al, zorder=3, linewidth=0)
        ax.text(i, t + 2.0, lab, ha="center", va="bottom", fontsize=11, fontweight="bold")
        if i < len(barras) - 1:
            nivel = b if (col == COS) else t
            ax.plot([i + 0.31, i + 1 - 0.31], [nivel, nivel], color=GRIS, lw=0.7, ls=":", zorder=2)
    ax.set_ylim(0, 112); ax.set_xlim(-0.5, len(barras) - 0.5)
    ax.set_yticks([0, 25, 50, 75, 100], ["0%", "25%", "50%", "75%", "100%"], fontsize=9, color=GRIS_T)
    ax.set_xticks([])
    limpio(ax); ax.spines["bottom"].set_color(GRIS)
    for i, (nom, esl, *_r) in enumerate(barras):
        x = (0.07 + 0.90 * (i + 0.5) / len(barras))
        fig.text(x, 0.20, nom, ha="center", fontsize=10.5, fontweight="bold")
        fig.text(x, 0.155, esl, ha="center", fontsize=9, color=GRIS_T)
    fig.text(0.30, 0.095, "■", ha="right", fontsize=11, color=COS, alpha=ALF)
    fig.text(0.305, 0.095, "Negro: eslabón de la cadena que consume margen" if meta else "Rojo: eslabón de la cadena que consume margen", ha="left", fontsize=9, color=GRIS_T)
    fig.text(0.665, 0.095, "■", ha="right", fontsize=11, color=TOT)
    fig.text(0.67, 0.095, "Azul: totales" if meta else "Gris: totales", ha="left", fontsize=9, color=GRIS_T)
    guardar(fig, "01_cascada_margen_operativo_FY2025.png" if meta else "01_cascada_margen_operativo_FY2025_gris_rojo.png")
    return calc, [round(p(c[2]), 1) for c in costos]


# ---------------------------------------------------------------- 2. mapa de calor del PO: WACC × g
def mapa_po():
    V = valor_meta.precio_objetivo()
    from riesgo_capex import _base
    _, _, F, _ = _base()
    w0 = dcf_meta.wacc(F)
    ke0 = V["ke"]
    waccs = [w0 + d for d in (-0.01, -0.005, 0, 0.005, 0.01)]
    gs = [0.025, 0.030, 0.035, 0.040, 0.045]
    M = np.zeros((len(gs), len(waccs)))
    for i, g in enumerate(gs):
        for j, w in enumerate(waccs):
            r = dcf_meta.valorar(replace(F, g=g, wacc_fijo=w))
            d12 = r["ps"] * (1 + ke0 + (w - w0)) - V["div"]
            M[i, j] = 0.2 * d12 + 0.8 * V["mult"]
    P = valor_meta.PRECIO
    lo, hi = P * 0.9, P * 1.1
    fig = lienzo()
    cabecera(fig, "El precio objetivo se mueve poco con WACC y g: el múltiplo pesa 80%",
             "Precio objetivo por acción (USD) · 20% DCF a 12 meses + 80% P/E de comparables · WACC × crecimiento terminal (g)",
             f"Fuente: modelo DCF del equipo (dcf_meta.py) y múltiplos Bloomberg. Cierre USD {num(P,'es',2)} (23-11-2026). "
             "Celdas: precio objetivo y alza sobre el cierre.")
    ax = fig.add_axes([0.12, 0.22, 0.80, 0.60])
    cm = LinearSegmentedColormap.from_list("m", [tinte(AZUL, 0.12), tinte(AZUL, 0.55), AZUL_OSCURO])
    ax.imshow(M, cmap=cm, aspect="auto", vmin=M.min() - 8, vmax=M.max() + 4)
    for i in range(len(gs)):
        for j in range(len(waccs)):
            v = M[i, j]
            base = (i == 2 and j == 2)
            col = "white" if (v - M.min()) / (M.max() - M.min()) > 0.55 else NEGRO
            ax.text(j, i, f"{num(v,'es',0)}\n{"+" if v>P else ""}{num((v/P-1)*100,'es',1)}%", ha="center", va="center", fontsize=11,
                    fontweight="bold" if base else "normal", color=col)
    j0 = 2
    ax.add_patch(plt.Rectangle((j0 - .5, 1.5), 1, 1, fill=False, ec=NEGRO, lw=2.2))
    ax.set_xticks(range(5), [num(w * 100, "es", 1) + "%" for w in waccs], fontsize=10)
    ax.set_yticks(range(5), [num(g * 100, "es", 1) + "%" for g in gs], fontsize=10)
    ax.set_xlabel(f"WACC (base {num(w0*100,'es',1)}%; el costo del patrimonio se mueve igual)", fontsize=10.5, labelpad=8)
    ax.set_ylabel("Crecimiento terminal g (base 3,5%)", fontsize=10.5)
    
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(length=0)
    n = int((M / P - 1 > 0.15).sum())
    fig.text(0.12, 0.075, f"Rango: USD {num(M.min(),'es',0)} a {num(M.max(),'es',0)} (+{num((M.min()/P-1)*100,'es',1)}% a +{num((M.max()/P-1)*100,'es',1)}% sobre el cierre).\n"
             f"Banda Mantener = ±15%: {25-n} de 25 celdas son Mantener; las {n} con borde punteado superan +15% (Comprar).", fontsize=9, color=GRIS_T)
    for i in range(5):
        for j in range(5):
            if M[i, j] / P - 1 > 0.15:
                ax.add_patch(plt.Rectangle((j - .5, i - .5), 1, 1, fill=False, ec=NEGRO, lw=1.2, ls=":"))
    guardar(fig, "02_mapa_calor_PO_wacc_g.png")
    return M, w0


# ---------------------------------------------------------------- 3. Reality Labs vs Family of Apps
def reality_labs():
    wb = openpyxl.load_workbook(RAIZ / "modelos" / "Meta_Datos_Graficos.xlsx", data_only=True)
    filas = [r for r in wb["Fig_19_reality_labs"].iter_rows(min_row=7, max_row=15, values_only=True) if r[0]]
    d = [r for r in filas if r[0] != "LTM"]
    ltm = next(r for r in filas if r[0] == "LTM")
    q = [r[0] for r in d]; foa = [r[1] / 1000 for r in d]; rl = [r[3] / 1000 for r in d]
    fig = lienzo()
    cabecera(fig, "Reality Labs consume 19% del resultado operacional de Family of Apps",
             "Resultado operacional trimestral por segmento · USD miles de millones",
             "Fuente: Meta, informes trimestrales (Bloomberg, libro META_Bloomberg_RC_VF.xlsx). Los costos compartidos asignados a cada segmento no son observables.")
    ax = fig.add_axes([0.07, 0.17, 0.62, 0.64])
    x = np.arange(len(q))
    ax.bar(x, foa, 0.62, color=AZUL, zorder=3); ax.bar(x, rl, 0.62, color=NEGRO, zorder=3)
    for xi, a, b in zip(x, foa, rl):
        ax.text(xi, a + 0.6, num(a, "es", 1), ha="center", fontsize=9.5)
        ax.text(xi, b - 0.6, num(b, "es", 1), ha="center", va="top", fontsize=9.5)
    ax.axhline(0, color=NEGRO, lw=0.7)
    ax.set_ylim(-9.5, 35); ax.set_xticks(x, q, fontsize=10)
    ax.set_yticks([-5, 0, 10, 20, 30], ["−5", "0", "10", "20", "30"], fontsize=9, color=GRIS_T)
    limpio(ax); ax.spines["bottom"].set_visible(False)
    ax.annotate("3T26: FoA cae a 17,1\n(25,0 un año antes, −31%)", xy=(7, foa[-1]), xytext=(4.9, 31.5), fontsize=9,
                arrowprops=dict(arrowstyle="-", color=GRIS, lw=0.8), va="center")
    fig.text(0.07, 0.845, "■ Family of Apps", color=AZUL, fontsize=10, fontweight="bold")
    fig.text(0.22, 0.845, "■ Reality Labs", color=NEGRO, fontsize=10, fontweight="bold")
    # panel LTM y razón
    ax2 = fig.add_axes([0.76, 0.17, 0.21, 0.65])
    pc = [r[5] * 100 for r in d]
    ax2.plot(range(len(q)), pc, color=NEGRO, marker="o", ms=4, lw=1.4, zorder=3)
    ax2.axhline(ltm[5] * 100, color=AZUL, lw=1, ls="--")
    ax2.text(0, ltm[5] * 100 + 1.0, f"LTM {num(ltm[5]*100,'es',1)}%", color=AZUL, fontsize=9, fontweight="bold")
    ax2.set_ylim(10, 28); ax2.set_xticks(range(len(q)), [t[:2] + t[-2:] if False else t for t in q], fontsize=6.5, rotation=90)
    ax2.set_yticks([10, 15, 20, 25], ["10%", "15%", "20%", "25%"], fontsize=8.5, color=GRIS_T)
    ax2.set_title("Pérdida RL / resultado FoA", fontsize=9.5, loc="left")
    limpio(ax2)
    guardar(fig, "03_reality_labs_vs_foa.png")
    return ltm[3], ltm[1], ltm[5]


# ---------------------------------------------------------------- 4. múltiplos vs comparables
def multiplos():
    p = valor_meta.pares()
    V = valor_meta.precio_objetivo()
    usados = ["GOOGL US Equity", "MSFT US Equity", "RDDT US Equity"]
    otros = ["AMZN US Equity", "PINS US Equity", "SNAP US Equity"]
    nom = lambda t: t.split()[0]
    fig = lienzo()
    cabecera(fig, "Meta cotiza bajo Alphabet y Microsoft, pero sobre la mediana del grupo ampliado",
             "Múltiplos a 12 meses (forward) · veces",
             "Fuente: Bloomberg (libro de pares). Azul: Meta; negro: comparables de la valuación (GOOGL, MSFT, RDDT); gris: descartados.\n"
             "La línea punteada es la mediana de los tres comparables de la valuación.")
    for k, (campo, tit) in enumerate((("P/E fwd (x)", "P/E forward"), ("EV/EBITDA fwd (x)", "EV/EBITDA forward"))):
        ax = fig.add_axes([0.12 + k * 0.45, 0.19, 0.36, 0.62])
        orden = ["META US Equity"] + sorted(usados + otros, key=lambda t: -p[t][campo])
        vals = [p[t][campo] for t in orden]
        cols = [AZUL if t.startswith("META") else NEGRO if t in usados else "#b5b5b5" for t in orden]
        y = np.arange(len(orden))[::-1]
        ax.barh(y, vals, 0.62, color=cols, zorder=3)
        for yi, v in zip(y, vals):
            ax.text(v + 0.3, yi, num(v, "es", 1) + "x", va="center", fontsize=10, zorder=5, bbox=dict(fc="white", ec="none", pad=1.2))
        med = st.median([p[t][campo] for t in usados])
        ax.axvline(med, color=GRIS_T, lw=1, ls="--", zorder=2)
        ax.text(med, len(orden) - 0.35, f"mediana {num(med,'es',1)}x", ha="center", fontsize=9, color=GRIS_T)
        ax.set_yticks(y, [nom(t) for t in orden], fontsize=10.5)
        ax.set_xlim(0, max(vals) * 1.18); ax.set_xticks([]); ax.set_title(tit, fontsize=11.5, fontweight="bold", loc="left")
        limpio(ax, y=True); ax.spines["bottom"].set_visible(False); ax.spines["left"].set_color(GRIS)
    fig.text(0.12, 0.10, f"Meta a {num(p['META US Equity']['P/E fwd (x)'],'es',1)}x P/E vs. mediana de comparables {num(V['pe_comp'],'es',1)}x: "
             f"aplicada al BPA 2027 (USD {num(V['bpa'],'es',2)}) da USD {num(V['mult'],'es',0)} por acción.", fontsize=9.5, color=GRIS_T)
    guardar(fig, "04_multiplos_vs_comparables.png")
    return {k: round(p[k][c], 1) for k in usados + otros + ["META US Equity"] for c in ("P/E fwd (x)",)}


# ---------------------------------------------------------------- 5. drivers de ingresos
def drivers():
    imp = np.arange(0, 21, 2.5)
    prc = np.arange(0, 21, 2.5)
    G = (1 + imp[None, :] / 100) * (1 + prc[:, None] / 100) * 100 - 100
    fig = lienzo()
    cabecera(fig, "El consenso exige que precio e impresiones sigan creciendo a la vez",
             "Crecimiento del ingreso publicitario (%) según crecimiento de impresiones y de precio por anuncio",
             "Fuente: Meta, resultados 3T26 (impresiones +10%, precio por anuncio +14%); consenso Bloomberg de ventas totales 2026e +27,8% y 2027e +22,1%.\n"
             "Se asume que el ingreso publicitario crece como las ventas totales; crecimiento = (1+impresiones)×(1+precio)−1.")
    ax = fig.add_axes([0.10, 0.20, 0.60, 0.62])
    cm = LinearSegmentedColormap.from_list("m", [tinte(AZUL, 0.1), tinte(AZUL, 0.6), AZUL_OSCURO])
    X, Y = np.meshgrid(imp, prc)
    xs = np.linspace(0, 20, 200)
    xx, yy = np.meshgrid(xs, np.linspace(0, 20, 200))
    ax.imshow((1 + xx / 100) * (1 + yy / 100) * 100 - 100, extent=(0, 20, 0, 20), origin="lower", cmap=cm, aspect="auto", zorder=1)
    ax.plot(xs, ((1.221 / (1 + xs / 100)) - 1) * 100, color=NEGRO, lw=1.8, ls="--", zorder=3)
    ax.plot(xs, ((1.278 / (1 + xs / 100)) - 1) * 100, color=NEGRO, lw=1.8, zorder=3)
    ax.set_ylim(0, 20); ax.set_xlim(0, 20)
    ax.text(13.6, 14.6, "Consenso 2026: +27,8%\n(línea continua)", fontsize=9.5, fontweight="bold", color="white")
    ax.text(0.6, 1.4, "Consenso 2027: +22,1% (línea punteada)", fontsize=9.5, fontweight="bold")
    ax.plot(10, 14, marker="o", ms=12, mfc="white", mec=NEGRO, mew=2, zorder=4)
    ax.annotate("3T26 real: impresiones +10%,\nprecio +14% → ≈ +25,4%", xy=(10, 14), xytext=(11.3, 17.4), fontsize=9.5, fontweight="bold",
                color="white", arrowprops=dict(arrowstyle="-", color="white", lw=1), zorder=5)
    ax.set_xlabel("Crecimiento de impresiones de anuncios (%)", fontsize=10.5)
    ax.set_ylabel("Crecimiento del precio por anuncio (%)", fontsize=10.5)
    ax.set_xticks([0, 5, 10, 15, 20], ["0", "5", "10", "15", "20"], fontsize=9)
    ax.set_yticks([0, 5, 10, 15, 20], ["0", "5", "10", "15", "20"], fontsize=9)
    for s in ax.spines.values():
        s.set_visible(False)
    ax.tick_params(length=0)
    # lado derecho: lectura
    t = fig.text(0.75, 0.76, "Cómo leerlo", fontsize=11, fontweight="bold")
    fig.text(0.75, 0.70, "El color es el crecimiento del\ningreso publicitario que resulta de\ncombinar impresiones y precio.\nLas líneas marcan el consenso.", fontsize=9.5, va="top", color=GRIS_T)
    fig.text(0.75, 0.46, "Qué vigilar", fontsize=11, fontweight="bold")
    fig.text(0.75, 0.40, "Para +22% en 2027, con\nimpresiones de +5% el precio\ndebe subir 16%; con precio de\n+8%, las impresiones deben\nsubir 13%.",
             fontsize=9.5, va="top", color=GRIS_T)
    guardar(fig, "05_drivers_ingresos_publicitarios.png")
    return float((1.10 * 1.14 - 1) * 100), float((1.221 / 1.05 - 1) * 100), float((1.221 / 1.08 - 1) * 100)



# ---------------------------------------------------------------- 6. impacto de cada riesgo en el precio objetivo
RIESGOS = [("R0", "P/E de comparables −20%", "Financiero"), ("R1", "Capex sin retorno sobre la WACC", "Financiero"),
           ("R2", "Margen 5 pp bajo el consenso", "Competitivo"), ("R3", "Costos legales recurrentes", "Legal"),
           ("R4", "Más deuda (beta 1,44)", "Financiero"), ("R5", "Control del fundador", "Gobierno"),
           ("R6", "Contingencias no provisionadas", "Legal"), ("R7", "Autarquía y aranceles", "Político")]


def impacto_riesgos():
    from riesgo_capex import sensibilidades_po
    r = sensibilidades_po()
    base, P = r["base"], r["precio"]
    datos = sorted(((k, n, t, r["riesgos"][k]["po"]) for k, n, t in RIESGOS), key=lambda x: x[3])
    vender = P * 0.85
    fig = lienzo()
    cabecera(fig, "Ningún riesgo, por sí solo, lleva el precio objetivo al umbral de VENDER",
             f"Precio objetivo (USD) si se materializa cada riesgo · base USD {num(base,'es',0)} · cierre USD {num(P,'es',2)}",
             "Fuente: modelo DCF y múltiplos del equipo (riesgo_capex.py); cada riesgo se mide solo. Los supuestos de R7 y las magnitudes son del equipo.")
    ax = fig.add_axes([0.30, 0.15, 0.64, 0.68])
    y = np.arange(len(datos))[::-1]
    for yi, (k, n, t, po) in zip(y, datos):
        ax.barh(yi, po - base, left=base, height=0.62, color=AZUL if k == datos[0][0] else NEGRO, alpha=1.0 if k == datos[0][0] else 0.85, zorder=3)
        ax.text(po - 3, yi, f"USD {num(po,'es',0)} ({num(po-base,'es',0)})", ha="right", va="center", fontsize=9.5, color=NEGRO, fontweight="bold", zorder=4, bbox=dict(fc="white", ec="none", pad=1))
    for xv, txt, col in ((base, "Base 656", NEGRO), (P, "Cierre 597,6", AZUL_OSCURO), (vender, "VENDER 508", GRIS_T)):
        ax.axvline(xv, color=col, lw=1.2, ls="--" if xv != base else "-", zorder=2)
        ax.text(xv, len(datos) - 0.35, txt, ha="center", va="bottom", fontsize=9, color=col, fontweight="bold", bbox=dict(fc="white", ec="none", pad=1.5), zorder=5)
    ax.set_xlim(445, 670); ax.set_ylim(-0.6, len(datos) + 0.1)
    ax.set_yticks(y, [f"{k}  {n}" for k, n, t, po in datos], fontsize=10)
    for yi, (k, n, t, po) in zip(y, datos):
        ax.text(-0.02, yi - 0.34, t, transform=ax.get_yaxis_transform(), ha="right", va="center", fontsize=8, color=GRIS_T)
    ax.set_xticks([450, 500, 550, 600, 650], ["450", "500", "550", "600", "650"], fontsize=9, color=GRIS_T)
    limpio(ax); ax.spines["bottom"].set_color(GRIS)
    guardar(fig, "06_impacto_riesgos_precio_objetivo.png")
    return [(k, round(po)) for k, n, t, po in datos]


# ---------------------------------------------------------------- 7. usuarios e impulsores del ingreso publicitario
DAP = [("3T24", 3.29, 5, 7, 11), ("4T24", 3.35, 5, 6, 14), ("1T25", 3.43, 6, 5, 10), ("2T25", 3.48, 6, 11, 9), ("3T25", 3.54, 8, 14, 10),
       ("4T25", 3.58, 7, 18, 6), ("1T26", 3.56, 4, 19, 12), ("2T26", 3.60, 3, 14, 12), ("3T26", 3.64, 3, 10, 14)]


def usuarios():
    fig = lienzo()
    cabecera(fig, "Los usuarios crecen 3%: el ingreso depende de impresiones y precio por anuncio",
             "Personas activas diarias de la familia de apps (DAP, miles de millones) y crecimiento anual de impresiones y precio por anuncio",
             "Fuente: Meta, comunicados de resultados trimestrales (8-K, Anexo 99.1), 3T24 a 3T26. Variaciones anuales.")
    q = [d[0] for d in DAP]; x = np.arange(len(DAP))
    a1 = fig.add_axes([0.07, 0.52, 0.90, 0.30])
    a1.bar(x, [d[1] for d in DAP], 0.62, color=AZUL, zorder=3)
    for xi, d in zip(x, DAP):
        a1.text(xi, d[1] + 0.03, f"{num(d[1],'es',2)}\n(+{d[2]}%)", ha="center", va="bottom", fontsize=9)
    a1.set_ylim(3.0, 3.95); a1.set_xticks(x, [""] * 9); a1.set_yticks([])
    limpio(a1, y=False); a1.spines["bottom"].set_color(GRIS)
    a1.text(-0.45, 3.9, "DAP (mil millones) y variación anual", fontsize=9.5, fontweight="bold", va="top")
    a2 = fig.add_axes([0.07, 0.11, 0.90, 0.30])
    a2.bar(x - 0.17, [d[3] for d in DAP], 0.32, color=AZUL, zorder=3)
    a2.bar(x + 0.17, [d[4] for d in DAP], 0.32, color=NEGRO, zorder=3)
    for xi, d in zip(x, DAP):
        a2.text(xi - 0.17, d[3] + 0.5, str(d[3]), ha="center", fontsize=8.5)
        a2.text(xi + 0.17, d[4] + 0.5, str(d[4]), ha="center", fontsize=8.5)
    a2.set_ylim(0, 24); a2.set_xticks(x, q, fontsize=9.5); a2.set_yticks([])
    limpio(a2, y=False); a2.spines["bottom"].set_color(GRIS)
    fig.text(0.07, 0.455, "■ Impresiones", color=AZUL, fontsize=9.5, fontweight="bold")
    fig.text(0.19, 0.455, "■ Precio por anuncio", color=NEGRO, fontsize=9.5, fontweight="bold")
    fig.text(0.34, 0.455, "(variación anual, %)", color=GRIS_T, fontsize=9)
    guardar(fig, "07_usuarios_impresiones_precio.png")



if __name__ == "__main__":
    cascada_margen(False)
    print(cascada_margen())
    M, w0 = mapa_po(); print(w0, M.min(), M.max(), M[2, 2])
    print(reality_labs())
    print(multiplos())
    print(drivers())
    print(impacto_riesgos())
    usuarios()
