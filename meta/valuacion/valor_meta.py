"""Precio objetivo de Meta según las reglas del equipo (fuente única para figuras y texto).

Reglas (Doc1 del equipo, 30-11-2026; revisadas el 01-12-2026):
- WACC: la calculada en Meta_Datos_Graficos.xlsx (10,35% tras las correcciones del 01-12-2026), sin métodos alternativos.
- Ponderación: flujos predecibles → 50% DCF (FCFF) + 50% múltiplos comparables; impredecibles → 20% DCF + 80% múltiplos.
- Comparables de valoración: GOOGL, MSFT y RDDT (cumplen ≥2 de 3 criterios: publicidad ≥50% de los ingresos, escala global,
  margen operacional ≥20%). Los competidores de la industria (Google, Amazon, ByteDance) se analizan aparte.
- Precio: cierre oficial del lunes 23-11-2026, USD 597,60 (regla D08).
Predictibilidad: ver predictibilidad() (el flujo libre de Meta resulta impredecible → 20/80).
"""
import statistics as st
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parents[1]
DATOS = RAIZ / "modelos" / "Meta_Datos_Graficos.xlsx"
BBG = RAIZ / "modelos" / "META_Bloomberg_RC_VF.xlsx"
PRECIO = 597.60
ACCIONES = 2556.241               # 10-Q 3T26, portada (16-10-2026)
COMPARABLES = ["GOOGL US Equity", "MSFT US Equity", "RDDT US Equity"]
BANDA = 0.15


def _bbg():
    return openpyxl.load_workbook(BBG, data_only=True)


def pares(wb=None):
    """Fila de la hoja Pares por ticker: {ticker: {encabezado: valor}}."""
    wb = wb or _bbg()
    filas = list(wb["Pares"].iter_rows(values_only=True))
    i = next(i for i, r in enumerate(filas) if r[0] == "Ticker")
    enc = filas[i]
    out = {r[0]: dict(zip(enc, r)) for r in filas[i + 1:i + 7] if r[0]}
    j = next(i for i, r in enumerate(filas) if r[0] == "Ticker (BDS)")      # lista BLOOMBERG_PEERS (incluye RDDT)
    for r in filas[j + 1:]:
        if r[1] == "RDDT US Equity":
            out["RDDT US Equity"] = {"Ticker": r[1], "P/E LTM (x)": r[2], "P/E fwd (x)": r[3], "EV/EBITDA LTM (x)": r[4],
                                     "EV/EBITDA fwd (x)": r[5], "Margen operacional (%)": r[6], "ROIC (%)": r[7]}
    return out


def predictibilidad(wb=None):
    """Criterios sobre el flujo libre histórico (FY2021-LTM) y el de consenso 2026E-2029E."""
    wb = wb or _bbg()

    def fila(hoja, nombre, cols):
        f = list(wb[hoja].iter_rows(values_only=True))
        i0 = next(i for i, r in enumerate(f) if r[0] == "Concepto")
        idx = [f[i0].index(c) for c in cols]
        return next([r[i] for i in idx] for r in f[i0 + 1:] if r[0] == nombre)

    anios = ["FY 2021", "FY 2022", "FY 2023", "FY 2024", "FY 2025"]
    fcf = fila("EEFF_Anual", "Flujo libre (Bloomberg)", anios) + fila("EEFF_Trim", "Flujo libre (Bloomberg)", ["LTM"])
    cfo = fila("EEFF_Anual", "Flujo operativo", anios) + fila("EEFF_Trim", "Flujo operativo", ["LTM"])
    var = lambda v: [v[i] / v[i - 1] - 1 for i in range(1, len(v))]
    cons = [-5446.6, -50586.8, -23600.4, 23197.7]          # Consenso!E50:H50 (2026E-2029E), vía Meta_Datos_Graficos
    r = {"fcf": fcf, "cfo": cfo, "var_fcf": var(fcf), "var_cfo": var(cfo),
         "de_fcf": st.pstdev(var(fcf)), "de_cfo": st.pstdev(var(cfo)),
         "caidas_fcf": sum(x < 0 for x in var(fcf)), "caidas_cfo": sum(x < 0 for x in var(cfo)),
         "cons": cons, "negativos_cons": sum(x < 0 for x in cons)}
    # predecible si: desviación de la variación anual < 25 pp, a lo más 1 caída en 5 años y sin flujo negativo proyectado
    r["predecible"] = r["de_fcf"] < 0.25 and r["caidas_fcf"] <= 1 and r["negativos_cons"] == 0
    return r


def precio_objetivo():
    wb = openpyxl.load_workbook(DATOS, data_only=True)
    po = {r[0]: r[1] for r in wb["Precio_Objetivo"].iter_rows(values_only=True) if r[0]}
    dcf, ke, dv, bpa = po["Valor DCF por acción hoy"], po["Costo del patrimonio (Ke)"], po["Dividendo anual por acción"], po["BPA consenso 2027"]
    p = pares()
    pe = [p[t]["P/E fwd (x)"] for t in COMPARABLES]
    pred = predictibilidad()
    w = 0.5 if pred["predecible"] else 0.2
    dcf12 = dcf * (1 + ke) - dv
    mult = st.median(pe) * bpa
    obj = w * dcf12 + (1 - w) * mult
    alza = obj / PRECIO - 1
    rec = "COMPRAR" if alza > BANDA else "VENDER" if alza < -BANDA else "MANTENER"
    return {"dcf": dcf, "ke": ke, "div": dv, "bpa": bpa, "dcf12": dcf12, "pe_comp": st.median(pe), "pe": dict(zip(COMPARABLES, pe)),
            "mult": mult, "w": w, "objetivo": obj, "alza": alza, "rec": rec, "pred": pred}


if __name__ == "__main__":
    v = precio_objetivo()
    for k, x in v.items():
        print(k, x)
