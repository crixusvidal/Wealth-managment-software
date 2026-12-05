"""Riesgo principal: el capex no rinde sobre el WACC → menos flujo libre → más deuda → presión de liquidez.

Tres piezas, todas reproducibles desde el modelo y Bloomberg:
1. Valor: margen −5,8 pp y retorno sobre capital nuevo = WACC (DCF −USD 178). El tramo de múltiplos se muestra con el BPA de
   consenso fijo y con el BPA 2027 ajustado por el menor margen (el segundo es el efecto real sobre el precio objetivo).
2. Umbral: cuántos puntos de margen bajo el consenso llevan el objetivo a VENDER (−15%).
3. Liquidez: caja del 3T26 + flujo libre de consenso (4T26-2028) − dividendos − vencimientos − pagos legales; deuda nueva necesaria
   para mantener una caja mínima, y apalancamiento resultante. Escenario base y adverso (multa de Nuevo México y contingentes).
Uso: python3 riesgo_capex.py
"""
import sys
from dataclasses import replace
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import valor_meta  # noqa: E402
from dcf_meta import Supuestos, valorar, wacc  # noqa: E402

CAJA_MIN = 20000          # colchón mínimo de caja (supuesto del equipo)
DIVIDENDO_ANUAL = 5398    # LTM 3T26 (10-Q); se mantiene constante
LEGAL_CORRIENTE = 11577   # provisiones legales de corto plazo (10-Q 3T26, Nota 8)
NM = 25000                # multa de Nuevo México (10-Q 3T26, Nota 10); escenario adverso
CONTINGENTE = 5300        # pagos contingentes del acuerdo multiestatal no provisionados
VENCIMIENTOS = 2750 + 1500  # bonos 2027 y 2028 (10-Q 3T26, R54)
EBITDA_LTM = 104300


def calcular():
    V = valor_meta.precio_objetivo()
    P = valor_meta.PRECIO
    F = replace(Supuestos(), cap=P * valor_meta.ACCIONES, acciones=valor_meta.ACCIONES, deuda=83669, oneoff=19881, tax=0.1533, cxT=0.2415)
    base = valorar(F)
    w = wacc(F)
    ke = base["ke"]
    d12 = lambda x: x * (1 + ke) - V["div"]
    wb = openpyxl.load_workbook(valor_meta.BBG, data_only=True)
    c = wb["Consenso"]
    ebit27, ven27 = c["F22"].value, c["F8"].value

    def objetivo(dm_pp):
        r = valorar(replace(F, dm=-dm_pp, ronic=w))
        f = (ven27 * (ebit27 / ven27 - dm_pp)) / ebit27            # el BPA 2027 cae como el resultado operacional
        return r["ps"], 0.2 * d12(r["ps"]) + 0.8 * V["pe_comp"] * V["bpa"] * f

    dcf1, po_fijo_bpa = objetivo(0.058)[0], 0.2 * d12(objetivo(0.058)[0]) + 0.8 * V["mult"]
    _, po_bpa = objetivo(0.058)
    umbral = next(x / 1000 for x in range(0, 120) if objetivo(x / 1000)[1] / P - 1 <= -0.15)

    f = list(wb["EEFF_Trim"].iter_rows(values_only=True))
    h = next(r for r in f if r[0] == "Concepto")
    fila = next(r for r in f if r[0] == "Flujo libre (Bloomberg)")
    nueve_m = sum(fila[h.index(x)] for x in ("Q1 2026", "Q2 2026", "Q3 2026"))
    fcf_q4 = c["E50"].value - nueve_m
    fcf = fcf_q4 + c["F50"].value + c["G50"].value
    caja = 82449
    div = DIVIDENDO_ANUAL * 2.25
    liq = {}
    for nombre, extra in (("base", 0), ("adverso", NM + CONTINGENTE)):
        final = caja + fcf - div - VENCIMIENTOS - LEGAL_CORRIENTE - extra
        nueva = max(0, CAJA_MIN - final)
        deuda = 83669 - VENCIMIENTOS + nueva
        liq[nombre] = {"caja_final": final, "deuda_nueva": nueva, "deuda_total": deuda, "x_ebitda": deuda / EBITDA_LTM}
    return {"dcf_base": base["ps"], "dcf_r1": dcf1, "delta_dcf": dcf1 - base["ps"], "po_base": V["objetivo"],
            "po_bpa_fijo": po_fijo_bpa, "po_bpa_ajustado": po_bpa, "umbral_margen": umbral, "factor_bpa": (ven27 * (ebit27 / ven27 - 0.058)) / ebit27,
            "fcf_q4_26": fcf_q4, "fcf_27": c["F50"].value, "fcf_28": c["G50"].value, "fcf_acum": fcf, "caja": caja, "div": div,
            "venc": VENCIMIENTOS, "legal": LEGAL_CORRIENTE, "nm": NM, "contingente": CONTINGENTE, "liq": liq, "P": P}


if __name__ == "__main__":
    r = calcular()
    for k, v in r.items():
        print(k, v)
