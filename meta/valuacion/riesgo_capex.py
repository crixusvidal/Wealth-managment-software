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
# Financiamiento de octubre de 2026 (datos verificados 05-12-2026; insumos/Meta_datos_verificados_2026-12-05.md)
PREFERENTES = 287.5 * 50           # 250 MM + 37,5 MM de depositarias a USD 50 (comunicado de precio; 424B5 de la opción)
DIV_PREFERENTE = 0.065 * PREFERENTES
FORWARD_ACC = 40.0                 # millones de acciones clase A (inicial; la opción adicional no está verificada)
FORWARD_PRECIO = 622.92            # USD aprox.; liquidación a más tardar 19-11-2027 (FWP preliminar)
FORWARD_MONTO = FORWARD_ACC * FORWARD_PRECIO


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
    div_pref = DIV_PREFERENTE * 2                # 2027 y 2028; la fecha y forma de pago no están verificadas (se supone caja)
    liq = {}
    for nombre, extra in (("base", 0), ("adverso", NM + CONTINGENTE)):
        sin_fin = caja + fcf - div - VENCIMIENTOS - LEGAL_CORRIENTE - extra               # sin los instrumentos de octubre
        final = sin_fin + PREFERENTES + FORWARD_MONTO - div_pref                        # con preferentes, forward y su dividendo
        nueva = max(0, CAJA_MIN - final)
        nueva_sin = max(0, CAJA_MIN - sin_fin)
        deuda = 83669 - VENCIMIENTOS + nueva
        liq[nombre] = {"caja_sin_fin": sin_fin, "deuda_nueva_sin_fin": nueva_sin, "caja_final": final, "deuda_nueva": nueva,
                       "deuda_total": deuda, "x_ebitda": deuda / EBITDA_LTM, "x_ebitda_con_pref": (deuda + PREFERENTES) / EBITDA_LTM}
    # ajuste del precio objetivo por los instrumentos: dividendo preferente y acciones del forward al liquidar (efecto máximo en el BPA 2027)
    ni27 = c["F29"].value if isinstance(c["F29"].value, (int, float)) else None
    acc_base = valor_meta.ACCIONES
    bpa_aj = V["bpa"] * (1 - DIV_PREFERENTE / ni27) * (acc_base / (acc_base + FORWARD_ACC)) if ni27 else None
    po_aj = 0.2 * d12(base["ps"]) + 0.8 * V["pe_comp"] * bpa_aj if bpa_aj else None
    dcf_aj = (base["ps"] * acc_base + FORWARD_MONTO) / (acc_base + FORWARD_ACC)         # preferente neutral (caja = pasivo); forward a USD 622,92
    return {"dcf_base": base["ps"], "dcf_r1": dcf1, "delta_dcf": dcf1 - base["ps"], "po_base": V["objetivo"],
            "po_bpa_fijo": po_fijo_bpa, "po_bpa_ajustado": po_bpa, "umbral_margen": umbral, "factor_bpa": (ven27 * (ebit27 / ven27 - 0.058)) / ebit27,
            "fcf_q4_26": fcf_q4, "fcf_27": c["F50"].value, "fcf_28": c["G50"].value, "fcf_acum": fcf, "caja": caja, "div": div,
            "venc": VENCIMIENTOS, "legal": LEGAL_CORRIENTE, "nm": NM, "contingente": CONTINGENTE, "liq": liq, "P": P, "ni27": ni27, "bpa_ajustado": bpa_aj, "po_ajustado": po_aj, "dcf_ajustado": dcf_aj,
            "preferentes": PREFERENTES, "div_pref": DIV_PREFERENTE, "forward_monto": FORWARD_MONTO, "dil_forward": FORWARD_ACC / acc_base}


if __name__ == "__main__":
    r = calcular()
    for k, v in r.items():
        print(k, v)
