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
# Financiamiento de octubre-noviembre de 2026 (datos verificados 06-12-2026; insumos/Meta_datos_verificados_2026-12-06.md)
PREFERENTES = 14375.0              # 287,5 MM de depositarias × USD 50: 250 MM base + 37,5 MM de sobreasignación ejercida el 29-10-2026 (424B5, Reg. 333-295425)
PREFERENTES_NETO = 14327.375       # base 12.458,4 (portada del 424B5) + ≈1.869 de la sobreasignación
DIV_PREFERENTE = 0.065 * PREFERENTES   # USD 812,5 MM al año; pagos trimestrales desde el 15-02-2027
FORWARD_ACC = 46.0                 # 40 MM + 6 MM de la opción ejercida el 04-11-2026 (8-K 05-11-2026)
FORWARD_PRECIO = 622.91875         # precio forward inicial; se ajusta a diario (OBFR menos un spread); liquida a más tardar el 19-11-2027
FORWARD_MONTO = FORWARD_ACC * FORWARD_PRECIO
BONOS_USD = 15000.0                # 05-11-2026
BONOS_EUR = 9000.0                 # 12-11-2026 (en euros)
EURUSD = 1.1081                    # tipo de referencia del BCE del 12-11-2026 (fecha de emisión); el cambio de liquidación puede diferir
BONOS_NOV = BONOS_USD + BONOS_EUR * EURUSD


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
    div_pref = DIV_PREFERENTE * 2                # 2027 y 2028: ocho pagos trimestrales desde el 15-02-2027 (se supone en efectivo)
    liq = {}
    for nombre, extra in (("base", 0), ("adverso", NM + CONTINGENTE)):                  # adverso: cota superior (la multa se suma completa)
        sin_fin = caja + fcf - div - VENCIMIENTOS - LEGAL_CORRIENTE - extra               # sin los financiamientos de oct-nov
        final = sin_fin + PREFERENTES_NETO + FORWARD_MONTO + BONOS_NOV - div_pref
        nueva = max(0, CAJA_MIN - final)
        nueva_sin = max(0, CAJA_MIN - sin_fin)
        deuda = 83669 - VENCIMIENTOS + BONOS_NOV + nueva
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
            "preferentes": PREFERENTES, "preferentes_neto": PREFERENTES_NETO, "div_pref": DIV_PREFERENTE, "forward_monto": FORWARD_MONTO,
            "dil_forward": FORWARD_ACC / acc_base, "bonos_nov": BONOS_NOV, "bonos_usd": BONOS_USD, "bonos_eur": BONOS_EUR, "eurusd": EURUSD,
            "total_oct_nov": PREFERENTES_NETO + FORWARD_MONTO + BONOS_NOV}


if __name__ == "__main__":
    r = calcular()
    for k, v in r.items():
        print(k, v)


# ------------------------------------------------------------------ sensibilidades del precio objetivo, riesgos y creación de valor
def _base():
    V = valor_meta.precio_objetivo()
    P = valor_meta.PRECIO
    F = replace(Supuestos(), cap=P * valor_meta.ACCIONES, acciones=valor_meta.ACCIONES, deuda=83669, oneoff=19881, tax=0.1533, cxT=0.2415)
    return V, P, F, wacc(F)


def sensibilidades_po():
    """Precio objetivo (20% DCF a 12 meses + 80% P/E × BPA 2027) al mover un driver a la vez, y precio objetivo por riesgo."""
    from dcf_meta import _insumos
    V, P, F, w = _base()
    ins = _insumos()
    E27, V27, V26 = ins["ebit"][2], ins["ventas"][2], ins["ventas"][1]
    g27 = V27 / V26 - 1
    ni27 = openpyxl.load_workbook(valor_meta.BBG, data_only=True)["Consenso"]["F29"].value

    def po(r, bpa_f=1.0, pe=V["pe_comp"], wd=0.2):
        d12 = r["ps"] * (1 + r["ke"]) - V["div"]
        return wd * d12 + (1 - wd) * pe * V["bpa"] * bpa_f

    b = valorar(F)
    base = po(b)
    bm = lambda dm: (V27 * (E27 / V27 + dm)) / E27                 # el BPA 2027 se mueve con el margen
    bg = lambda k: (V26 * (1 + g27 * k)) / V27                     # y con el crecimiento de 2027
    casos = [("P/E de comparables ±20%", po(b, pe=V["pe_comp"] * 0.8), po(b, pe=V["pe_comp"] * 1.2)),
             ("Margen operacional ±3 pp", po(valorar(replace(F, dm=-0.03)), bm(-0.03)), po(valorar(replace(F, dm=0.03)), bm(0.03))),
             ("BPA 2027 ±10%", po(b, 0.9), po(b, 1.1)),
             ("Peso del DCF 50% / 0%", po(b, wd=0.5), po(b, wd=0.0)),
             ("Crecimiento ×0,85 / ×1,15", po(valorar(replace(F, kg=0.85)), bg(0.85)), po(valorar(replace(F, kg=1.15)), bg(1.15))),
             ("Prima de riesgo +1 / −1 pp", po(valorar(replace(F, erp=0.055))), po(valorar(replace(F, erp=0.035)))),
             ("Capex 2027-30 +15% / −15%", po(valorar(replace(F, kcx=1.15))), po(valorar(replace(F, kcx=0.85)))),
             ("RONIC 11% / 25%", po(valorar(replace(F, ronic=0.11))), po(valorar(replace(F, ronic=0.25))))]
    casos.sort(key=lambda c: -abs(c[2] - c[1]))
    ga = 5820 * (1 - 0.1533) / ni27
    rs = {"R0": ("P/E de comparables −20%", b["ps"], po(b, pe=V["pe_comp"] * 0.8)),
          "R1": ("Capex sin retorno sobre WACC (margen −5,8 pp, RONIC = WACC)", None, None),
          "R2": ("Margen 5 pp bajo consenso", None, None),
          "R3": ("Costos legales recurrentes (G&A +USD 5.820 MM/año)", None, None),
          "R4": ("Beta 1,44", None, None),
          "R5": ("Prima de gobierno +0,5 pp de WACC", None, None),
          "R6": ("Contingencias no provisionadas USD 30.300 MM", None, None),
          "R7": ("Autarquía y aranceles (capex +15%, crecimiento ×0,90)", None, None)}
    x = {"R1": (valorar(replace(F, dm=-0.058, ronic=w)), bm(-0.058)), "R2": (valorar(replace(F, dm=-0.05)), bm(-0.05)),
         "R3": (valorar(replace(F, rl=-5820)), 1 - ga), "R4": (valorar(replace(F, beta=1.438859701156616)), 1.0),
         "R5": (valorar(replace(F, wacc_fijo=w + 0.005)), 1.0), "R6": (valorar(replace(F, oneoff=19881 + 30300)), 1.0),
         "R7": (valorar(replace(F, kcx=1.15, kg=0.90)), bg(0.90))}
    for k, (r, f) in x.items():
        rs[k] = (rs[k][0], r["ps"], po(r, f))
    out = {k: {"texto": t, "dcf": d, "delta_dcf": (d - b["ps"]) if k != "R0" else 0.0, "po": p, "delta_po": p - base, "pct": p / P - 1}
           for k, (t, d, p) in rs.items()}
    return {"base": base, "precio": P, "casos": casos, "riesgos": out}


def creacion_de_valor():
    """ROIC histórico y proyectado (capital promedio, impuesto normalizado) y retorno incremental frente al WACC."""
    V, P, F, w = _base()
    wb = openpyxl.load_workbook(valor_meta.BBG, data_only=True)

    def h(nombre, cols):
        f = list(wb[nombre].iter_rows(values_only=True))
        i0 = next(i for i, r in enumerate(f) if r[0] == "Concepto")
        idx = [f[i0].index(c) for c in cols]
        return {r[0]: [r[i] for i in idx] for r in f[i0 + 1:] if r[0]}
    A = h("EEFF_Anual", [f"FY {a}" for a in range(2019, 2026)])
    T = h("EEFF_Trim", ["Q3 2026", "LTM"])
    g = lambda k, ltm=False: A[k] + [T[k][1 if ltm else 0]]
    arr = [a + b for a, b in zip(g("Arrendamiento operativo — corto plazo"), g("Arrendamiento operativo — largo plazo"))]
    dfin = [d - a for d, a in zip(g("Deuda total (Bloomberg)"), arr)]
    dfin[-1] += 2747
    caja = [a + b for a, b in zip(g("Caja y equivalentes"), g("Inversiones de corto plazo"))]
    ic = [e + d - c for e, d, c in zip(g("Patrimonio"), dfin, caja)]            # capital invertido operativo
    nopat = [x * (1 - 0.1533) for x in g("Resultado operacional", True)]
    hist = [nopat[i] / ((ic[i] + ic[i - 1]) / 2) for i in range(1, len(ic))]       # 2020..LTM

    def proy(r):
        icp, out = ic[-1], []
        for k in range(9):
            nuevo = icp + r["capex"][k] - r["da"][k]
            out.append(r["nopat"][k] / ((icp + nuevo) / 2))
            icp = nuevo
        return out
    base = proy(valorar(F))
    r1 = proy(valorar(replace(F, dm=-0.058)))
    ronic = [("Hist.\n23-LTM", 0.1567), ("Consenso\n26E-30E", 0.1513), ("Base\nterminal", 0.15), ("Bajista", 0.12),
             ("R1", w), ("Alcista", 0.20)]
    return {"wacc": w, "anios_hist": ["2020", "2021", "2022", "2023", "2024", "2025", "LTM"], "roic_hist": hist,
            "anios_proy": [str(2027 + k) for k in range(9)], "roic_base": base, "roic_r1": r1, "ronic": ronic}
