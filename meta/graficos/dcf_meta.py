"""Réplica en Python del Modelo_DCF de Meta_Datos_Graficos.xlsx (bloque [base]) para recalcular con supuestos nuevos.

Mismas fórmulas que la hoja: consenso 2027-2030, convergencia lineal 2031-2035 (crecimiento → g, capex y D&A → S14/S15),
FCFF = NOPAT + D&A − capex (+ SBC si sbc_add), descuento a mitad de año (4T26: 41 días; 2027: 223 días), valor terminal
NOPAT·(1+g)·(1 − g/RONIC)/(WACC − g). Verificación: con los supuestos del libro debe dar USD 473,12 por acción.
"""
from dataclasses import dataclass, replace
from pathlib import Path

import openpyxl

LIBRO = Path(__file__).resolve().parents[1] / "modelos" / "Meta_Datos_Graficos.xlsx"


def _insumos():
    wb = openpyxl.load_workbook(LIBRO, data_only=True)
    c, t = wb["E_Consenso"], wb["E_EEFF_Trim"]
    fila = lambda r: [c[f"{col}{r}"].value for col in "JEFGHI"]        # 4T26, 2026, 2027, 2028, 2029, 2030
    return {"ventas": fila(8), "ebitda": fila(15), "ebit": fila(22), "capex": fila(43),
            "sbc_ratio": t["Y45"].value / t["Y8"].value}


@dataclass
class Supuestos:
    rf: float = 0.049438
    beta: float = 1.26672221594282
    erp: float = 0.045
    kd: float = 0.0579981409072638
    tax: float = 0.19038537787934
    deuda: float = 80922            # deuda financiera para WACC y puente
    cap: float = 1626326.63808      # capitalización (precio × acciones)
    g: float = 0.035
    ronic: float = 0.15
    kg: float = 1.0
    dm: float = 0.0
    kcx: float = 1.0
    cxT: float = 0.22
    daT: float = 0.17
    sbc_add: float = 0.0
    rl: float = 0.0
    oneoff: float = 0.0             # cargo deducido del patrimonio (p. ej. contingencias legales)
    caja: float = 82449             # caja + valores negociables
    acciones: float = 2596.224
    wacc_fijo: float = 0.0          # si > 0, reemplaza el WACC calculado (DCF inverso)


def wacc(s: Supuestos):
    if s.wacc_fijo > 0:
        return s.wacc_fijo
    wd = s.deuda / (s.deuda + s.cap)
    return (1 - wd) * (s.rf + s.beta * s.erp) + wd * s.kd * (1 - s.tax)


def valorar(s: Supuestos = Supuestos(), ins=None):
    ins = ins or _insumos()
    V, D, E, X = ins["ventas"], ins["ebitda"], ins["ebit"], ins["capex"]
    w = wacc(s)
    gr, ven, mg, da, cx = [], [], [], [], []
    for k in range(4):                                    # 2027-2030 (índices 2..5 del consenso)
        gr.append((V[2 + k] / V[1 + k] - 1) * s.kg)
        mg.append(E[2 + k] / V[2 + k] + s.dm)
        da.append((D[2 + k] - E[2 + k]) / V[2 + k])
        cx.append(-X[2 + k] / V[2 + k] * s.kcx)
    for j in range(1, 6):                                 # 2031-2035
        gr.append(gr[3] + (s.g - gr[3]) * j / 5)
        mg.append(mg[3])
        da.append(da[3] + (s.daT - da[3]) * j / 5)
        cx.append(cx[3] + (s.cxT - cx[3]) * j / 5)
    v = V[1]
    fcf, nopat, vp = [], [], []
    for k in range(9):
        v = v * (1 + gr[k]); ven.append(v)
        n = v * mg[k] * (1 - s.tax); nopat.append(n)
        f = n + v * (da[k] - cx[k]) + s.sbc_add * ins["sbc_ratio"] * v + s.rl * (1 - s.tax)
        fcf.append(f)
        vp.append(f / (1 + w) ** (223 / 365 + k))
    q4 = (E[0] * (1 - s.tax) + (D[0] - E[0]) + X[0] + s.sbc_add * ins["sbc_ratio"] * V[0] + s.rl / 4 * (1 - s.tax)) / (1 + w) ** (41 / 365)
    tv = (nopat[-1] + s.rl * (1 - s.tax) + s.sbc_add * ins["sbc_ratio"] * ven[-1]) * (1 + s.g) * (1 - s.g / s.ronic) / (w - s.g) \
        / (1 + w) ** (223 / 365 + 8)
    ev = q4 + sum(vp) + tv
    deuda_neta = s.deuda - s.caja
    ps = (ev - deuda_neta - s.oneoff) / s.acciones
    return {"wacc": w, "ke": s.rf + s.beta * s.erp, "ev": ev, "vp_q4": q4, "vp_27_30": sum(vp[:4]), "vp_31_35": sum(vp[4:]),
            "vp_tv": tv, "ps": ps, "ventas": ven, "fcf": fcf, "nopat": nopat, "capex": [a * b for a, b in zip(cx, ven)],
            "da": [a * b for a, b in zip(da, ven)], "deuda_neta": deuda_neta}


if __name__ == "__main__":
    r = valorar()
    print(f"base: WACC {r['wacc']:.4%}  EV {r['ev']:,.0f}  valor/acción {r['ps']:.4f}  (libro: 473,1187)")
