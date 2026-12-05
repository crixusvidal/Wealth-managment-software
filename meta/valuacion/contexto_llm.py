"""Genera meta/contexto_llm/cifras_clave_meta.md: cifras vigentes de Meta con su fuente, para subir a un chat (claude.ai).

Lee el modelo (Meta_Datos_Graficos.xlsx), valor_meta.py y la sección Meta de pendientes.md. No se edita a mano: se regenera.
Uso: python3 contexto_llm.py
"""
import re
import statistics as st
import sys
from datetime import date
from pathlib import Path

import openpyxl

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parents[1]
sys.path.insert(0, str(AQUI))
import valor_meta  # noqa: E402

SALIDA = AQUI.parent / "contexto_llm" / "cifras_clave_meta.md"
MODELO = "Meta_Datos_Graficos.xlsx"


def n(v, d=0):
    s = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("−" if v < 0 else "") + s


def pc(v, d=1):
    return n(v * 100, d) + "%"


def main():
    wb = openpyxl.load_workbook(valor_meta.DATOS, data_only=True)
    V = valor_meta.precio_objetivo()
    PO = {r[0]: r[1] for r in wb["Precio_Objetivo"].iter_rows(values_only=True) if r[0]}
    M = wb["Modelo_DCF"]
    blk = {c.value.split("]")[0][1:]: M.cell(c.row + 12, 4).value for c in M["A"] if isinstance(c.value, str) and c.value.startswith("[")}
    base = blk["base"]
    ke = V["ke"]
    precio = valor_meta.PRECIO
    d12 = lambda x, k=ke: x * (1 + k) - V["div"]
    po = lambda dcf, m=V["mult"], w=V["w"], k=ke: w * d12(dcf, k) + (1 - w) * m
    pares = valor_meta.pares()
    pe = {t.split()[0]: pares[t]["P/E fwd (x)"] for t in valor_meta.COMPARABLES}
    pred = V["pred"]
    ev = M["U22"].value
    tv_share = M["S22"].value / ev if ev else None

    L = []
    w = L.append
    w("# Cifras clave del informe de Meta (contexto para el LLM)\n")
    w(f"Generado {date.today().isoformat()} por `meta/valuacion/contexto_llm.py` desde `meta/modelos/{MODELO}` y `meta/valuacion/valor_meta.py`. "
      "**No editar a mano**: se reemplaza completo al regenerar.\n")
    w("Si un texto contradice esta tabla, está mal el texto. Todas las cifras son USD nominales. "
      "Informe vigente: `meta/informe/vigente/Meta_Informe_CFA_v4.docx`.\n")
    w("## Reglas para quien use este archivo (LLM)\n")
    w("- **No inventes ni cambies cifras.** Si falta un dato, dilo y marca `[verificar]`. Cita siempre documento, página y fecha (10-K 2025, 10-Q 3T26, release 3T26, proxy 2026).")
    w("- Usa solo fuentes oficiales (SEC, sitio de inversionistas, Bloomberg del equipo). Sin columnas de opinión de medios no estadounidenses.")
    w("- Una conjetura no es un hecho: mantén «conjetura» o un condicional. No sumes efectos entre conjeturas (se calculan de a una).")
    w("- Distingue siempre valor DCF de hoy, DCF a 12 meses y precio objetivo. La remuneración en acciones (SBC) se trata como costo.")
    w("- El informe NO lleva capturas de pantalla: solo Figuras y Anexo. Las fuentes primarias van en la Tabla de fuentes del Anexo; no pidas ni propongas capturas.")
    w("- Cualquier cambio de cifras se hace en Claude Code (modelo, scripts y Word); este chat entrega texto y datos con fuente para integrar.\n")

    w("## Recomendación y precio objetivo\n")
    w("| Cifra | Valor | Fuente |")
    w("|---|---|---|")
    w(f"| Recomendación | **{V['rec']}** (bandas ±15%) | `{MODELO}!Precio_Objetivo!B14` |")
    w(f"| Precio de mercado (cierre lun 23-11-2026, regla D08) | USD {n(precio, 2)} | dato del equipo; `valor_meta.PRECIO` |")
    w(f"| Precio objetivo 12 meses | **USD {n(PO['PRECIO OBJETIVO 12 MESES'])}** | `{MODELO}!Precio_Objetivo!B12` |")
    w(f"| Alza implícita | {pc(PO['Alza o caída implícita'])} | `{MODELO}!Precio_Objetivo!B13` |")
    w(f"| Fórmula | {pc(V['w'], 0)} × DCF 12m (USD {n(V['dcf12'])}) + {pc(1 - V['w'], 0)} × múltiplos (USD {n(V['mult'])}) | `valor_meta.py` |")
    w(f"| Regla de ponderación | flujo libre {'predecible → 50/50' if pred['predecible'] else 'impredecible → 20% DCF / 80% múltiplos'} | `valor_meta.predictibilidad()` |")
    w(f"| Umbral COMPRAR / VENDER (P/E de comparables) | sobre {n(((precio * 1.15) - V['w'] * V['dcf12']) / (1 - V['w']) / V['bpa'], 1)}x / bajo {n(((precio * 0.85) - V['w'] * V['dcf12']) / (1 - V['w']) / V['bpa'], 1)}x | cálculo |")
    w(f"| Precio objetivo de consenso (Bloomberg) | USD 842,68 (+41,0%); 73 compra / 6 mantener / 1 venta | `META_Bloomberg_RC_VF.xlsx!Mercado` |\n")

    w("## Valuación (DCF de flujo libre a la firma)\n")
    w("| Cifra | Valor | Fuente |")
    w("|---|---|---|")
    w(f"| WACC | {pc(M['B22'].value, 2)} (CAPM con insumos de Bloomberg y la misma metodología de su función WACC; sin métodos alternativos) | `{MODELO}!Modelo_DCF!B22` |")
    w(f"| Costo del patrimonio (Ke) | {pc(ke, 2)} (rf 4,94% + beta 1,27 × prima 4,5%; **prima provisional, sin fuente**) | `{MODELO}!Supuestos` S02-S04 |")
    w(f"| Valor DCF de hoy por acción | USD {n(base, 2)} | `{MODELO}!Modelo_DCF!D22` |")
    w(f"| DCF a 12 meses | USD {n(V['dcf12'], 2)} (valor hoy × (1+Ke) − dividendo USD 2,10) | `{MODELO}!Precio_Objetivo!B7` |")
    w(f"| Valor empresa | USD {n(ev)} MM; valor terminal {pc(tv_share, 0) if tv_share else 'n.d.'} del valor empresa | `{MODELO}!Modelo_DCF!U22, S22` |")
    w("| Crecimiento perpetuo / RONIC | 3,5% / 15% (reinversión neta 2035 = g/RONIC = 23,3% del NOPAT) | `Supuestos` S09-S10 |")
    w("| Capex / ventas 2035; D&A / ventas 2035 | 24,15%; 17% | `Supuestos` S14-S15 |")
    w("| Tasa de impuestos | 15,3% (promedio 5 años sin el cargo OBBBA de 2025) | `Supuestos` S06 |")
    w("| Deuda del puente | USD 83.669 MM (bonos 3T26) + provisiones legales USD 19.881 MM; caja y valores USD 82.449 MM | `Supuestos` S07, S18; 10-Q 3T26 |")
    w("| Acciones | 2.556,241 MM (clase A 2.214,47 + clase B 341,77; 10-Q 3T26, portada, 16-10-2026) | `Supuestos` S19 |")
    w(f"| Escenario bajista / alcista (DCF hoy) | USD {n(blk['bear'])} / USD {n(blk['bull'])} | `Modelo_DCF` [bear], [bull] |")
    w("| Bajista | crecimiento ×0,85; margen −4 pp; capex ×1,10; RONIC 12%; g 3,0% | `Supuestos` S35 |")
    w("| Alcista | crecimiento ×1,10; margen +3 pp; capex ×0,85; RONIC 20%; g 3,5% | `Supuestos` S36 |\n")

    w("## Múltiplos y comparables\n")
    w("| Cifra | Valor | Fuente |")
    w("|---|---|---|")
    w(f"| Comparables de valoración | Google, Microsoft, Reddit (cumplen ≥2 de 3: publicidad ≥50% de ingresos, escala global, margen op. ≥20%) | decisión D09 |")
    w(f"| P/E forward | " + "; ".join(f"{k} {n(v, 1)}x" for k, v in pe.items()) + f"; mediana {n(V['pe_comp'], 1)}x | `META_Bloomberg_RC_VF.xlsx!Pares` |")
    w(f"| BPA de consenso 2027 | USD {n(V['bpa'], 2)} (GAAP: ya resta la remuneración en acciones) | `Consenso!F36` |")
    w(f"| Valor por múltiplos | USD {n(V['mult'])} (P/E); EV/EBITDA da ≈ USD 689 | `Precio_Objetivo!B10` |")
    w("| Descartados | Amazon (publicidad 9,6% de ingresos), Pinterest, Snap (no cumplen); Trade Desk sin datos; regresión P/E vs crecimiento (4 puntos, R² 0,59, extrapola) | informe §5.2 |")
    w(f"| Sensibilidad al set | Google+Amazon USD 696 (Comprar); Google+Microsoft USD 720 (Comprar); 5 pares USD 656; 50/50 USD 617 | informe Tabla 20 |\n")

    w("## Estados financieros y liquidez (Bloomberg y 10-Q 3T26)\n")
    w("| Cifra | Valor | Fuente |")
    w("|---|---|---|")
    w("| Ingresos LTM (4T25-3T26) | USD 241.606 MM (+27,5%); publicidad 97,5% | `EEFF_Trim` |")
    w("| Margen operacional | 41,4% (2025); 32,9% LTM; 20,1% en 3T26 (35,4% sin el cargo legal) | `EEFF_Anual`, `EEFF_Trim`; release 3T26 p. 1 |")
    w("| Flujo libre LTM | USD 28.650 MM; USD 1.707 MM neto de SBC (USD 26.943 MM) | `EEFF_Trim` |")
    w("| Capex LTM; consenso 2026E / 2027E | USD 104.438 MM; USD 139.369 MM / USD 218.930 MM | `EEFF_Trim`, `Consenso` |")
    w("| Razón corriente / prueba ácida / capital de trabajo (3T26) | 1,90x / 1,67x / USD 56.889 MM | 10-Q 3T26, balance (R2) |")
    w("| Bonos y vencimientos | USD 84.000 MM; 2027: 2.750; 2028: 1.500; 2029: 1.000; 2030: 5.000; después: 73.750 | 10-Q 3T26, R54 |")
    w("| Cobertura de intereses | 104,8x (2023) → 28,6x (LTM) | `EEFF_Anual`, `EEFF_Trim` |\n")

    w("## Hechos legales y tributarios (10-Q)\n")
    w("| Partida | Dato | Fuente |")
    w("|---|---|---|")
    w("| G&A 3T26 | USD 14.857 MM, con cargo de USD 9.890 MM por el acuerdo con 52 fiscales estatales (salud mental adolescente); acuerdo de hasta USD 18.590 MM, USD 5.300 MM contingentes no provisionados | release 3T26 p. 1 y 6; 10-Q 3T26 Nota 10, p. 26-27 |")
    w("| Multa Nuevo México | USD 25.000 MM ordenada el 21-10-2026, en apelación; provisión no revelada | 10-Q 3T26 Nota 10, p. 22 |")
    w("| Provisiones legales | USD 19.881 MM (11.577 corrientes + 8.304 no corrientes) | 10-Q 3T26 Nota 8, p. 20 |")
    w("| Impuesto 3T25 | USD 18.954 MM, con cargo discreto de USD 15.930 MM por la ley OBBBA (no recurrente) | 10-Q 3T25 Nota 11, p. 29 |")
    w("| Impuesto 1T26 | beneficio de USD 5.021 MM, con beneficio discreto de USD 8.030 MM por el impuesto mínimo corporativo (no recurrente; tasa sin él: 14%) | 10-Q 1T26 Nota 10, p. 29; MD&A p. 32 |\n")

    w("## Industria\n")
    w("| Cifra | Valor | Fuente |")
    w("|---|---|---|")
    w("| Ingresos publicitarios 10-K 2025 (USD MM) | Meta 196.175; Google 294.691; Amazon 68.635 | `modelos/datos_10k/ingresos_publicitarios.csv` |")
    w("| Participación 2025 entre las tres | Meta 35%; Google 53%; Amazon 12% (2030E con crecimiento 2023-2025: 44% / 42% / 15%) | cálculo; proyección = estimación del equipo |")
    w("| Participación global 2026e (cifras netas del equipo) | Meta 26,8%; Google 26,4%; Amazon 9,0%; ByteDance 7,9% | `insumos/Instrucciones_equipo_2026-11-30_top_down.docx`; **sin fuente oficial** |")
    w("| Publicidad / ingresos 2025 | Meta 97,6%; Alphabet 73,1%; Amazon 9,6% (equivalen a 1,0 / 2,8 / 4,1 negocios por Herfindahl) | `modelos/datos_10k/mezcla_ingresos_2025.csv` |\n")

    import riesgo_capex
    R = riesgo_capex.calcular()
    w("## Financiamiento de octubre-noviembre de 2026 y guía de la empresa (datos verificados 06-12-2026)\n")
    w("| Dato | Valor | Fuente |")
    w("|---|---|---|")
    w(f"| Preferentes convertibles obligatorias al 6,50% | 250 MM de depositarias × USD 50 = USD {n(R['preferentes'])} MM (neto de comisiones USD {n(R['preferentes_neto'])} MM); dividendo ≈ USD {n(R['div_pref'])} MM/año desde 15-02-2027; sobreasignación NO VERIFICADA | 424B5 (acc. 0001193125-26-436405, 28-10-2026), 8-K 29-10 |")
    w(f"| Venta a plazo de acciones clase A | 46 MM (40 + 6 por opción ejercida el 04-11) a USD 622,92 = USD {n(R['forward_monto'])} MM; liquida a más tardar 19-11-2027; dilución {pc(R['dil_forward'])} | 424B5 (acc. -436410), 8-K 05-11 (acc. -450074) |")
    w(f"| Bonos de noviembre | USD 15.000 MM (8-K 05-11) y EUR 9.000 MM (8-K 12-11, acc. -458525); equivalen a USD {n(R['bonos_nov'])} MM con EUR/USD 1,1081 (BCE, 12-11-2026); cupones USD 5,85-7,50% y EUR 4,30-6,40%. Total oct-nov ≈ USD {n(R['total_oct_nov'])} MM | 8-K |")
    w(f"| Efecto en el precio objetivo | DCF +USD 2 por acción; BPA 2027 {n(R['bpa_ajustado'], 2)} (−2,6%); objetivo USD {n(R['po_ajustado'])} ({pc(R['po_ajustado'] / precio - 1)}), Mantener | `riesgo_capex.py` |")
    w("| Programa ATM clase C | ≈USD 60.000 MM (60 bn), postergado; no lanzado, no incluido; dividendo de acciones clase C 1:1 efectivo 19-01-2027 (NO se emitirá mientras dure el litigio de Delaware; juicio desde 19-04-2027; renuncia vence a más tardar 30-06-2027; el ATM no se lanza hasta que la clase C cotice): equivale a split 2:1, las cifras por acción son anteriores | 8-K 23-11-2026 (acc. 0001628280-26-075541) |")
    w("| Calificación | S&P AA- con perspectiva NEGATIVA; Moody's Aa3 | FWP 03-11-2026 (acc. -445646) |")
    w("| Guía de capex 2026 | USD 135.000-145.000 MM (antes 130.000-145.000); consenso 2026E USD 139.369 MM dentro de la guía; sin cifra para 2027 | release 3T26; FWP |")
    w("| Gastos totales 2026; pérdida RL 2027 | USD 175.000-179.000 MM (incluye cargo legal); RL ≈ USD 15.000 MM en 2027 | release 3T26 |")
    w("| Usuarios e impulsores 3T26 | DAP 3.640 MM (+3%); impresiones +10%; precio por anuncio +14% | release 3T26 |")
    w("| Tasa de impuestos esperada 4T26 | 15%-17% (9M26: 2%) | 10-Q 3T26, MD&A |")
    w("| Procesos legales | 52 fiscales: hasta ≈18.590 (≈12.700 en cuotas anuales por 10 años; 5.300 contingentes); Nuevo México: veredicto 375 (24-03-2026) y multa 25.000 (21-10-2026); FTC antimonopolio: fallo favorable apelado; UE: EUR 798 MM y 200 MM apeladas | 10-Q 3T26, Nota 10 |")
    w("| Publicidad / ingresos de comparables | Microsoft 4,6% (Search advertising 15.176 / 331.839; piso); Reddit 93,6%; Snap 87% (10-K 2025); Pinterest «sustancialmente todo» (10-K); Trade Desk ingresos 2.896 MM, margen 20,3% (2 de 3; sin múltiplos) | 10-K de cada empresa |")
    w("| Junta 27-05-2026 | 12 directores elegidos; propuesta sobre estructura dual rechazada (1.312.681.056 a favor; 3.647.675.248 en contra) | 8-K 27-05-2026 |")
    w("| NO VERIFICADO | ejercicio de la sobreasignación de las preferentes (opción de 37,5 MM de depositarias = USD 1.875 MM, vencida ~25-11; ningún 8-K lo informa); arrendamientos financieros al 30-09-2026 (el balance no los separa); resultado de la audiencia del 12-11-2026 sobre la orden de consentimiento de la FTC (2020); monto provisionado por Nuevo México (el 10-Q solo dice «accrued an amount»); arriendos por iniciar USD 355.730 MM, compromisos no cancelables USD 454.520 MM (45.850 en 2026 y 121.410 en 2027), compras contingentes de nube USD 14.720 MM y caja restringida USD 10.800 MM en garantía (10-Q Nota 10, hechos verificados); el 10-Q condensado no trae nota con el saldo de arrendamientos financieros (9M26: principal pagado 2.769); provisión ya registrada por la multa de Nuevo México (posible doble conteo con 19.881); fuente oficial de cuotas publicitarias; mitigaciones (el 10-K solo declara diálogo con reguladores por DMA/GDPR) | `insumos/Meta_datos_verificados_2026-12-06.md` |\n")

    w("## Gobierno (proxy DEF 14A, 16-04-2026)\n")
    w("Zuckerberg: 60,8% del voto con 99,8% de la clase B (10 votos); controlled company. Directorio de 12 (11 independientes), director líder Robert Kimmitt. "
      "Remuneración 2025 del CEO USD 25,1 MM (casi todo seguridad). Verificar cambios posteriores a abril de 2026.\n")

    w("## Conjeturas (efecto sobre el DCF de hoy, de a una, no aditivas)\n")
    w("| ID | Postura | Efecto (USD/acción) | Objetivo resultante |")
    w("|---|---|---|---|")
    nombres = {"c01": ("C01 (SBC sumada: análisis de consenso)", "En contra"), "c03t": ("C03 RONIC 20%", "En contra"),
               "c03f": ("C03 retorno incremental = WACC", "En contra"), "c05": ("C05 costos legales recurrentes", "A favor"),
               "c06": ("C06 margen 5 pp bajo consenso", "A favor"), "c07": ("C07 pérdida de Reality Labs a la mitad", "En contra"),
               "c08": ("C08 beta 1,44", "A favor"), "c09": ("C09 prima de gobierno +0,5 pp", "A favor"),
               "c10": ("C10 contingencias USD 30.300 MM", "A favor"), "c11": ("C11 crecimiento +15% sobre consenso", "En contra"),
               "c12": ("C12 capex −20% (bloqueada: sin guía)", "En contra")}
    for k, (nom, pos) in nombres.items():
        kk = 0.049438 + 1.438859701156616 * 0.045 if k == "c08" else ke
        w(f"| {nom} | {pos} | {n(blk[k] - base, 1)} | USD {n(po(blk[k], k=kk))} ({pc(po(blk[k], k=kk) / precio - 1)}) |")
    w("\nC01 reformulada: la brecha con el consenso (USD 843 = 22,7x el BPA 2027, el P/E de Microsoft) es de múltiplo, no de flujo; el BPA de consenso ya resta la remuneración en acciones.\n")

    w("## Pendientes de Meta (de `pendientes.md`)\n")
    p = (RAIZ / "pendientes.md").read_text(encoding="utf-8")
    i = p.index("## Meta Platforms")
    j = p.find("\n## ", i + 5)
    w((p[i:j if j > 0 else None]).split("\n", 1)[1].strip() + "\n")

    SALIDA.parent.mkdir(exist_ok=True)
    SALIDA.write_text("\n".join(L), encoding="utf-8")
    print("escrito", SALIDA, len(L), "líneas")


if __name__ == "__main__":
    main()
