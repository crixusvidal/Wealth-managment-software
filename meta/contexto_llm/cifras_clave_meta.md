# Cifras clave del informe de Meta (contexto para el LLM)

Generado 2026-12-05 por `meta/valuacion/contexto_llm.py` desde `meta/modelos/Meta_Datos_Graficos.xlsx` y `meta/valuacion/valor_meta.py`. **No editar a mano**: se reemplaza completo al regenerar.

Si un texto contradice esta tabla, está mal el texto. Todas las cifras son USD nominales. Informe vigente: `meta/informe/vigente/Meta_Informe_CFA_v4.docx`.

## Reglas para quien use este archivo (LLM)

- **No inventes ni cambies cifras.** Si falta un dato, dilo y marca `[verificar]`. Cita siempre documento, página y fecha (10-K 2025, 10-Q 3T26, release 3T26, proxy 2026).
- Usa solo fuentes oficiales (SEC, sitio de inversionistas, Bloomberg del equipo). Sin columnas de opinión de medios no estadounidenses.
- Una conjetura no es un hecho: mantén «conjetura» o un condicional. No sumes efectos entre conjeturas (se calculan de a una).
- Distingue siempre valor DCF de hoy, DCF a 12 meses y precio objetivo. La remuneración en acciones (SBC) se trata como costo.
- Cualquier cambio de cifras se hace en Claude Code (modelo, scripts y Word); este chat entrega texto y datos con fuente para integrar.

## Recomendación y precio objetivo

| Cifra | Valor | Fuente |
|---|---|---|
| Recomendación | **MANTENER** (bandas ±15%) | `Meta_Datos_Graficos.xlsx!Precio_Objetivo!B14` |
| Precio de mercado (cierre lun 23-11-2026, regla D08) | USD 597,60 | dato del equipo; `valor_meta.PRECIO` |
| Precio objetivo 12 meses | **USD 656** | `Meta_Datos_Graficos.xlsx!Precio_Objetivo!B12` |
| Alza implícita | 9,8% | `Meta_Datos_Graficos.xlsx!Precio_Objetivo!B13` |
| Fórmula | 20% × DCF 12m (USD 551) + 80% × múltiplos (USD 682) | `valor_meta.py` |
| Regla de ponderación | flujo libre impredecible → 20% DCF / 80% múltiplos | `valor_meta.predictibilidad()` |
| Umbral COMPRAR / VENDER (P/E de comparables) | sobre 19,4x / bajo 13,4x | cálculo |
| Precio objetivo de consenso (Bloomberg) | USD 842,68 (+41,0%); 73 compra / 6 mantener / 1 venta | `META_Bloomberg_RC_VF.xlsx!Mercado` |

## Valuación (DCF de flujo libre a la firma)

| Cifra | Valor | Fuente |
|---|---|---|
| WACC | 10,35% (sin métodos alternativos) | `Meta_Datos_Graficos.xlsx!Modelo_DCF!B22` |
| Costo del patrimonio (Ke) | 10,64% (rf 4,94% + beta 1,27 × prima 4,5%; **prima provisional, sin fuente**) | `Meta_Datos_Graficos.xlsx!Supuestos` S02-S04 |
| Valor DCF de hoy por acción | USD 499,84 | `Meta_Datos_Graficos.xlsx!Modelo_DCF!D22` |
| DCF a 12 meses | USD 550,94 (valor hoy × (1+Ke) − dividendo USD 2,10) | `Meta_Datos_Graficos.xlsx!Precio_Objetivo!B7` |
| Valor empresa | USD 1.298.812 MM; valor terminal 86% del valor empresa | `Meta_Datos_Graficos.xlsx!Modelo_DCF!U22, S22` |
| Crecimiento perpetuo / RONIC | 3,5% / 15% (reinversión neta 2035 = g/RONIC = 23,3% del NOPAT) | `Supuestos` S09-S10 |
| Capex / ventas 2035; D&A / ventas 2035 | 24,15%; 17% | `Supuestos` S14-S15 |
| Tasa de impuestos | 15,3% (promedio 5 años sin el cargo OBBBA de 2025) | `Supuestos` S06 |
| Deuda del puente | USD 83.669 MM (bonos 3T26) + provisiones legales USD 19.881 MM; caja y valores USD 82.449 MM | `Supuestos` S07, S18; 10-Q 3T26 |
| Acciones | 2.556,241 MM (clase A 2.214,47 + clase B 341,77; 10-Q 3T26, portada, 16-10-2026) | `Supuestos` S19 |
| Escenario bajista / alcista (DCF hoy) | USD 279 / USD 727 | `Modelo_DCF` [bear], [bull] |
| Bajista | crecimiento ×0,85; margen −4 pp; capex ×1,10; RONIC 12%; g 3,0% | `Supuestos` S35 |
| Alcista | crecimiento ×1,10; margen +3 pp; capex ×0,85; RONIC 20%; g 3,5% | `Supuestos` S36 |

## Múltiplos y comparables

| Cifra | Valor | Fuente |
|---|---|---|
| Comparables de valoración | Google, Microsoft, Reddit (cumplen ≥2 de 3: publicidad ≥50% de ingresos, escala global, margen op. ≥20%) | decisión D09 |
| P/E forward | GOOGL 18,3x; MSFT 22,7x; RDDT 11,9x; mediana 18,3x | `META_Bloomberg_RC_VF.xlsx!Pares` |
| BPA de consenso 2027 | USD 37,20 (GAAP: ya resta la remuneración en acciones) | `Consenso!F36` |
| Valor por múltiplos | USD 682 (P/E); EV/EBITDA da ≈ USD 689 | `Precio_Objetivo!B10` |
| Descartados | Amazon (publicidad 9,6% de ingresos), Pinterest, Snap (no cumplen); Trade Desk sin datos; regresión P/E vs crecimiento (4 puntos, R² 0,59, extrapola) | informe §5.2 |
| Sensibilidad al set | Google+Amazon USD 696 (Comprar); Google+Microsoft USD 720 (Comprar); 5 pares USD 656; 50/50 USD 617 | informe Tabla 20 |

## Estados financieros y liquidez (Bloomberg y 10-Q 3T26)

| Cifra | Valor | Fuente |
|---|---|---|
| Ingresos LTM (4T25-3T26) | USD 241.606 MM (+27,5%); publicidad 97,5% | `EEFF_Trim` |
| Margen operacional | 41,4% (2025); 32,9% LTM; 20,1% en 3T26 (35,4% sin el cargo legal) | `EEFF_Anual`, `EEFF_Trim`; release 3T26 p. 1 |
| Flujo libre LTM | USD 28.650 MM; USD 1.707 MM neto de SBC (USD 26.943 MM) | `EEFF_Trim` |
| Capex LTM; consenso 2026E / 2027E | USD 104.438 MM; USD 139.369 MM / USD 218.930 MM | `EEFF_Trim`, `Consenso` |
| Razón corriente / prueba ácida / capital de trabajo (3T26) | 1,90x / 1,67x / USD 56.889 MM | 10-Q 3T26, balance (R2) |
| Bonos y vencimientos | USD 84.000 MM; 2027: 2.750; 2028: 1.500; 2029: 1.000; 2030: 5.000; después: 73.750 | 10-Q 3T26, R54 |
| Cobertura de intereses | 104,8x (2023) → 28,6x (LTM) | `EEFF_Anual`, `EEFF_Trim` |

## Hechos legales y tributarios (10-Q)

| Partida | Dato | Fuente |
|---|---|---|
| G&A 3T26 | USD 14.857 MM, con cargo de USD 9.890 MM por el acuerdo con 52 fiscales estatales (salud mental adolescente); acuerdo de hasta USD 18.590 MM, USD 5.300 MM contingentes no provisionados | release 3T26 p. 1 y 6; 10-Q 3T26 Nota 10, p. 26-27 |
| Multa Nuevo México | USD 25.000 MM ordenada el 21-10-2026, en apelación; provisión no revelada | 10-Q 3T26 Nota 10, p. 22 |
| Provisiones legales | USD 19.881 MM (11.577 corrientes + 8.304 no corrientes) | 10-Q 3T26 Nota 8, p. 20 |
| Impuesto 3T25 | USD 18.954 MM, con cargo discreto de USD 15.930 MM por la ley OBBBA (no recurrente) | 10-Q 3T25 Nota 11, p. 29 |
| Impuesto 1T26 | beneficio de USD 5.021 MM, con beneficio discreto de USD 8.030 MM por el impuesto mínimo corporativo (no recurrente; tasa sin él: 14%) | 10-Q 1T26 Nota 10, p. 29; MD&A p. 32 |

## Industria

| Cifra | Valor | Fuente |
|---|---|---|
| Ingresos publicitarios 10-K 2025 (USD MM) | Meta 196.175; Google 294.691; Amazon 68.635 | `modelos/datos_10k/ingresos_publicitarios.csv` |
| Participación 2025 entre las tres | Meta 35%; Google 53%; Amazon 12% (2030E con crecimiento 2023-2025: 44% / 42% / 15%) | cálculo; proyección = estimación del equipo |
| Participación global 2026e (cifras netas del equipo) | Meta 26,8%; Google 26,4%; Amazon 9,0%; ByteDance 7,9% | `insumos/Instrucciones_equipo_2026-11-30_top_down.docx`; **sin fuente oficial** |
| Publicidad / ingresos 2025 | Meta 97,6%; Alphabet 73,1%; Amazon 9,6% (equivalen a 1,0 / 2,8 / 4,1 negocios por Herfindahl) | `modelos/datos_10k/mezcla_ingresos_2025.csv` |

## Gobierno (proxy DEF 14A, 16-04-2026)

Zuckerberg: 60,8% del voto con 99,8% de la clase B (10 votos); controlled company. Directorio de 12 (11 independientes), director líder Robert Kimmitt. Remuneración 2025 del CEO USD 25,1 MM (casi todo seguridad). Verificar cambios posteriores a abril de 2026.

## Conjeturas (efecto sobre el DCF de hoy, de a una, no aditivas)

| ID | Postura | Efecto (USD/acción) | Objetivo resultante |
|---|---|---|---|
| C01 (SBC sumada: análisis de consenso) | En contra | 293,6 | USD 721 (20,6%) |
| C03 RONIC 20% | En contra | 33,1 | USD 663 (11,0%) |
| C03 retorno incremental = WACC | En contra | −177,9 | USD 617 (3,2%) |
| C05 costos legales recurrentes | A favor | −21,4 | USD 651 (9,0%) |
| C06 margen 5 pp bajo consenso | A favor | −110,2 | USD 632 (5,7%) |
| C07 pérdida de Reality Labs a la mitad | En contra | 34,6 | USD 664 (11,1%) |
| C08 beta 1,44 | A favor | −69,1 | USD 641 (7,3%) |
| C09 prima de gobierno +0,5 pp | A favor | −50,1 | USD 645 (7,9%) |
| C10 contingencias USD 30.300 MM | A favor | −11,9 | USD 653 (9,3%) |
| C11 crecimiento +15% sobre consenso | En contra | 75,3 | USD 673 (12,6%) |
| C12 capex −20% (bloqueada: sin guía) | En contra | 84,7 | USD 675 (12,9%) |

C01 reformulada: la brecha con el consenso (USD 843 = 22,7x el BPA 2027, el P/E de Microsoft) es de múltiplo, no de flujo; el BPA de consenso ya resta la remuneración en acciones.

## Pendientes de Meta (de `pendientes.md`)

Vigente: `meta/informe/vigente/Meta_Informe_CFA_v4` (MANTENER, objetivo USD 656, +9,8% sobre el cierre de USD 597,60 del 23-11-2026; 20% DCF / 80% P/E de Google, Microsoft y Reddit). Penúltima: `meta/informe/anterior/Meta_Informe_CFA_v3`. Entrega 04-12-2026. Lo pendiente está en amarillo dentro del Word.
- [ ] Notas del equipo (01-12-2026) aplicadas en v4: parámetros de escenarios (Fig. 1), definición de SBC (§4.2), gráfico de márgenes (Fig. 12), respaldo de la ponderación (Yee 2004; Kaplan y Ruback 1995; Liu, Nissim y Thomas 2002) y diversificación (Fig. 7). Validar redacción.
- [ ] Riesgo principal definido por el equipo (05-12-2026): el capex no rinde sobre el WACC, baja el flujo libre y sube la deuda con riesgo de liquidez; ya está en §6 y en la Tabla 22 (prueba de liquidez, `meta/valuacion/riesgo_capex.py`). Validar supuestos (caja mínima USD 20.000 MM, sin recompras, dividendo constante) y probabilidades.
- [ ] Etapa 3 de la revisión: proyección de ingresos desde drivers (DAP, impresiones, precio por anuncio; FoA vs RL) y ROIC del capex incremental (hoy 15,7% vs WACC 10,35%).
- [ ] Etapa 4: cerrar marcadores [verificar], [citar fuente] y capturas (comando Bloomberg por cada una); revisar crecimiento 2026E de Google.
- [ ] Etapas 5 y 6: probabilidades de riesgos con criterio explícito; 10 preguntas del profesor.
- [ ] Fuente de la prima de riesgo de 4,5% (WACC 10,35%).
- [ ] Fuente oficial de las cuotas publicitarias 2026e (tabla del equipo, cifras netas).
- [ ] Publicidad / ingresos de Microsoft, Reddit, Pinterest y Snap (10-K) para la tabla de selección de comparables; datos de Trade Desk (Bloomberg).
- [ ] Gerencia y directorio: verificar cambios posteriores al proxy del 16-04-2026.
- [ ] Arrendamientos financieros del 3T26 (Bloomberg n.d.).
- [ ] ¿Se acepta el formato CFA? (la pauta pide Times 12 e interlineado 1,5).
- [ ] Nombres de los estudiantes en la portada.
