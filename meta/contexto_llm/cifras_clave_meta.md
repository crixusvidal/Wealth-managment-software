# Cifras clave del informe de Meta (contexto para el LLM)

Generado 2026-12-06 por `meta/valuacion/contexto_llm.py` desde `meta/modelos/Meta_Datos_Graficos.xlsx` y `meta/valuacion/valor_meta.py`. **No editar a mano**: se reemplaza completo al regenerar.

Si un texto contradice esta tabla, está mal el texto. Todas las cifras son USD nominales. Informe vigente: `meta/informe/vigente/Meta_Informe_CFA_VF.docx`.

## Reglas para quien use este archivo (LLM)

- **No inventes ni cambies cifras.** Si falta un dato, dilo y marca `[verificar]`. Cita siempre documento, página y fecha (10-K 2025, 10-Q 3T26, release 3T26, proxy 2026).
- Usa solo fuentes oficiales (SEC, sitio de inversionistas, Bloomberg del equipo). Sin columnas de opinión de medios no estadounidenses.
- Una conjetura no es un hecho: mantén «conjetura» o un condicional. No sumes efectos entre conjeturas (se calculan de a una).
- Distingue siempre valor DCF de hoy, DCF a 12 meses y precio objetivo. La remuneración en acciones (SBC) se trata como costo.
- El informe NO lleva capturas de pantalla: solo Figuras y Anexo. Las fuentes primarias van en la Tabla de fuentes del Anexo; no pidas ni propongas capturas.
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
| WACC | 10,35% (CAPM con insumos de Bloomberg y la misma metodología de su función WACC; sin métodos alternativos) | `Meta_Datos_Graficos.xlsx!Modelo_DCF!B22` |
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

## Financiamiento de octubre-noviembre de 2026 y guía de la empresa (datos verificados 06-12-2026)

| Dato | Valor | Fuente |
|---|---|---|
| Preferentes convertibles obligatorias al 6,50% | 287,5 MM de depositarias (250 + 37,5 de sobreasignación ejercida el 29-10) × USD 50 = USD 14.375 MM (neto de comisiones USD 14.327 MM); dividendo ≈ USD 934 MM/año desde 15-02-2027; sobreasignación ejercida (424B5, Reg. 333-295425) | 424B5 (acc. 0001193125-26-436405, 28-10-2026), 8-K 29-10 |
| Venta a plazo de acciones clase A | 46 MM (40 + 6 por opción ejercida el 04-11) a USD 622,92 = USD 28.654 MM; liquida a más tardar 19-11-2027; dilución 1,8% | 424B5 (acc. -436410), 8-K 05-11 (acc. -450074) |
| Bonos de noviembre | USD 15.000 MM (8-K 05-11) y EUR 9.000 MM (8-K 12-11, acc. -458525); equivalen a USD 24.973 MM con EUR/USD 1,1081 (BCE, 12-11-2026); cupones USD 5,85-7,50% y EUR 4,30-6,40%. Total oct-nov ≈ USD 67.955 MM | 8-K |
| Efecto en el precio objetivo | DCF +USD 2 por acción; BPA 2027 36,19 (−2,7%); objetivo USD 641 (7,3%), Mantener | `riesgo_capex.py` |
| Programa ATM clase C | ≈USD 60.000 MM (60 bn), postergado; no lanzado, no incluido; dividendo de acciones clase C 1:1 efectivo 19-01-2027 (NO se emitirá mientras dure el litigio de Delaware; juicio desde 19-04-2027; renuncia vence a más tardar 30-06-2027; el ATM no se lanza hasta que la clase C cotice): equivale a split 2:1, las cifras por acción son anteriores | 8-K 23-11-2026 (acc. 0001628280-26-075541) |
| Calificación | S&P AA- con perspectiva NEGATIVA; Moody's Aa3 | FWP 03-11-2026 (acc. -445646) |
| Guía de capex 2026 | USD 135.000-145.000 MM (antes 130.000-145.000); consenso 2026E USD 139.369 MM dentro de la guía; sin cifra para 2027 | release 3T26; FWP |
| Gastos totales 2026; pérdida RL 2027 | USD 175.000-179.000 MM (incluye cargo legal); RL ≈ USD 15.000 MM en 2027 | release 3T26 |
| Usuarios e impulsores 3T26 | DAP 3.640 MM (+3%); impresiones +10%; precio por anuncio +14% | release 3T26 |
| Tasa de impuestos esperada 4T26 | 15%-17% (9M26: 2%) | 10-Q 3T26, MD&A |
| Procesos legales | 52 fiscales: hasta ≈18.590 (≈12.700 en cuotas anuales por 10 años; 5.300 contingentes); Nuevo México: veredicto 375 (24-03-2026) y multa 25.000 (21-10-2026); FTC antimonopolio: fallo favorable apelado; UE: EUR 798 MM y 200 MM apeladas | 10-Q 3T26, Nota 10 |
| Publicidad / ingresos de comparables | Microsoft 4,6% (Search advertising 15.176 / 331.839; piso); Reddit 93,6%; Snap 87% (10-K 2025); Pinterest «sustancialmente todo» (10-K); Trade Desk ingresos 2.896 MM, margen 20,3% (2 de 3; sin múltiplos) | 10-K de cada empresa |
| Junta 27-05-2026 | 12 directores elegidos; propuesta sobre estructura dual rechazada (1.312.681.056 a favor; 3.647.675.248 en contra) | 8-K 27-05-2026 |
| NO VERIFICADO | arrendamientos financieros al 30-09-2026 (el balance no los separa); resultado de la audiencia del 12-11-2026 sobre la orden de consentimiento de la FTC (2020); monto provisionado por Nuevo México (el 10-Q solo dice «accrued an amount»); arriendos por iniciar USD 355.730 MM, compromisos no cancelables USD 454.520 MM (45.850 en 2026 y 121.410 en 2027), compras contingentes de nube USD 14.720 MM y caja restringida USD 10.800 MM en garantía (10-Q Nota 10, hechos verificados); el 10-Q condensado no trae nota con el saldo de arrendamientos financieros (9M26: principal pagado 2.769); provisión ya registrada por la multa de Nuevo México (posible doble conteo con 19.881); fuente oficial de cuotas publicitarias; mitigaciones (el 10-K solo declara diálogo con reguladores por DMA/GDPR) | `insumos/Meta_datos_verificados_2026-12-06.md` |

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

Vigente: `meta/informe/vigente/Meta_Informe_CFA_VF` (versión final, 07-12-2026) (MANTENER, objetivo USD 656, +9,8% sobre el cierre de USD 597,60 del 23-11-2026; 20% DCF / 80% P/E de Google, Microsoft y Reddit). Penúltima: `meta/informe/anterior/Meta_Informe_CFA_v4`. Lo pendiente está en amarillo dentro del Word.
- [ ] 2.ª ronda de verificación (07-12, `meta/contexto_llm/prompt_verificar_pendientes.md`): sin hallar en documentos primarios, monto provisionado de Nuevo México, juez y resolución de la FTC, Form 4/13D de Zuckerberg posteriores a abril, saldo de arrendamientos al 30-09-2026, demandantes de la clase C (el 8-K no los nombra: no citar CalSTRS ni PFA) y fecha del 4,41% de Damodaran (mes previo).
- [ ] Confirmar en el original cada cifra de `insumos/Meta_datos_verificados_2026-12-05.md` (el chat leyó tramos y resúmenes; páginas impresas no verificadas salvo proxy p. 64).
- [x] Financiamiento oct-nov verificado en EDGAR (07-12): bonos USD 15.000 MM (5 series, 5,85-7,50%) y EUR 9.000 MM (6 series, 4,30-6,40%); EUR/USD 1,1081 (BCE 12-11). Sobreasignación de las preferentes: ejercida en su totalidad el 29-10-2026 (total USD 14.375 MM; verificación del 06-12, 424B5 Reg. 333-295425); el modelo ya la incluye (objetivo con instrumentos: USD 641, +7,3%).
- [ ] Decidir si el puente del DCF incorpora preferentes (neutras) y forward (+USD 2) en la base; hoy son sensibilidad (objetivo USD 642, +7,4%).
- [ ] Resultado de la audiencia del 12-11-2026 (búsqueda web 08-12: sin noticias de 2026, solo la audiencia homónima de 2024; revisar el expediente c-4365 de la FTC) (es sobre la orden de consentimiento de privacidad de la FTC de 2020, no el caso antimonopolio): buscar la resolución del tribunal (PACER/CourtListener) o el 10-K 2026. Monto provisionado por Nuevo México: el 10-Q solo dice «accrued an amount».
- [ ] Mitigaciones: el 10-K 2025 solo declara diálogo con reguladores por DMA/GDPR (pp. 17 y 40); las demás son juicio del equipo (marcado en la Tabla 21).
- [ ] Etapa 3: proyección de ingresos desde drivers (DAP 3.640 MM +3%, impresiones +10%, precio por anuncio +14%; FoA vs RL; guía de pérdida RL 2027 ≈15.000) y ROIC del capex incremental (hoy 15,7% vs WACC 10,35%).
- [ ] Etapa 5: probabilidades de riesgos con criterio explícito (juicio del equipo). Etapa 6: borrador de las 10 preguntas del profesor en `meta/informe/preguntas_profesor.md` (08-12), por ensayar.
- [ ] Riesgo principal del equipo (capex sin retorno, menos flujo libre, más deuda): validar supuestos de la Tabla 22 (caja mínima USD 20.000 MM, sin recompras, dividendo constante, dividendo preferente en caja).
- [ ] WACC (avance 08-12: el costo de deuda de 5,80% del modelo ya es el campo WACC_COST_DEBT de Bloomberg, y la beta y el UST salen del libro; falta solo el WACC total y la prima de la pantalla): contrastar con la pantalla de Bloomberg (`META US Equity WACC <GO>`: costo del patrimonio, de la deuda, pesos y WACC; buscar «Market Risk Premium» y `EQRP <GO>` para la prima de Bloomberg e implícita). Hoy solo la prima (4,5%) es del equipo; el método (CAPM, beta ajustada 0,67/0,33, pesos de mercado) coincide con el de Bloomberg según guías (Babson, Lei y Li), no según su documentación oficial.
- [ ] Gráficos nuevos de v4 (05-12): matriz de riesgo 3×3 (Fig. 18), tornado del precio objetivo (Fig. 17) y creación de valor ROIC/RONIC vs WACC (Fig. 16). Probabilidades de la matriz por validar (etapa 5).
- [ ] Prima de 4,5%: Damodaran implícita 4,41% (01-11) y 4,62% (01-12) la acotan; falta la de Bloomberg. Fuente oficial de cuotas publicitarias 2026e; revisar crecimiento 2026E de Google; estado de TikTok.
- [ ] Múltiplos de Trade Desk (Bloomberg): cumple 2 de 3 criterios (margen 20,3%) pero no entra sin P/E.
- [x] Nota de arrendamientos leída (10-Q 3T26, Nota 10): el 10-Q condensado no revela el saldo de arrendamientos financieros (solo principal pagado 9M26: USD 2.769 MM); se sabrá en el 10-K 2026. Compromisos verificados: arriendos por iniciar USD 355.730 MM, no cancelables USD 454.520 MM (45.850 en 2026; 121.410 en 2027), compras contingentes de nube 14.720, caja restringida 10.800 en garantía. Pendiente: decidir si el stress de liquidez debe tratar los compromisos de 2027 por separado del capex de consenso.
- [x] Cierre de USD 597,60 del 23-11-2026 verificado en Nasdaq. Sin capturas por decisión del equipo.
- [ ] ¿Se acepta el formato CFA? (la pauta pide Times 12 e interlineado 1,5).
