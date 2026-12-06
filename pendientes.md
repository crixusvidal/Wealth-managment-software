# Lista de pendientes del proyecto (informe CFA Mallplaza)

Una sola lista para todo lo que sigue abierto. Al cerrar un pendiente, pasarlo a «Cerrados» con la fecha. Detalle de las inconsistencias de cifras: `narrativa_y_coherencia.md` (sección 5).

## Datos que faltan (Bloomberg y fuentes)
- [ ] YTM del bono UF de Mallplaza (YAS): reemplaza el Kd por el cupón de 3,6% y la tasa efectiva de 4,33% (inconsistencia 2; con 4,33% el precio objetivo baja a ~CLP 2.042).
- [ ] Fechas y monto del dividendo 2S26 (DVD, ~CLP 27 por acción) (inconsistencia 5).
- [ ] Verificar el dato de Gran Plaza (cap rate 9,4% en la Figura 26; −CLP 10,7 por acción) (inconsistencia 6).
- [ ] Verificar una por una las URL de las fuentes políticas de RR2 en Riesgos (inconsistencia 10).
- [ ] Valores exactos de los tramos de inflación y moneda de la Figura 15 de FA, hoy derivados de los totales del borrador (inconsistencia 8).
- [x] Precios de los hitos de la Figura R1: se usan los de los documentos del equipo, sin validar.
- [x] GLA de la industria: no se dispone del GLA total del mercado; el análisis usa el GLA de los principales operadores (≈4,3 millones de m², GLA del trío sin oficinas ÷ 76%) y así lo dice el texto.
- [ ] Renta variable: 5,1% del ingreso (1S26) frente a 5,7% (UDM); el texto rotula cada cifra con su período; unificar cuando el equipo defina cuál usar.

## Meta Platforms (ruta `meta/`)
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

## Valuación
- [x] Modelo v4: lo construye `valuacion/graficos/modelo_v4.py`; no se necesita un modelo externo.
- [ ] Probabilidades de los escenarios (bear 0,5%, base 99,4%, bull 0,1%): derivadas de la matriz de riesgo con baja 2%, media 5% y alta 10% por variable en su extremo (`riesgos/graficos/matriz_datos.py`); supuestos del equipo, validar la escala.
- [ ] Comparar los dos cap rates sobre la misma base (6,0% del mercado y 5,55% real de los tasadores) con una conversión explícita.
- [ ] TIR del accionista por escenario (bear y bull): exige rehacer la trayectoria de deuda de cada caso (hoy solo TIR de la firma).
- [ ] Llevar el DCF al 30-sep-26 (~CLP 2.119) o dejar explícito que no se aplica (inconsistencia 4; el texto lo dice).
- [ ] Rebaja del impuesto corporativo a 23%: no está en el caso base (+5,2% al precio objetivo; sí está en el bull) (inconsistencia 11).
- [ ] Escudo tributario (goodwill tributario y pérdidas): el modelo lo agota en 2029 (impuesto en caja 16,8% → 27%); verificar contra la Nota 13 de los EEFF.
- [ ] Pasar al Excel (hoja TIR_Implicita o TIR_Accionista) las TIR del activo al precio objetivo y al valor DCF, hoy calculadas solo con `tir_valuacion.py`.
- [ ] TIR del proyecto nuevo (4,84% real, 7,98% nominal): validar los supuestos del flujo de un m² (impuesto de largo plazo de 27%, mantención de 5,5% y capital de trabajo de 15,6%).
- [ ] Modelo de sensibilidad a tasas largas e inflación (`Mallplaza_Sensibilidad_Tasas_Inflacion.xlsx`): validar los supuestos de traspaso (θ y λ).
- [ ] Hipótesis de por qué la administración se expande (contabilidad, revalorización, controlador, compensación): verificar con la memoria, las notas de partes relacionadas y la política de bonos.

## ESG
- [ ] Ahorros ESG (Figura E6): los precios unitarios (energía CLP 110/kWh, agua CLP 1.500/m³, residuos CLP 10.000/t) y el 25% del ahorro que retiene Mallplaza son supuestos ilustrativos de la hoja ESG_Ahorros; reemplazarlos con datos reales.
- [ ] Falabella: la matriz de riesgo del borrador decía 53,05% y la tabla y el texto 53,10%; se usó 53,10%. Confirmar con la Memoria.
- [ ] Track record: se usó la versión neutral de la beta 4.1; decidir si se incorporan las «referencias» más elogiosas del equipo (chocan con las sanciones de 2025).
- [ ] ESG: diferencias de texto frente a la versión anterior (Cadem 31/385, Ley I+D 55%, mujeres 53,2%).
- [ ] Idioma: la beta 4.1 trae títulos y etiquetas en inglés dentro del texto en español; se dejó tal cual.

## Gráficos y diseño
- [ ] Word consolidado: sin la portada de Mallplaza ni el ajuste de gráficos del PDF de Typst, sin las tablas del Resumen y con la Figura 34 sin ubicar (19 páginas); el PDF (20 páginas) es el entregable.
- [ ] Los números de figura citados en los textos con letra («figura 12») están en minúscula en ESG; unificar el estilo de citas.

## Mantenimiento
- [ ] Conservar solo dos versiones: al sacar la próxima versión de Valuación, borrar `secciones/valuacion/documento/anterior/` y mover la actual allí.

## Cerrados
- [x] Meta, coherencia (07-12): seis pares = cinco originales + Reddit (mediana 15,1x); los cinco originales dan USD 656 porque su mediana es el P/E de Google (18,3x); el flujo propio queda bajo el de consenso porque resta la remuneración en acciones (Fig_18 del libro); publicidad 97,5% LTM y 97,6% 2025 (10-K), pie de F26 corregido; riesgos al alza movidos a la introducción de §6.
- [x] Meta: precio del 23-11-2026 verificado (cierre USD 597,60); causas del G&A del 3T26 (cargo legal USD 9.890 MM) y de los impuestos del 3T25/1T26 identificadas en los 10-Q; liquidez, razón corriente, prueba ácida y vencimientos (10-Q 3T26); deuda corregida (+USD 2.747 MM), acciones 2.556 MM, provisiones legales como deuda, tasa 15,3%, valor terminal coherente; comparables por criterio explícito; C01 reformulada.
- [x] 17-oct-26: portada con colores de Mallplaza, márgenes casi nulos, gráficos al costado en el PDF.
- [x] 17-oct-26: TIR (firma y accionista, nominal y real) en Valuación y modelo v3.
- [x] 17-oct-26: informe final y definitivo ES/EN (A4, 20 páginas: 10 de cuerpo + 10 de anexos): modelo v4 (pipeline con fecha de 170.200 m²), GLA real de la industria (≈4,3 millones de m²), DCF y figuras dependientes regenerados, relación precio → ventas, nominal/real rotulado, Abstract sin «rinde un 5,0%», escenarios bear/base/bull con el oso y el toro (1.542 / 2.077 / 2.915), Resumen de inversión con tres figuras nuevas (R1–R3), tabla de escenarios y de sensibilidades, Figura 2 horizontal, Figuras 18 y 19 a ancho completo, Anexos 3, 7, 9–19 sincronizados y todas las figuras y anexos citados.
- [x] 17-oct-26: consenso de Bloomberg (14 fuentes, CLP 4.111) incorporado; inconsistencias 9, 12, 13, 14, 15 y 16 resueltas; textos de Industria y Riesgos con cifras vigentes (se cerró el +3,9% por impuesto, ahora +5,2%).


- **Meta: figuras.** Cuerpo en 9 páginas (presupuesto 10) con 25 figuras; insights de las figuras 5, 10, 14, 20, 22 y 24 incorporados (07-12) y recortes de texto para no pasar de página. Versiones 16:9 en `meta/informe/figuras/extra/`.
