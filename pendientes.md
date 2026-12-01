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
Vigente: `meta/informe/Meta_Informe_CFA_v3` (top-down; 20% DCF / 80% múltiplos de Google y Amazon; MANTENER, USD 690, +10,1%). Penúltima: `Meta_Informe_CFA_v2`. Entrega 04-12-2026. Lo pendiente está en amarillo dentro del Word.
- [ ] Área apilada de participación (Figura 4): es sobre Meta + Google + Amazon (10-K, cifras brutas). Para participación global con ByteDance y resto falta una serie oficial del mercado total por año.
- [ ] Fuente oficial y fecha de las cuotas publicitarias 2026e (Meta 26,8%, Google 26,4%, Amazon 9,0%, ByteDance 7,9%).
- [ ] Fuente de la prima de riesgo de 4,5% que usa la WACC del modelo (10,36%).
- [ ] URGENTE: el precio de USD 626,42 podría estar desactualizado (+11,7% sobre el cierre del 20-11 y coincide con el cierre del 16-11, 626,41). Captura `META US Equity HP <GO>` (16-11 a 24-11-2026) o `=BDH("META US Equity","PX_LAST","20261123","20261123")`. Si el cierre es < USD 600, la recomendación pasa a COMPRAR.
- [ ] Aplicar hallazgos del 10-Q 3T26 (en espera de aprobación): cargo legal USD 9.890 MM en G&A, contingencias USD 5.300 MM + multa NM USD 25.000 MM, porción corriente de bonos USD 2.747 MM omitida por Bloomberg, razón corriente 1,90x, vencimientos; tasa normalizada 15,3% (etapa 2).
- [ ] Regla D08: todos los precios al lunes 23-11-2026 (USD 626,42). Confirmar en la captura que es el cierre oficial del 23-11 (el libro lo extrajo a las 14:00; el cierre del 20-11 fue USD 560,84).
- [ ] Decisiones por aprobar: D01, D03, D05-D07, D10 (D02, D04 y D09 definidas por el equipo).
- [ ] Gerencia y directorio: verificar cambios posteriores al proxy del 16-04-2026.
- [ ] Negocio: DAP, impresiones y precio por anuncio (release 3T26); concentración de clientes; segmentos de Alphabet y Amazon (10-K).
- [ ] Causa del exceso de G&A del 3T26 (USD 11.253 MM) y de los impuestos atípicos.
- [ ] Liquidez: activos y pasivos corrientes y vencimientos de deuda (10-Q, DDIS).
- [ ] Litigios y procesos regulatorios (10-K Item 3); estado de TikTok en EE. UU.
- [ ] Capturas de pantalla de cada fuente; con ellas habrá que cuadrar de nuevo la extensión.
- [ ] Revisar crecimiento 2026E-2027E de Google (7,8% y 31,3%): posible error de extracción.
- [ ] ¿Se acepta el formato CFA? (la pauta pide Times 12 e interlineado 1,5). El modo pauta sigue en `armar_borrador.py` sin `--cfa`.
- [ ] Nombres de los estudiantes en la portada.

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
- [x] 17-oct-26: portada con colores de Mallplaza, márgenes casi nulos, gráficos al costado en el PDF.
- [x] 17-oct-26: TIR (firma y accionista, nominal y real) en Valuación y modelo v3.
- [x] 17-oct-26: informe final y definitivo ES/EN (A4, 20 páginas: 10 de cuerpo + 10 de anexos): modelo v4 (pipeline con fecha de 170.200 m²), GLA real de la industria (≈4,3 millones de m²), DCF y figuras dependientes regenerados, relación precio → ventas, nominal/real rotulado, Abstract sin «rinde un 5,0%», escenarios bear/base/bull con el oso y el toro (1.542 / 2.077 / 2.915), Resumen de inversión con tres figuras nuevas (R1–R3), tabla de escenarios y de sensibilidades, Figura 2 horizontal, Figuras 18 y 19 a ancho completo, Anexos 3, 7, 9–19 sincronizados y todas las figuras y anexos citados.
- [x] 17-oct-26: consenso de Bloomberg (14 fuentes, CLP 4.111) incorporado; inconsistencias 9, 12, 13, 14, 15 y 16 resueltas; textos de Industria y Riesgos con cifras vigentes (se cerró el +3,9% por impuesto, ahora +5,2%).

