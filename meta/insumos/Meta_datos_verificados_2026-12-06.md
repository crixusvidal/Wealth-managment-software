# META: datos verificados 06-12-2026

Meta Platforms, Inc. (META US, CIK 0001326801). Lectura hecha el 05-12-2026 en fuentes primarias (SEC EDGAR, investor.atmeta.com, Nasdaq y Damodaran), solo en modo lectura: sin iniciar sesión, sin descargas y sin capturas de pantalla.

**Cómo se obtuvieron las páginas.** Las páginas son las que vienen impresas al pie de cada documento en EDGAR (por ejemplo «20 / Table of Contents» o «S-31»). Cuando la portada no tiene número, se indica «portada». Las citas se dejan en el idioma original y tienen menos de 20 palabras.

**Siglas.** Acc. = número de accesión de EDGAR. Base = `https://www.sec.gov/Archives/edgar/data/1326801/`

---

## Resumen de diferencias con el borrador v4 (lo más importante)

1. **Venta a plazo (forward):** los bancos ejercieron la opción adicional, así que son **46 millones de acciones** y no 40 millones. Al precio forward inicial dan unos USD 28.654 millones, no 24.917 (8-K del 05-11-2026).
2. **Preferentes:** el tamaño base es **USD 12.500 millones** (250 millones de acciones depositarias). La cifra de USD 14.375 millones del borrador supone que se ejerció la opción de sobreasignación, y **no se encontró ningún documento que confirme ese ejercicio**.
3. **«Pre-financió el ciclo sin deuda»:** en noviembre Meta emitió **USD 15.000 millones** en bonos (05-11) y **EUR 9.000 millones** (12-11). Por eso la §4.3 y las Tablas 12, 13 y 22 están desactualizadas.
4. **ATM de clase C:** está planificado en **unos USD 60.000 millones**, pero no se ha lanzado. El dividendo de acciones clase C quedó suspendido por un litigio en Delaware (juicio desde el 19-04-2027), y el ATM no parte hasta que se pague ese dividendo (8-K del 23-11-2026).
5. **Nuevo México:** el 10-Q dice que Meta *sí* provisionó un monto (sin revelar cuánto). Parte de la multa podría estar ya dentro de los USD 19.881 millones de provisiones legales, lo que daría un posible doble conteo en R6/C10.
6. **Prima de riesgo:** Damodaran publica una ERP implícita de **4,62% al 01-12-2026** y de 4,41% el mes anterior. El modelo usa 4,50%.
7. **Cargo legal:** los cargos por el acuerdo con los fiscales suman USD 11.890 millones en 9M26. De esos, USD 9.890 millones caen en el 3T26 y unos USD 2.000 millones en trimestres anteriores.
8. **Trade Desk:** ahora sí hay datos: ingresos 2025 de USD 2.896 millones y margen operacional de 20,3%.
9. **S&P:** la calificación es AA- con **perspectiva negativa**, según el FWP del 03-11-2026.

---

## A. Precio de cierre

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Cierre de META, lun 23-11-2026 | **USD 597,60**; volumen 19.106.850. Apertura 591,715, máximo 602,46, mínimo 579,78 | Nasdaq, Historical Data (datos del servicio que alimenta la página). Sin accesión | Tabla «Close/Last» | https://www.nasdaq.com/market-activity/stocks/meta/historical | "11/23/2026" … "close":"$597.60","volume":"19,106,850" |
| Cierre de META, vie 20-11-2026 | **USD 560,84**; volumen 25.687.220 | Ídem | Ídem | Ídem | "11/20/2026" … "close":"$560.84","volume":"25,687,220" |
| ¿Precio ajustado? | La página no dice si está ajustado (no aparece la palabra «adjusted»). Es la serie de cierre que publica Nasdaq. Entre el 20-11 y el 23-11 no hay splits ni dividendos que lo afecten | Ídem | — | Ídem | — |

Estado: **VERIFICADO**. El cierre de USD 597,60 que usa el informe es correcto.

---

## B. Financiamiento de octubre de 2026 y posterior

### B1. Preferentes convertibles obligatorias Serie A al 6,50%

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Monto total (base) | 250.000.000 acciones depositarias × USD 50 = **USD 12.500.000.000** | 424B5 definitivo, presentado el 28-10-2026, acc. 0001193125-26-436405 | Portada (sin número) | Base + `000119312526436405/d133631d424b5.htm` | "Price to public(1) $ 50.00 $ 12,500,000,000" |
| Monto neto de comisiones | **USD 12.458.375.000** antes de gastos. Neto estimado ≈ USD 12.500 millones (≈ USD 14.300 millones si se ejerce la opción) | Ídem | Portada; «Use of Proceeds», S-31 | Ídem | "Proceeds, before expenses, to Meta Platforms, Inc. $ 49.8335 $ 12,458,375,000" |
| Opción de sobreasignación | Hasta 37.500.000 acciones depositarias adicionales, por 30 días. **No se encontró confirmación de que se haya ejercido** | Ídem; 8-K del 29-10-2026, acc. 0001193125-26-438017 | Portada | Ídem | "30-day option to purchase up to 37,500,000 additional Series A Depositary Shares" |
| Tasa de dividendo | 6,50% anual sobre la preferencia de liquidación de USD 1.000 (USD 65 por acción al año) | 8-K del 29-10-2026, acc. 0001193125-26-438017 | Item 3.03 | Base + `000119312526438017/d183592d8k.htm` | "at a rate per annum equal to 6.50% on the liquidation preference thereof" |
| Fechas de pago de dividendos | 15-feb, 15-may, 15-ago y 15-nov, desde el 15-02-2027 hasta el 15-08-2029 | 424B5, acc. 0001193125-26-436405 | «Description of … Preferred Stock», S-35 | Base + `000119312526436405/d133631d424b5.htm` | "payable quarterly on February 15, May 15, August 15 and November 15 of each year" |
| ¿Efectivo o acciones? | Efectivo, acciones clase A o una combinación, a elección del directorio. Las acciones se valoran al 97% del precio promedio de 5 días, con un piso de USD 218,75 | 8-K del 29-10-2026; 424B5 S-5 | Item 3.03; resumen S-5 | Ídem | "may be paid in cash or, subject to certain limitations, in shares of the Class A Common Stock" |
| Fecha de conversión obligatoria | Se espera el **15-08-2029** | 424B5 | Resumen «The Offering», S-6 | Ídem | "The mandatory conversion date is expected to be August 15, 2029." |
| Rango de la razón de conversión | Entre 1,3620 y 1,6000 acciones clase A por preferente (entre 0,0681 y 0,0800 por acción depositaria) | 8-K del 29-10-2026 | Item 3.03 | Base + `000119312526438017/d183592d8k.htm` | "into between 1.3620 and 1.6000 shares of Class A Common Stock" |
| Precios de referencia | Precio inicial **USD 625,0000**; precio umbral de apreciación **USD 734,2144** (+17,5%) | 424B5 | Factores de riesgo, S-19; descripción, S-43 | Base + `000119312526436405/d133631d424b5.htm` | "Given an initial price of $625.0000 and a threshold appreciation price of $734.2144" |
| Ticker y cierre de la emisión | METAM (Nasdaq). La emisión cerró el 29-10-2026 | 8-K del 29-10-2026 | Item 1.01 | Base + `000119312526438017/d183592d8k.htm` | "The Depositary Shares Offering closed on October 29, 2026." |

### B2. Venta a plazo (forward) de acciones clase A

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Número de acciones (inicial) | 40.000.000 acciones clase A, con precio al público de USD 625,00 | 424B5 definitivo, 28-10-2026, acc. 0001193125-26-436410 | Portada | Base + `000119312526436410/d94886d424b5.htm` | "The forward sellers referred to below are offering 40,000,000 shares of our Class A Common Stock" |
| Precio forward inicial | **USD 622,91875** por acción. Se ajusta a diario según la tasa OBFR menos un spread | 8-K del 29-10-2026, acc. 0001193125-26-438017 | Item 1.01 | Base + `000119312526438017/d183592d8k.htm` | "The forward sale price is initially $622.91875 per share." |
| Fecha máxima de liquidación | **19-11-2027** | Ídem | Item 1.01 | Ídem | "on a settlement date or dates to be specified at the Company's discretion … on or prior to November 19, 2027" |
| ¿Acciones o efectivo? | Se espera liquidación física (en acciones). Tras el evento clase C, Meta podría liquidar entregando solo acciones clase C | 424B5, acc. 0001193125-26-436410 | Portada | Base + `000119312526436410/d94886d424b5.htm` | "We expect that the forward sale agreements will be physically settled" |
| Opción adicional | **Se ejerció completa el 04-11-2026: 6.000.000 de acciones más.** Total de 46.000.000 acciones | 8-K del 05-11-2026, acc. 0001193125-26-450074 | Item 8.01 | Base + `000119312526450074/d166273d8k.htm` | "the Underwriters exercised in full their option to purchase the additional 6,000,000 shares" |
| Ingreso neto esperado | ≈ USD 24.900 millones con 40 millones de acciones; ≈ USD 28.700 millones con la opción completa (cálculo propio: 46 MM × 622,91875 = USD 28.654 MM) | 424B5, acc. 0001193125-26-436410 | Portada, nota (1) | Base + `000119312526436410/d94886d424b5.htm` | "approximately $24.9 billion (or approximately $28.7 billion if the underwriters' option … is exercised in full" |

### B3. Programa ATM y acciones clase C

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Monto del ATM | **≈ USD 60.000.000.000 (USD 60 mil millones).** Es un plan anunciado: no hay contrato firmado y el tamaño y los términos no están definidos | Comunicado de Meta del 26-10-2026 (investor.atmeta.com). Sin accesión | «Financing Plan» | https://investor.atmeta.com/investor-news/press-release-details/2026/Meta-Announces-Launch-of-Offering-of-Depositary-Shares-Representing-Series-A-Mandatory-Convertible-Preferred-Stock-and-Offering-of-Class-A-Common-Stock-in-Connection-with-Forward-Sale-Agreements/default.aspx | "The Company plans to launch an approximately $60 billion at-the-market ("ATM") program" |
| Plazo y condiciones del ATM | Se lanzaría al empezar a transar las acciones clase C. Desde el 23-11-2026 queda **postergado hasta después de pagar el dividendo clase C** | 8-K del 23-11-2026, acc. 0001628280-26-075541 | Item 8.01 | Base + `000162828026075541/meta-20261118.htm` | "it does not expect to launch the at-the-market program until after the Stock Dividend is paid" |
| Fecha efectiva de la clase C | Estatutos con fecha efectiva **19-01-2027**. Dividendo de 1 acción clase C por cada acción A y B | 8-K del 21-10-2026, acc. 0001628280-26-066700 | Item 1.01 | Base + `000162828026066700/meta-20261019.htm` | "with an effective date of January 19, 2027" |
| Características de la clase C | Sin voto (A = 1 voto, B = 10 votos). Listado previsto en Nasdaq. Tras el dividendo, el precio de la clase A debería reflejar un efecto equivalente a un split 2 por 1 | 424B5 forward, acc. 0001193125-26-436410; PRE 14C del 21-10-2026, acc. 0001628280-26-066710 | Portada; PRE 14C «Effect on Market Price» | Base + `000162828026066710/meta-20261021.htm` | "each share of Class C Common Stock will have no voting rights" |
| Hecho posterior: litigio clase C | Meta no emitirá acciones clase C mientras dure el litigio *In re Meta Platforms, Inc. Class C Reclassification Litigation* (juicio desde el 19-04-2027). Zuckerberg renunció al plazo de pago, con vencimiento máximo el 30-06-2027 | 8-K del 23-11-2026, acc. 0001628280-26-075541 | Item 8.01 | Base + `000162828026075541/meta-20261118.htm` | "the Company has agreed that it will not issue any shares of Class C common stock" |

### B4. Otros financiamientos posteriores a septiembre de 2026

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Bonos en USD (05-11-2026) | **USD 15.000 millones**: 3.250 al 5,850% (2031), 3.250 al 6,250% (2033), 4.000 al 6,550% (2036), 1.750 al 7,350% (2046) y 2.750 al 7,500% (2056) | 8-K del 05-11-2026, acc. 0001193125-26-450074; 424B5 del 05-11-2026, acc. 0001193125-26-448015 | Item 8.01 | Base + `000119312526450074/d166273d8k.htm` | "completed an offering of $3,250,000,000 aggregate principal amount of its 5.850% Senior Notes due 2031" |
| Bonos en EUR (12-11-2026) | **EUR 9.000 millones**: 1.750 al 4,300% (2031), 1.250 al 4,650% (2033), 1.000 al 4,900% (2035), 1.750 al 5,400% (2038), 1.750 al 6,050% (2044) y 1.500 al 6,400% (2065) | 8-K del 12-11-2026, acc. 0001193125-26-458525; 424B5 del 06-11-2026, acc. 0001193125-26-450754 | Item 8.01 | Base + `000119312526458525/d177728d8k.htm` | "completed an offering of €1,750,000,000 aggregate principal amount of its 4.300% Senior Notes due 2031" |
| Calificación al 03-11-2026 | Moody's Aa3 (estable); S&P AA- (**negativa**) | FWP del 03-11-2026, acc. 0001193125-26-445646 | Términos | Base + `000119312526445646/d186765dfwp.htm` | "Aa3/Stable (Moody's Investors Service, Inc.) AA-/Negative (Standard & Poor's" |
| Líneas de crédito nuevas | No se encontró ningún 8-K (Item 1.01 o 2.03) por líneas de crédito entre el 01-10-2026 y el 05-12-2026 | Listado de 8-K de EDGAR | — | https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001326801&type=8-K | — |

Estado B: **VERIFICADO**, salvo el ejercicio de la opción de las preferentes (NO VERIFICADO).

---

## C. 10-Q del 3T26 (acc. 0001628280-26-066773, presentado el 22-10-2026)

URL: Base + `000162828026066773/meta-20260930.htm`

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Pasivos por arrendamiento financiero al 30-09-2026 | **No se revelan por separado** en el 10-Q (tampoco hay un dato XBRL para esa fecha). El balance solo muestra arrendamientos operativos: 2.522 corrientes y 28.651 no corrientes | 10-Q 3T26 | Balance, p. 6 | 10-Q | "Operating lease liabilities, current2,522" |
| Línea del balance donde van | Según el 10-K 2025, van dentro de «Accrued expenses and other current liabilities» (corriente) y de «Other liabilities» (no corriente) | 10-K 2025, acc. 0001628280-26-003942 | Nota de arrendamientos, p. 99 | Base + `000162828026003942/meta-20251231.htm` | "Finance leases are included in property and equipment, net, accrued expenses and other current liabilities, and other liabilities" |
| Último saldo revelado (31-12-2025) | Corriente USD 308 MM; no corriente USD 876 MM; total USD 1.184 MM | 10-K 2025 | Tabla de vencimientos, p. 108 | Ídem | "Lease liabilities, current$2,213 $308 Lease liabilities, non-current22,940 876" |
| MD&A: G&A | +USD 11.350 MM (+323%) en el 3T y +USD 14.620 MM (+173%) en 9M, sobre todo por costos legales. Cargo por el acuerdo con fiscales: 9.890 (3T) y 11.890 (9M) | 10-Q 3T26 | MD&A, «General and administrative», p. 47 | 10-Q | "The increases were mostly due to higher legal-related costs, including charges related to the August 2026 multistate attorneys general agreement" |
| MD&A: Provision for income taxes | Tasa efectiva de 24% en el 3T26 (87% en el 3T25) y de 2% en 9M26 (38% en 9M25). La baja se debe a la OBBBA (3T25) y al Notice 2026-7 (alivio del CAMT), compensada por la parte no deducible del acuerdo con fiscales | 10-Q 3T26 | MD&A, «Provision for income taxes», p. 48 | 10-Q | "mostly due to the effects of the enactment of the One Big Beautiful Bill Act (OBBBA) in the third quarter of 2025" |
| Página de la Nota 8 (Liabilities) | **p. 20.** Provisiones legales: 11.577 corrientes + 8.304 no corrientes = 19.881 | 10-Q 3T26 | Nota 8, p. 20 | 10-Q | "Legal-related accruals, current (1)$11,577" |
| Página de la Nota 10 (Commitments and Contingencies) | **pp. 21–28.** Nuevo México (multa de USD 25.000 MM): p. 22. Acuerdo con 52 fiscales: p. 26 | 10-Q 3T26 | Nota 10 | 10-Q | "Note 10. Commitments and Contingencies" |
| Página de la Nota 11 (Stockholders' Equity) | **pp. 29–30.** Sin recompras en 9M26 (quedan USD 25.030 MM autorizados). RSU sin reconocer: USD 75.590 MM (p. 30) | 10-Q 3T26 | Nota 11, p. 29 | 10-Q | "We did not repurchase any shares of Class A common stock during the nine months ended September 30, 2026." |

Estado C: **VERIFICADO**, salvo los saldos de arrendamiento financiero al 30-09-2026, que el 10-Q no revela (NO VERIFICADO).

---

## D. Litigios y hechos posteriores

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Audiencia FTC del 12-11-2026 (orden de 2020) | El 10-Q solo dice que estaba programada. **No hay 8-K ni 10-Q posterior que informe el resultado** (los 8-K posteriores al 12-11 son el de bonos en EUR y el del litigio clase C) | 10-Q 3T26 | Nota 10, p. 23 | 10-Q | "The district court scheduled a hearing on the motion for November 12, 2026." |
| Nuevo México: multa | USD 25.000 MM, con 15% de interés posterior al fallo (orden del 21-10-2026). **Meta sí provisionó un monto, sin revelar cuánto**, y apelará | 10-Q 3T26 | Nota 10, p. 22 | 10-Q | "We have accrued an amount for loss contingencies related to this matter and intend to appeal." |
| Nuevo México: estado posterior | No hay documentos de Meta posteriores al 22-10-2026 que lo actualicen | Listado de EDGAR al 05-12-2026 | — | https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001326801 | — |
| Acuerdo con 52 fiscales | Hasta ≈ USD 18.590 MM: ≈ 12.700 en 10 cuotas anuales, 75 para costos y ≈ 5.300 contingentes. No incluye Florida, Nuevo México ni las Islas Vírgenes | 10-Q 3T26 | Nota 10, p. 26 | 10-Q | "The agreement provides for payments of up to approximately $18.59 billion" |
| Acuerdo: condición | Una parte depende de que pares como YouTube y TikTok acepten términos similares | 10-Q 3T26 | Factores de riesgo, p. 82 | 10-Q | "a portion of which is contingent on industry peers such as YouTube and TikTok agreeing to similar terms" |
| 10-K 2025, Item 3 (Legal Proceedings) | Item 3 ocupa las **pp. 51–57** | 10-K 2025, acc. 0001628280-26-003942, presentado el 29-01-2026 | Item 3, pp. 51–57 | Base + `000162828026003942/meta-20251231.htm` | "we are, and expect to continue to be, subject to numerous claims, litigation, regulatory, tax, and government inquiries" |

Estado D: Nuevo México, el acuerdo con fiscales e Item 3 están **VERIFICADOS**. El resultado de la audiencia FTC está **NO VERIFICADO**.

---

## E. 10-K 2025, Items 1 y 1A (acc. 0001628280-26-003942)

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| ¿Hay subasta? | **El 10-K no usa la palabra «auction» en ninguna parte.** Describe una plataforma de autoservicio y un cobro según impresiones o acciones | 10-K 2025 | Item 1, «Sales and Operations», p. 8 | Base + `000162828026003942/meta-20251231.htm` | "The majority of our marketers use our self-service ad platform to launch and manage their advertising campaigns." |
| Cómo se cobra | Según el número de impresiones entregadas o de acciones (por ejemplo, clics) | 10-K 2025 | MD&A p. 71; Nota 2 p. 94 | Ídem | "based on the number of impressions delivered or the number of actions, such as clicks, taken by users" |
| Riesgo: regulación y DMA | Mitigación declarada: diálogo con reguladores sobre el modelo de consentimiento y apelación ante la Comisión Europea | 10-K 2025 | Item 1A, p. 17 (señales de datos) y p. 40 (cumplimiento FTC/GDPR/DMA) | Ídem | "We are engaging with regulators on our consent model, including regarding compliance with requirements under the GDPR, DMA" |
| Riesgo: menores | No hay una mitigación propia. Se trata dentro del riesgo regulatorio (privacidad, IA, competencia, *youth*) | 10-K 2025 | Item 1A, p. 37 | Ídem | "laws and regulations regarding privacy, data use, data combination, data protection, content, AI, competition, youth, safety" |
| Riesgo: competencia | No se declara mitigación | 10-K 2025 | Item 1A, p. 22 | Ídem | "Our business is highly competitive. Competition presents an ongoing threat to the success of our business." |
| Riesgo: dependencia de Apple/Google | No se declara mitigación; solo se describe la exposición | 10-K 2025 | Item 1A, p. 17 | Ídem | "depend upon effective operation with mobile operating systems, networks, technologies, products, and standards that we do not control" |
| Riesgo: inversión en IA | No se declara mitigación: el texto describe la inversión creciente | 10-K 2025 | Item 1A, p. 19 y p. 26 | Ídem | "We may not be successful in our artificial intelligence initiatives" |
| Riesgo: control del fundador | No se declara mitigación | 10-K 2025 | Item 1A, p. 35 y p. 47 | Ídem | "Our CEO has control over key decision making as a result of his control of a majority of the voting power" |

Estado E: **VERIFICADO**. El 10-K no menciona una subasta, y para la mayoría de los riesgos no declara mitigaciones. Si el informe atribuye mitigaciones a la empresa, deben reformularse como juicio propio.

---

## F. Gerencia y directorio (8-K Item 5.02)

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| 8-K con Item 5.02 entre el 16-04-2026 y el 05-12-2026 | **Ninguno encontrado.** Los 8-K del periodo son: 29-04 (2.02), 04-05 (8.01), 29-05 (5.07, junta del 27-05), 29-07 (2.02), 21-10 (1.01/2.02/8.01), 29-10 (1.01/3.03/5.03), 05-11 (8.01), 12-11 (8.01) y 23-11 (8.01) | Índice de presentaciones de EDGAR (data.sec.gov/submissions) | — | https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001326801&type=8-K | — |
| Nota | El 8-K de la junta (acc. 0001628280-26-039193) se presentó el **29-05-2026**; la junta fue el 27-05 | Ídem | — | Ídem | — |

Estado F: **VERIFICADO** (ninguno encontrado).

---

## G. Guía 2027 (release 3T26, Anexo 99.1, acc. 0001628280-26-066700, 21-10-2026)

URL: Base + `000162828026066700/meta-09302026xexhibit991.htm`

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Guía de capex 2027 | **No existe.** Solo hay guía para 2026: USD 135.000–145.000 MM | Release 3T26 | «CFO Outlook Commentary», p. 2 | Release | "we are still developing our budget and capacity plans for next year" |
| Guía de gastos totales 2027 | **No existe.** Para 2026: USD 175.000–179.000 MM (incluye el cargo de 9.900) | Release 3T26 | Ídem, p. 2 | Release | "We now expect full year 2026 total expenses to be in the range of $175-179 billion." |
| Ingresos 2027 | No hay guía; se espera un crecimiento «fuerte» | Release 3T26 | Ídem, p. 2 | Release | "although we are not providing a full-year 2027 revenue outlook" |
| Pérdida de Reality Labs 2027 | ≈ USD 15.000 MM (para 2026: 18.000–19.000) | Release 3T26 | Ídem, p. 2 | Release | "expect losses to narrow next year to around $15 billion" |
| Presentación del CFO | **NO VERIFICADO**: no está en EDGAR y no se abrió en el sitio de inversionistas | — | — | — | — |

---

## H. Competidores (10-K 2025)

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Pinterest: ingresos publicitarios | **No se publica un monto separado.** Los ingresos totales 2025 fueron **USD 4.221.767 miles**, y casi todos vienen de publicidad. Resultado operacional: USD 319.883 miles (margen de 7,6%) | 10-K 2025, acc. 0001506293-26-000021, presentado el 12-02-2026 | Resultados p. 56; riesgos p. 14 | https://www.sec.gov/Archives/edgar/data/1506293/000150629326000021/pins-20251231.htm | "Substantially all of our revenue is generated from third-party advertising." |
| Snap: ingresos publicitarios 2025 | **USD 5.186.077 miles** (87% de los ingresos totales de 5.931.447) | 10-K 2025, acc. 0001564408-26-000013, presentado el 05-02-2026 | Nota de ingresos p. 96; riesgos p. 14 | https://www.sec.gov/Archives/edgar/data/1564408/000156440826000013/snap-20251231.htm | "Advertising revenue$5,186,077 $4,903,703 $4,408,306" |
| Trade Desk: ingresos 2025 | **USD 2.896.284 miles** (+18%) | 10-K 2025, acc. 0001671933-26-000014, presentado el 27-02-2026 | MD&A p. 45 y p. 50 | https://www.sec.gov/Archives/edgar/data/1671933/000167193326000014/ttd-20251231.htm | "Revenue$2,896,284 $2,444,831 $451,453 18 %" |
| Trade Desk: margen operacional 2025 | Resultado operacional de USD 589.321 miles → **20,3%** (el documento lo redondea a 20%) | Ídem | MD&A, resultados, p. 50 | Ídem | "Income from operations589,321 20 %427,167 17 %" |

Estado H: Snap y Trade Desk **VERIFICADOS**. Pinterest queda **VERIFICADO**, con la salvedad de que la empresa no separa el ingreso publicitario.

---

## I. Mercado publicitario

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| Tamaño del mercado digital global 2025 y cuotas de Meta, Google, Amazon y ByteDance | **NO VERIFICADO.** Ninguno de los documentos oficiales revisados (10-K de Meta, Pinterest, Snap y Trade Desk) publica el tamaño del mercado ni las cuotas | — | — | — | — |

Las cifras de cuotas suelen venir de fuentes privadas de pago: eMarketer/Insider Intelligence, WARC, Magna (IPG Mediabrands) y WPP Media (ex GroupM). No se consultaron porque no son fuentes primarias autorizadas.

---

## J. Prima de riesgo (Damodaran)

| dato | valor | documento, fecha y accesión | sección y página | URL | cita textual |
|---|---|---|---|---|---|
| ERP implícita de EE. UU., más reciente | **4,62%** al 01-12-2026 (últimos 12 meses, con payout ajustado). Tesoro de 4,96% | Damodaran Online, página de inicio | «Equity Risk Premiums» | https://pages.stern.nyu.edu/~adamodar/New_Home_Page/home.htm | "Implied ERP on December 1, 2026 = 4.62% (Trailing 12 month, with adjusted payout)" |
| ERP del mes anterior | **4,41%**, con Tesoro de 4,94%. La página no indica la fecha exacta; debería ser el 01-11-2026 | Ídem | Ídem | Ídem | "Implied ERP in previous month = 4.41% (Trailing 12 month, with adjusted payout)" |
| Variantes al 01-12-2026 | 3,97% (rendimiento de caja 12M); 6,08% (promedio de flujos de 10 años); 3,58% (caja neta); 3,55% (utilidades normalizadas) | Ídem | Ídem | Ídem | — |

Estado J: **VERIFICADO**. El 4,50% del modelo queda entre ambos valores. Para la fecha del 23-11-2026, el dato coherente es el del mes anterior (4,41%).

---

## NO VERIFICADO (qué falta y por qué)

1. **Ejercicio de la opción de sobreasignación de las preferentes** (37,5 MM de acciones depositarias, USD 1.875 MM). Ningún 8-K, 424B5 ni comunicado posterior lo confirma. La tabla de comisiones registra el máximo de USD 14.375 MM, pero eso no prueba que la opción se haya ejercido.
2. **Pasivos por arrendamiento financiero al 30-09-2026.** El 10-Q no los revela y no hay dato XBRL para esa fecha. Solo está el saldo al 31-12-2025 (308 + 876).
3. **Resultado de la audiencia FTC del 12-11-2026.** Ningún documento posterior de Meta en EDGAR lo informa.
4. **Estado posterior al 22-10-2026 del caso de Nuevo México y del acuerdo con 52 fiscales.** No hay documentos nuevos de Meta. El 10-Q tampoco revela el monto provisionado para Nuevo México.
5. **Presentación del CFO del 3T26.** No está en EDGAR y no se abrió en investor.atmeta.com.
6. **Cuotas del mercado publicitario global 2025.** No hay una fuente oficial; solo existen en fuentes privadas de pago (eMarketer, WARC, Magna, WPP Media).
7. **Ingreso publicitario exacto de Pinterest.** La empresa no lo separa de sus ingresos totales.
8. **Mecanismo de subasta en el 10-K.** El documento no lo menciona.
9. **Mitigaciones del Item 1A para competencia, Apple/Google, IA y control del fundador.** El 10-K no las declara. La búsqueda de frases de mitigación fue por texto dentro de cada riesgo, así que conviene una relectura manual de las pp. 17–47 si el informe las cita.
