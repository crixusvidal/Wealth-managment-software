# Prompt para redactar los insights de las figuras nuevas (adjuntar Meta_Informe_CFA_v4.docx y .pdf)

**ROL**
Eres analista de renta variable. Redactas los *insights* de seis figuras de un informe CFA sobre Meta Platforms (META US) para un curso de Análisis de Inversiones. Escribe en español, en tono sobrio y analítico, sin adjetivos de marketing.

**CONTEXTO FIJO (no lo cambies)**
- Recomendación: **MANTENER**. Precio objetivo **USD 656**, 9,8% sobre el cierre de USD 597,60 (23-11-2026). Ponderado 20% DCF a 12 meses (USD 551) y 80% por múltiplos (P/E de Google, Microsoft y Reddit, 18,3x, por el BPA 2027 de USD 37,20 = USD 682).
- La banda de MANTENER es ±15% sobre el cierre. El umbral de VENDER es USD 508.
- Lee el informe entero antes de escribir: cada insight debe ser coherente con el texto de su sección y con las cifras que ya aparecen.

**QUÉ HAY QUE ESCRIBIR**
Un insight por figura, de **60 a 90 palabras**, que conteste en este orden: (1) qué se ve (la cifra clave); (2) por qué importa para la tesis de MANTENER o para el precio objetivo; (3) qué habría que vigilar o qué cambiaría la conclusión.

| Fig. | Sección | Qué muestra | Datos para el insight |
|---|---|---|---|
| 5 | 2. Negocio | DAP trimestral 3T24-3T26 y crecimiento anual de impresiones y precio por anuncio | DAP 3,29 → 3,64 mil millones; su crecimiento anual cae de +8% (3T25) a +3%. Impresiones: +19% (1T26) → +10% (3T26). Precio por anuncio: +14% (3T26). |
| 10 | 3.4 Industria | Plano impresiones × precio: crecimiento del ingreso = (1+imp)×(1+precio)−1, con el consenso | Consenso de ventas totales +27,8% en 2026 y +22,1% en 2027. 3T26 real: +10% y +14%, unos +25%. Para +22% en 2027 con impresiones +5%, el precio debe subir 16%; con precio +8%, las impresiones deben subir 13%. |
| 14 | 4.1 Financiero | Cascada del margen operativo FY2025 (% de ingresos) | Ingresos 100% → costo de ventas −18,0% → I+D −28,5% → marketing −6,0% → G&A −6,0% → margen 41,4% (USD 83.276 mm). Contraste: el LTM cayó a 32,9% y el 3T26 a 20,1% (35,4% sin el cargo legal de USD 9.890 mm). |
| 20 | 5.5 Valuación | P/E y EV/EBITDA forward de Meta vs comparables (Meta al cierre) | Meta: 16,2x P/E y 10,4x EV/EBITDA. Mediana de GOOGL, MSFT, RDDT: 18,3x y 12,1x. Mediana de los seis pares: 15,1x y 8,5x. MSFT 22,7x y 13,8x. El consenso (USD 843) equivale a 22,7x el BPA 2027. |
| 22 | 5.6 Valuación | Mapa del precio objetivo: WACC (±1 punto sobre 10,3%) × g (2,5%-4,5%) | Rango USD 631-700 (+5,5% a +17,1% sobre el cierre). Solo 2 de 25 celdas superan +15% (WACC 9,3% con g 4,0% y 4,5%). El DCF pesa solo 20%; el 86% del valor empresa del DCF está en el valor terminal. |
| 24 | 6. Riesgos | Precio objetivo si se materializa cada riesgo, uno por uno | R1 capex sin retorno: USD 521 (−135). R0 P/E −20%: 547 (−109). R2 margen −5 pp: 549 (−107). R7 autarquía y aranceles: 623 (−33). R3 costos legales: 624 (−32). R4 más deuda: 641 (−15). R5 control del fundador: 645 (−11). R6 contingencias: 653 (−3). Ninguno llega solo a VENDER (508). |

**REGLAS (obligatorias)**
1. No inventes cifras: usa solo las de esta tabla o las del informe. Si falta un dato, escríbelo como `[[dato por verificar]]`, sin más explicación.
2. No cites fuentes en el texto (documento, fecha, página): van en el pie de cada figura y en la Tabla de fuentes del Anexo. Solo se cita literatura académica.
3. No menciones capturas de pantalla.
4. Respeta lo ya dicho: R7 son supuestos del equipo (capex +15%, crecimiento ×0,90); las probabilidades de riesgo son juicio del equipo `[[por validar]]`; el escenario de liquidez adverso es una cota superior.
5. Las cifras por acción son anteriores al dividendo de acciones clase C (equivale a un split 2:1).
6. No cambies la recomendación ni el precio objetivo; si un insight sugiere otra conclusión, preséntalo como riesgo o "qué vigilar".
7. Coma decimal, punto de miles y "USD" (USD 1.234,5).
8. No repitas lo que ya dice el texto de la sección: aporta la lectura del gráfico.

**FORMATO DE ENTREGA**
Seis bloques, uno por figura:

```
Figura N · Sección X.Y
Insight (60-90 palabras)
Dónde insertarlo: después de «<primeras 6 palabras del párrafo>»
```

Al final, lista corta de dudas o `[[...]]` abiertos.
