# Prompt: verificar las cifras que aún no están verificadas (informe de Meta)

Pega esto en un LLM con acceso a la web y adjunta `Meta_Informe_CFA_v4.docx` (o el PDF) y, si puedes, `META_datos_verificados_06-12-2026.md`.

---

Eres analista de renta variable. Adjunto el informe sobre Meta Platforms (META US), con precio al cierre del 23-11-2026 (USD 597,60). Te pido que verifiques SOLO las cifras que siguen sin verificar, usando fuentes primarias, y que no cambies nada más.

**Reglas**
1. Fuentes aceptadas: SEC EDGAR (10-K, 10-Q, 8-K, 424B5, DEF 14A, Form 4), sitios oficiales de las empresas, FTC, CourtListener o PACER, Damodaran, Nasdaq. Si usas otra, dilo. No uses blogs ni resúmenes sin fuente.
2. Para cada cifra entrega: valor encontrado, documento exacto, fecha y página o número de acceso (accession number), y un veredicto: **CONFIRMADA**, **CORREGIR (valor correcto)** o **NO ENCONTRADA**.
3. Si no la encuentras, di «no encontrada». No estimes ni completes con memoria. Si dos fuentes difieren, muestra ambas.
4. Dame los resultados en una tabla: cifra del informe | veredicto | valor y fuente | impacto en el informe (en qué sección o tabla cambia).
5. Escribe en español.

**Cifras por verificar**
1. **Cuotas del mercado publicitario digital 2026e:** Google 26,4%, Meta 26,8%, Amazon 9,0%, ByteDance 7,9% (TikTok 4,8%, Douyin 3,1%); las cuatro suman 70,1% de un mercado de unos USD 910 mil millones. Busca la fuente oficial (eMarketer, Magna, GroupM u otra) y confirma si son cifras netas o brutas.
2. **Ingresos publicitarios 2026e (USD mil MM):** Google 243,5, Meta 239,5, Amazon 82,1. Compáralos con el consenso y con los 10-K.
3. **Google, crecimiento 2026E:** el salto de 7,8% a 31,3% puede ser un error de extracción. Recalcúlalo con los estados financieros y el consenso.
4. **Sobreasignación de las preferentes convertibles de Meta (octubre de 2026):** opción de USD 1.875 millones; ¿se ejerció? Busca 8-K, 424B5 o comunicados posteriores al 29-10-2026. Confirma también el monto final (USD 12.500 millones al 6,50%).
5. **Venta a plazo (forward) de 46 millones de acciones clase A a USD 622,92 (USD 28.654 millones, liquidación a más tardar el 19-11-2027)** y **bonos de USD 15.000 millones y EUR 9.000 millones:** confirma montos, series y tasas en los 424B5 y 8-K.
6. **Programa de venta continua de acciones clase C por unos USD 60.000 millones, «postergado por un litigio»:** verifica el monto, el litigio y su estado.
7. **Audiencia del 12-11-2026 sobre la orden de consentimiento de privacidad de la FTC de 2020 (expediente C-4365):** busca la resolución o el estado actual.
8. **Nuevo México:** monto provisionado por Meta (el 10-Q solo dice «accrued an amount») y estado de la multa de USD 25.000 millones y de la apelación; acuerdo de USD 5.300 millones con 52 fiscales generales.
9. **Saldo de arrendamientos financieros de Meta:** el 10-Q 3T26 solo informa el principal pagado en nueve meses (USD 2.769 millones). Busca el saldo en el 10-K 2025 y compáralo con la deuda del informe.
10. **Gobierno corporativo:** Zuckerberg con 99,8% de la clase B, 60,8% del voto, y 12 millones de acciones clase B prendadas (≈2,1% del voto). Verifica en el DEF 14A de 2026 y en Form 4 o 13D posteriores a abril de 2026.
11. **Prima de riesgo de mercado:** Damodaran implícita de 4,41% (01-11-2026) y 4,62% (01-12-2026) frente al 4,5% del equipo. Confirma las dos cifras en su sitio.
12. **Trade Desk:** margen operacional 20,3% e ingresos de USD 2.896 millones (10-K, acc. 0001671933-26-000014), y sus múltiplos (P/E, EV/EBITDA) si existen en una fuente verificable.
13. **TikTok en EE. UU.:** estado legal y de propiedad a noviembre de 2026.
14. **Reality Labs:** pérdida de USD 18.797 millones en el LTM y guía de unos USD 15.000 millones de pérdida para 2027; verifica la guía en el comunicado o la llamada del 3T26.
15. **EUR/USD de los bonos:** el informe usa 1,1081 (BCE, 12-11-2026) y un supuesto de 1,15 en otro lugar; indica cuál corresponde y confirma el tipo del día de la emisión.

**Al final**
- Lista las cifras que cambiarían el precio objetivo (USD 656), la recomendación (MANTENER, banda ±15%) o el riesgo R1 (USD 521).
- Marca separado lo que solo se puede verificar en Bloomberg: WACC total y prima de riesgo de la pantalla (`WACC <GO>`, `EQRP <GO>`), múltiplos de Trade Desk.
