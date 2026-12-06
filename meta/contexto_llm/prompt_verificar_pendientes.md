# Prompt: verificar lo que sigue sin verificar (informe de Meta, 2.ª ronda)

Pega esto en un LLM con acceso a la web y adjunta `Meta_Informe_CFA_v4.docx` y `Meta_verificacion_cifras_06-12-2026.md` (la 1.ª ronda).

---

Eres analista de renta variable. Adjunto el informe sobre Meta Platforms (META US; precio base USD 597,60 al 23-11-2026; precio objetivo USD 656; MANTENER con banda ±15%) y el resultado de una primera verificación. Quedan las cifras de abajo. Verifica SOLO esas.

**Reglas**
1. Fuentes aceptadas: SEC EDGAR (10-K, 10-Q, 8-K, 424B5, DEF 14A, Form 4, Schedule 13D/13G), documentos judiciales (CourtListener, PACER, tribunales de Nuevo México y Delaware, expediente C-4365 de la FTC), sitios oficiales de las empresas, Damodaran, BCE. Si usas prensa, dilo y busca el documento primario que cita.
2. Para cada cifra entrega: valor encontrado, documento exacto, fecha, página o número de acceso (accession number) y veredicto: **CONFIRMADA**, **CORREGIR (valor correcto)** o **NO ENCONTRADA**. Si no la encuentras, dilo; no estimes ni completes de memoria. Si dos fuentes difieren, muestra ambas.
3. Lee el documento original, no solo resúmenes. Si solo viste un tramo o un resumen, indícalo.
4. Entrega una tabla: cifra | veredicto | valor y fuente | impacto en el informe (sección o tabla).
5. Responde en español.

**Por verificar**
1. **Nuevo México, monto provisionado por Meta** (el 10-Q 3T26 dice solo «accrued an amount»). Busca el 10-K 2025, 8-K posteriores, la llamada del 3T26 o presentaciones judiciales. Confirma también: multa de USD 25.000 millones (21-10-2026), interés posterior al fallo de 15% anual, si se presentó la apelación y si se exige fianza.
2. **Acuerdo con 52 fiscales:** el 10-Q da hasta ≈USD 18.590 millones (≈12.700 fijos en cuotas anuales por 10 años y ≈5.300 contingentes no provisionados); una fuente secundaria dio 11.660 garantizados y 5.020 contingentes. Concílialas con el 10-Q, Nota 10, y el documento del acuerdo.
3. **Arrendamientos financieros de Meta al 30-09-2026** (saldo corriente y no corriente). El 10-Q condensado solo da el principal pagado en nueve meses (USD 2.769 millones). El saldo al 31-12-2025 es USD 1.184 millones (10-K 2025). Busca el desglose en el 10-Q, en la nota de arrendamientos o en el 8-K del 3T26.
4. **FTC, orden de consentimiento de 2020 (C-4365), audiencia del 12-11-2026:** tribunal, juez, qué se discutió y si hay resolución o fecha de decisión. Los fallos de 2024 (Kelly y Moss) no sirven.
5. **Zuckerberg después del 01-04-2026:** Form 4 y Schedule 13D/A sobre las acciones clase B (99,8%, 60,8% del voto, 12 millones prendadas ≈2,1% del voto). Confirma si la prenda cambió y cuántas acciones clase B había según la portada del 10-Q 3T26 (reportadas 341.768.886 al 16-10-2026).
6. **Reality Labs, pérdida de 2025:** el LTM de USD 18.797 millones depende de 19.193 millones para FY2025. Confírmalo en el 10-K 2025 (nota de segmentos) y en el release del 28-01-2026.
7. **Cuotas publicitarias 2026e de eMarketer:** confirma la cuota de Douyin (3,1%) y la de TikTok (4,8%), y que las cifras son netas; el informe completo es de pago, así que busca versiones públicas del comunicado del 13-04-2026 o de sus gráficos.
8. **Crecimiento de Google 2026:** Bloomberg da +7,8% de ventas totales y eMarketer +11,9% de publicidad neta; el 4T25 de Alphabet creció 14-15%. Busca la guía o el consenso público de ingresos 2026 de Alphabet (resultados 3T26, 28-10-2026 aprox.) y explica si +7,8% es plausible o un error de extracción (¿año fiscal, base o definición distintos?).
9. **Bonos de noviembre de 2026:** abre la tabla original del 8-K (acc. 0001193125-26-450074) y confirma las 5 series en USD (montos y cupones) y las 6 en EUR, sobre todo la serie 2031 en euros (EUR 1.750 millones al 4,300%), que salió de prensa.
10. **Damodaran:** confirma que 4,41% corresponde al 01-11-2026 (el sitio solo dice «previous month») revisando la hoja histórica `histimpl` o el archivo mensual.
11. **Trade Desk:** confirma que el 10-K 2025 es el acc. 0001671933-26-000014 y su fecha de presentación (27-02-2026), con ingresos de USD 2.896,3 millones y utilidad operativa de USD 589,3 millones.
12. **Clase C:** confirma en el expediente de Delaware (C.A. No. 2026-1413-KSJM) los demandantes (CalSTRS y PFA, hoy solo de prensa) y la fecha de juicio del 19-04-2027.
13. **TikTok EE. UU.:** cambios de propiedad, de gobierno o de estado legal entre febrero y noviembre de 2026, con el comunicado de TikTok o un documento oficial.

**Al final**
- Indica cuáles cifras cambian el precio objetivo (USD 656; con instrumentos, USD 641), la recomendación o el riesgo R1 (USD 521), y cuánto.
- Lista aparte lo que solo se puede verificar en Bloomberg: WACC total y prima de riesgo de la pantalla (`WACC <GO>`, `EQRP <GO>`), múltiplos de Trade Desk y consenso de ingresos publicitarios y de crecimiento de Google.
