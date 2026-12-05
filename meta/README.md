# Meta Platforms (META US) · informe de análisis fundamental

Ruta independiente de `secciones/` (Mallplaza): no comparte paleta ni código. Arma el informe de Meta para Análisis de
Inversiones II (UdeC, entrega 04-12-2026) en formato CFA, con figuras y valuación reproducibles desde los libros de datos.

## Carpetas (cada archivo va en su lugar; nada suelto)
```
meta/
  README.md
  insumos/                      ORIGINALES del equipo, sin editar (ver insumos/LEEME.md)
    Pauta_Trabajo_analisis_fundamental.pdf
    Instrucciones_equipo_2026-11-30_top_down.docx
    Notas_equipo_2026-12-01_tesis_bajista.docx
    Meta_Conjeturas_y_Supuestos.docx
    Meta_Datos_Graficos_original_2026-11-30.xlsx
  modelos/                      DATOS que leen los scripts
    Meta_Datos_Graficos.xlsx    modelo vigente (DCF, supuestos, hojas Fig_*/Res_*), corregido el 01-12-2026
    META_Bloomberg_RC_VF.xlsx   libro original de Bloomberg (EEFF, pares, mercado)
    datos_10k/                  cifras tomadas de los 10-K, con su fuente en cada CSV
  valuacion/
    contexto_llm.py             genera contexto_llm/cifras_clave_meta.md desde el modelo
    riesgo_capex.py             riesgo principal (valor, umbral de VENDER, liquidez 4T26-2028), tornado del precio objetivo, impactos por riesgo y creación de valor (ROIC/RONIC vs WACC)
    dcf_meta.py                 réplica en Python del Modelo_DCF (verificada contra el Excel)
    valor_meta.py               precio objetivo con las reglas del equipo (precio, comparables, ponderación)
  contexto_llm/
    cifras_clave_meta.md        cifras vigentes con fuente, para subir a un chat (se regenera; no se edita)
  graficos/
    estilo_meta.py              paleta #0082fb / #0064e0 + negro + blanco, formato de números
    plantillas.py               barras, líneas, cascada, football field, tornado, mapa de calor…
    figuras_borrador.py         figuras del informe → informe/figuras/
    figuras_extra.py            7 figuras 16:9 (cascada de margen, mapa PO, RL vs FoA, múltiplos, drivers) → informe/figuras/extra/
    generar_meta.py             generador genérico (fichas Fig_NN del libro)
  informe/
    armar_borrador.py           arma el Word (formato CFA con --cfa)
    figuras/                    PNG generados (se regeneran; no se editan a mano)
    vigente/                    versión actual del informe (.docx y .pdf)
    anterior/                   penúltima versión
```

## Cómo regenerar todo
```
cd meta/graficos && python3 figuras_borrador.py
cd ../informe   && python3 armar_borrador.py --cfa      # escribe en informe/vigente/
cd ../valuacion && python3 contexto_llm.py              # actualiza contexto_llm/ (correr tras cada cambio de cifras)
```
(`generar_todo.sh` en la raíz hace lo mismo.)

## Reglas de orden
- **Insumos nuevos del equipo** → `insumos/` con nombre descriptivo y fecha (`Tipo_tema_AAAA-MM-DD.ext`), y una línea en `insumos/LEEME.md`.
- **Datos que usa un script** → `modelos/` (libros) o `modelos/datos_10k/` (CSV con fuente).
- **Solo dos versiones del informe**: al crear una nueva, la de `vigente/` pasa a `anterior/` y la de `anterior/` se borra.
- Temporales y PDF de prueba van al scratchpad, nunca al repo.

## Convenciones del informe
- Cada sección es un solo bloque de dos columnas (texto corrido a la izquierda, figuras a la derecha, 2,78 in) para no dejar huecos entre párrafos; `figuras(..., ancho_cfa=)` permite achicar una figura.
- Las figuras X01, X02, X04, X05, X06 y X07 (`figuras_borrador.py`) son la versión de columna de las 16:9 de `figuras_extra.py` (cascada, mapa del PO, múltiplos, drivers, impacto por riesgo, usuarios); Reality Labs usa F19.
- **Presupuesto de páginas del cuerpo** (portada aparte; cada sección parte en página nueva): Resumen 1, Negocio 1, Industria 1,5, Valuación 2, Financiero 2, Riesgos 1 (orden: 1 Resumen, 2 Negocio, 3 Industria, 4 Financiero, 5 Valuación, 6 Riesgos por tipo) ≈ 8,5; el resto es margen (énfasis en Valuación y Financiero). Anexos: 5.
- **Sin capturas de pantalla** (decisión del 05-12-2026): el texto solo cita Figuras y Anexo; las fuentes primarias están en la Tabla 1 de fuentes y en el pie de cada figura y tabla.
- Paleta: AZUL identifica siempre a Meta; grises solo en ejes y grillas; series distinguidas por color, línea y marcador.
- Tablas: todas en Anexos, numeradas por orden de primera cita (`{T:clave}` y `ORDEN_TABLAS`); figuras numeradas por orden de aparición.
- Precios al cierre del lunes 23-11-2026 (USD 597,60, regla D08); lo pendiente va en amarillo entre `[[...]]`.
