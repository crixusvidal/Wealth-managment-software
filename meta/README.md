# Meta Platforms · gráficos (ruta independiente)

Ruta de Python aparte de `secciones/` (que es el informe de Mallplaza): no comparte paleta ni código con él. Genera los gráficos del informe sobre Meta Platforms (META US Equity) desde un libro de datos.

## Paleta (estilo_meta.py)
`#0082fb` (AZUL, identifica siempre a Meta) · `#0064e0` (AZUL_OSCURO) · negro · blanco. Grises solo para ejes, grillas y texto secundario. Las tintas (mezcla con blanco) se usan solo para rellenos y series secundarias. Con solo dos azules, las series se distinguen por color + estilo de línea + marcador; si hay más de 4 series o dos azules muy juntos, preferir etiquetas directas.

## Carpetas
```
meta/
  README.md
  modelos/                      libros de entrada: Meta_Datos_Graficos.xlsx (el que genera el prompt de datos y gráficos) y el libro de Bloomberg
  graficos/
    estilo_meta.py              paleta, formato de números ES/EN, figura/ejes/guardar, titulado (copia con título y fuente)
    plantillas.py               barras, líneas (base 100), barras+línea, cascada, football field, tornado, histograma, mapa de calor
    generar_meta.py             lee el libro y escribe las figuras
    figuras/                    {es,en}_FigNN_tema.png y _titulado.png
```

## Uso
```
cd meta/graficos
python3 generar_meta.py ../modelos/Meta_Datos_Graficos.xlsx            # todas las figuras
python3 generar_meta.py ../modelos/Meta_Datos_Graficos.xlsx figuras --solo 01,04
```

## Convención del libro (una hoja por figura, nombre `Fig_NN_tema`)
- **Ficha** (columna A = nombre, columna B = valor): `Tipo de gráfico`, `Título EN`, `Título ES`, `Nota y fuente EN`, `Nota y fuente ES`, y según el tipo `Precio actual`, `Precio objetivo`, `Caso base`, `Unidad`.
- **Tabla de datos**: una fila de encabezado y filas de números. Las columnas cuyo encabezado contenga «origen», «celda» o «fuente» se ignoran.
- Tipos y su tabla: `Barras` (categoría | serie…; si es una sola serie, «Meta» va en azul y el resto en negro) · `Líneas` o `Líneas, base 100` (fecha | serie…) · `Barras y línea` (categoría | barras | línea en %) · `Cascada` (paso | valor; primera fila = punto de partida, última = total) · `Football field` (método | bajo | alto | punto) · `Tornado` (variable | bajo | alto, ordenado de mayor a menor rango) · `Histograma` (una columna de valores simulados) · `Mapa de calor` (fila \ columna | valores).
- Reglas del proyecto: sin título ni fuente dentro de la figura del informe; las `_titulado` son para compartir. Solo dos versiones de cada figura.

## Estado
La ruta se probó con un libro sintético (datos inventados, no incluido). Falta el libro real de Meta.

## Borrador del informe (v1)
- `graficos/figuras_borrador.py`: lee las hojas `Fig_*`/`Res_*` del libro real y dibuja 17 figuras en español (`informe/figuras/`), con la plantilla elegida a mano por figura.
- `informe/armar_borrador.py`: Word con el formato de la pauta del curso (Times 12, interlineado 1,5, márgenes 2,5 cm, 10 + 5 páginas, portada con rúbrica). Lo pendiente queda resaltado en amarillo.
- `graficos/valor_meta.py`: precio objetivo con las reglas del equipo (predictibilidad del flujo → 20/80 o 50/50; comparables Google y Amazon; WACC del modelo).
- `python3 armar_borrador.py --cfa`: mismo contenido en formato CFA (banda de recomendación, texto 60% a la izquierda y gráficos 40% a la derecha junto a su cita, Times 10, márgenes 1,5 cm) → `Meta_Informe_CFA_v3` (vigente).
- Entradas: `modelos/Meta_Datos_Graficos.xlsx`, `modelos/Meta_Conjeturas_y_Supuestos.docx` y `modelos/META_Bloomberg_RC_VF.xlsx` (estados financieros de los anexos).
- Tablas: todas van en Anexos (A. Tablas), numeradas en el orden de su primera cita; en el texto se citan con `{T:clave}` (ver `ORDEN_TABLAS`). Las figuras de anexo (B. Figuras) siguen también el orden de cita.
