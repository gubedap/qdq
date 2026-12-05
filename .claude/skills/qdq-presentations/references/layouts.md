# Referencia de layouts (especificación JSON)

Estructura del archivo:

```json
{
  "meta":   { "title": "...", "author": "qdq", "agenda": [...], "footer_left": "...", "footer_center": "...", "page_numbers": true },
  "slides": [ { "layout": "cover", ... }, ... ]
}
```

Campos comunes a todos los layouts: `"notes": "texto"` (notas del orador).
Texto enriquecido (viñetas, párrafos, notas): `**negrita**`, `*cursiva*`, `\*` para un asterisco literal, `\n` para salto de línea.
Una viñeta puede ser un string o `{"text": "...", "level": 1, "bold": true, "color": "B23F1B", "size": 12}` (`level: 1` = subviñeta con guion).

---

## `cover`
```json
{"layout": "cover", "title": "Business\nReview", "subtitle": "(opcional)", "date": "21.10.2026"}
```
`\n` en el título fuerza salto. Título 48 pt (baja solo hasta 28 pt si es largo).

## `index`
```json
{"layout": "index", "active": 1, "title": "Index", "items": [ {"text": "Overview"}, {"text": "Monthly", "children": ["OKRs", "Sales"]} ]}
```
- `items` opcional si defines `meta.agenda` (misma forma; los ítems pueden ser strings).
- `active`: índice (desde 0) del ítem principal que se resalta en morado.
- Con muchas líneas el tamaño y el espaciado se comprimen solos.

## `section`
```json
{"layout": "section", "title": "Sales & marketing overview"}
```

## `columns` (2–4 columnas)
```json
{"layout": "columns", "title": "Month Overview", "subtitle": "(opcional)", "size": 18,
 "columns": [ {"heading": "Organization", "color": "1B2A6B", "bullets": ["...", "..."]}, ... ]}
```
Colores por defecto por orden: azul marino `1B2A6B`, magenta `D6007B`, marrón `9A5A00`, verde azulado `00796B`. El tamaño de texto se unifica entre columnas (el mínimo que haga caber la más larga).

## `media_text` — el comodín
```json
{"layout": "media_text", "title": "P&L Group", "subtitle": "EBITDA 27k€, better than Forecast",
 "media": { ... } | [ {...}, {...} ],
 "media_position": "left" | "right" | "top",
 "media_ratio": 0.58, "media_weights": [1, 1], "media_height": 0.64,
 "bullets": ["..."], "blocks": [{"heading": "VALUE", "text": "..."}],
 "highlight": "OPEN RATE 60%", "note": "*Cifras preliminares.*", "size": 14}
```
- Sin `bullets`/`blocks`/`highlight`, el `media` ocupa todo el ancho.
- `media_position`: `left` (defecto) y `right` ponen el texto al lado (`media_ratio` = fracción del ancho para el media); `top` pone el media arriba a todo el ancho (`media_height` = fracción del alto) y el texto debajo.
- `media` como lista: varias piezas en fila; `media_weights` reparte el ancho.
- `note`: línea pequeña en cursiva al pie del contenido.

### `media`: tabla
```json
{"type": "table", "style": "finance", "title": "(solo report)",
 "groups": [{"text": "Result", "span": 1}, {"text": "Comparatives", "span": 6}],
 "columns": [ {"header": "Group P&L ('000s)", "width": 2.4}, {"header": "Sep'26", "align": "right"} ],
 "rows": [ ["Revenue", "1,116", ...], ["Gross margin", ...] ],
 "highlight_cols": [1], "variance_cols": [3, 4], "variance_invert": false,
 "bold_rows": [2], "section_rows": [], "bold_first_col": false,
 "font_size": 11, "row_height": 0.3}
```
- Estilos: `finance` (cabecera morada, columna resultado en lima, varianzas verde/rojo, líneas de total), `report` (barra negra de título + cabecera azul claro, filas de sección), `lime` (cabecera lima, primera columna verdosa, rejilla negra: ideal para "Etapa / Resultado / Valor"), `plain` (rejilla gris fina).
- Una columna es numérica (alineada a la derecha) si >60 % de sus celdas lo son; fuerza con `"align"`.
- Una celda puede ser `{"text": "...", "fill": "E6B8B7", "bold": true, "color": "...", "align": "center"}`.
- `font_size` fija el cuerpo; si no, crece/baja solo para ocupar el espacio sin romper columnas. `bold_rows`/`section_rows` son índices de `rows` (desde 0).

### `media`: gráfico (nativo, editable con "Editar datos")
```json
{"type": "chart", "kind": "line|column|bar|stacked|doughnut",
 "categories": ["Jan", "Feb"], "series": [{"name": "Direct billing", "values": [6.8, 7.0]}],
 "title": "(opcional)", "labels": true, "legend": true, "number_format": "#,##0",
 "y_min": 0, "y_max": 10, "colors": ["1B2A6B", "7BC043"], "smooth": false, "gap_width": 60, "hole": 60}
```
Cascada / puente (EBITDA mes anterior → mes actual):
```json
{"type": "chart", "kind": "bridge", "number_format": "0",
 "steps": [ {"label": "EBITDA Aug", "value": 76, "total": true}, {"label": "Gross margin", "value": -25}, {"label": "EBITDA Sep", "value": 22, "total": true} ]}
```
Colores del puente: totales morado, bajadas rojo, subidas verde. Los totales los pones tú (`total: true`); el script no los calcula.
Paleta por defecto de series: azul marino, verde, morado, magenta, marrón, oscuro.

### `media`: imagen
```json
{"type": "image", "path": "capturas/churn.png", "align": "left|center|right", "valign": "top|middle|bottom"}
```
Se ajusta al hueco sin deformar. Úsala solo para lo que no se pueda hacer nativo (capturas de dashboard, gráficos combinados).

## `media_callouts`
```json
{"layout": "media_callouts", "title": "Monthly headcount evolution",
 "media": [ {tabla}, {gráfico} ], "media_weights": [1.25, 1],
 "callouts": [ {"title": "ERE Preparation Status", "weight": 1.7, "bullets": ["..."]}, {"title": "Next Steps", "bullets": ["..."]} ],
 "callout_height": 2.2, "size": 14}
```
Cajas gris claro con borde verde y esquinas muy redondeadas; `weight` reparte el ancho.

## `kpi_cards`
```json
{"layout": "kpi_cards", "title": "TRAZADA", "pill": "Net revenue · March–September 2026",
 "cards": [ {"label": "March 2026", "value": "€107,965", "delta": "+11.8%", "delta_label": "vs. March",
             "rows": [{"kind": "up", "text": "1 new client"}, {"kind": "down", "text": "4 clients lost"}],
             "highlight": true, "tag": "Latest"} ],
 "summary": [ {"icon": "€", "value": "€787,214", "label": "Cumulative revenue"} ],
 "footnotes": ["..."], "bullets": ["**Tema:** comentario."]}
```
- `delta` que empieza por `+` sale en verde, por `-`/`−` en rojo, `—` en gris.
- `rows[].kind`: `up` (verde, +), `down` (rojo, −), `info`. Máx. 2 filas por tarjeta.
- Recomendado 3–7 tarjetas; `summary` 1–4 KPIs; `bullets` hasta ~4 líneas cortas.

## `pills_columns`
```json
{"layout": "pills_columns", "title": "SIINDA", "size": 13,
 "columns": [ {"heading": "Market trends", "weight": 1,
               "paragraphs": ["Texto.", "**Lead:** resto.", {"text": "**Partner:** hecho.", "box": true}]},
              {"image": "fotos/evento.png", "weight": 0.5} ]}
```
`box: true` enmarca el párrafo con borde lima. Una columna con `image` en vez de `heading` pinta solo la imagen.
