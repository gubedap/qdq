# Sistema de diseño qdq (extraído de la Business Review 21.10.2026)

Formato: 16:9, 13,333 × 7,5 in (960 × 540 pt). Tipografía única: **DM Sans** (Regular, Bold, Italic, Bold Italic).

## Color

| Token | Hex | Uso |
|---|---|---|
| Oscuro | `#03181E` | Fondos de portada/índice/divisor, títulos y texto sobre claro |
| Lima (marca) | `#C1FC6E` | Texto y formas sobre oscuro, cabeceras `lime`, círculos de KPI |
| Fondo claro | `#F8FAF5` | Fondo de diapositivas de contenido |
| Morado subtítulo | `#CEA3FF` | Subtítulo con el mensaje clave |
| Morado activo | `#B879FF` | Sección activa en el índice |
| Morado tabla / lavanda | `#CC99FF` / `#CCCCFF` | Cabeceras de tablas financieras |
| Resultado lima | `#CCFF66` | Columna "Result" en tablas financieras |
| Azul marino / Magenta / Marrón | `#1B2A6B` / `#D6007B` / `#9A5A00` | Encabezados de columna (Organization / Finance / Business) |
| Verde / Rojo (deltas) | `#3E7907` / `#B23F1B` | Variaciones positivas / negativas |
| Tinte verde / rojo (celdas) | `#D8E4BC` / `#E6B8B7` | Fondo de varianzas en tablas |
| Tinte lima | `#E9F5D6` · `#F4FDE5` | Píldoras y tarjeta destacada |
| Cuerpo | `#0B2528` | Texto de viñetas |
| Pie de página | `#9AA3A5` | Copyright, lema, nº de página |
| Puente (cascada) | `#CC99FF` · `#FF7C80` · `#99FF66` | Totales · bajadas · subidas |

## Escala tipográfica (pt)

| Elemento | Tamaño | Peso |
|---|---|---|
| Título portada | 48 | Bold, interlineado 0,9 |
| Título de diapositiva / divisor / "Index" | 40 | Bold |
| Encabezado de columna (`columns`) | 26 | Bold |
| Subtítulo morado | 20 | Bold |
| Ítems del índice | 19 | Bold (subítems Regular) |
| Cuerpo / viñetas | 14–18 (auto-ajuste, mín. 11) | Regular |
| Tablas | 8–14 (auto) | Regular / Bold en totales |
| Pie de página | 10 | Regular |

## Geometría (pulgadas)

- Título: x 0,5 · caja 0,28→1,08 · centrado vertical. Subtítulo: 1,08→1,58. Contenido empieza en 1,3 (1,8 con subtítulo) y acaba en 6,95.
- Logo (versión oscura en claro, lima en oscuro): esquina superior derecha, x 12,41 · y 0,27 · ancho 0,55.
- Pie: y 7,08 — copyright a la izquierda, lema centrado, nº a la derecha.
- Portada: bloque oscuro en L (`0,36,0,34` → `9,21,7,18`) + dos rectángulos lima redondeados (radios 0,70 y 0,30).
- Divisor: marco lima de 1,5 pt en forma de L (`0,37,0,62` → `12,96,7,13`), título abajo-izquierda.

## Decisiones tomadas al normalizar el original

El PDF de referencia no es 100 % consistente (algunas diapositivas tienen logo más grande, títulos en mayúsculas, sin pie o con tamaños distintos). La skill **normaliza** al patrón mayoritario (el de *Month Overview*, *P&L Group*, *Free Cash Flow*…):

- Título siempre en 40 pt Bold, alineado a la izquierda y en minúscula/mayúscula normal (no todo en mayúsculas); es responsabilidad de quien escribe el JSON mantener títulos cortos.
- Logo pequeño arriba a la derecha y pie con número en todas las diapositivas claras.
- Las tablas de Excel pegadas como imagen del original pasan a ser tablas **nativas** con los mismos colores (cabecera morada, resultado lima, varianzas verde/rojo).
- El pie conserva el texto original, pero con el año en curso en lugar de 2024 (configurable con `meta.footer_left`).

## Activos

- `assets/logo-lime.png`, `logo-dark.png` — rasterizados a ~900 px de ancho desde el PDF (fondo transparente). Si hay logo vectorial oficial, sustitúyelos manteniendo nombre y proporción (≈2,86:1).
- `assets/arrows-lime.png` — ilustración de flechas del índice.
- `assets/fonts/DMSans-*.ttf` — instancias estáticas generadas de la fuente variable oficial (Google Fonts, SIL OFL 1.1; ver `OFL.txt`).
