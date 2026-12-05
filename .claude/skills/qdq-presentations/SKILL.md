---
name: qdq-presentations
description: Crea presentaciones PowerPoint (.pptx) con el formato corporativo de qdq (portada en L verde lima, índice con flechas, divisores de sección, P&L con subtítulo morado, tarjetas KPI, tipografía DM Sans). Úsala siempre que el usuario pida una presentación, deck, diapositivas, slides, business review, informe mensual/trimestral o resumen para dirección "con el formato de qdq", aunque no diga la palabra "skill". / Build qdq-branded PowerPoint decks (cover, index, section dividers, tables, native charts, KPI cards) in DM Sans.
---

# Presentaciones con el formato qdq

Genera `.pptx` **editables** (texto, tablas y gráficos nativos, no imágenes) que replican el formato de la *Business Review* de qdq: fondo claro `#F8FAF5`, fondos oscuros `#03181E` para portada/índice/divisores, verde lima `#C1FC6E` como color de marca, subtítulos morados con el mensaje clave y tipografía **DM Sans**.

Todo el motor está en `scripts/qdq_deck.py`. Tú escribes una especificación JSON (contenido + patrón de diapositiva) y el script maquetea.

## Flujo de trabajo

1. **Entiende el contenido.** Si el usuario no ha dado cifras, textos o periodo, **pregunta**; no inventes datos ni conclusiones. Si algo es un hueco asumido, márcalo en pantalla como `XX` y dilo en tu respuesta.
2. **Diseña la historia** antes de maquetar (ver "Estructura recomendada"). Una idea por diapositiva.
3. **Escribe el JSON** (`spec.json`) eligiendo un layout por diapositiva. Catálogo abajo; campos exactos en [references/layouts.md](references/layouts.md). Hay un ejemplo completo en [examples/example_deck.json](examples/example_deck.json) (datos ficticios).
4. **Construye:**
   ```bash
   python3 .claude/skills/qdq-presentations/scripts/qdq_deck.py spec.json salida.pptx
   ```
   Los `⚠` que imprime son **avisos de desborde** (texto o tabla que no cabe). Arréglalos: acorta, divide en dos diapositivas o reduce filas. No los ignores. (`--strict` hace que el script termine con código 1 si hay avisos.)
5. **Revisa visualmente** (obligatorio antes de entregar):
   ```bash
   python3 .claude/skills/qdq-presentations/scripts/render_preview.py salida.pptx carpeta_preview
   ```
   Abre `contact_sheet.png` con la herramienta Read para ver el conjunto y los `slide-NN.png` que dudes. Comprueba: nada cortado, jerarquía clara, subtítulos con cifra, índice con la sección correcta resaltada.
6. **Entrega** el `.pptx` y resume qué diapositivas hay. Recuerda al usuario que debe tener **DM Sans** instalada (ver "Fuente").

Requisitos: `python-pptx` y `Pillow` (`pip install python-pptx pillow`). El render usa LibreOffice + poppler; si no están, entrega sin preview y dilo.

## Catálogo de patrones

| `layout` | Cuándo usarlo |
|---|---|
| `cover` | Siempre la primera. Título grande lima en bloque oscuro en L + logo + fecha. |
| `index` | Agenda numerada con flechas. **Repítela antes de cada bloque** con `"active": n` para resaltar en morado dónde estás. Define la agenda una vez en `meta.agenda`. |
| `section` | Divisor de sección: marco lima con el título abajo a la izquierda. |
| `columns` | Resumen ejecutivo en 2–4 columnas con encabezado de color (p. ej. *Organization / Finance / Business*). |
| `media_text` | **El comodín.** Un elemento (tabla, gráfico o imagen) + viñetas de comentario. Admite título, subtítulo morado, varias piezas a la vez, bloques con encabezado y píldora destacada (`OPEN RATE 60%`). |
| `media_callouts` | Tabla/gráfico arriba y 1–3 cajas redondeadas debajo (*Estado*, *Próximos pasos*). |
| `kpi_cards` | Fila de tarjetas por periodo con delta en verde/rojo, la última destacada, más KPIs acumulados. |
| `pills_columns` | 2–4 columnas con cabecera en píldora lima y texto con **negrita** de arranque; admite una caja destacada y una columna de imagen. |

Piezas dentro de `media`: `table` (estilos `finance`, `report`, `lime`, `plain`), `chart` (`line`, `column`, `bar`, `stacked`, `doughnut`, `bridge` = cascada/puente) e `image`.

## Estructura recomendada (Business Review)

Portada → Índice (1) → Resumen del mes (`columns`) → Índice (2) → P&L del mes / YTD / caja / balance (`media_text` con tabla `finance`) → Índice (3) → `section` + diapositivas de OKRs, ventas, churn, NPS… → Índice (4) → Back up.
Para decks más cortos basta: portada → resumen → 3–6 diapositivas de contenido.

## Reglas de contenido (lo que hace que "parezca qdq")

- **Título = etiqueta corta** del tema (`P&L Group`, `Sales`, `Churn – Client`), 40 pt. No frases largas.
- **Subtítulo morado = la conclusión con la cifra** (`EBITDA 305k€, +33% over Forecast`). Si no hay una conclusión, no pongas subtítulo.
- **Comentario en 3–6 viñetas**, una idea por viñeta, con la cifra clave en **negrita** (`**1,95%**`). Marcado: `**negrita**`, `*cursiva*`.
- Cifras con unidad y periodo (`€27k`, `Sep'26`, `vs. Forecast`). Notas de preliminar/estimado en `note` (cursiva pequeña abajo).
- Una tabla o gráfico por diapositiva; si no cabe, divide. Máx. ~12 filas en tablas financieras.
- Idioma: el del usuario. El deck de referencia es en inglés con pie en español; respeta lo que pida.
- Varianzas en tablas `finance`: `variance_cols` colorea verde/rojo por signo (negativo/entre paréntesis = rojo). Si una columna es un coste donde "más" es malo, usa `"variance_invert": true` o fija `fill` por celda.

## Pie de página y fuente

- El pie por defecto es el del original: `© qdq, 2024. Todos los derechos reservados.` · `Tus clientes, cada vez más cerca.` · nº de diapositiva. **Ojo: el original dice 2024.** Cámbialo con `meta.footer_left` si procede (p. ej. el año en curso) y confirma con el usuario.
- **DM Sans** (licencia OFL) va en `assets/fonts/`. El `.pptx` no la incrusta: quien lo abra debe instalarla (o usar Google Fonts). `render_preview.py` la instala automáticamente en el entorno de renderizado.

## Límites conocidos (di la verdad al usuario si le afectan)

- **Gráficos combinados** (barras + línea con eje secundario, como *Leads vs CPL*) no están soportados de forma nativa: usa dos gráficos en `media` o una imagen exportada de Excel.
- El `.pptx` lleva un único layout "En blanco" con fondo y tema de marca; el logo, el pie y los números van dibujados en cada diapositiva. Si se añade una diapositiva a mano en PowerPoint, no traerá logo ni pie. *Mejora futura:* una plantilla `.potx` con masters/layouts reales.
- El auto-ajuste de texto se mide con la métrica de DM Sans; PowerPoint puede diferir ligeramente. Deja margen.
- Las imágenes (`type: image`, `path`) se resuelven relativas al JSON.

## Archivos

- `scripts/qdq_deck.py` — motor (CLI y librería `Deck`).
- `scripts/render_preview.py` — preview PNG + hoja de contactos.
- `references/layouts.md` — referencia de campos de cada layout.
- `references/design-system.md` — paleta, tipografía, medidas y decisiones de diseño.
- `assets/` — logo (lima/oscuro), flechas del índice, fuentes DM Sans.
- `examples/example_deck.json` — deck de ejemplo con todos los patrones (datos ficticios).
