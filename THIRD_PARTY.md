# Componentes de terceros

Mi Oficina MX se distribuye bajo la **GPL-3.0-or-later**. Incluye estas bibliotecas libres, todas compatibles con la GPL-3.0:

| Componente | Uso | Licencia |
| --- | --- | --- |
| [Electron](https://www.electronjs.org/) | Contenedor de escritorio multiplataforma | MIT |
| [HyperFormula](https://github.com/handsontable/hyperformula) | Motor de fórmulas de Calcula Datos | GPL-3.0-only |
| [ExcelJS](https://github.com/exceljs/exceljs) | Leer y escribir .xlsx | MIT |
| [Apache ECharts](https://echarts.apache.org/) | Gráficos | Apache-2.0 |
| [docx](https://github.com/dolanmiu/docx) | Escribir .docx | MIT |
| [mammoth](https://github.com/mwilliamson/mammoth.js) | Leer .docx | BSD-2-Clause |
| [nspell](https://github.com/wooorm/nspell) | Corrector ortográfico (Hunspell en JavaScript) | MIT |
| [dictionary-es-mx](https://github.com/wooorm/dictionaries) (diccionario de español de México de LibreOffice, proyecto RLA-ES) | Ortografía y sugerencias en español | GPL-3.0 / LGPL-3.0 / MPL-1.1 |
| [JSZip](https://stuk.github.io/jszip/) | Archivos .zip de Office | MIT o GPL-3.0 |
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | Escribir .pptx | MIT |
| [pptxtojson](https://github.com/pipipi-pikachu/pptxtojson) | Leer .pptx | MIT |
| [PDF.js](https://mozilla.github.io/pdf.js/) | Mostrar PDF (PapelPDF) | Apache-2.0 |
| [pdf-lib](https://pdf-lib.js.org/) | Editar PDF (PapelPDF) | MIT |
| [qpdf-wasm](https://github.com/neslinesli93/qpdf-wasm) | Cifrar y comprimir PDF | Apache-2.0 |
| [Tesseract.js](https://tesseract.projectnaptha.com/) | OCR sin conexión | Apache-2.0 |
| [Temml](https://temml.org/) | Ecuaciones (LaTeX → MathML) | MIT |
| [Lucide](https://lucide.dev/) (selección de 203 iconos en `apps/impresiona/src/iconos-data.js`) | Iconos para insertar en Impresiona | ISC |
| [jsdiff](https://github.com/kpdecker/jsdiff) | Comparar documentos | BSD-3-Clause |
| [webm-muxer](https://github.com/Vanilagy/webm-muxer) | Exportar presentaciones a video | MIT |
| [officecrypto-tool](https://github.com/zurmokeeper/officecrypto-tool) (con crypto-js, xml2js y cfb) | Cifrar y abrir archivos de Office con contraseña | MIT · Apache-2.0 (cfb) |
| [word-extractor](https://github.com/morungos/node-word-extractor) | Abrir .doc de Word 97-2003 | MIT |
| Diccionarios Hunspell de Chromium: español ([RLA-ES](https://github.com/sbosio/rla-es)) e inglés ([SCOWL](http://wordlist.aspell.net/)) | Revisión ortográfica sin internet | GPL-3.0 / LGPL-3.0 / MPL-1.1 (es) · licencia SCOWL, tipo BSD (en) |
| Diccionario de sinónimos del español `th_es_v2` ([RLA-ES](https://github.com/sbosio/rla-es)), en `apps/shared/data/thes-es.json.gz` | Sinónimos (Ctrl+F7) en Escribiente | GPL-3.0 / LGPL-3.0 / MPL-1.1 |
| Patrones de separación silábica del español `hyph_es` (Javier Bezos, CervanTeX; RLA-ES), en `apps/shared/data/hyph-es.json` | Separación silábica en Escribiente | MIT / GPL-3.0 / LGPL-3.0 / MPL-1.1 |
| [esbuild](https://esbuild.github.io/) | Empaquetar la interfaz (solo desarrollo) | MIT |
| [axe-core](https://github.com/dequelabs/axe-core) | Auditoría de accesibilidad en las pruebas (solo desarrollo) | MPL-2.0 |

**PapelPDF** es del mismo autor y se publicó originalmente bajo MIT; dentro de esta suite se distribuye bajo la GPL-3.0.

Los logotipos, íconos de la interfaz, temas y plantillas de Mi Oficina MX son originales (GPL-3.0); los iconos que se insertan en las diapositivas son de Lucide (ISC). No se usa ningún nombre, ícono, fuente, plantilla ni texto de Microsoft. "Microsoft Office", "Word", "Excel" y "PowerPoint" son marcas de Microsoft Corporation y solo se mencionan para describir la compatibilidad de formatos.

## Fuentes incluidas (`apps/shared/fonts/`)

Las fuentes libres que trae LibreOffice y otras muy usadas, para que la suite se vea igual en Windows, macOS y Linux. Se generan con `scripts/fonts/build.py` a partir de los paquetes de Fontsource (Google Fonts) y de `dejavu-fonts-ttf`.

| Fuente | Licencia |
|---|---|
| Liberation Sans, Serif y Mono (servidas con Arimo, Tinos y Cousine, de medidas idénticas) | Apache-2.0 |
| Carlito, Caladea, Gelasio, Linux Libertine G y Linux Biolinum G (Libertinus), Gentium Book Basic (Gentium Book Plus), Noto Sans/Serif/Sans Mono/Sans Arabic/Sans Hebrew, Source Sans Pro, Source Serif Pro, Source Code Pro, Open Sans, Karla, Rubik, EB Garamond, Alef, Frank Ruhl Libre, David Libre, Miriam Libre, Amiri, Reem Kufi, Scheherazade New, Inter, Lato, Roboto, Montserrat, Comic Neue | SIL Open Font License 1.1 |
| DejaVu Sans, DejaVu Serif, DejaVu Sans Mono | Licencia de Bitstream Vera y Arev (libre) |
