<div align="center">

# PDF → PPTX

**Turn a PDF into a PowerPoint presentation, right in the browser.**<br>
Each page becomes a slide with the original proportions. No upload, no install.

[![License: MIT](https://img.shields.io/badge/license-MIT-e8683a)](LICENSE)
![Browser](https://img.shields.io/badge/browser-PDF.js%20%2B%20PptxGenJS-f7df1e?logo=javascript&logoColor=black)
![Python](https://img.shields.io/badge/CLI-Python-3776ab?logo=python&logoColor=white)

[**Open the converter**](https://bernardo-vignatti.github.io/PDF_to_PPTX/) · [Leia em português](README.pt-BR.md)

<img src="docs/images/app.png" alt="Converter page with the drop area for a PDF" width="80%">

</div>

## Features

| | |
|---|---|
| 🔒 **Private** | The browser reads the PDF and builds the `.pptx`. The file is never uploaded. |
| 📐 **Faithful** | Slides keep the proportions of the first selected page. |
| 🎚️ **Adjustable** | Quality from 0.5× (36 dpi) to 6× (432 dpi), in JPEG or PNG. |
| 📄 **Page ranges** | Convert only what you need, such as `1-3,5,8-10`. |
| ⌨️ **CLI** | A Python script with the same slide geometry, for batch jobs. |

## Python CLI

```bash
pip install -r requirements.txt
python pdf_para_ppt.py input.pdf -o output.pptx --zoom 3 --paginas 1-16
```

| Argument | Default | Description |
|---|---|---|
| `pdf` | required | Input PDF |
| `-o`, `--output` | same name as the PDF | Output `.pptx` |
| `--zoom` | `2.0` | Quality: 1 = 72 dpi, 2 = 144 dpi, 3 = 216 dpi |
| `--paginas` | all | Pages, such as `1-3,5,8-10` |

## How it works

```mermaid
flowchart LR
  A[PDF] --> B[Render each page<br>PDF.js or PyMuPDF]
  B --> C[Image per page<br>JPEG or PNG]
  C --> D[Build slides<br>PptxGenJS or python-pptx]
  D --> E[.pptx]
```

Three details keep the web version reliable:

- Pages render with `intent: 'print'`, because the default mode pauses when the tab goes to the background.
- For the same reason, the loop between pages uses `setTimeout` instead of `requestAnimationFrame`.
- Each page is limited to 24 megapixels, because some browsers silently return a blank canvas above that.

## Development

The site is the `docs/` folder and has no build step:

```bash
python -m http.server 8765 --directory docs   # http://localhost:8765
```

Opening `index.html` through `file://` does not work, because the PDF.js worker needs HTTP.

## Known limitations

- Slides are images, so the text in the PowerPoint file is **not editable**.
- There is no automated test suite yet.

## License

[MIT](LICENSE).
