<div align="center">

# PDF → PPTX

**Transforme um PDF em apresentação do PowerPoint, direto no navegador.**<br>
Cada página vira um slide, na proporção original. Sem upload e sem instalação.

[![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-e8683a)](LICENSE)
![Navegador](https://img.shields.io/badge/navegador-PDF.js%20%2B%20PptxGenJS-f7df1e?logo=javascript&logoColor=black)
![Python](https://img.shields.io/badge/CLI-Python-3776ab?logo=python&logoColor=white)

[**Abrir o conversor**](https://bernardo-vignatti.github.io/PDF_to_PPTX/) · [Read in English](README.md)

<img src="docs/images/app.png" alt="Página do conversor com a área para soltar o PDF" width="80%">

</div>

## Recursos

| | |
|---|---|
| 🔒 **Privado** | O navegador lê o PDF e monta o `.pptx`. O arquivo nunca é enviado. |
| 📐 **Fiel** | Os slides seguem a proporção da primeira página selecionada. |
| 🎚️ **Ajustável** | Qualidade de 0,5× (36 dpi) a 6× (432 dpi), em JPEG ou PNG. |
| 📄 **Intervalos** | Converta só o necessário, como `1-3,5,8-10`. |
| ⌨️ **Linha de comando** | Script Python com a mesma geometria de slide, para converter em lote. |

## Script Python

```bash
pip install -r requirements.txt
python pdf_para_ppt.py entrada.pdf -o resultado.pptx --zoom 3 --paginas 1-16
```

| Argumento | Padrão | Descrição |
|---|---|---|
| `pdf` | obrigatório | PDF de entrada |
| `-o`, `--output` | mesmo nome do PDF | `.pptx` de saída |
| `--zoom` | `2.0` | Qualidade: 1 = 72 dpi, 2 = 144 dpi, 3 = 216 dpi |
| `--paginas` | todas | Páginas, como `1-3,5,8-10` |

## Como funciona

```mermaid
flowchart LR
  A[PDF] --> B[Renderiza as páginas<br>PDF.js ou PyMuPDF]
  B --> C[Imagem por página<br>JPEG ou PNG]
  C --> D[Monta os slides<br>PptxGenJS ou python-pptx]
  D --> E[.pptx]
```

Três detalhes mantêm a versão web confiável:

- As páginas usam `intent: 'print'`, porque o modo padrão para quando a aba vai para o fundo.
- Pelo mesmo motivo, o laço entre páginas usa `setTimeout`, não `requestAnimationFrame`.
- Cada página tem teto de 24 megapixels, porque acima disso alguns navegadores devolvem um canvas em branco sem avisar.

## Desenvolvimento

O site é a pasta `docs/`, sem etapa de build:

```bash
python -m http.server 8765 --directory docs   # http://localhost:8765
```

Abrir o `index.html` por `file://` não funciona, porque o worker do PDF.js exige HTTP.

## Limitações conhecidas

- Os slides são imagens, então o texto no PowerPoint **não é editável**.
- Ainda não há testes automáticos.

## Licença

[MIT](LICENSE).
