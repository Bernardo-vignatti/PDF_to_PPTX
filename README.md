# PDF → PPTX

Converte um PDF em apresentação do PowerPoint: cada página vira um slide, na proporção original.

Existem duas formas de usar, e as duas produzem o **mesmo resultado geométrico** (mesmo tamanho de slide em EMU, mesma resolução de imagem):

| | Onde roda | Quando usar |
|---|---|---|
| **Versão web** (`docs/`) | No navegador, sem instalar nada | Uso do dia a dia, em qualquer computador ou celular |
| **Script Python** (`pdf_para_ppt.py`) | Linha de comando | Automação, lote, integração com outros scripts |

---

## Versão web

Abra a página publicada, solte o PDF e clique em converter. **O arquivo não é enviado para lugar nenhum** — a leitura do PDF e a montagem do `.pptx` acontecem inteiramente dentro do navegador, e a página funciona até com a internet caindo depois de carregada.

Opções disponíveis:

- **Qualidade** — de 0,5× (36 dpi) a 6× (432 dpi). Equivale ao `--zoom` do script.
- **Páginas** — `1-3,5,8-10`. Vazio converte todas. Equivale ao `--paginas`.
- **Formato das imagens** — JPEG (padrão, arquivo bem menor) ou PNG (sem perda).
- **Nome do arquivo** — o `.pptx` cai na pasta de downloads.

### Publicar no GitHub Pages

O site é a pasta `docs/`, sem etapa de build.

1. Crie um repositório no GitHub e envie este projeto.
2. No repositório: **Settings → Pages**.
3. Em *Source*, escolha **Deploy from a branch**.
4. Selecione a branch `main` e a pasta **`/docs`**. Salve.

Em um ou dois minutos o endereço fica disponível:

```
https://SEU-USUARIO.github.io/NOME-DO-REPO/
```

Funciona em repositório público ou privado (Pages privado exige conta paga). Para usar no celular, é só abrir esse endereço e adicionar à tela de início.

### Rodar localmente

```bash
py -m http.server 8765 --directory docs
```

Depois abra <http://localhost:8765>. Abrir o `index.html` direto pelo `file://` **não funciona** — o worker do PDF.js exige `http://`.

---

## Script Python

### Instalação

```bash
pip install -r requirements.txt
```

### Uso

```bash
py pdf_para_ppt.py entrada.pdf
```

```bash
py pdf_para_ppt.py entrada.pdf -o resultado.pptx --zoom 3 --paginas 1-16
```

| Argumento | Padrão | Descrição |
|---|---|---|
| `pdf` | — | Arquivo PDF de entrada |
| `-o`, `--output` | mesmo nome do PDF | Arquivo `.pptx` de saída |
| `--zoom` | `2.0` | Qualidade: 1 = 72 dpi, 2 = 144 dpi, 3 = 216 dpi |
| `--paginas` | todas | Seleção, ex.: `1-3,5,8-10` |

---

## Como funciona

Os dois caminhos fazem exatamente a mesma coisa, com bibliotecas equivalentes:

| Etapa | Python | Navegador |
|---|---|---|
| Ler e rasterizar o PDF | PyMuPDF (`fitz`) | PDF.js |
| Montar o `.pptx` | python-pptx | PptxGenJS |

O slide tem altura fixa de 6.858.000 EMU (7,5 polegadas) e largura calculada pela proporção da primeira página selecionada. A imagem de cada página é inserida ocupando o slide inteiro, a partir de (0, 0).

### Detalhes de implementação

Três pontos da versão web que não são óbvios e não devem ser "simplificados" sem testar:

- **`intent: 'print'` no `page.render()`** — no modo padrão o PDF.js agenda cada passo da renderização com `requestAnimationFrame`, que o navegador suspende em abas de fundo. Sem esse ajuste, a conversão trava se o usuário trocar de aba no meio.
- **`setTimeout` em vez de `requestAnimationFrame`** entre páginas, pelo mesmo motivo.
- **Teto de 24 megapixels por página** — acima disso alguns navegadores devolvem canvas em branco em vez de erro. Quando o zoom pedido ultrapassa o teto, a escala é reduzida proporcionalmente e o log avisa.

## Licença

MIT.
