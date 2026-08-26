"""
pdf_para_ppt.py — Converte PDF em apresentação PowerPoint (.pptx)
Cada página do PDF vira um slide, mantendo proporção original.

Uso:
    python pdf_para_ppt.py entrada.pdf
    python pdf_para_ppt.py entrada.pdf -o resultado.pptx --zoom 3
    python pdf_para_ppt.py entrada.pdf --paginas 1-5
"""

import os
import sys
import logging
import argparse
import tempfile
import time
from pathlib import Path

import fitz  # PyMuPDF
from pptx import Presentation
from pptx.util import Emu

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ── Helpers ────────────────────────────────────────────────────────────────────

def _parse_paginas(texto: str, total: int) -> list[int]:
    """Converte '1-3,5,7-9' em lista de índices 0-based válidos."""
    indices = set()
    for parte in texto.split(","):
        parte = parte.strip()
        if "-" in parte:
            inicio, fim = parte.split("-", 1)
            indices.update(range(int(inicio) - 1, int(fim)))
        else:
            indices.add(int(parte) - 1)
    validos = sorted(i for i in indices if 0 <= i < total)
    if not validos:
        raise ValueError(f"Nenhuma página válida em '{texto}' (total: {total})")
    return validos


def _blocos() -> tuple[str, str]:
    """Escolhe os caracteres da barra conforme o que o console aceita.

    Consoles Windows em cp1252 não codificam '█'; como UnicodeEncodeError é
    subclasse de ValueError, o except do CLI engoliria o erro e o .pptx nunca
    seria salvo. Nesses casos usamos ASCII.
    """
    enc = sys.stdout.encoding or "ascii"
    try:
        "█░".encode(enc)
        return "█", "░"
    except (UnicodeEncodeError, LookupError):
        return "#", "-"


_CHEIO, _VAZIO = _blocos()


def _barra_progresso(atual: int, total: int, inicio: float, largura: int = 30) -> str:
    """Retorna string com barra de progresso e tempo estimado."""
    frac = atual / total
    blocos = int(frac * largura)
    barra = _CHEIO * blocos + _VAZIO * (largura - blocos)
    elapsed = time.time() - inicio
    eta = (elapsed / atual * (total - atual)) if atual else 0
    return f"[{barra}] {atual}/{total}  ETA {eta:.0f}s"


# ── Função principal ────────────────────────────────────────────────────────────

def pdf_para_ppt(
    pdf_path: str | Path,
    output_ppt: str | Path = "saida.pptx",
    zoom: float = 2.0,
    paginas: str | None = None,
) -> Path:
    """
    Converte um PDF em arquivo .pptx.

    Parâmetros
    ----------
    pdf_path   : Caminho para o PDF de entrada.
    output_ppt : Caminho do arquivo .pptx gerado (padrão: saida.pptx).
    zoom       : Fator de qualidade da imagem (padrão 2 = 144 dpi).
                 Valores maiores aumentam qualidade e tamanho do arquivo.
    paginas    : Seleção de páginas, ex.: '1-3,5' (padrão: todas).

    Retorna
    -------
    Path do arquivo .pptx gerado.
    """
    pdf_path = Path(pdf_path)
    output_ppt = Path(output_ppt)

    # Validações
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF não encontrado: {pdf_path}")
    if pdf_path.suffix.lower() != ".pdf":
        raise ValueError(f"Arquivo não é um PDF: {pdf_path}")
    if not (0.5 <= zoom <= 6):
        raise ValueError(f"Zoom deve estar entre 0.5 e 6 (recebido: {zoom})")
    if output_ppt.suffix.lower() != ".pptx":
        output_ppt = output_ppt.with_suffix(".pptx")

    log.info("Abrindo PDF: %s", pdf_path)
    doc = fitz.open(str(pdf_path))
    total_paginas = len(doc)
    log.info("Total de páginas: %d", total_paginas)

    # Selecionar páginas
    indices = _parse_paginas(paginas, total_paginas) if paginas else list(range(total_paginas))
    log.info("Páginas a exportar: %d", len(indices))

    prs = Presentation()
    blank_layout = prs.slide_layouts[6]  # layout completamente vazio

    # Adaptar tamanho do slide à primeira página selecionada
    primeira_pag = doc[indices[0]]
    rect = primeira_pag.rect
    proporcao = rect.width / rect.height
    # Altura fixa em EMU ≈ 19 cm (padrão widescreen), largura ajustada
    ALTURA_EMU = 6_858_000
    prs.slide_height = Emu(ALTURA_EMU)
    prs.slide_width = Emu(int(ALTURA_EMU * proporcao))

    inicio = time.time()
    matriz = fitz.Matrix(zoom, zoom)

    with tempfile.TemporaryDirectory() as tmp_dir:
        for pos, idx in enumerate(indices, start=1):
            page = doc[idx]
            img_path = os.path.join(tmp_dir, f"page_{idx:04d}.png")

            # Renderizar página como imagem
            pix = page.get_pixmap(matrix=matriz, alpha=False)
            pix.save(img_path)

            # Criar slide e inserir imagem em tela cheia
            slide = prs.slides.add_slide(blank_layout)
            slide.shapes.add_picture(
                img_path,
                left=0,
                top=0,
                width=prs.slide_width,
                height=prs.slide_height,
            )

            # Progresso
            print(f"\r  {_barra_progresso(pos, len(indices), inicio)}", end="", flush=True)

        print()  # quebra de linha após barra

    prs.save(str(output_ppt))
    elapsed = time.time() - inicio
    log.info("Concluído em %.1fs → %s", elapsed, output_ppt)
    return output_ppt


# ── CLI ─────────────────────────────────────────────────────────────────────────

def _cli() -> None:
    parser = argparse.ArgumentParser(
        description="Converte PDF em apresentação PowerPoint.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("pdf", help="Arquivo PDF de entrada")
    parser.add_argument(
        "-o", "--output",
        default=None,
        help="Arquivo .pptx de saída (padrão: mesmo nome do PDF)",
    )
    parser.add_argument(
        "--zoom",
        type=float,
        default=2.0,
        help="Qualidade da imagem: 1=72dpi, 2=144dpi, 3=216dpi (padrão: 2)",
    )
    parser.add_argument(
        "--paginas",
        default=None,
        help="Páginas a exportar, ex.: '1-3,5,8-10' (padrão: todas)",
    )

    args = parser.parse_args()

    pdf_path = Path(args.pdf)
    output = Path(args.output) if args.output else pdf_path.with_suffix(".pptx")

    try:
        pdf_para_ppt(pdf_path, output, zoom=args.zoom, paginas=args.paginas)
    except (FileNotFoundError, ValueError) as e:
        log.error("%s", e)
        sys.exit(1)


if __name__ == "__main__":
    _cli()
