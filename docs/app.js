/*
 * app.js — porte para navegador do script pdf_para_ppt.py
 *
 * Cada página do PDF é renderizada em um <canvas> pelo PDF.js e inserida
 * como imagem de tela cheia num slide montado pelo PptxGenJS. Nada trafega
 * pela rede: o arquivo é lido com FileReader e o .pptx é gerado localmente.
 */

'use strict';

pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';

// Altura do slide em polegadas. O script Python usa 6.858.000 EMU, e
// 6858000 / 914400 = 7,5 pol — mesma medida, outra unidade.
const ALTURA_POL = 7.5;

// PowerPoint recusa slides acima de 56 polegadas em qualquer eixo.
const MAX_POL = 56;

// Teto de pixels por página. Acima disso o navegador começa a devolver
// canvas em branco (o limite real varia por navegador; Safari é o menor).
const MAX_PIXELS = 24e6;

const $ = (id) => document.getElementById(id);

const el = {
  drop: $('drop'), file: $('file'),
  fileCard: $('fileCard'), fileName: $('fileName'),
  metaPages: $('metaPages'), metaSize: $('metaSize'), metaRatio: $('metaRatio'),
  clearBtn: $('clearBtn'),
  options: $('options'), actions: $('actions'),
  zoom: $('zoom'), zoomOut: $('zoomOut'), zoomHelp: $('zoomHelp'),
  paginas: $('paginas'), saida: $('saida'),
  formato: $('formato'), qualidade: $('qualidade'),
  qualidadeOut: $('qualidadeOut'), qualidadeField: $('qualidadeField'),
  runBtn: $('runBtn'), cancelBtn: $('cancelBtn'),
  progressBox: $('progressBox'), barFill: $('barFill'),
  progressLabel: $('progressLabel'), progressEta: $('progressEta'),
  alert: $('alert'), logBox: $('logBox'), log: $('log'),
};

let pdfDoc = null;      // documento PDF.js carregado
let pdfNome = '';       // nome do arquivo de origem
let cancelado = false;
let rodando = false;

// ── Utilidades ───────────────────────────────────────────────────────────────

function log(msg) {
  const hora = new Date().toLocaleTimeString('pt-BR', { hour12: false });
  el.logBox.hidden = false;
  el.log.textContent += `${hora}  ${msg}\n`;
  el.log.scrollTop = el.log.scrollHeight;
}

function aviso(msg, tipo) {
  el.alert.hidden = false;
  el.alert.className = `alert ${tipo}`;
  el.alert.textContent = msg;
}

function limparAviso() {
  el.alert.hidden = true;
  el.alert.textContent = '';
}

function formatarBytes(n) {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${(n / 1048576).toFixed(1)} MB`;
}

function formatarSegundos(s) {
  if (s < 60) return `${Math.round(s)}s`;
  return `${Math.floor(s / 60)}min ${Math.round(s % 60)}s`;
}

/** Converte '1-3,5,7-9' em lista de índices 0-based válidos. */
function parsePaginas(texto, total) {
  const indices = new Set();
  for (let parte of texto.split(',')) {
    parte = parte.trim();
    if (!parte) continue;
    let ini, fim;
    if (parte.includes('-')) {
      const [a, b] = parte.split('-', 2);
      ini = Number(a.trim());
      fim = Number(b.trim());
    } else {
      ini = fim = Number(parte);
    }
    if (!Number.isInteger(ini) || !Number.isInteger(fim)) {
      throw new Error(`Trecho inválido em "${texto}": "${parte}"`);
    }
    if (fim < ini) [ini, fim] = [fim, ini];
    for (let i = ini; i <= fim; i++) indices.add(i - 1);
  }
  const validos = [...indices].filter((i) => i >= 0 && i < total).sort((a, b) => a - b);
  if (!validos.length) {
    throw new Error(`Nenhuma página válida em "${texto}" (o PDF tem ${total}).`);
  }
  return validos;
}

/** Devolve o corpo base64 de um data URL, sem o prefixo "data:". */
function corpoBase64(dataUrl) {
  return dataUrl.slice('data:'.length);
}

/*
 * Cede o controle ao navegador para que a barra de progresso seja pintada.
 * Usa setTimeout e não requestAnimationFrame: em abas ocultas o rAF é
 * suspenso, o que travaria a conversão se o usuário trocasse de aba.
 */
const respirar = () => new Promise((r) => setTimeout(r, 0));

// ── Estado da interface ──────────────────────────────────────────────────────

function atualizarZoom() {
  const z = Number(el.zoom.value);
  el.zoomOut.textContent = `${z.toFixed(1).replace('.', ',')}× · ${Math.round(z * 72)} dpi`;
  el.zoomHelp.textContent = z >= 4
    ? 'Muito alto: pode estourar a memória do navegador em PDFs longos.'
    : 'Resolução de cada slide. Acima de 3× o arquivo cresce rápido.';
}

function atualizarFormato() {
  el.qualidadeField.hidden = el.formato.value !== 'image/jpeg';
}

function atualizarQualidade() {
  el.qualidadeOut.textContent = `${el.qualidade.value}%`;
}

function mostrarProgresso(feitos, total, inicio) {
  const frac = total ? feitos / total : 0;
  el.barFill.style.width = `${(frac * 100).toFixed(1)}%`;
  el.progressLabel.textContent = `Renderizando página ${feitos} de ${total}`;
  if (feitos > 0 && feitos < total) {
    const decorrido = (performance.now() - inicio) / 1000;
    const eta = (decorrido / feitos) * (total - feitos);
    el.progressEta.textContent = `faltam ~${formatarSegundos(eta)}`;
  } else {
    el.progressEta.textContent = '';
  }
}

function travarInterface(travado) {
  rodando = travado;
  el.runBtn.disabled = travado;
  el.cancelBtn.hidden = !travado;
  el.clearBtn.disabled = travado;
  el.drop.style.pointerEvents = travado ? 'none' : '';
  for (const c of el.options.querySelectorAll('input, select')) c.disabled = travado;
}

function limparArquivo() {
  if (pdfDoc) { pdfDoc.destroy(); pdfDoc = null; }
  el.file.value = '';
  el.fileCard.hidden = true;
  el.options.hidden = true;
  el.actions.hidden = true;
  el.progressBox.hidden = true;
  el.drop.hidden = false;
  limparAviso();
}

// ── Carregamento do PDF ──────────────────────────────────────────────────────

async function carregarPDF(file) {
  limparAviso();

  if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
    aviso(`O arquivo não é um PDF: ${file.name}`, 'err');
    return;
  }

  try {
    log(`Abrindo PDF: ${file.name}`);
    const buffer = await file.arrayBuffer();

    if (pdfDoc) pdfDoc.destroy();
    pdfDoc = await pdfjsLib.getDocument({ data: buffer }).promise;
    pdfNome = file.name.replace(/\.pdf$/i, '');

    const primeira = await pdfDoc.getPage(1);
    const vp = primeira.getViewport({ scale: 1 });
    const proporcao = vp.width / vp.height;
    primeira.cleanup();

    el.fileName.textContent = file.name;
    el.metaPages.textContent = String(pdfDoc.numPages);
    el.metaSize.textContent = formatarBytes(file.size);
    el.metaRatio.textContent = `${proporcao.toFixed(3)} (${Math.round(vp.width)}×${Math.round(vp.height)} pt)`;
    el.saida.value = pdfNome;
    el.paginas.placeholder = `todas (1-${pdfDoc.numPages})`;

    el.drop.hidden = true;
    el.fileCard.hidden = false;
    el.options.hidden = false;
    el.actions.hidden = false;
    el.progressBox.hidden = true;

    log(`Total de páginas: ${pdfDoc.numPages}`);
  } catch (e) {
    if (e && e.name === 'PasswordException') {
      aviso('Este PDF é protegido por senha. Remova a proteção antes de converter.', 'err');
    } else {
      aviso(`Não foi possível ler o PDF: ${e.message || e}`, 'err');
    }
    log(`ERRO ao abrir: ${e.message || e}`);
  }
}

// ── Conversão ────────────────────────────────────────────────────────────────

async function converter() {
  if (!pdfDoc || rodando) return;

  limparAviso();
  cancelado = false;

  const total = pdfDoc.numPages;
  const zoom = Number(el.zoom.value);
  const mime = el.formato.value;
  const qualidade = Number(el.qualidade.value) / 100;
  const nomeSaida = (el.saida.value.trim() || pdfNome || 'saida') + '.pptx';

  let indices;
  try {
    indices = el.paginas.value.trim()
      ? parsePaginas(el.paginas.value.trim(), total)
      : Array.from({ length: total }, (_, i) => i);
  } catch (e) {
    aviso(e.message, 'err');
    return;
  }

  travarInterface(true);
  el.progressBox.hidden = false;
  el.barFill.classList.remove('done');
  mostrarProgresso(0, indices.length, 0);
  el.progressLabel.textContent = 'Preparando…';
  log(`Páginas a exportar: ${indices.length} · zoom ${zoom}× · ${mime.split('/')[1].toUpperCase()}`);

  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d', { alpha: false });
  const inicio = performance.now();

  try {
    // Tamanho do slide segue a proporção da primeira página selecionada.
    const pagRef = await pdfDoc.getPage(indices[0] + 1);
    const vpRef = pagRef.getViewport({ scale: 1 });
    const proporcao = vpRef.width / vpRef.height;
    pagRef.cleanup();

    let alturaPol = ALTURA_POL;
    let larguraPol = ALTURA_POL * proporcao;
    if (larguraPol > MAX_POL) {
      larguraPol = MAX_POL;
      alturaPol = MAX_POL / proporcao;
      log(`Slide muito largo; reduzido para ${larguraPol}×${alturaPol.toFixed(2)} pol.`);
    }

    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: 'PDF_ORIGINAL', width: larguraPol, height: alturaPol });
    pptx.layout = 'PDF_ORIGINAL';

    let avisouEscala = false;

    for (let pos = 0; pos < indices.length; pos++) {
      if (cancelado) throw new Error('__cancelado__');

      const page = await pdfDoc.getPage(indices[pos] + 1);

      // Reduz a escala se a página estourar o teto de pixels do navegador.
      let escala = zoom;
      const base = page.getViewport({ scale: 1 });
      const area = base.width * base.height * escala * escala;
      if (area > MAX_PIXELS) {
        escala = escala * Math.sqrt(MAX_PIXELS / area);
        if (!avisouEscala) {
          log(`Zoom reduzido para ${escala.toFixed(2)}× nesta página: o tamanho pedido excede o limite do navegador.`);
          avisouEscala = true;
        }
      }

      const viewport = page.getViewport({ scale: escala });
      canvas.width = Math.max(1, Math.floor(viewport.width));
      canvas.height = Math.max(1, Math.floor(viewport.height));

      // PDFs podem ter fundo transparente; JPEG não tem canal alfa.
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      /*
       * intent 'print' é obrigatório aqui: no modo padrão o PDF.js agenda
       * cada passo da renderização com requestAnimationFrame, que o navegador
       * suspende em abas de fundo — a conversão travaria se o usuário
       * trocasse de aba. Com 'print' o agendamento vira microtask, e a
       * aparência é a mesma que o PDF teria impresso.
       */
      await page.render({ canvasContext: ctx, viewport, intent: 'print' }).promise;

      const dataUrl = mime === 'image/jpeg'
        ? canvas.toDataURL(mime, qualidade)
        : canvas.toDataURL(mime);

      page.cleanup();

      const slide = pptx.addSlide();
      slide.addImage({
        data: corpoBase64(dataUrl),
        x: 0, y: 0, w: larguraPol, h: alturaPol,
      });

      mostrarProgresso(pos + 1, indices.length, inicio);
      await respirar();
    }

    if (cancelado) throw new Error('__cancelado__');

    el.progressLabel.textContent = 'Montando o arquivo .pptx…';
    el.progressEta.textContent = '';
    await respirar();

    const blob = await pptx.write({ outputType: 'blob' });
    const segundos = (performance.now() - inicio) / 1000;

    baixar(blob, nomeSaida);

    el.barFill.style.width = '100%';
    el.barFill.classList.add('done');
    el.progressLabel.textContent = `Pronto — ${indices.length} slides, ${formatarBytes(blob.size)}`;
    aviso(`${nomeSaida} foi baixado. Se nada aparecer, verifique se o navegador bloqueou o download.`, 'ok');
    log(`Concluído em ${segundos.toFixed(1)}s → ${nomeSaida} (${formatarBytes(blob.size)})`);
  } catch (e) {
    if (e.message === '__cancelado__') {
      el.progressLabel.textContent = 'Cancelado.';
      el.progressEta.textContent = '';
      log('Conversão cancelada pelo usuário.');
    } else {
      aviso(`Falha na conversão: ${e.message || e}`, 'err');
      log(`ERRO: ${e.message || e}`);
    }
  } finally {
    canvas.width = canvas.height = 0;  // libera a memória do canvas
    travarInterface(false);
  }
}

function baixar(blob, nome) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = nome;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

// ── Eventos ──────────────────────────────────────────────────────────────────

el.file.addEventListener('change', () => {
  if (el.file.files[0]) carregarPDF(el.file.files[0]);
});

['dragenter', 'dragover'].forEach((ev) =>
  el.drop.addEventListener(ev, (e) => {
    e.preventDefault();
    el.drop.classList.add('over');
  })
);

['dragleave', 'drop'].forEach((ev) =>
  el.drop.addEventListener(ev, (e) => {
    e.preventDefault();
    el.drop.classList.remove('over');
  })
);

el.drop.addEventListener('drop', (e) => {
  const f = e.dataTransfer.files[0];
  if (f) carregarPDF(f);
});

// Impede que soltar o arquivo fora da área faça o navegador abrir o PDF.
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => e.preventDefault());

el.zoom.addEventListener('input', atualizarZoom);
el.qualidade.addEventListener('input', atualizarQualidade);
el.formato.addEventListener('change', atualizarFormato);
el.runBtn.addEventListener('click', converter);
el.cancelBtn.addEventListener('click', () => { cancelado = true; });
el.clearBtn.addEventListener('click', limparArquivo);

el.saida.addEventListener('input', () => {
  el.saida.value = el.saida.value.replace(/\.pptx$/i, '');
});

atualizarZoom();
atualizarQualidade();
atualizarFormato();
