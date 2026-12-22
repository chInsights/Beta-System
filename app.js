let rawRows = [];
let sapByOrder = new Map();
let sapByMaterial = new Map();
let availableDates = [];
let currentTab = 'todas';
let lastUploadedSignature = '';
let lastSapSignature = '';
let renderDebounceTimer = null;
let ultimoSyncPlano = '—';
let ultimoSyncSap = '—';

let manualObsMap = {};
const LOCAL_OBS_STORAGE_KEY = 'pcp_escolha_obs_manuais_v1';

const columnFilters = new Map();
let activeFilterCol = null;
let popoverDraftValues = new Set();
let popoverOptionsCache = [];

const COLUMN_LABELS = {
  status: 'Status',
  maq: 'MAQ',
  art: 'ART',
  inicio: 'Início Data',
  fim: 'Fim Data',
  ordem: 'Ordem',
  skuDesc: 'SKU + Descrição',
  classe: 'Classe',
  tipo: 'Tipo',
  progPeriodo: 'Prog. Período (DZ)',
  totalOrdem: 'Total Ordem (CX/PL)',
  realSap: 'Real. SAP',
  pendente: 'Pendente',
  pctOrdem: '% Ordem',
  obs: 'OBS'
};

function carregarObsLocal() {
  try {
    const raw = localStorage.getItem(LOCAL_OBS_STORAGE_KEY);
    if (raw) manualObsMap = JSON.parse(raw) || {};
  } catch (_) {
    manualObsMap = {};
  }
}

function salvarObsLocal() {
  try {
    localStorage.setItem(LOCAL_OBS_STORAGE_KEY, JSON.stringify(manualObsMap));
  } catch (_) {}
}

function getRowObsKey(row) {
  return [
    String(row.local || '').trim(),
    String(row.maq || '').trim(),
    String(row.ordem || '').trim(),
    String(row.sku || '').trim(),
    String(row.rowIndex || '').trim()
  ].join('|');
}

function getRowObsTexto(row) {
  const key = getRowObsKey(row);
  if (Object.prototype.hasOwnProperty.call(manualObsMap, key)) {
    return manualObsMap[key] || '';
  }
  return row.obs || '';
}

async function atualizarObservacaoLinha(encodedKey, novoTexto) {
  const key = decodeURIComponent(encodedKey);
  const limpo = String(novoTexto || '').trim();

  if (limpo) {
    manualObsMap[key] = limpo;
  } else {
    delete manualObsMap[key];
  }
  salvarObsLocal();

  rawRows.forEach(r => {
    if (getRowObsKey(r) === key) {
      r.obs = limpo;
    }
  });

  atualizarPainelAnalitico();

  if (window.FirebaseSync && typeof window.FirebaseSync.salvarObservacaoManualNoFirestore === 'function') {
    await window.FirebaseSync.salvarObservacaoManualNoFirestore(key, limpo);
  }
}

function setPlanoStatus(msg, statusTexto = null) {
  const meta = document.getElementById('planoCloudMeta');
  if (meta) meta.textContent = msg;
  const st = document.getElementById('planoStatus');
  if (st && statusTexto) st.textContent = statusTexto;
}

function setSapStatus(msg, statusTexto = null) {
  const meta = document.getElementById('sapCloudMeta');
  if (meta) meta.textContent = msg;
  const st = document.getElementById('sapStatus');
  if (st && statusTexto) st.textContent = statusTexto;
}

function abrirSeletor(inputId) {
  if (inputId === 'inputPlano') {
    setPlanoStatus("Abrindo seletor de arquivo...", "Selecionar");
  } else if (inputId === 'inputSap') {
    setSapStatus("Abrindo seletor de arquivo...", "Selecionar");
  }
  const inp = document.getElementById(inputId);
  if (inp) inp.click();
}

function setupDragAndDrop(cardId, handlerFn) {
  const card = document.getElementById(cardId);
  if (!card) return;
  card.addEventListener('dragover', (e) => {
    e.preventDefault();
    e.stopPropagation();
    card.classList.add('dragover');
  });
  card.addEventListener('dragleave', (e) => {
    e.preventDefault();
    e.stopPropagation();
    card.classList.remove('dragover');
  });
  card.addEventListener('drop', (e) => {
    e.preventDefault();
    e.stopPropagation();
    card.classList.remove('dragover');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
      handlerFn(e.dataTransfer.files[0]);
    }
  });
}

setupDragAndDrop('cardPlano', processarArquivoPlano);
setupDragAndDrop('cardSap', processarArquivoSap);

document.getElementById('inputPlano').addEventListener('change', (e) => {
  if (e.target.files && e.target.files[0]) {
    const arq = e.target.files[0];
    e.target.value = '';
    processarArquivoPlano(arq);
  }
});

document.getElementById('inputSap').addEventListener('change', (e) => {
  if (e.target.files && e.target.files[0]) {
    const arq = e.target.files[0];
    e.target.value = '';
    processarArquivoSap(arq);
  }
});

const searchInput = document.getElementById('searchInput');
const btnClearSearch = document.getElementById('btnClearSearch');
const quickOrderInput = document.getElementById('quickOrderInput');
const btnClearQuickOrder = document.getElementById('btnClearQuickOrder');

function agendarRender() {
  clearTimeout(renderDebounceTimer);
  renderDebounceTimer = setTimeout(renderTable, 120);
}

searchInput.addEventListener('input', () => {
  btnClearSearch.style.display = searchInput.value.trim() ? 'inline-block' : 'none';
  agendarRender();
});

if (quickOrderInput) {
  quickOrderInput.addEventListener('input', () => {
    btnClearQuickOrder.style.display = quickOrderInput.value.trim() ? 'inline-block' : 'none';
    agendarRender();
  });
}

function limparBusca() {
  searchInput.value = '';
  btnClearSearch.style.display = 'none';
  searchInput.focus();
  renderTable();
}

function limparBuscaRapida() {
  if (!quickOrderInput) return;
  quickOrderInput.value = '';
  btnClearQuickOrder.style.display = 'none';
  quickOrderInput.focus();
  renderTable();
}

document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    currentTab = btn.dataset.tab;
    renderTable();
  });
});

function inferYearForMonth(monthNum) {
  const now = new Date();
  let year = now.getFullYear();
  const currentMonth = now.getMonth() + 1;
  if (currentMonth === 12 && monthNum === 1) year += 1;
  else if (currentMonth === 1 && monthNum === 12) year -= 1;
  return year;
}

function parseExcelDate(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number' && val > 20000 && val < 90000) {
    const utcDays = Math.floor(val - 25569);
    const dateObj = new Date(utcDays * 86400 * 1000);
    return dateObj.toISOString().split('T')[0];
  }
  const str = String(val).trim();
  const numAsStr = Number(str);
  if (!isNaN(numAsStr) && numAsStr > 20000 && numAsStr < 90000) {
    const utcDays = Math.floor(numAsStr - 25569);
    const dateObj = new Date(utcDays * 86400 * 1000);
    return dateObj.toISOString().split('T')[0];
  }
  const brMatch = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (brMatch) {
    return `${brMatch[3]}-${brMatch[2].padStart(2, '0')}-${brMatch[1].padStart(2, '0')}`;
  }
  const brShort = str.match(/^(\d{1,2})\/(\d{1,2})$/);
  if (brShort) {
    const monthNum = parseInt(brShort[2], 10);
    const year = inferYearForMonth(monthNum);
    return `${year}-${brShort[2].padStart(2, '0')}-${brShort[1].padStart(2, '0')}`;
  }
  const meses = { jan:'01', fev:'02', mar:'03', abr:'04', mai:'05', jun:'06', jul:'07', ago:'08', set:'09', out:'10', nov:'11', dez:'12' };
  const ptMatch = str.toLowerCase().match(/^(\d{1,2})[-\/.]([a-z]{3})$/);
  if (ptMatch && meses[ptMatch[2]]) {
    const monthNum = parseInt(meses[ptMatch[2]], 10);
    const year = inferYearForMonth(monthNum);
    return `${year}-${meses[ptMatch[2]]}-${ptMatch[1].padStart(2, '0')}`;
  }
  return null;
}

function formatDateBR(iso) {
  if (!iso || iso === 'SEM_DATA') return '—';
  const [, m, d] = iso.split('-');
  return `${d}/${m}`;
}

function parseNumber(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined) return 0;
  const str = String(val).trim();
  if (str === '-' || str === '') return 0;
  if (str.includes(',') && str.includes('.')) {
    return parseFloat(str.replace(/\./g, '').replace(',', '.')) || 0;
  }
  if (str.includes(',')) {
    return parseFloat(str.replace(',', '.')) || 0;
  }
  if (/^\d{1,3}(\.\d{3})+$/.test(str)) {
    return parseFloat(str.replace(/\./g, '')) || 0;
  }
  return parseFloat(str.replace(/[^\d.-]/g, '')) || 0;
}

function formatQty(val, decimals = 0) {
  return Number(val || 0).toLocaleString('pt-BR', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals
  });
}

function normalizeKey(str) {
  return String(str || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function calcPendente(totalOrdem, realSap) {
  return Math.max(0, Number(totalOrdem || 0) - Number(realSap || 0));
}

function calcularStatusLinha(row) {
  const totalOrdem = Number(row.totalOrdem || 0);
  const realSap = Number(row.realSap || 0);
  const pendente = calcPendente(totalOrdem, realSap);
  const hojeIso = new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().split('T')[0];
  const fimIso = row.fimIso && row.fimIso !== 'SEM_DATA' ? row.fimIso : null;

  if (totalOrdem > 0 && realSap >= totalOrdem) return 'Ordem Concluída';
  if (fimIso && fimIso < hojeIso && pendente > 0) return 'Ordem Encerrada c/ Pendência';
  if (totalOrdem > 0 || Object.keys(row.dailyMap || {}).length > 0 || realSap > 0) return 'Em Andamento';
  return 'Sem Programação';
}

function extrairNumeroAposPl(texto) {
  const str = String(texto || '').trim();
  if (!str) return 0;
  const match = str.match(/\bPL\s*(\d+)/i);
  if (match && match[1]) {
    const num = parseInt(match[1], 10);
    return isNaN(num) ? 0 : num;
  }
  return 0;
}

function converterSapParaDuzias(qtdSap, umSap, row, sapDesc = '') {
  const q = Number(qtdSap || 0);
  if (q <= 0) return 0;

  const um = String(umSap || '').trim().toUpperCase();
  if (um === 'PEC' || um === 'PC') return q / 12;

  const nPl = extrairNumeroAposPl(sapDesc) || extrairNumeroAposPl(row && row.descricao);
  if (nPl > 0) return (q * nPl) / 12;

  const colQ = Number((row && row.pcsCx) || 0);
  return colQ > 0 ? (q * colQ) / 12 : q / 12;
}

function getRowColumnValue(row, colKey) {
  const periodoInfo = getRowPeriodoInfo(row);
  const pendenteVal = calcPendente(row.totalOrdem, row.realSap);
  switch (colKey) {
    case 'status': return row.status || 'Sem Programação';
    case 'maq': return row.maq || '—';
    case 'art': return row.art || '—';
    case 'inicio': return formatDateBR(row.inicioIso);
    case 'fim': return formatDateBR(row.fimIso);
    case 'ordem': return row.ordem || '—';
    case 'skuDesc': return `${row.sku || ''} ${row.descricao || ''}`.trim() || '—';
    case 'classe': return row.classe || '—';
    case 'tipo': return row.tipo || '—';
    case 'progPeriodo': return periodoInfo.somaPeriodoDz > 0 ? formatQty(periodoInfo.somaPeriodoDz, 0) : '—';
    case 'totalOrdem': return formatQty(row.totalOrdem, 0);
    case 'realSap': return formatQty(row.realSap, 0);
    case 'pendente': return formatQty(pendenteVal, 0);
    case 'pctOrdem': return `${row.pctOrdem || 0}%`;
    case 'obs': return getRowObsTexto(row) || '—';
    default: return '';
  }
}

function atualizarIndicadoresFiltrosColunas() {
  document.querySelectorAll('th[data-col] .th-filter-btn').forEach(btn => {
    const colKey = btn.parentElement.dataset.col;
    btn.classList.toggle('filtered', columnFilters.has(colKey));
  });
  const clearBtn = document.getElementById('btnClearColFilters');
  if (clearBtn) clearBtn.classList.toggle('visible', columnFilters.size > 0);
}

function limparFiltrosColunas() {
  columnFilters.clear();
  fecharFiltroColuna();
  renderTable();
}

function fecharFiltroColuna() {
  activeFilterCol = null;
  const pop = document.getElementById('excelFilterPopover');
  if (pop) pop.classList.remove('open');
}

function abrirFiltroColuna(event, colKey) {
  event.stopPropagation();
  const pop = document.getElementById('excelFilterPopover');
  if (!pop) return;

  if (activeFilterCol === colKey && pop.classList.contains('open')) {
    fecharFiltroColuna();
    return;
  }

  activeFilterCol = colKey;

  const baseRows = getBaseTabAndTopFilteredRows();
  const valoresSet = new Set(baseRows.map(r => getRowColumnValue(r, colKey)));
  popoverOptionsCache = Array.from(valoresSet).sort((a, b) =>
    String(a).localeCompare(String(b), 'pt-BR', { numeric: true, sensitivity: 'base' })
  );

  const filtroAtual = columnFilters.get(colKey);
  popoverDraftValues = filtroAtual
    ? new Set(Array.from(filtroAtual).filter(v => valoresSet.has(v)))
    : new Set(popoverOptionsCache);

  document.getElementById('efTitle').textContent = `Filtrar: ${COLUMN_LABELS[colKey] || colKey}`;
  const efSearch = document.getElementById('efSearch');
  efSearch.value = '';
  renderizarListaExcelPopover();

  const rect = event.currentTarget.getBoundingClientRect();
  const popWidth = 270;
  let left = rect.left;
  if (left + popWidth > window.innerWidth - 12) left = Math.max(12, window.innerWidth - popWidth - 12);
  const top = Math.min(rect.bottom + 4, window.innerHeight - 360);

  pop.style.left = `${left}px`;
  pop.style.top = `${Math.max(12, top)}px`;
  pop.classList.add('open');
  efSearch.focus();
}

function renderizarListaExcelPopover() {
  const listEl = document.getElementById('efList');
  const query = normalizeKey(document.getElementById('efSearch').value);
  const visiveis = popoverOptionsCache.filter(v => !query || normalizeKey(v).includes(query));

  if (visiveis.length === 0) {
    listEl.innerHTML = `<div style="padding:10px; font-size:0.76rem; color:var(--text-muted); text-align:center;">Nenhum valor encontrado</div>`;
    return;
  }

  listEl.innerHTML = visiveis.map(v => {
    const checked = popoverDraftValues.has(v) ? 'checked' : '';
    return `
      <label class="ef-item">
        <input type="checkbox" data-val="${escapeHtml(v)}" ${checked} onchange="toggleItemExcelPopover(this)" />
        <span class="ef-item-label" title="${escapeHtml(v)}">${escapeHtml(v)}</span>
      </label>
    `;
  }).join('');
}

function filtrarListaExcelPopover() {
  renderizarListaExcelPopover();
}

function toggleItemExcelPopover(checkbox) {
  const val = checkbox.dataset.val;
  if (checkbox.checked) popoverDraftValues.add(val);
  else popoverDraftValues.delete(val);
}

function efSelecionarVisiveis(marcar) {
  const query = normalizeKey(document.getElementById('efSearch').value);
  popoverOptionsCache.forEach(v => {
    if (!query || normalizeKey(v).includes(query)) {
      if (marcar) popoverDraftValues.add(v);
      else popoverDraftValues.delete(v);
    }
  });
  renderizarListaExcelPopover();
}

function efResetColunaAtual() {
  if (!activeFilterCol) return;
  columnFilters.delete(activeFilterCol);
  fecharFiltroColuna();
  renderTable();
}

function efAplicarColunaAtual() {
  if (!activeFilterCol) return;
  if (popoverDraftValues.size === popoverOptionsCache.length) columnFilters.delete(activeFilterCol);
  else columnFilters.set(activeFilterCol, new Set(popoverDraftValues));
  fecharFiltroColuna();
  renderTable();
}

document.addEventListener('click', (e) => {
  const pop = document.getElementById('excelFilterPopover');
  if (!pop || !pop.classList.contains('open')) return;
  if (!pop.contains(e.target) && !e.target.closest('.th-filter-btn')) fecharFiltroColuna();
});

function processarArquivoPlano(file) {
  if (typeof XLSX === 'undefined') {
    alert('Biblioteca SheetJS (XLSX) não carregou.');
    setPlanoStatus("Erro: SheetJS não carregou.", "Erro");
    return;
  }

  setPlanoStatus(`Lendo arquivo "${file.name}"...`, "Lendo...");
  const reader = new FileReader();
  reader.onerror = () => setPlanoStatus("Erro ao ler o arquivo no navegador.", "Erro");
  reader.onload = (evt) => {
    setTimeout(() => {
      try {
        const buffer = evt.target.result;
        const metaWb = XLSX.read(buffer, { type: 'array', bookSheets: true });
        const sheetNames = metaWb.SheetNames || [];
        const sheetName = sheetNames.find(n => normalizeKey(n).includes('programacao fornos'))
          || sheetNames.find(n => normalizeKey(n).includes('forno'))
          || sheetNames[0];

        setPlanoStatus(`Extraindo guia "${sheetName}"...`, "Lendo...");
        const wb = XLSX.read(buffer, { type: 'array', sheets: [sheetName] });
        const ws = wb.Sheets[sheetName];
        const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

        const headerIdx = matrix.findIndex(row =>
          row.some(cell => normalizeKey(cell) === 'local') &&
          row.some(cell => normalizeKey(cell) === 'sku')
        );

        if (headerIdx === -1) {
          alert('Não encontrei os cabeçalhos "LOCAL" e "SKU" na guia "' + sheetName + '".');
          setPlanoStatus(`Cabeçalhos LOCAL/SKU não encontrados em "${sheetName}".`, "Erro");
          return;
        }

        const rawHeaders = matrix[headerIdx];
        const headers = rawHeaders.map(h => normalizeKey(h));

        const col = {
          local: headers.findIndex(h => h === 'local'),
          maq: headers.findIndex(h => h === 'maq'),
          art: headers.findIndex(h => h === 'art.' || h === 'art'),
          inicio: headers.findIndex(h => h === 'inicio'),
          fim: headers.findIndex(h => h === 'fim'),
          ordem: headers.findIndex(h => h === 'ordem'),
          sku: headers.findIndex(h => h === 'sku'),
          descricao: headers.findIndex(h => h === 'descricao'),
          classe: headers.findIndex(h => h === 'classe'),
          tipo: headers.findIndex(h => h === 'tipo'),
          pcsCx: headers.findIndex(h => h === 'pcs/cx' || h.includes('pcs/cx')),
          uniBasica: headers.findIndex(h => h.includes('uni basica')),
          pcUm: headers.findIndex(h => h === 'pc um' || h.includes('pc um')),
          totalCxPl: headers.findIndex(h => h.includes('total programado cx') || h.includes('total programado cx/pl')),
          totalDzs: headers.findIndex(h => h.includes('total programado dz')),
          obs: headers.findIndex(h => h === 'obs')
        };

        const idxPcsCx = col.pcsCx >= 0 ? col.pcsCx : 16;
        const idxUniBasica = col.uniBasica >= 0 ? col.uniBasica : 17;
        const idxPcUm = col.pcUm >= 0 ? col.pcUm : 18;

        const dayCols = [];
        for (let c = 0; c < rawHeaders.length; c++) {
          const iso = parseExcelDate(rawHeaders[c]);
          if (iso && c !== col.inicio && c !== col.fim) dayCols.push({ colIdx: c, dataIso: iso });
        }

        const dateSet = new Set(dayCols.map(d => d.dataIso));
        const parsedRows = [];

        for (let i = headerIdx + 1; i < matrix.length; i++) {
          const r = matrix[i];
          const sku = String(r[col.sku] || '').trim();
          const descricao = String(r[col.descricao] || '').trim();
          const local = String(r[col.local] || '').trim();

          if (!sku && !descricao) continue;
          if (!local && !sku) continue;

          const maq = String(r[col.maq] || '').trim();
          const art = String(r[col.art] || '').trim();
          const inicioIso = parseExcelDate(r[col.inicio]) || 'SEM_DATA';
          const fimIso = parseExcelDate(r[col.fim]) || 'SEM_DATA';
          if (inicioIso !== 'SEM_DATA') dateSet.add(inicioIso);
          if (fimIso !== 'SEM_DATA') dateSet.add(fimIso);

          const ordem = String(r[col.ordem] || '').trim();
          const classe = String(r[col.classe] || '').trim().toUpperCase();
          const tipo = String(r[col.tipo] || '').trim().toUpperCase();
          const pcsCx = parseNumber(r[idxPcsCx]);
          const uniBasica = String(r[idxUniBasica] || '').trim().toUpperCase();
          const pcUm = parseNumber(r[idxPcUm]);
          const pecasPl = extrairNumeroAposPl(descricao);
          const totalOrdem = col.totalCxPl >= 0 ? parseNumber(r[col.totalCxPl]) : 0;
          const totalDzs = col.totalDzs >= 0 ? parseNumber(r[col.totalDzs]) : 0;
          const obs = col.obs >= 0 ? String(r[col.obs] || '').trim() : '';

          const dailyMap = {};
          dayCols.forEach(dc => {
            const val = parseNumber(r[dc.colIdx]);
            if (val > 0) dailyMap[dc.dataIso] = val;
          });

          const rowObj = {
            rowIndex: i + 1, local, maq, art, inicioIso, fimIso, ordem, sku, descricao,
            classe, tipo, pcsCx, uniBasica, pcUm, pecasPl, totalOrdem, totalDzs,
            realSap: 0, realSapDz: 0, pendente: calcPendente(totalOrdem, 0),
            pctOrdem: 0, status: 'Sem Programação', foraDoProgramado: false, obs, dailyMap
          };
          rowObj.periodoInfo = computeRowPeriodoInfo(rowObj);
          rowObj.status = calcularStatusLinha(rowObj);
          parsedRows.push(rowObj);
        }

        rawRows = parsedRows;
        availableDates = Array.from(dateSet).sort();

        document.getElementById('cardPlano').classList.add('loaded');
        document.getElementById('planoFileName').textContent = `${file.name} • Guia "${sheetName}" (${rawRows.length} itens)`;
        document.getElementById('planoStatus').textContent = 'Carregado ✓';

        recalcularCruzamentoSap();
        popularFiltrosDinamicos();
        updateKpisAndCounts();
        renderTable();

        const assinatura = `${file.name}_${file.size}_${parsedRows.length}`;
        if (assinatura !== lastUploadedSignature) {
          lastUploadedSignature = assinatura;
          setPlanoStatus(`Carregado (${rawRows.length} itens).`, 'Carregado ✓');
          if (window.FirebaseSync) window.FirebaseSync.salvarPlanoNoFirestore(file.name, sheetName, rawRows);
        } else {
          setPlanoStatus(`Carregado (${rawRows.length} itens).`, 'Carregado ✓');
        }
      } catch (err) {
        console.error(err);
        alert('Erro ao ler a planilha: ' + err.message);
        setPlanoStatus("Erro ao processar: " + err.message, "Erro");
      }
    }, 30);
  };
  reader.readAsArrayBuffer(file);
}

function processarArquivoSap(file) {
  if (typeof XLSX === 'undefined') {
    alert('Biblioteca SheetJS (XLSX) não carregou.');
    setSapStatus("Erro: SheetJS não carregou.", "Erro");
    return;
  }

  setSapStatus(`Lendo COOIS "${file.name}"...`, "Lendo...");
  const reader = new FileReader();
  reader.onerror = () => setSapStatus("Erro ao ler o arquivo COOIS.", "Erro");
  reader.onload = (evt) => {
    setTimeout(() => {
      try {
        const buffer = evt.target.result;
        const wb = XLSX.read(buffer, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

        if (!matrix || matrix.length < 2) {
          alert('Planilha COOIS vazia ou sem linhas.');
          setSapStatus("Arquivo vazio.", "Erro");
          return;
        }

        const orderIdx = 1, matIdx = 3, descIdx = 5, qtdIdx = 14, umIdx = 15;
        const planSkus = new Set((rawRows || []).map(r => String(r.sku || '').trim()).filter(Boolean));
        const hasPlanLoaded = rawRows && rawRows.length > 0;

        const newByOrder = new Map();
        const newByMat = new Map();
        const entriesArr = [];
        let ignoradosForaDoPlano = 0;

        for (let i = 1; i < matrix.length; i++) {
          const r = matrix[i];
          const ordem = String(r[orderIdx] || '').trim();
          const material = String(r[matIdx] || '').trim();
          const descricao = String(r[descIdx] || '').trim();
          const qtdBoa = parseNumber(r[qtdIdx]);
          const um = String(r[umIdx] || '').trim().toUpperCase();

          if (!ordem && !material) continue;
          if (hasPlanLoaded && material && !planSkus.has(material)) {
            ignoradosForaDoPlano++;
            continue;
          }

          const itemObj = { ordem, material, descricao, qtdBoa, um };
          entriesArr.push(itemObj);
          if (ordem) {
            if (!newByOrder.has(ordem)) newByOrder.set(ordem, []);
            newByOrder.get(ordem).push(itemObj);
          }
          if (material) {
            if (!newByMat.has(material)) newByMat.set(material, []);
            newByMat.get(material).push(itemObj);
          }
        }

        sapByOrder = newByOrder;
        sapByMaterial = newByMat;

        document.getElementById('cardSap').classList.add('loaded');
        document.getElementById('sapFileName').textContent = `${file.name} (${entriesArr.length} itens no plano • ${ignoradosForaDoPlano} fora)`;
        document.getElementById('sapStatus').textContent = 'Carregado ✓';

        recalcularCruzamentoSap();
        updateKpisAndCounts();
        renderTable();

        const assinatura = `${file.name}_${file.size}_${entriesArr.length}_${ignoradosForaDoPlano}`;
        if (assinatura !== lastSapSignature) {
          lastSapSignature = assinatura;
          setSapStatus(`COOIS filtrado (${entriesArr.length} itens da planilha).`, 'Carregado ✓');
          if (window.FirebaseSync) window.FirebaseSync.salvarSapNoFirestore(file.name, entriesArr);
        } else {
          setSapStatus(`COOIS filtrado (${entriesArr.length} itens da planilha).`, 'Carregado ✓');
        }
      } catch (err) {
        console.error(err);
        alert('Erro ao ler o relatório COOIS: ' + err.message);
        setSapStatus("Erro ao processar: " + err.message, "Erro");
      }
    }, 30);
  };
  reader.readAsArrayBuffer(file);
}

function recalcularCruzamentoSap() {
  if (!rawRows || rawRows.length === 0) return;

  const countBySku = new Map();
  rawRows.forEach(r => {
    if (r.sku) countBySku.set(r.sku, (countBySku.get(r.sku) || 0) + 1);
  });

  rawRows.forEach(r => {
    let realSap = 0, realSapDz = 0;
    const matches = r.sku ? (sapByMaterial.get(r.sku) || []) : [];
    const div = r.sku ? (countBySku.get(r.sku) || 1) : 1;

    matches.forEach(item => {
      const shareQtd = item.qtdBoa / div;
      realSap += shareQtd;
      realSapDz += converterSapParaDuzias(shareQtd, item.um, r, item.descricao);
    });

    r.realSap = realSap;
    r.realSapDz = realSapDz;
    r.pendente = calcPendente(r.totalOrdem, realSap);
    r.pctOrdem = r.totalOrdem > 0 ? Math.min(100, Math.round((realSap / r.totalOrdem) * 100)) : 0;

    const progZero = (r.totalOrdem || 0) <= 0 && (r.totalDzs || 0) <= 0;
    const saiuAcima = (r.totalOrdem > 0 && realSap > r.totalOrdem);
    r.foraDoProgramado = r.classe === 'SEMI' && ((progZero && realSap > 0) || saiuAcima);
    r.status = calcularStatusLinha(r);
  });
}

function computeRowPeriodoInfo(row) {
  const entries = Object.entries(row.dailyMap || {}).sort((a, b) => a[0].localeCompare(b[0]));
  let startIso = row.inicioIso && row.inicioIso !== 'SEM_DATA' ? row.inicioIso : null;
  let endIso = row.fimIso && row.fimIso !== 'SEM_DATA' ? row.fimIso : null;

  if (!startIso && entries.length > 0) startIso = entries[0][0];
  if (!endIso && entries.length > 0) endIso = entries[entries.length - 1][0];
  if (startIso && endIso && startIso > endIso) {
    const tmp = startIso;
    startIso = endIso;
    endIso = tmp;
  }

  let somaPeriodoDz = 0;
  entries.forEach(([iso, qtd]) => {
    const dentroInicio = !startIso || iso >= startIso;
    const dentroFim = !endIso || iso <= endIso;
    if (dentroInicio && dentroFim) somaPeriodoDz += qtd;
  });

  if (somaPeriodoDz === 0 && entries.length > 0 && !startIso && !endIso) {
    somaPeriodoDz = entries.reduce((acc, [, v]) => acc + v, 0);
  }

  const labelPeriodo = (startIso && endIso) ? `${formatDateBR(startIso)} a ${formatDateBR(endIso)}` : 'Período inteiro';
  return { somaPeriodoDz, labelPeriodo, startIso, endIso };
}

function getRowPeriodoInfo(row) {
  return row.periodoInfo || computeRowPeriodoInfo(row);
}

function rowCoversDate(row, targetIso) {
  if (!targetIso || targetIso === 'TODAS') return true;
  const pInfo = getRowPeriodoInfo(row);
  if (pInfo.startIso && pInfo.endIso) return targetIso >= pInfo.startIso && targetIso <= pInfo.endIso;
  if (pInfo.startIso) return targetIso >= pInfo.startIso;
  if (pInfo.endIso) return targetIso <= pInfo.endIso;
  return Boolean(row.dailyMap && row.dailyMap[targetIso] > 0);
}

function popularFiltrosDinamicos() {
  const tipos = Array.from(new Set(rawRows.map(r => r.tipo).filter(Boolean))).sort();
  const selTipo = document.getElementById('filterTipo');
  if (selTipo && tipos.length > 0) {
    selTipo.innerHTML = `<option value="TODOS">Tipo: Todos</option>` +
      tipos.map(t => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join('');
  }

  const selData = document.getElementById('filterDataDia');
  if (selData) {
    const atual = selData.value || 'TODAS';
    selData.innerHTML = `<option value="TODAS">Data: Todas</option>` +
      availableDates.map(iso => `<option value="${iso}">${formatDateBR(iso)}</option>`).join('');
    selData.value = Array.from(selData.options).some(o => o.value === atual) ? atual : 'TODAS';
  }
}

function updateKpisAndCounts() {
  const semiRows = rawRows.filter(r => r.classe === 'SEMI');
  const acabRows = rawRows.filter(r => r.classe === 'ACAB');
  const foraProgRows = rawRows.filter(r => r.foraDoProgramado);

  document.getElementById('kpiSemiPl').textContent = `${formatQty(semiRows.reduce((a, r) => a + r.totalOrdem, 0), 0)} pl`;
  document.getElementById('kpiSemiPlSub').textContent = `${semiRows.length} itens Semi-Acabado`;

  document.getElementById('kpiAcabCx').textContent = `${formatQty(acabRows.reduce((a, r) => a + r.totalOrdem, 0), 0)} cx`;
  document.getElementById('kpiAcabCxSub').textContent = `${acabRows.length} itens Acabado`;

  document.getElementById('kpiSemiDz').textContent = `${formatQty(semiRows.reduce((a, r) => a + r.totalDzs, 0), 0)} dz`;
  document.getElementById('kpiAcabDz').textContent = `${formatQty(acabRows.reduce((a, r) => a + r.totalDzs, 0), 0)} dz`;

  document.getElementById('kpiRealSemiDz').textContent = `${formatQty(semiRows.reduce((a, r) => a + (r.realSapDz || 0), 0), 0)} dz`;
  document.getElementById('kpiRealAcabDz').textContent = `${formatQty(acabRows.reduce((a, r) => a + (r.realSapDz || 0), 0), 0)} dz`;

  document.getElementById('kpiForaProgDz').textContent = `${formatQty(foraProgRows.reduce((a, r) => a + (r.realSapDz || 0), 0), 0)} dz`;
  document.getElementById('kpiForaProgDzSub').textContent = `${foraProgRows.length} itens fora do programado`;

  document.getElementById('cntTodas').textContent = rawRows.length;
  document.getElementById('cntAcab').textContent = acabRows.length;
  document.getElementById('cntSemi').textContent = semiRows.length;
  document.getElementById('cntForaProg').textContent = foraProgRows.length;
}

function atualizarPainelAnalitico(lista = null) {
  const rows = lista || getFilteredRows();
  const acab = rows.filter(r => r.classe === 'ACAB');
  const semi = rows.filter(r => r.classe === 'SEMI');

  const progAcabDz = acab.reduce((a, r) => a + (r.totalDzs || 0), 0);
  const realAcabDz = acab.reduce((a, r) => a + (r.realSapDz || 0), 0);
  const pctAcab = progAcabDz > 0 ? Math.round((realAcabDz / progAcabDz) * 100) : 0;

  const progSemiDz = semi.reduce((a, r) => a + (r.totalDzs || 0), 0);
  const realSemiDz = semi.reduce((a, r) => a + (r.realSapDz || 0), 0);
  const pctSemi = progSemiDz > 0 ? Math.round((realSemiDz / progSemiDz) * 100) : 0;

  const concluidas = rows.filter(r => r.status === 'Ordem Concluída').length;
  const encerradasPend = rows.filter(r => r.status === 'Ordem Encerrada c/ Pendência');
  const pctConclusao = rows.length > 0 ? Math.round((concluidas / rows.length) * 100) : 0;

  const criticos = rows.filter(r => r.status === 'Ordem Encerrada c/ Pendência' || r.foraDoProgramado);
  const criticosComObs = criticos.filter(r => Boolean(getRowObsTexto(r).trim())).length;
  const pctObs = criticos.length > 0 ? Math.round((criticosComObs / criticos.length) * 100) : 100;

  const setText = (id, txt) => { const el = document.getElementById(id); if (el) el.textContent = txt; };
  const setWidth = (id, pct) => { const el = document.getElementById(id); if (el) el.style.width = `${Math.min(100, Math.max(0, pct))}%`; };

  setText('anAderenciaAcabPct', `${pctAcab}%`);
  setText('anAderenciaAcabVal', `${formatQty(realAcabDz, 0)} / ${formatQty(progAcabDz, 0)} dz`);
  setWidth('anAderenciaAcabBar', pctAcab);

  setText('anAderenciaSemiPct', `${pctSemi}%`);
  setText('anAderenciaSemiVal', `${formatQty(realSemiDz, 0)} / ${formatQty(progSemiDz, 0)} dz`);
  setWidth('anAderenciaSemiBar', pctSemi);

  setText('anConclusaoPct', `${pctConclusao}%`);
  setText('anConclusaoVal', `${concluidas} / ${rows.length}`);
  setWidth('anConclusaoBar', pctConclusao);
  setText('anPendenciaSub', `${encerradasPend.length} encerradas c/ pendência`);

  setText('anObsPct', `${pctObs}%`);
  setText('anObsVal', `${criticosComObs} / ${criticos.length}`);
  setWidth('anObsBar', pctObs);
  setText('anSyncSub', `Plano: ${ultimoSyncPlano} • COOIS: ${ultimoSyncSap}`);

  const cargaByMaq = new Map();
  rows.forEach(r => {
    const maq = String(r.maq || 'S/M').trim() || 'S/M';
    cargaByMaq.set(maq, (cargaByMaq.get(maq) || 0) + (r.totalDzs || 0));
  });
  const topMaq = Array.from(cargaByMaq.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5);

  const chipsEl = document.getElementById('anTopMaqChips');
  if (chipsEl) {
    chipsEl.innerHTML = topMaq.length === 0
      ? `<span class="maq-chip">Sem dados no filtro atual</span>`
      : topMaq.map(([m, dz]) => `<span class="maq-chip">MAQ ${escapeHtml(m)}: ${formatQty(dz, 0)} dz</span>`).join('');
  }
}

function getCombinedSearchTerms() {
  const q1 = normalizeKey(searchInput.value);
  const q2 = quickOrderInput ? normalizeKey(quickOrderInput.value) : '';
  const combined = [q1, q2].filter(Boolean).join(',');
  return combined.split(/[,;]+/).map(t => t.trim()).filter(Boolean);
}

function getBaseTabAndTopFilteredRows() {
  const terms = getCombinedSearchTerms();
  const statusFilter = document.getElementById('filterStatus').value;
  const classFilter = document.getElementById('filterClass').value;
  const tipoFilter = document.getElementById('filterTipo').value;
  const dateFilter = document.getElementById('filterDataDia') ? document.getElementById('filterDataDia').value : 'TODAS';

  return rawRows.filter(r => {
    if (currentTab === 'acab' && r.classe !== 'ACAB') return false;
    if (currentTab === 'semi' && r.classe !== 'SEMI') return false;
    if (currentTab === 'fora_prog' && !r.foraDoProgramado) return false;

    if (statusFilter !== 'TODOS' && r.status !== statusFilter) return false;
    if (classFilter !== 'TODOS' && r.classe !== classFilter) return false;
    if (tipoFilter !== 'TODOS' && r.tipo !== tipoFilter) return false;
    if (!rowCoversDate(r, dateFilter)) return false;

    if (terms.length > 0) {
      const hay = normalizeKey(`${r.status} ${r.local} ${r.maq} ${r.art} ${r.ordem} ${r.sku} ${r.descricao} ${r.classe} ${r.tipo} ${getRowObsTexto(r)}`);
      if (!terms.some(term => hay.includes(term))) return false;
    }
    return true;
  });
}

function getFilteredRows() {
  const baseRows = getBaseTabAndTopFilteredRows();
  if (columnFilters.size === 0) return baseRows;

  return baseRows.filter(r => {
    for (const [colKey, allowedSet] of columnFilters.entries()) {
      if (!allowedSet.has(getRowColumnValue(r, colKey))) return false;
    }
    return true;
  });
}

function renderTimelineSummary(filtered) {
  const card = document.getElementById('orderTimelineCard');
  const titleEl = document.getElementById('timelineTitle');
  const statsEl = document.getElementById('timelineStats');
  const chipsEl = document.getElementById('timelineChips');

  const terms = getCombinedSearchTerms();
  const dateFilter = document.getElementById('filterDataDia') ? document.getElementById('filterDataDia').value : 'TODAS';

  if ((terms.length === 0 && dateFilter === 'TODAS' && columnFilters.size === 0) || filtered.length === 0) {
    card.classList.remove('visible');
    return;
  }

  const somaPeriodoDzFiltro = filtered.reduce((s, r) => s + getRowPeriodoInfo(r).somaPeriodoDz, 0);
  const somaMesCxPlFiltro = filtered.reduce((s, r) => s + r.totalOrdem, 0);
  const somaDzFiltro = filtered.reduce((s, r) => s + r.totalDzs, 0);

  const byDate = new Map();
  filtered.forEach(r => {
    Object.entries(r.dailyMap || {}).forEach(([iso, qtd]) => {
      if (dateFilter !== 'TODAS' && iso !== dateFilter) return;
      byDate.set(iso, (byDate.get(iso) || 0) + qtd);
    });
  });

  const diasOrdenados = Array.from(byDate.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  const intervaloTexto = dateFilter !== 'TODAS'
    ? `Data ${formatDateBR(dateFilter)}`
    : diasOrdenados.length > 0
      ? `${formatDateBR(diasOrdenados[0][0])} a ${formatDateBR(diasOrdenados[diasOrdenados.length - 1][0])}`
      : 'Período inteiro';

  const rotuloFiltro = terms.length > 0 ? `"${terms.join(', ')}"` : intervaloTexto;
  titleEl.textContent = `📅 Programação Período (DZ) (${intervaloTexto}) — ${rotuloFiltro} (${filtered.length} itens)`;
  statsEl.textContent = `Prog. Período (DZ): ${formatQty(somaPeriodoDzFiltro, 0)} • Total Ordem (CX/PL): ${formatQty(somaMesCxPlFiltro, 0)} • Dúzias: ${formatQty(somaDzFiltro, 0)} dz`;

  chipsEl.innerHTML = diasOrdenados.length === 0
    ? `<span style="font-size:0.78rem; color:var(--text-muted);">Sem quantidades diárias lançadas para este filtro.</span>`
    : diasOrdenados.map(([iso, qtd]) => `
        <div class="timeline-chip">
          <div class="timeline-chip-date">${formatDateBR(iso)}</div>
          <div class="timeline-chip-qty">${formatQty(qtd, 0)}</div>
        </div>
      `).join('');

  card.classList.add('visible');
}

function renderTable() {
  atualizarIndicadoresFiltrosColunas();

  const tbody = document.getElementById('tableBody');
  const filtered = getFilteredRows();
  renderTimelineSummary(filtered);
  atualizarPainelAnalitico(filtered);

  const counterEl = document.getElementById('searchCounter');
  if (rawRows.length > 0) {
    const somaProgPeriodoDz = filtered.reduce((acc, r) => acc + getRowPeriodoInfo(r).somaPeriodoDz, 0);
    const somaProgMesCxPl = filtered.reduce((acc, r) => acc + r.totalOrdem, 0);
    counterEl.innerHTML = `
      <span>${filtered.length} itens</span>
      <span class="periodo-pill">Prog. Período (DZ): ${formatQty(somaProgPeriodoDz, 0)}</span>
      <span>• Total Ordem (CX/PL): <strong>${formatQty(somaProgMesCxPl, 0)}</strong></span>
    `;
  } else {
    counterEl.textContent = '';
  }

  if (filtered.length === 0) {
    tbody.innerHTML = `<tr><td colspan="15" class="empty-state">Nenhum item encontrado com os filtros atuais.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.map(r => {
    const periodoInfo = getRowPeriodoInfo(r);
    const progPeriodoDz = periodoInfo.somaPeriodoDz;
    const pendenteVal = calcPendente(r.totalOrdem, r.realSap);
    const obsKey = encodeURIComponent(getRowObsKey(r));
    const obsTexto = getRowObsTexto(r);

    const statusBadgeMap = {
      'Ordem Concluída': `<span class="pill pill-concluida">🟢 Ordem Concluída</span>`,
      'Ordem Encerrada c/ Pendência': `<span class="pill pill-pendencia">🔴 Ordem Encerrada c/ Pendência</span>`,
      'Em Andamento': `<span class="pill pill-andamento">🔵 Em Andamento</span>`,
      'Sem Programação': `<span class="pill pill-neutro">⚪ Sem Programação</span>`
    };
    const statusBadge = statusBadgeMap[r.status] || `<span class="pill pill-neutro">${escapeHtml(r.status)}</span>`;
    const classeBadge = r.classe === 'SEMI' ? `<span class="pill pill-semi">SEMI</span>` : `<span class="pill pill-acab">ACAB</span>`;
    const tipoBadge = r.tipo ? `<span class="pill pill-tipo">${escapeHtml(r.tipo)}</span>` : `—`;
    const barColor = r.pctOrdem >= 100 ? 'var(--success)' : 'var(--accent)';

    return `
      <tr>
        <td>${statusBadge}</td>
        <td class="mono" style="font-weight:700;">${escapeHtml(r.maq || '—')}</td>
        <td class="mono">${escapeHtml(r.art || '—')}</td>
        <td><span class="date-badge">${formatDateBR(r.inicioIso)}</span></td>
        <td><span class="date-badge">${formatDateBR(r.fimIso)}</span></td>
        <td class="mono">${escapeHtml(r.ordem || '—')}</td>
        <td>
          <div style="font-weight:700; color:var(--text-main);">${escapeHtml(r.sku)}</div>
          <div style="font-size:0.75rem; color:var(--text-muted);">${escapeHtml(r.descricao)}</div>
        </td>
        <td>${classeBadge}</td>
        <td>${tipoBadge}</td>
        <td class="mono" style="color:${progPeriodoDz > 0 ? 'var(--accent)' : 'var(--text-muted)'}; font-weight:${progPeriodoDz > 0 ? '800' : '500'};" title="Período: ${escapeHtml(periodoInfo.labelPeriodo)}">
          ${progPeriodoDz > 0 ? formatQty(progPeriodoDz, 0) : '—'}
        </td>
        <td class="mono" style="font-weight:800;">${formatQty(r.totalOrdem, 0)}</td>
        <td class="mono" style="color:var(--info);" title="Convertido: ${formatQty(r.realSapDz, 1)} dz">${formatQty(r.realSap, 0)}</td>
        <td class="mono" style="color:var(--warning);">${formatQty(pendenteVal, 0)}</td>
        <td>
          <div class="mono" style="font-size:0.76rem;">${r.pctOrdem}%</div>
          <div class="progress-bar"><div class="progress-fill" style="width:${r.pctOrdem}%; background:${barColor};"></div></div>
        </td>
        <td class="obs-cell">
          <input
            type="text"
            class="obs-input"
            value="${escapeHtml(obsTexto)}"
            placeholder="Digite uma obs..."
            onchange="atualizarObservacaoLinha('${obsKey}', this.value)"
            onkeydown="if(event.key==='Enter'){this.blur();}"
          />
        </td>
      </tr>
    `;
  }).join('');
}

function exportarExcel(tipo) {
  if (rawRows.length === 0) return alert('Importe a planilha antes de exportar.');

  let lista = getFilteredRows();
  let nomeAba = 'Programacao_Fornos_Todas';

  if (tipo === 'acab') {
    lista = lista.filter(r => r.classe === 'ACAB');
    nomeAba = 'Acabados_ACAB';
  } else if (tipo === 'semi') {
    lista = lista.filter(r => r.classe === 'SEMI');
    nomeAba = 'Semi_Acabados_SEMI';
  }

  const rows = lista.map(r => {
    const pInfo = getRowPeriodoInfo(r);
    const pendenteVal = calcPendente(r.totalOrdem, r.realSap);
    return {
      'Status': r.status,
      'MAQ': r.maq,
      'ART': r.art,
      'Início Data': formatDateBR(r.inicioIso),
      'Fim Data': formatDateBR(r.fimIso),
      'Ordem': r.ordem || '-',
      'SKU': r.sku,
      'Descrição': r.descricao,
      'Classe': r.classe,
      'Tipo': r.tipo,
      'Prog. Período (DZ)': Number(pInfo.somaPeriodoDz.toFixed(2)),
      'Total Ordem (CX/PL)': Number(r.totalOrdem.toFixed(2)),
      'Total Dúzias (dz)': Number(r.totalDzs.toFixed(2)),
      'Real. SAP': Number((r.realSap || 0).toFixed(2)),
      'Real. SAP (DZ)': Number((r.realSapDz || 0).toFixed(2)),
      'Pendente': Number(pendenteVal.toFixed(2)),
      '% Ordem': `${r.pctOrdem}%`,
      'OBS': getRowObsTexto(r)
    };
  });

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, nomeAba);

  const dataArquivo = new Date().toISOString().split('T')[0];
  XLSX.writeFile(wb, `Controle_Producao_Escolha_${nomeAba}_${dataArquivo}.xlsx`);
}

carregarObsLocal();

if (window.FirebaseSync) {
  window.FirebaseSync.iniciarEscutaFirestore({
    onPlanoAtualizado: async (meta, allRows) => {
      ultimoSyncPlano = meta.updatedAt || 'agora';
      if (allRows.length > 0) {
        const dateSet = new Set();
        rawRows = allRows.map(r => {
          const dailyMap = r.dailyMap || {};
          Object.keys(dailyMap).forEach(d => dateSet.add(d));
          if (r.inicioIso && r.inicioIso !== 'SEM_DATA') dateSet.add(r.inicioIso);
          if (r.fimIso && r.fimIso !== 'SEM_DATA') dateSet.add(r.fimIso);
          const rowObj = { ...r, dailyMap, obs: r.obs || '' };
          rowObj.periodoInfo = computeRowPeriodoInfo(rowObj);
          rowObj.status = calcularStatusLinha(rowObj);
          return rowObj;
        });
        availableDates = Array.from(dateSet).sort();

        document.getElementById('cardPlano').classList.add('loaded');
        document.getElementById('planoFileName').textContent =
          `${meta.fileName || 'Programação'} • Guia "${meta.sheetName || 'Programação fornos'}" (${rawRows.length} itens)`;
        document.getElementById('planoCloudMeta').textContent =
          `☁️ Sincronizado via nuvem/Power Automate (${meta.updatedAt || 'agora'})`;
        document.getElementById('planoStatus').textContent = 'Na Nuvem ✓';

        recalcularCruzamentoSap();
        popularFiltrosDinamicos();
        updateKpisAndCounts();
        renderTable();
      }
    },
    onSapAtualizado: async (sapMeta, { byOrder, byMaterial, totalEntries }) => {
      ultimoSyncSap = sapMeta.updatedAt || 'agora';
      sapByOrder = byOrder;
      sapByMaterial = byMaterial;
      document.getElementById('cardSap').classList.add('loaded');
      document.getElementById('sapFileName').textContent =
        `${sapMeta.fileName || 'COOIS'} (${totalEntries} itens no plano)`;
      document.getElementById('sapCloudMeta').textContent =
        `☁️ Sincronizado via nuvem/Power Automate (${sapMeta.updatedAt || 'agora'})`;
      document.getElementById('sapStatus').textContent = 'Na Nuvem ✓';

      if (rawRows.length > 0) {
        recalcularCruzamentoSap();
        updateKpisAndCounts();
        renderTable();
      } else {
        atualizarPainelAnalitico([]);
      }
    }
  });

  if (typeof window.FirebaseSync.iniciarEscutaObservacoesFirestore === 'function') {
    window.FirebaseSync.iniciarEscutaObservacoesFirestore((notasNuvem) => {
      manualObsMap = { ...manualObsMap, ...notasNuvem };
      salvarObsLocal();
      if (rawRows.length > 0) renderTable();
    });
  }
}