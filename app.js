// ============ STATE ============
const state = {
  files: [],          // [{id, name, color, workbook, sheets:{name:{headers,rows}}, activeSheet, headers, rows}]
  activeFileId: null,
  filtered: [],
  sortCol: null,
  sortDir: 'asc',
  page: 1,
  pageSize: 20,
  charts: {}
};

const PALETTE = [
  '#6C63FF','#22C55E','#F59E0B','#EF4444','#3B82F6',
  '#EC4899','#14B8A6','#F97316','#8B5CF6','#06B6D4'
];

let _fileIdCounter = 0;

// ============ UTILS ============
function showToast(msg, type = '') {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.className = 'toast show ' + type;
  setTimeout(() => { t.className = 'toast'; }, 3200);
}

function num(v) {
  const n = parseFloat(String(v).replace(/[^\d.\-]/g, ''));
  return isNaN(n) ? null : n;
}

function fmtNum(v) {
  if (v === null || v === undefined || v === '') return '-';
  const n = num(v);
  if (n === null) return v;
  return n % 1 === 0 ? n.toLocaleString('pt-BR') : n.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function isNumericCol(rows, col) {
  const vals = rows.map(r => r[col]).filter(v => v !== null && v !== undefined && v !== '');
  if (!vals.length) return false;
  return vals.filter(v => num(v) !== null).length / vals.length > 0.6;
}

function destroyChart(id) {
  if (state.charts[id]) { state.charts[id].destroy(); delete state.charts[id]; }
}

function hexToRgba(hex, alpha) {
  const r = parseInt(hex.slice(1,3),16), g = parseInt(hex.slice(3,5),16), b = parseInt(hex.slice(5,7),16);
  return `rgba(${r},${g},${b},${alpha})`;
}

function linearRegression(points) {
  const n = points.length;
  const sumX = points.reduce((s,p) => s+p.x, 0);
  const sumY = points.reduce((s,p) => s+p.y, 0);
  const sumXY = points.reduce((s,p) => s+p.x*p.y, 0);
  const sumXX = points.reduce((s,p) => s+p.x*p.x, 0);
  const denom = (n*sumXX - sumX*sumX);
  if (!denom) return { m: 0, b: sumY / n };
  const m = (n*sumXY - sumX*sumY) / denom;
  const b = (sumY - m*sumX) / n;
  return { m, b };
}

function getActiveFile() {
  return state.files.find(f => f.id === state.activeFileId) || null;
}

function chartOpts() {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: { legend: { labels: { font: { size: 12 } } } },
    scales: { x: { ticks: { maxRotation: 40, font: { size: 11 } } }, y: { ticks: { font: { size: 11 } } } }
  };
}

// ============ FILE INPUT ============
document.getElementById('uploadBtn').addEventListener('click', () => document.getElementById('fileInput').click());
document.getElementById('emptyUploadBtn').addEventListener('click', () => document.getElementById('fileInput').click());
document.getElementById('fileInput').addEventListener('change', handleFiles);
document.getElementById('clearBtn').addEventListener('click', clearAll);
document.getElementById('menuToggle').addEventListener('click', () => document.getElementById('sidebar').classList.toggle('open'));

function handleFiles(e) {
  const files = Array.from(e.target.files);
  if (!files.length) return;
  let loaded = 0;
  files.forEach(file => {
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result);
        const wb = XLSX.read(data, { type: 'array', cellDates: true });
        const id = ++_fileIdCounter;
        const color = PALETTE[(state.files.length) % PALETTE.length];
        const fileObj = { id, name: file.name, color, workbook: wb, sheets: {}, activeSheet: wb.SheetNames[0], headers: [], rows: [] };
        wb.SheetNames.forEach(sname => {
          const ws = wb.Sheets[sname];
          const json = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });
          fileObj.sheets[sname] = { headers: json.length ? Object.keys(json[0]) : [], rows: json };
        });
        const firstSheet = fileObj.sheets[fileObj.activeSheet];
        fileObj.headers = firstSheet.headers;
        fileObj.rows = firstSheet.rows;
        state.files.push(fileObj);
        loaded++;
        if (loaded === files.length) {
          if (!state.activeFileId) state.activeFileId = state.files[0].id;
          afterFilesLoaded();
          showToast(loaded === 1 ? `"${files[0].name}" carregado!` : `${loaded} arquivos carregados!`, 'success');
        }
      } catch(err) {
        showToast('Erro ao ler ' + file.name + ': ' + err.message, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  });
  e.target.value = '';
}

function afterFilesLoaded() {
  renderFilesList();
  renderActiveFileSelectors();
  populateSelects();
  renderDashboard();
  renderTable();
  renderCompareFileList();
  // show dashboard
  switchView('dashboard');
}

function clearAll() {
  if (!state.files.length) return showToast('Nenhum dado carregado.', '');
  Object.keys(state.charts).forEach(id => destroyChart(id));
  state.files = [];
  state.activeFileId = null;
  state.filtered = [];
  state.sortCol = null;
  state.page = 1;
  renderFilesList();
  renderActiveFileSelectors();
  document.getElementById('sheetSelector').style.display = 'none';
  document.getElementById('sheetSelect').innerHTML = '';
  document.getElementById('searchInput').value = '';
  document.getElementById('kpiGrid').innerHTML = '';
  document.getElementById('tableWrapper').innerHTML = '<div class="no-data-msg">Importe uma planilha para visualizar os dados.</div>';
  document.getElementById('pagination').innerHTML = '';
  document.getElementById('crossResult').innerHTML = '';
  document.getElementById('chartsGrid').innerHTML = '<div class="no-data-msg">Configure e gere uma projecao acima.</div>';
  document.getElementById('compareResult').innerHTML = '';
  document.getElementById('compareFileList').innerHTML = '<div class="no-data-msg" style="padding:16px">Nenhum arquivo carregado.</div>';
  document.getElementById('dashboardContent').style.display = 'none';
  document.getElementById('emptyState').style.display = 'flex';
  ['crossRow','crossCol','crossVal','projX','projY','overviewColSelect','trendColSelect','cmpX','cmpY'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.innerHTML = '';
  });
  switchView('dashboard');
  showToast('Todos os dados foram removidos.', '');
}

function removeFile(id) {
  Object.keys(state.charts).forEach(cid => destroyChart(cid));
  state.files = state.files.filter(f => f.id !== id);
  if (state.activeFileId === id) state.activeFileId = state.files.length ? state.files[0].id : null;
  if (!state.files.length) { clearAll(); return; }
  afterFilesLoaded();
  showToast('Arquivo removido.', '');
}

// ============ SIDEBAR FILE LIST ============
function renderFilesList() {
  const list = document.getElementById('filesList');
  document.getElementById('filesCount').textContent = state.files.length;
  if (!state.files.length) {
    list.innerHTML = '<div class="files-empty">Nenhum arquivo</div>';
    return;
  }
  list.innerHTML = state.files.map(f => `
    <div class="file-item ${f.id === state.activeFileId ? 'active' : ''}" data-id="${f.id}">
      <div class="file-item-dot" style="background:${f.color}"></div>
      <span class="file-item-name" title="${f.name}">${f.name}</span>
      <span class="file-item-rows">${f.rows.length.toLocaleString('pt-BR')}</span>
      <button class="file-item-remove" data-id="${f.id}" title="Remover">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
      </button>
    </div>
  `).join('');

  list.querySelectorAll('.file-item').forEach(el => {
    el.addEventListener('click', e => {
      if (e.target.closest('.file-item-remove')) return;
      state.activeFileId = parseInt(el.dataset.id);
      const af = getActiveFile();
      if (af) { syncActiveFile(af); afterFilesLoaded(); }
    });
  });
  list.querySelectorAll('.file-item-remove').forEach(btn => {
    btn.addEventListener('click', () => removeFile(parseInt(btn.dataset.id)));
  });
}

function syncActiveFile(f) {
  f.headers = f.sheets[f.activeSheet].headers;
  f.rows = f.sheets[f.activeSheet].rows;
}

// ============ TOPBAR SELECTORS ============
function renderActiveFileSelectors() {
  const sel = document.getElementById('activeFileSelector');
  const afSel = document.getElementById('activeFileSelect');
  const shSel = document.getElementById('sheetSelector');
  const shSelect = document.getElementById('sheetSelect');
  if (!state.files.length) { sel.style.display = 'none'; shSel.style.display = 'none'; return; }
  sel.style.display = 'flex';
  afSel.innerHTML = state.files.map(f => `<option value="${f.id}">${f.name}</option>`).join('');
  afSel.value = state.activeFileId;

  const af = getActiveFile();
  if (af && af.workbook.SheetNames.length > 1) {
    shSel.style.display = 'flex';
    shSelect.innerHTML = af.workbook.SheetNames.map(s => `<option value="${s}">${s}</option>`).join('');
    shSelect.value = af.activeSheet;
  } else {
    shSel.style.display = 'none';
  }
}

document.getElementById('activeFileSelect').addEventListener('change', e => {
  state.activeFileId = parseInt(e.target.value);
  const af = getActiveFile();
  if (af) { syncActiveFile(af); afterFilesLoaded(); }
});

document.getElementById('sheetSelect').addEventListener('change', e => {
  const af = getActiveFile();
  if (!af) return;
  af.activeSheet = e.target.value;
  syncActiveFile(af);
  state.filtered = [...af.rows];
  state.page = 1;
  populateSelects();
  renderDashboard();
  renderTable();
});

// ============ NAV ============
document.querySelectorAll('.nav-item').forEach(btn => {
  btn.addEventListener('click', () => {
    switchView(btn.dataset.view);
    document.getElementById('pageTitle').textContent = btn.textContent.trim();
  });
});

function switchView(view) {
  document.querySelectorAll('.nav-item').forEach(b => b.classList.remove('active'));
  const navBtn = document.querySelector(`[data-view="${view}"]`);
  if (navBtn) navBtn.classList.add('active');
  document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
  const viewEl = document.getElementById('view-' + view);
  if (viewEl) viewEl.classList.add('active');
}

// ============ POPULATE SELECTS ============
function populateSelects() {
  const af = getActiveFile();
  if (!af) return;
  const h = af.headers;
  const numCols = h.filter(c => isNumericCol(af.rows, c));
  const selDefs = {
    crossRow: h, crossCol: h,
    crossVal: numCols.length ? numCols : h,
    projX: h, projY: numCols.length ? numCols : h,
    overviewColSelect: h,
    trendColSelect: numCols.length ? numCols : h
  };
  Object.entries(selDefs).forEach(([id, cols]) => {
    const el = document.getElementById(id);
    if (!el) return;
    el.innerHTML = cols.map(c => `<option value="${c}">${c}</option>`).join('');
  });
  const nonNum = h.filter(c => !isNumericCol(af.rows, c));
  if (nonNum.length) { document.getElementById('projX').value = nonNum[0]; document.getElementById('overviewColSelect').value = nonNum[0]; }
  state.filtered = [...af.rows];

  // compare selects: union of common columns across all files
  rebuildCompareSelects();
}

function rebuildCompareSelects() {
  if (!state.files.length) return;
  const allHeaders = state.files.map(f => f.headers);
  const common = allHeaders[0].filter(h => allHeaders.every(hs => hs.includes(h)));
  const cols = common.length ? common : (state.files[0] ? state.files[0].headers : []);
  const numCols = cols.filter(c => state.files.some(f => isNumericCol(f.rows, c)));
  ['cmpX'].forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    el.innerHTML = cols.map(c => `<option value="${c}">${c}</option>`).join('');
  });
  ['cmpY'].forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    el.innerHTML = (numCols.length ? numCols : cols).map(c => `<option value="${c}">${c}</option>`).join('');
  });
}

// ============ DASHBOARD ============
function renderDashboard() {
  const af = getActiveFile();
  if (!af || !af.rows.length) {
    document.getElementById('emptyState').style.display = 'flex';
    document.getElementById('dashboardContent').style.display = 'none';
    return;
  }
  document.getElementById('emptyState').style.display = 'none';
  document.getElementById('dashboardContent').style.display = 'block';
  renderKPIs(af);
  renderOverviewChart(af);
  renderPieChart(af);
  renderTrendChart(af);
  renderScatterChart(af);

  document.getElementById('overviewColSelect').onchange = () => renderOverviewChart(getActiveFile());
  document.getElementById('trendColSelect').onchange = () => renderTrendChart(getActiveFile());
}

function renderKPIs(af) {
  const numCols = af.headers.filter(c => isNumericCol(af.rows, c));
  const kpis = [
    { label: 'Registros', value: af.rows.length.toLocaleString('pt-BR'), sub: af.name, cls: '' },
    { label: 'Colunas', value: af.headers.length, sub: 'campos', cls: 'info' },
    { label: 'Arquivos', value: state.files.length, sub: 'carregados', cls: 'warning' }
  ];
  numCols.slice(0, 2).forEach((col, i) => {
    const vals = af.rows.map(r => num(r[col])).filter(v => v !== null);
    kpis.push({ label: 'Total: ' + col, value: fmtNum(vals.reduce((a,b)=>a+b,0)), sub: 'soma', cls: i === 0 ? 'success' : '' });
  });
  document.getElementById('kpiGrid').innerHTML = kpis.map(k => `
    <div class="kpi-card ${k.cls}">
      <div class="kpi-label">${k.label}</div>
      <div class="kpi-value">${k.value}</div>
      <div class="kpi-sub">${k.sub}</div>
    </div>`).join('');
}

function renderOverviewChart(af) {
  if (!af) return;
  destroyChart('overview');
  const col = document.getElementById('overviewColSelect').value;
  if (!col) return;
  const freq = {};
  af.rows.forEach(r => { const k = r[col] !== undefined && r[col] !== '' ? String(r[col]) : '(vazio)'; freq[k] = (freq[k]||0)+1; });
  const sorted = Object.entries(freq).sort((a,b)=>b[1]-a[1]).slice(0,15);
  const ctx = document.getElementById('overviewChart').getContext('2d');
  state.charts['overview'] = new Chart(ctx, {
    type: 'bar',
    data: { labels: sorted.map(e=>e[0]), datasets: [{ label: 'Contagem', data: sorted.map(e=>e[1]), backgroundColor: af.color, borderRadius: 6 }] },
    options: chartOpts()
  });
}

function renderPieChart(af) {
  destroyChart('pie');
  const nonNum = af.headers.filter(c => !isNumericCol(af.rows, c));
  const col = nonNum[0] || af.headers[0];
  if (!col) return;
  const freq = {};
  af.rows.forEach(r => { const k = r[col] !== undefined && r[col] !== '' ? String(r[col]) : '(vazio)'; freq[k] = (freq[k]||0)+1; });
  const sorted = Object.entries(freq).sort((a,b)=>b[1]-a[1]).slice(0,8);
  const ctx = document.getElementById('pieChart').getContext('2d');
  state.charts['pie'] = new Chart(ctx, {
    type: 'doughnut',
    data: { labels: sorted.map(e=>e[0]), datasets: [{ data: sorted.map(e=>e[1]), backgroundColor: PALETTE }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right', labels: { font: { size: 11 } } } } }
  });
}

function renderTrendChart(af) {
  if (!af) return;
  destroyChart('trend');
  const col = document.getElementById('trendColSelect').value;
  if (!col) return;
  const vals = af.rows.map(r => num(r[col])).filter(v => v !== null);
  if (vals.length < 2) return;
  const { m, b } = linearRegression(vals.map((y,x)=>({x,y})));
  const ext = Math.ceil(vals.length * 0.3);
  const trendData = [...Array(vals.length + ext)].map((_,x) => m*x+b);
  const ctx = document.getElementById('trendChart').getContext('2d');
  state.charts['trend'] = new Chart(ctx, {
    type: 'line',
    data: {
      labels: trendData.map((_,i) => i < vals.length ? 'P'+(i+1) : 'Proj'+(i-vals.length+1)),
      datasets: [
        { label: col, data: [...vals, ...Array(ext).fill(null)], borderColor: af.color, backgroundColor: hexToRgba(af.color, 0.1), fill: true, tension: 0.4, pointRadius: 3 },
        { label: 'Tendencia', data: trendData, borderColor: PALETTE[3], borderDash: [6,4], pointRadius: 0, fill: false }
      ]
    },
    options: chartOpts()
  });
}

function renderScatterChart(af) {
  destroyChart('scatter');
  const numCols = af.headers.filter(c => isNumericCol(af.rows, c));
  if (numCols.length < 2) return;
  const [cx, cy] = numCols;
  const data = af.rows.map(r => ({ x: num(r[cx]), y: num(r[cy]) })).filter(p => p.x !== null && p.y !== null);
  const ctx = document.getElementById('scatterChart').getContext('2d');
  state.charts['scatter'] = new Chart(ctx, {
    type: 'scatter',
    data: { datasets: [{ label: cx+' x '+cy, data, backgroundColor: hexToRgba(af.color, 0.6), pointRadius: 5 }] },
    options: { ...chartOpts(), scales: { x: { title: { display: true, text: cx } }, y: { title: { display: true, text: cy } } } }
  });
}

// ============ TABLE ============
function renderTable() {
  const af = getActiveFile();
  const wrapper = document.getElementById('tableWrapper');
  if (!af || !af.rows.length) { wrapper.innerHTML = '<div class="no-data-msg">Importe uma planilha para visualizar os dados.</div>'; document.getElementById('pagination').innerHTML=''; return; }
  const total = state.filtered.length;
  const pages = Math.ceil(total / state.pageSize);
  state.page = Math.min(state.page || 1, Math.max(1, pages));
  const start = (state.page-1)*state.pageSize;
  const slice = state.filtered.slice(start, start+state.pageSize);
  let html = '<table><thead><tr>';
  af.headers.forEach(h => { html += `<th class="${state.sortCol===h?'sort-'+state.sortDir:''}" data-col="${h}">${h}</th>`; });
  html += '</tr></thead><tbody>';
  slice.forEach(row => { html += '<tr>'+af.headers.map(h=>`<td title="${row[h]??''}">${fmtNum(row[h])}</td>`).join('')+'</tr>'; });
  html += '</tbody></table>';
  wrapper.innerHTML = html;
  wrapper.querySelectorAll('th').forEach(th => {
    th.addEventListener('click', () => {
      const col = th.dataset.col;
      if (state.sortCol===col) state.sortDir = state.sortDir==='asc'?'desc':'asc'; else { state.sortCol=col; state.sortDir='asc'; }
      state.filtered.sort((a,b) => { const va=a[col],vb=b[col],na=num(va),nb=num(vb); const cmp=na!==null&&nb!==null?na-nb:String(va).localeCompare(String(vb)); return state.sortDir==='asc'?cmp:-cmp; });
      state.page=1; renderTable();
    });
  });
  document.getElementById('rowCount').textContent = `${total.toLocaleString('pt-BR')} registros`;
  const pag = document.getElementById('pagination');
  if (pages<=1) { pag.innerHTML=''; return; }
  let ph = '';
  const btn=(lbl,p,cls='')=>`<button class="page-btn ${cls}" data-p="${p}">${lbl}</button>`;
  ph += btn('&laquo;',1)+btn('&lsaquo;',Math.max(1,state.page-1));
  for(let i=Math.max(1,state.page-2);i<=Math.min(pages,state.page+2);i++) ph+=btn(i,i,i===state.page?'active':'');
  ph += btn('&rsaquo;',Math.min(pages,state.page+1))+btn('&raquo;',pages);
  pag.innerHTML = ph;
  pag.querySelectorAll('.page-btn').forEach(b => b.addEventListener('click', ()=>{ state.page=parseInt(b.dataset.p); renderTable(); }));
}

document.getElementById('searchInput').addEventListener('input', e => {
  const af = getActiveFile();
  if (!af) return;
  const q = e.target.value.toLowerCase().trim();
  state.filtered = q ? af.rows.filter(r => af.headers.some(h => String(r[h]??'').toLowerCase().includes(q))) : [...af.rows];
  state.page = 1;
  renderTable();
});

document.getElementById('exportBtn').addEventListener('click', () => {
  const af = getActiveFile();
  if (!af || !state.filtered.length) return showToast('Nenhum dado para exportar.', 'error');
  const rows = [af.headers, ...state.filtered.map(r => af.headers.map(h=>r[h]??''))];
  const csv = rows.map(r=>r.map(v=>`"${String(v).replace(/"/g,'""')}"`).join(',')).join('\n');
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\uFEFF'+csv], {type:'text/csv;charset=utf-8;'}));
  a.download = (af.activeSheet||'dados')+'.csv';
  a.click();
});

// ============ CROSS ANALYSIS ============
document.getElementById('runCross').addEventListener('click', () => {
  const af = getActiveFile();
  if (!af) return showToast('Selecione um arquivo primeiro.', 'error');
  const rowCol = document.getElementById('crossRow').value;
  const colCol = document.getElementById('crossCol').value;
  const valCol = document.getElementById('crossVal').value;
  const func = document.getElementById('crossFunc').value;
  if (!rowCol || !colCol) return showToast('Selecione as colunas de linha e coluna.', 'error');
  const rowVals = [...new Set(af.rows.map(r=>String(r[rowCol]??'')))].sort();
  const colVals = [...new Set(af.rows.map(r=>String(r[colCol]??'')))].sort();
  const matrix = {};
  rowVals.forEach(rv => { matrix[rv]={}; colVals.forEach(cv=>{ matrix[rv][cv]=[]; }); });
  af.rows.forEach(r => {
    const rv=String(r[rowCol]??''), cv=String(r[colCol]??'');
    if(matrix[rv]&&matrix[rv][cv]!==undefined) { const v=num(r[valCol]); matrix[rv][cv].push(v!==null?v:1); }
  });
  function agg(arr) {
    if(!arr.length) return '-';
    switch(func) {
      case 'count': return arr.length;
      case 'sum': return +arr.reduce((a,b)=>a+b,0).toFixed(2);
      case 'avg': return +(arr.reduce((a,b)=>a+b,0)/arr.length).toFixed(2);
      case 'max': return Math.max(...arr);
      case 'min': return Math.min(...arr);
    }
  }
  const limitCols = colVals.slice(0,15);
  let html = '<div class="pivot-table-wrap"><table><thead><tr><th>'+rowCol+' \\ '+colCol+'</th>';
  limitCols.forEach(cv => html+=`<th>${cv}</th>`);
  html += '<th>Total</th></tr></thead><tbody>';
  rowVals.slice(0,30).forEach(rv => {
    html += `<tr><td class="row-head">${rv}</td>`;
    let rt=0;
    limitCols.forEach(cv => { const v=agg(matrix[rv][cv]); rt+=typeof v==='number'?v:0; html+=`<td>${typeof v==='number'?fmtNum(v):v}</td>`; });
    html += `<td><strong>${fmtNum(rt)}</strong></td></tr>`;
  });
  html += '</tbody></table></div>';
  const cid = 'crossChart';
  html += `<div class="cross-chart-wrap"><h3>Visualizacao do Cruzamento</h3><div class="cross-chart-container"><canvas id="${cid}"></canvas></div></div>`;
  document.getElementById('crossResult').innerHTML = html;
  destroyChart(cid);
  const datasets = rowVals.slice(0,8).map((rv,i)=>({
    label: rv,
    data: limitCols.map(cv=>{ const v=agg(matrix[rv][cv]); return typeof v==='number'?v:0; }),
    backgroundColor: hexToRgba(PALETTE[i%PALETTE.length],0.8),
    borderColor: PALETTE[i%PALETTE.length], borderWidth:1
  }));
  state.charts[cid] = new Chart(document.getElementById(cid).getContext('2d'), {
    type:'bar', data:{ labels:limitCols, datasets },
    options:{ responsive:true, maintainAspectRatio:false, plugins:{ legend:{ position:'top' } } }
  });
});

// ============ PROJECTIONS ============
document.getElementById('runProj').addEventListener('click', () => {
  const af = getActiveFile();
  if (!af) return showToast('Selecione um arquivo primeiro.', 'error');
  const xCol=document.getElementById('projX').value, yCol=document.getElementById('projY').value;
  const type=document.getElementById('projType').value, periods=parseInt(document.getElementById('projPeriods').value)||3;
  const validRows=af.rows.filter(r=>r[yCol]!==''&&num(r[yCol])!==null);
  if(validRows.length<2) return showToast('Coluna Y precisa ter valores numericos.','error');
  const labels=validRows.map(r=>String(r[xCol]??'')), values=validRows.map(r=>num(r[yCol]));
  const {m,b}=linearRegression(values.map((y,x)=>({x,y})));
  const projVals=[...Array(periods)].map((_,i)=>+(m*(values.length+i)+b).toFixed(2));
  const projLabels=[...Array(periods)].map((_,i)=>'Proj+'+(i+1));
  const allLabels=[...labels,...projLabels];
  const realData=[...values,...Array(periods).fill(null)];
  const projData=[...Array(values.length-1).fill(null),values[values.length-1],...projVals];
  const grid=document.getElementById('chartsGrid');
  grid.innerHTML='';
  const card=document.createElement('div'); card.className='proj-card';
  const pct=(((projVals[projVals.length-1]-values[values.length-1])/Math.abs(values[values.length-1]||1))*100).toFixed(1);
  card.innerHTML=`<h3>Projecao: ${yCol} por ${xCol}</h3>
    <div class="proj-chart-container"><canvas id="projChart"></canvas></div>
    <div class="proj-stats">
      <div class="proj-stat"><span class="proj-stat-label">Tendencia</span><span class="proj-stat-value">${m>=0?'+':''}${fmtNum(m)} / periodo</span></div>
      <div class="proj-stat"><span class="proj-stat-label">Ultimo Valor</span><span class="proj-stat-value">${fmtNum(values[values.length-1])}</span></div>
      <div class="proj-stat"><span class="proj-stat-label">Valor Projetado</span><span class="proj-stat-value">${fmtNum(projVals[projVals.length-1])}</span></div>
      <div class="proj-stat"><span class="proj-stat-label">Variacao Esperada</span><span class="proj-stat-value">${fmtNum(pct)}%</span></div>
    </div>`;
  grid.appendChild(card);
  destroyChart('projChart');
  state.charts['projChart']=new Chart(document.getElementById('projChart').getContext('2d'),{
    type: type==='area'?'line':type,
    data:{ labels:allLabels, datasets:[
      { label:yCol+' (Real)', data:realData, borderColor:af.color, backgroundColor:hexToRgba(af.color,0.15), fill:type==='area', tension:0.4, pointRadius:4, borderWidth:2 },
      { label:'Projecao', data:projData, borderColor:PALETTE[3], backgroundColor:hexToRgba(PALETTE[3],0.15), borderDash:[8,4], fill:type==='area', tension:0.4, pointRadius:5, pointStyle:'triangle', borderWidth:2 }
    ]},
    options:{ responsive:true, maintainAspectRatio:false, plugins:{ legend:{ position:'top' }, tooltip:{ callbacks:{ label:ctx=>ctx.dataset.label+': '+fmtNum(ctx.parsed.y) } } }, scales:{ x:{ ticks:{ maxRotation:40, font:{size:11} } }, y:{ ticks:{ font:{size:11}, callback:v=>fmtNum(v) } } } }
  });
});

// ============ COMPARE ============
function renderCompareFileList() {
  const container = document.getElementById('compareFileList');
  if (!state.files.length) { container.innerHTML='<div class="no-data-msg" style="padding:16px">Nenhum arquivo carregado.</div>'; return; }
  container.innerHTML = state.files.map(f => `
    <label class="compare-file-check checked" style="background:${f.color};border-color:${f.color}" data-id="${f.id}">
      <input type="checkbox" checked value="${f.id}" />
      <div class="check-dot" style="background:white;opacity:.8"></div>
      <span>${f.name}</span>
    </label>`).join('');
  container.querySelectorAll('.compare-file-check').forEach(lbl => {
    lbl.addEventListener('click', () => {
      const cb = lbl.querySelector('input');
      cb.checked = !cb.checked;
      if (cb.checked) { lbl.classList.add('checked'); lbl.style.background=PALETTE[state.files.findIndex(f=>f.id==lbl.dataset.id)%PALETTE.length]; lbl.style.borderColor=lbl.style.background; }
      else { lbl.classList.remove('checked'); lbl.style.background=''; lbl.style.borderColor='var(--border)'; lbl.style.color=''; }
    });
  });
  rebuildCompareSelects();
}

document.getElementById('runCompare').addEventListener('click', runCompare);

function runCompare() {
  const checkedIds = [...document.querySelectorAll('#compareFileList input:checked')].map(i=>parseInt(i.value));
  if (checkedIds.length < 2) return showToast('Selecione ao menos 2 arquivos para comparar.', 'error');
  const selFiles = state.files.filter(f => checkedIds.includes(f.id));
  const xCol = document.getElementById('cmpX').value;
  const yCol = document.getElementById('cmpY').value;
  const cmpType = document.getElementById('cmpType').value;
  const cmpFunc = document.getElementById('cmpFunc').value;
  if (!xCol || !yCol) return showToast('Selecione as colunas X e Y.', 'error');

  function aggFile(rows, col) {
    const map = {};
    rows.forEach(r => {
      const k = String(r[xCol]??'');
      const v = num(r[col]);
      if (!map[k]) map[k] = [];
      if (v !== null) map[k].push(v); else if (cmpFunc==='count') map[k].push(1);
    });
    return map;
  }
  function aggVal(arr) {
    if (!arr.length) return 0;
    switch(cmpFunc) {
      case 'count': return arr.length;
      case 'sum': return +arr.reduce((a,b)=>a+b,0).toFixed(2);
      case 'avg': return +(arr.reduce((a,b)=>a+b,0)/arr.length).toFixed(2);
      case 'max': return Math.max(...arr);
      case 'min': return Math.min(...arr);
    }
  }

  const maps = selFiles.map(f => aggFile(f.rows, yCol));
  const allKeys = [...new Set(selFiles.flatMap(f => f.rows.map(r => String(r[xCol]??''))))].sort();
  const limitKeys = allKeys.slice(0, 20);

  const result = document.getElementById('compareResult');
  result.innerHTML = '';

  // KPI summary
  const kpiDiv = document.createElement('div'); kpiDiv.className = 'compare-kpis';
  selFiles.forEach(f => {
    const vals = f.rows.map(r => num(r[yCol])).filter(v => v !== null);
    const total = vals.reduce((a,b)=>a+b,0);
    kpiDiv.innerHTML += `
      <div class="compare-kpi" style="border-top-color:${f.color}">
        <div class="compare-kpi-file" style="color:${f.color}">${f.name}</div>
        <div class="compare-kpi-val">${fmtNum(total)}</div>
        <div class="compare-kpi-label">Total de ${yCol}</div>
      </div>`;
  });
  result.appendChild(kpiDiv);

  // Comparison chart
  const chartsDiv = document.createElement('div'); chartsDiv.className = 'compare-charts-grid'; result.appendChild(chartsDiv);
  const mainCard = document.createElement('div'); mainCard.className = 'compare-chart-card full';
  mainCard.innerHTML = `<h3>Comparativo: ${yCol} por ${xCol}</h3><div class="compare-chart-container"><canvas id="cmpMainChart"></canvas></div>`;
  chartsDiv.appendChild(mainCard);

  destroyChart('cmpMainChart');
  const datasets = selFiles.map(f => ({
    label: f.name,
    data: limitKeys.map(k => aggVal(maps[selFiles.indexOf(f)][k]||[])),
    backgroundColor: hexToRgba(f.color, 0.75),
    borderColor: f.color,
    borderWidth: 2,
    tension: 0.4,
    fill: false,
    pointRadius: 4
  }));
  state.charts['cmpMainChart'] = new Chart(document.getElementById('cmpMainChart').getContext('2d'), {
    type: cmpType === 'radar' ? 'radar' : cmpType,
    data: { labels: limitKeys, datasets },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { position: 'top' } },
      ...(cmpType !== 'radar' ? { scales: { x: { ticks: { maxRotation: 40, font: { size: 11 } } }, y: { ticks: { font: { size: 11 } } } } } : {})
    }
  });

  // Delta table (2 files)
  if (selFiles.length === 2) {
    const [fA, fB] = selFiles;
    const mA = maps[0], mB = maps[1];
    const tableWrap = document.createElement('div'); tableWrap.className = 'compare-table-wrap';
    let tbl = `<h3>Tabela Comparativa: ${fA.name} vs ${fB.name}</h3><table>
      <thead><tr><th>${xCol}</th><th style="color:${fA.color}">${fA.name}</th><th style="color:${fB.color}">${fB.name}</th><th>Diferenca</th><th>Variacao %</th></tr></thead><tbody>`;
    limitKeys.forEach(k => {
      const vA = aggVal(mA[k]||[]), vB = aggVal(mB[k]||[]);
      const delta = +(vB - vA).toFixed(2);
      const pct = vA ? +((delta/Math.abs(vA))*100).toFixed(1) : null;
      const cls = delta > 0 ? 'delta-positive' : delta < 0 ? 'delta-negative' : '';
      tbl += `<tr><td>${k}</td><td>${fmtNum(vA)}</td><td>${fmtNum(vB)}</td><td class="${cls}">${delta>=0?'+':''}${fmtNum(delta)}</td><td class="${cls}">${pct!==null?(pct>=0?'+':'')+pct+'%':'-'}</td></tr>`;
    });
    tbl += '</tbody></table>';
    tableWrap.innerHTML = tbl;
    result.appendChild(tableWrap);
  }

  // Distribution chart per file
  const distCard = document.createElement('div'); distCard.className = 'compare-chart-card full';
  distCard.innerHTML = `<h3>Distribuicao Total por Arquivo</h3><div class="compare-chart-container"><canvas id="cmpDistChart"></canvas></div>`;
  chartsDiv.appendChild(distCard);
  destroyChart('cmpDistChart');
  const totals = selFiles.map(f => { const vals=f.rows.map(r=>num(r[yCol])).filter(v=>v!==null); return vals.reduce((a,b)=>a+b,0); });
  state.charts['cmpDistChart'] = new Chart(document.getElementById('cmpDistChart').getContext('2d'), {
    type: 'doughnut',
    data: { labels: selFiles.map(f=>f.name), datasets: [{ data: totals, backgroundColor: selFiles.map(f=>f.color) }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right' } } }
  });
}
