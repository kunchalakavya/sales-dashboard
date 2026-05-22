let RAW_DATA = [];
let FILTERED = [];
let sortCol = 'Date', sortDir = 1;
let currentPage = 1;
const PAGE_SIZE = 10;
let charts = {};

document.addEventListener('DOMContentLoaded', () => {
  setupUpload();
  setupFilters();
  loadSampleData();
});

function setupUpload() {
  const zone = document.getElementById('upload-zone');
  const input = document.getElementById('file-input');
  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', e => {
    e.preventDefault(); zone.classList.remove('drag-over');
    handleFile(e.dataTransfer.files[0]);
  });
  input.addEventListener('change', () => handleFile(input.files[0]));
}

function handleFile(file) {
  if (!file) return;
  const ext = file.name.split('.').pop().toLowerCase();
  if (ext === 'csv') {
    const reader = new FileReader();
    reader.onload = e => parseCSV(e.target.result);
    reader.readAsText(file);
  } else if (['xlsx', 'xls'].includes(ext)) {
    const reader = new FileReader();
    reader.onload = e => parseExcel(e.target.result);
    reader.readAsArrayBuffer(file);
  } else {
    toast('⚠️ Unsupported format. Use CSV or XLSX.');
  }
}

function parseCSV(text) {
  const lines = text.trim().split('\n');
  const headers = lines[0].split(',').map(h => h.trim());
  const rows = lines.slice(1).map(line => {
    const vals = line.split(',').map(v => v.trim());
    const obj = {};
    headers.forEach((h, i) => obj[h] = vals[i] || '');
    return obj;
  });
  ingestData(rows);
}

function parseExcel(buffer) {
  try {
    const wb = XLSX.read(buffer, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
    ingestData(rows);
  } catch (err) {
    toast('❌ Could not parse Excel file.');
  }
}

function ingestData(rows) {
  RAW_DATA = rows.map(r => ({
    Date:     r.Date     || r.date     || '',
    Product:  r.Product  || r.product  || '',
    Category: r.Category || r.category || '',
    Region:   r.Region   || r.region   || '',
    Units:    Number(r.Units    || r.units    || 0),
    UnitPrice:Number(r.UnitPrice|| r['Unit Price'] || 0),
    Revenue:  Number(r.Revenue  || r.revenue  || 0),
    SalesRep: r.SalesRep || r['Sales Rep'] || ''
  }));
  toast(`✅ Loaded ${RAW_DATA.length} records`);
  populateFilters();
  applyFilters();
}

async function loadSampleData() {
  try {
    const resp = await fetch('data/sample_sales.csv');
    const text = await resp.text();
    parseCSV(text);
    toast('📊 Sample data loaded. Upload your own file to replace it.');
  } catch {
    showEmpty();
  }
}

function setupFilters() {
  ['filter-region','filter-category','filter-rep'].forEach(id => {
    document.getElementById(id).addEventListener('change', applyFilters);
  });
  document.getElementById('filter-date-from').addEventListener('change', applyFilters);
  document.getElementById('filter-date-to').addEventListener('change', applyFilters);
  document.getElementById('btn-reset').addEventListener('click', resetFilters);
  document.getElementById('btn-export').addEventListener('click', exportCSV);
  document.getElementById('table-search').addEventListener('input', applyFilters);
}

function populateFilters() {
  const regions = [...new Set(RAW_DATA.map(r => r.Region))].sort();
  const cats    = [...new Set(RAW_DATA.map(r => r.Category))].sort();
  const reps    = [...new Set(RAW_DATA.map(r => r.SalesRep))].sort();
  fillSelect('filter-region', regions);
  fillSelect('filter-category', cats);
  fillSelect('filter-rep', reps);
  const dates = RAW_DATA.map(r => r.Date).filter(Boolean).sort();
  if (dates.length) {
    document.getElementById('filter-date-from').value = dates[0];
    document.getElementById('filter-date-to').value   = dates[dates.length - 1];
  }
}

function fillSelect(id, options) {
  const sel = document.getElementById(id);
  const prev = sel.value;
  sel.innerHTML = '<option value="">All</option>';
  options.forEach(o => {
    const opt = document.createElement('option');
    opt.value = opt.textContent = o;
    sel.appendChild(opt);
  });
  if (prev) sel.value = prev;
}

function applyFilters() {
  const region = document.getElementById('filter-region').value;
  const cat    = document.getElementById('filter-category').value;
  const rep    = document.getElementById('filter-rep').value;
  const from   = document.getElementById('filter-date-from').value;
  const to     = document.getElementById('filter-date-to').value;
  const search = document.getElementById('table-search').value.toLowerCase();

  FILTERED = RAW_DATA.filter(r => {
    if (region && r.Region   !== region) return false;
    if (cat    && r.Category !== cat)    return false;
    if (rep    && r.SalesRep !== rep)    return false;
    if (from   && r.Date < from)         return false;
    if (to     && r.Date > to)           return false;
    if (search && !Object.values(r).join(' ').toLowerCase().includes(search)) return false;
    return true;
  });

  currentPage = 1;
  updateKPIs();
  updateCharts();
  renderTable();
}

function resetFilters() {
  ['filter-region','filter-category','filter-rep'].forEach(id => {
    document.getElementById(id).value = '';
  });
  document.getElementById('filter-date-from').value = '';
  document.getElementById('filter-date-to').value   = '';
  document.getElementById('table-search').value      = '';
  populateFilters();
  applyFilters();
}

function updateKPIs() {
  const totalRevenue  = FILTERED.reduce((s, r) => s + r.Revenue, 0);
  const totalUnits    = FILTERED.reduce((s, r) => s + r.Units, 0);
  const avgOrderValue = FILTERED.length ? totalRevenue / FILTERED.length : 0;
  const topProduct    = getTopProduct();
  const uniqueProd    = new Set(FILTERED.map(r => r.Product)).size;

  set('kpi-revenue',  formatINR(totalRevenue));
  set('kpi-units',    totalUnits.toLocaleString());
  set('kpi-aov',      formatINR(avgOrderValue));
  set('kpi-product',  topProduct);
  set('kpi-records',  FILTERED.length);
  set('kpi-products', uniqueProd);
}

function getTopProduct() {
  const map = {};
  FILTERED.forEach(r => { map[r.Product] = (map[r.Product] || 0) + r.Revenue; });
  return Object.entries(map).sort((a, b) => b[1] - a[1])[0]?.[0] || '—';
}

const PALETTE = ['#00e5a0','#7c6aff','#ff6b6b','#ffd93d','#38bdf8','#f97316','#a78bfa','#34d399'];

function updateCharts() {
  renderRevenueChart();
  renderCategoryChart();
  renderRegionChart();
  renderTopProductsChart();
  renderRepChart();
  renderMonthlyTable();
}

function renderRevenueChart() {
  const monthly = {};
  FILTERED.forEach(r => {
    const m = r.Date ? r.Date.slice(0,7) : 'Unknown';
    monthly[m] = (monthly[m] || 0) + r.Revenue;
  });
  const labels = Object.keys(monthly).sort();
  const values = labels.map(l => monthly[l]);
  destroyChart('revenueChart');
  const ctx = document.getElementById('revenueChart').getContext('2d');
  charts.revenueChart = new Chart(ctx, {
    type: 'line',
    data: {
      labels,
      datasets: [{
        label: 'Revenue',
        data: values,
        borderColor: '#00e5a0',
        backgroundColor: 'rgba(0,229,160,0.08)',
        borderWidth: 2,
        tension: 0.4,
        fill: true,
        pointBackgroundColor: '#00e5a0',
        pointRadius: 4
      }]
    },
    options: chartOpts({ prefix: '₹', compact: true })
  });
}

function renderCategoryChart() {
  const map = {};
  FILTERED.forEach(r => { map[r.Category] = (map[r.Category] || 0) + r.Revenue; });
  const labels = Object.keys(map);
  const values = labels.map(l => map[l]);
  destroyChart('categoryChart');
  const ctx = document.getElementById('categoryChart').getContext('2d');
  charts.categoryChart = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels,
      datasets: [{ data: values, backgroundColor: PALETTE, borderWidth: 0, hoverOffset: 6 }]
    },
    options: {
      ...donutOpts(),
      plugins: {
        ...donutOpts().plugins,
        tooltip: { callbacks: { label: c => ` ${c.label}: ${formatINR(c.raw)}` } }
      }
    }
  });
}

function renderRegionChart() {
  const map = {};
  FILTERED.forEach(r => { map[r.Region] = (map[r.Region] || 0) + r.Revenue; });
  const labels = Object.keys(map).sort();
  const values = labels.map(l => map[l]);
  destroyChart('regionChart');
  const ctx = document.getElementById('regionChart').getContext('2d');
  charts.regionChart = new Chart(ctx, {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label: 'Revenue',
        data: values,
        backgroundColor: PALETTE,
        borderRadius: 6,
        borderSkipped: false
      }]
    },
    options: chartOpts({ prefix: '₹', compact: true })
  });
}

function renderTopProductsChart() {
  const map = {};
  FILTERED.forEach(r => { map[r.Product] = (map[r.Product] || 0) + r.Revenue; });
  const sorted = Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 8);
  destroyChart('productsChart');
  const ctx = document.getElementById('productsChart').getContext('2d');
  charts.productsChart = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: sorted.map(e => e[0]),
      datasets: [{
        label: 'Revenue',
        data: sorted.map(e => e[1]),
        backgroundColor: PALETTE,
        borderRadius: 6,
        borderSkipped: false
      }]
    },
    options: chartOpts({ prefix: '₹', compact: true, indexAxis: 'y' })
  });
}

function renderRepChart() {
  const map = {};
  FILTERED.forEach(r => { map[r.SalesRep] = (map[r.SalesRep] || 0) + r.Revenue; });
  const sorted = Object.entries(map).sort((a, b) => b[1] - a[1]);
  destroyChart('repChart');
  const ctx = document.getElementById('repChart').getContext('2d');
  charts.repChart = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: sorted.map(e => e[0]),
      datasets: [{
        label: 'Revenue',
        data: sorted.map(e => e[1]),
        backgroundColor: '#7c6aff',
        borderRadius: 6
      }]
    },
    options: chartOpts({ prefix: '₹', compact: true })
  });
}

function renderMonthlyTable() {
  const monthly = {};
  FILTERED.forEach(r => {
    const m = r.Date ? r.Date.slice(0,7) : 'Unknown';
    if (!monthly[m]) monthly[m] = { revenue:0, units:0, orders:0 };
    monthly[m].revenue += r.Revenue;
    monthly[m].units   += r.Units;
    monthly[m].orders  += 1;
  });
  const tbody  = document.getElementById('monthly-tbody');
  const months = Object.keys(monthly).sort();
  let total = { revenue:0, units:0, orders:0 };
  tbody.innerHTML = months.map(m => {
    const d = monthly[m];
    total.revenue += d.revenue; total.units += d.units; total.orders += d.orders;
    return `<tr>
      <td>${m}</td>
      <td>${formatINR(d.revenue)}</td>
      <td>${d.units.toLocaleString()}</td>
      <td>${d.orders}</td>
      <td>${formatINR(d.orders ? d.revenue/d.orders : 0)}</td>
    </tr>`;
  }).join('') + `<tr style="font-weight:600;background:rgba(0,229,160,0.06)">
    <td>TOTAL</td>
    <td>${formatINR(total.revenue)}</td>
    <td>${total.units.toLocaleString()}</td>
    <td>${total.orders}</td>
    <td>${formatINR(total.orders ? total.revenue/total.orders : 0)}</td>
  </tr>`;
}

function renderTable() {
  const sorted = [...FILTERED].sort((a, b) => {
    let av = a[sortCol], bv = b[sortCol];
    if (typeof av === 'string') { av = av.toLowerCase(); bv = bv.toLowerCase(); }
    return (av > bv ? 1 : av < bv ? -1 : 0) * sortDir;
  });
  const total = sorted.length;
  const pages = Math.ceil(total / PAGE_SIZE) || 1;
  const slice = sorted.slice((currentPage-1)*PAGE_SIZE, currentPage*PAGE_SIZE);

  const tbody = document.getElementById('data-tbody');
  tbody.innerHTML = slice.map(r => `<tr>
    <td>${r.Date}</td>
    <td>${r.Product}</td>
    <td><span class="tag tag-${r.Category.toLowerCase()}">${r.Category}</span></td>
    <td>${r.Region}</td>
    <td>${r.Units}</td>
    <td>${formatINR(r.UnitPrice)}</td>
    <td style="color:var(--accent);font-weight:600">${formatINR(r.Revenue)}</td>
    <td>${r.SalesRep}</td>
  </tr>`).join('') || '<tr><td colspan="8" class="empty-state"><div class="icon">🔍</div>No matching records</td></tr>';

  document.getElementById('table-info').textContent =
    `Showing ${slice.length} of ${total} records`;

  const pag = document.getElementById('pagination');
  pag.innerHTML = '';
  for (let i = 1; i <= pages; i++) {
    const btn = document.createElement('button');
    btn.className = 'page-btn' + (i === currentPage ? ' active' : '');
    btn.textContent = i;
    btn.onclick = () => { currentPage = i; renderTable(); };
    pag.appendChild(btn);
  }
}

document.querySelectorAll('th[data-col]').forEach(th => {
  th.addEventListener('click', () => {
    const col = th.dataset.col;
    if (sortCol === col) sortDir *= -1; else { sortCol = col; sortDir = 1; }
    document.querySelectorAll('th[data-col]').forEach(t => t.textContent = t.dataset.label);
    th.textContent = th.dataset.label + (sortDir === 1 ? ' ↑' : ' ↓');
    renderTable();
  });
});

function exportCSV() {
  if (!FILTERED.length) return toast('⚠️ No data to export');
  const headers = ['Date','Product','Category','Region','Units','UnitPrice','Revenue','SalesRep'];
  const rows = FILTERED.map(r => headers.map(h => r[h]).join(','));
  const csv  = [headers.join(','), ...rows].join('\n');
  const blob = new Blob([csv], { type: 'text/csv' });
  const a    = document.createElement('a');
  a.href     = URL.createObjectURL(blob);
  a.download = `sales_export_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
  toast('📥 CSV exported!');
}

function formatINR(n) {
  if (n >= 1e7) return '₹' + (n/1e7).toFixed(2) + 'Cr';
  if (n >= 1e5) return '₹' + (n/1e5).toFixed(2) + 'L';
  return '₹' + Math.round(n).toLocaleString('en-IN');
}

function set(id, val) { const el = document.getElementById(id); if (el) el.textContent = val; }

function toast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 3000);
}

function showEmpty() {
  document.getElementById('kpi-grid').innerHTML =
    '<div class="empty-state"><div class="icon">📂</div><p>Upload a CSV or Excel file to begin</p></div>';
}

function destroyChart(id) { if (charts[id]) { charts[id].destroy(); delete charts[id]; } }

function chartOpts({ prefix='', compact=false, indexAxis='x' } = {}) {
  return {
    indexAxis,
    responsive: true,
    maintainAspectRatio: true,
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: {
          label: c => ` ${prefix}${compact ? compactNum(c.raw) : c.raw.toLocaleString()}`
        }
      }
    },
    scales: {
      x: { grid: { color:'#1e2330' }, ticks: { color:'#6b7280', font:{ family:'DM Mono', size:11 } } },
      y: { grid: { color:'#1e2330' }, ticks: { color:'#6b7280', font:{ family:'DM Mono', size:11 },
            callback: v => compact ? prefix+compactNum(v) : v } }
    }
  };
}

function donutOpts() {
  return {
    responsive: true,
    plugins: {
      legend: { position:'bottom', labels:{ color:'#6b7280', font:{ family:'DM Mono', size:11 }, padding:12 } }
    },
    cutout: '65%'
  };
}

function compactNum(n) {
  if (n >= 1e7) return (n/1e7).toFixed(1)+'Cr';
  if (n >= 1e5) return (n/1e5).toFixed(1)+'L';
  if (n >= 1000) return (n/1000).toFixed(0)+'K';
  return n;
}
