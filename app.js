// ─── State ───────────────────────────────────────────────
let parsedData = [];   // Array of row objects  { col: value, ... }
let headers    = [];   // Column names
let barChartInstance = null;
let pieChartInstance = null;

// ─── DOM Elements ─────────────────────────────────────────
const fileInput     = document.getElementById('fileInput');
const dashboard     = document.getElementById('dashboard');
const uploadSection = document.getElementById('upload-section');
const resetBtn      = document.getElementById('reset-btn');
const errorMsg      = document.getElementById('error-msg');
const xSelect       = document.getElementById('x-axis-select');
const ySelect       = document.getElementById('y-axis-select');
const renderBtn     = document.getElementById('render-btn');
const sheetTitle    = document.getElementById('sheet-title');

// ─── File Upload Handler ───────────────────────────────────
fileInput.addEventListener('change', function (e) {
  const file = e.target.files[0];
  if (!file) return;

  showError('');

  const reader = new FileReader();
  reader.onload = function (event) {
    try {
      const data   = new Uint8Array(event.target.result);
      const workbook = XLSX.read(data, { type: 'array' });

      // Use first sheet
      const sheetName = workbook.SheetNames[0];
      sheetTitle.textContent = `📋 ${file.name}  —  Sheet: ${sheetName}`;

      const sheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: '' });

      if (!jsonData.length) {
        showError('Sheet is empty or unreadable.');
        return;
      }

      parsedData = jsonData;
      headers    = Object.keys(jsonData[0]);

      populateSelectors();
      renderSummaryCards();
      renderTable();
      renderCharts();   // auto-render with defaults

      uploadSection.style.display = 'none';
      dashboard.style.display     = 'block';

    } catch (err) {
      showError('Could not read file: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
});

// ─── Populate column dropdowns ────────────────────────────
function populateSelectors() {
  xSelect.innerHTML = '';
  ySelect.innerHTML = '';

  headers.forEach((h, i) => {
    const optX = new Option(h, h);
    const optY = new Option(h, h);
    xSelect.appendChild(optX);
    ySelect.appendChild(optY);
  });

  // Auto-pick: first column for X, first numeric column for Y
  const numericCol = headers.find(h => parsedData.some(row => !isNaN(parseFloat(row[h]))));
  if (numericCol) ySelect.value = numericCol;
  // Default x to first column if it differs from y
  if (headers[0] !== numericCol) xSelect.value = headers[0];
}

// ─── Summary Cards ────────────────────────────────────────
function renderSummaryCards() {
  const container = document.getElementById('summary-cards');
  container.innerHTML = '';

  const numericCols = headers.filter(h =>
    parsedData.every(row => row[h] === '' || !isNaN(parseFloat(row[h])))
    && parsedData.some(row => !isNaN(parseFloat(row[h])))
  );

  // Card: total rows
  addCard(container, 'Total Rows', parsedData.length);
  addCard(container, 'Columns', headers.length);

  // Cards for each numeric column: sum + avg
  numericCols.slice(0, 4).forEach(col => {
    const values = parsedData
      .map(r => parseFloat(r[col]))
      .filter(v => !isNaN(v));
    const sum = values.reduce((a, b) => a + b, 0);
    const avg = (sum / values.length).toFixed(2);
    addCard(container, `Sum of ${col}`, sum.toLocaleString());
    addCard(container, `Avg of ${col}`, avg);
  });
}

function addCard(container, label, value) {
  const card = document.createElement('div');
  card.className = 'card';
  card.innerHTML = `<span class="card-label">${label}</span><span class="card-value">${value}</span>`;
  container.appendChild(card);
}

// ─── Chart Rendering ──────────────────────────────────────
renderBtn.addEventListener('click', renderCharts);

function renderCharts() {
  const xCol = xSelect.value;
  const yCol = ySelect.value;

  const labels = parsedData.map(row => String(row[xCol]));
  const values = parsedData.map(row => parseFloat(row[yCol]) || 0);

  const colors = generateColors(labels.length);

  // --- Bar Chart ---
  if (barChartInstance) barChartInstance.destroy();
  const barCtx = document.getElementById('barChart').getContext('2d');
  barChartInstance = new Chart(barCtx, {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label: yCol,
        data: values,
        backgroundColor: colors,
        borderColor: colors.map(c => c.replace('0.7', '1')),
        borderWidth: 1
      }]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: false },
        title:  { display: true, text: `${yCol} by ${xCol}` }
      },
      scales: { y: { beginAtZero: true } }
    }
  });

  // --- Pie Chart ---
  // Aggregate values by label for pie
  const aggregated = {};
  parsedData.forEach(row => {
    const key = String(row[xCol]);
    const val = parseFloat(row[yCol]) || 0;
    aggregated[key] = (aggregated[key] || 0) + val;
  });
  const pieLabels = Object.keys(aggregated);
  const pieValues = Object.values(aggregated);
  const pieColors = generateColors(pieLabels.length);

  if (pieChartInstance) pieChartInstance.destroy();
  const pieCtx = document.getElementById('pieChart').getContext('2d');
  pieChartInstance = new Chart(pieCtx, {
    type: 'pie',
    data: {
      labels: pieLabels,
      datasets: [{
        data: pieValues,
        backgroundColor: pieColors,
      }]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { position: 'bottom' },
        title:  { display: true, text: `${yCol} Distribution by ${xCol}` }
      }
    }
  });
}

// ─── Table Preview ────────────────────────────────────────
function renderTable() {
  const container = document.getElementById('table-container');
  const previewRows = parsedData.slice(0, 10);

  let html = '<table><thead><tr>';
  headers.forEach(h => { html += `<th>${h}</th>`; });
  html += '</tr></thead><tbody>';

  previewRows.forEach(row => {
    html += '<tr>';
    headers.forEach(h => { html += `<td>${row[h]}</td>`; });
    html += '</tr>';
  });

  html += '</tbody></table>';
  container.innerHTML = html;
}

// ─── Reset ────────────────────────────────────────────────
resetBtn.addEventListener('click', () => {
  parsedData = [];
  headers    = [];
  fileInput.value = '';
  dashboard.style.display     = 'none';
  uploadSection.style.display = 'block';
  if (barChartInstance) { barChartInstance.destroy(); barChartInstance = null; }
  if (pieChartInstance) { pieChartInstance.destroy(); pieChartInstance = null; }
});

// ─── Helpers ──────────────────────────────────────────────
function showError(msg) {
  errorMsg.textContent = msg;
  errorMsg.style.display = msg ? 'block' : 'none';
}

function generateColors(count) {
  const palette = [
    'rgba(54,162,235,0.7)',  'rgba(255,99,132,0.7)',
    'rgba(75,192,192,0.7)',  'rgba(255,206,86,0.7)',
    'rgba(153,102,255,0.7)', 'rgba(255,159,64,0.7)',
    'rgba(99,255,132,0.7)',  'rgba(235,54,162,0.7)',
    'rgba(192,75,75,0.7)',   'rgba(86,255,206,0.7)',
  ];
  const colors = [];
  for (let i = 0; i < count; i++) colors.push(palette[i % palette.length]);
  return colors;
}