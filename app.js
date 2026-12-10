/**
 * app.js — SimplifyData
 * Supports: CSV · Excel (XLSX/XLS) · XML · PDF (table extraction)
 */

// ─────────────────────────────────────────────
// GLOBAL STATE
// ─────────────────────────────────────────────
let dataset   = [];
let headers   = [];
let fileName  = '';
let fileType  = '';   // 'csv' | 'excel' | 'xml' | 'pdf'

// Excel-specific: hold all sheets until user picks one
let _xlsxWorkbook = null;

// XML-specific: hold parsed doc + candidate paths
let _xmlDoc       = null;
let _xmlPaths     = [];

// PDF-specific: hold extracted table candidates
let _pdfTables    = [];

let chartInstance         = null;
let forecastChartInstance = null;

// ─────────────────────────────────────────────
// HTML ESCAPE — used anywhere user-supplied file
// content (sheet names, column headers, cell values,
// filenames) is interpolated into innerHTML
// ─────────────────────────────────────────────
function escapeHtml(v) {
    return String(v ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

// Configure PDF.js worker (CDN-matched version)
if (typeof pdfjsLib !== 'undefined') {
    pdfjsLib.GlobalWorkerOptions.workerSrc =
        'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
}

// ─────────────────────────────────────────────
// TOAST
// ─────────────────────────────────────────────
function showToast(message, type = 'success') {
    const t = document.createElement('div');
    t.className = `toast-msg ${type}`;
    t.textContent = message;
    document.body.appendChild(t);
    setTimeout(() => {
        t.style.transition = 'opacity 0.3s';
        t.style.opacity = '0';
        setTimeout(() => t.remove(), 300);
    }, 4500);
}

// ─────────────────────────────────────────────
// TAB SWITCHING
// ─────────────────────────────────────────────
const TAB_TITLES = {
    upload:      'Upload a Dataset',
    data:        'Data View',
    stats:       'Column Statistics',
    visualize:   'Chart Builder',
    correlation: 'Correlation Matrix',
    forecast:    'Linear Forecast',
    history:     'Dataset History',
};

function switchTab(name, el) {
    document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
    document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active'));

    const pane = document.getElementById('tab-' + name);
    if (pane) pane.classList.add('active');
    if (el)   el.classList.add('active');

    document.getElementById('topbarTitle').textContent = TAB_TITLES[name] || '';

    if (name === 'correlation') renderCorrelation();
    if (name === 'forecast')    populateForecastSelect();
    if (name === 'history')     renderHistory();
    if (name === 'upload')      renderRecentUploads();
}

// ─────────────────────────────────────────────
// FILE TYPE DETECTION
// ─────────────────────────────────────────────
function detectFileType(name) {
    const ext = name.split('.').pop().toLowerCase();
    if (['xlsx', 'xls', 'xlsm', 'xlsb'].includes(ext)) return 'excel';
    if (ext === 'xml')  return 'xml';
    if (ext === 'pdf')  return 'pdf';
    return 'csv'; // default
}

// ─────────────────────────────────────────────
// MASTER FILE HANDLER — routes to correct parser
// ─────────────────────────────────────────────
function handleFile(file) {
    if (!file) return;
    fileName = file.name;
    fileType = detectFileType(file.name);

    // Hide all pickers
    ['sheetPickerWrap', 'pdfPickerWrap', 'xmlPickerWrap'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.style.display = 'none';
    });

    switch (fileType) {
        case 'excel': return readExcel(file);
        case 'xml':   return readXML(file);
        case 'pdf':   return readPDF(file);
        default:      return readCSV(file);
    }
}

// ─────────────────────────────────────────────
// CSV PARSER
// ─────────────────────────────────────────────
function detectDelimiter(line) {
    const counts = { ',': 0, ';': 0, '\t': 0 };
    for (const ch of line) if (ch in counts) counts[ch]++;
    return Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
}

function parseLine(line, delimiter) {
    const result = [];
    let cur = '', inQ = false;
    for (const ch of line) {
        if (ch === '"') { inQ = !inQ; }
        else if (ch === delimiter && !inQ) { result.push(cur); cur = ''; }
        else cur += ch;
    }
    result.push(cur);
    return result;
}

function cleanHeader(h) {
    return h.toLowerCase().trim()
        .replace(/\s+/g, '_')
        .replace(/[^a-z0-9_]/g, '') || 'col';
}

function readCSV(file) {
    const reader = new FileReader();
    reader.onload = (ev) => {
        try {
            const text      = ev.target.result.replace(/\r\n/g, '\n').trim();
            const lines     = text.split('\n');
            if (lines.length < 2) throw new Error('File is empty or has only a header row.');

            const auto      = document.getElementById('autoDetect').checked;
            const delim     = auto ? detectDelimiter(lines[0]) : ',';
            const rawH      = parseLine(lines[0], delim);
            const cleanH    = rawH.map(cleanHeader);

            const rows = [];
            for (let i = 1; i < lines.length; i++) {
                if (!lines[i].trim()) continue;
                const vals = parseLine(lines[i], delim);
                const row  = {};
                cleanH.forEach((h, idx) => { row[h] = (vals[idx] ?? '').trim(); });
                rows.push(row);
            }

            headers  = cleanH;
            dataset  = rows;
            finaliseLoad({ delimiter: delim });
        } catch (err) {
            showToast('CSV error: ' + err.message, 'error');
        }
    };
    reader.readAsText(file);
}

// ─────────────────────────────────────────────
// EXCEL PARSER — SheetJS
// ─────────────────────────────────────────────
function readExcel(file) {
    const reader = new FileReader();
    reader.onload = (ev) => {
        try {
            const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
            _xlsxWorkbook = wb;

            if (wb.SheetNames.length === 1) {
                loadSheetByName(wb.SheetNames[0]);
            } else {
                showSheetPicker(wb);
            }
        } catch (err) {
            showToast('Excel error: ' + err.message, 'error');
        }
    };
    reader.readAsArrayBuffer(file);
}

function showSheetPicker(wb) {
    const wrap = document.getElementById('sheetPickerWrap');
    const list = document.getElementById('sheetList');
    wrap.style.display = 'block';
    list.innerHTML = '';

    wb.SheetNames.forEach(name => {
        const ws   = wb.Sheets[name];
        const ref  = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null;
        const rows = ref ? ref.e.r - ref.s.r : 0;
        const cols = ref ? ref.e.c - ref.s.c + 1 : 0;

        const card = document.createElement('div');
        card.className = 'picker-card';
        card.innerHTML = `
            <div class="picker-name">${escapeHtml(name)}</div>
            <div class="picker-sub">~${rows} rows · ${cols} columns</div>
        `;
        card.onclick = () => {
            wrap.style.display = 'none';
            loadSheetByName(name);
        };
        list.appendChild(card);
    });
}

function loadSheetByName(name) {
    const wb  = _xlsxWorkbook;
    const ws  = wb.Sheets[name];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    if (aoa.length < 2) {
        showToast(`Sheet "${name}" appears to be empty.`, 'warn');
        return;
    }

    const rawH = aoa[0].map(String);
    headers    = rawH.map(cleanHeader);
    dataset    = aoa.slice(1)
        .filter(row => row.some(v => v !== '' && v !== null && v !== undefined))
        .map(row => {
            const r = {};
            headers.forEach((h, i) => { r[h] = row[i] !== undefined ? String(row[i]) : ''; });
            return r;
        });

    finaliseLoad({ sheet: name });
}

// ─────────────────────────────────────────────
// XML PARSER — native DOMParser
// ─────────────────────────────────────────────
function readXML(file) {
    const reader = new FileReader();
    reader.onload = (ev) => {
        try {
            const parser = new DOMParser();
            const doc    = parser.parseFromString(ev.target.result, 'application/xml');
            const err    = doc.querySelector('parsererror');
            if (err) throw new Error('Invalid XML: ' + err.textContent.slice(0, 100));

            _xmlDoc   = doc;
            _xmlPaths = discoverXMLPaths(doc);

            if (_xmlPaths.length === 0) {
                throw new Error('No repeating element groups found in this XML.');
            } else if (_xmlPaths.length === 1) {
                loadXMLPath(_xmlPaths[0]);
            } else {
                showXMLPicker(_xmlPaths);
            }
        } catch (err) {
            showToast('XML error: ' + err.message, 'error');
        }
    };
    reader.readAsText(file);
}

/**
 * Find element tag names that appear > 1 time (i.e. repeating records).
 * Returns array of { tag, count, sampleKeys }.
 */
function discoverXMLPaths(doc) {
    const tagCounts = {};
    for (const el of doc.querySelectorAll('*')) {
        const tag = el.tagName;
        tagCounts[tag] = (tagCounts[tag] || 0) + 1;
    }

    return Object.entries(tagCounts)
        .filter(([, c]) => c > 1)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 8)
        .map(([tag, count]) => {
            const sample = doc.querySelector(tag);
            const childTags = sample
                ? [...new Set([...sample.children].map(c => c.tagName))]
                : [];
            const attrKeys  = sample ? [...sample.attributes].map(a => a.name) : [];
            const keys      = [...childTags, ...attrKeys];
            return { tag, count, keys };
        })
        .filter(p => p.keys.length > 0 || p.count > 2);
}

function showXMLPicker(paths) {
    const wrap = document.getElementById('xmlPickerWrap');
    const list = document.getElementById('xmlPathList');
    wrap.style.display = 'block';
    list.innerHTML = '';

    paths.forEach(p => {
        const card = document.createElement('div');
        card.className = 'picker-card';
        card.innerHTML = `
            <div class="picker-name">&lt;${escapeHtml(p.tag)}&gt;</div>
            <div class="picker-sub">${p.count} records · ${escapeHtml(p.keys.slice(0, 4).join(', '))}${p.keys.length > 4 ? '…' : ''}</div>
        `;
        card.onclick = () => {
            wrap.style.display = 'none';
            loadXMLPath(p);
        };
        list.appendChild(card);
    });
}

function loadXMLPath(path) {
    const elements = [..._xmlDoc.querySelectorAll(path.tag)];
    if (!elements.length) { showToast('No elements found for <' + path.tag + '>', 'warn'); return; }

    // Collect all possible keys from children + attributes
    const keySet = new Set();
    elements.slice(0, 50).forEach(el => {
        [...el.children].forEach(c  => keySet.add(c.tagName));
        [...el.attributes].forEach(a => keySet.add('@' + a.name));
    });

    const allKeys = [...keySet];
    headers = allKeys.map(k => cleanHeader(k.replace('@', 'attr_')));

    dataset = elements.map(el => {
        const row = {};
        allKeys.forEach((k, i) => {
            const h = headers[i];
            if (k.startsWith('@')) {
                row[h] = el.getAttribute(k.slice(1)) ?? '';
            } else {
                const child = el.querySelector(k);
                row[h] = child ? (child.textContent ?? '').trim() : '';
            }
        });
        return row;
    });

    finaliseLoad({ xmlTag: path.tag });
}

// ─────────────────────────────────────────────
// PDF PARSER — PDF.js (table extraction from text)
// ─────────────────────────────────────────────
async function readPDF(file) {
    const pdfWrap = document.getElementById('pdfPickerWrap');
    const pdfSub  = document.getElementById('pdfPickerSub');
    const pdfList = document.getElementById('pdfTableList');

    pdfSub.textContent  = 'Scanning pages…';
    pdfList.innerHTML   = '<div class="progress-wrap"><div class="spinner"></div> Extracting text from PDF…</div>';
    pdfWrap.style.display = 'block';

    try {
        const arrayBuf = await file.arrayBuffer();
        const pdf      = await pdfjsLib.getDocument({ data: arrayBuf }).promise;
        const numPages = pdf.numPages;

        const pageTexts = [];
        for (let p = 1; p <= numPages; p++) {
            const page  = await pdf.getPage(p);
            const tc    = await page.getTextContent();
            const items = tc.items.map(i => ({ str: i.str, x: Math.round(i.transform[4]), y: Math.round(i.transform[5]) }));
            pageTexts.push({ page: p, items });
        }

        _pdfTables = extractTablesFromPDF(pageTexts);

        if (_pdfTables.length === 0) {
            showToast('No structured tables detected in this PDF. Try a different file.', 'warn');
            pdfList.innerHTML = '<p class="muted-note">No table structures detected. The PDF may be scanned or contain only unstructured text.</p>';
            pdfSub.textContent = `${numPages} page(s) scanned — no tables found.`;
            return;
        }

        pdfSub.textContent = `${numPages} page(s) scanned · ${_pdfTables.length} table candidate(s) found.`;
        pdfList.innerHTML  = '';

        if (_pdfTables.length === 1) {
            pdfWrap.style.display = 'none';
            loadPDFTable(0);
            return;
        }

        _pdfTables.forEach((tbl, idx) => {
            const card = document.createElement('div');
            card.className = 'picker-card';
            card.innerHTML = `
                <div class="picker-name">Table ${idx + 1} — Page ${tbl.page}</div>
                <div class="picker-sub">${tbl.rows.length} rows · ${tbl.cols} columns</div>
            `;
            card.onclick = () => {
                pdfWrap.style.display = 'none';
                loadPDFTable(idx);
            };
            pdfList.appendChild(card);
        });

    } catch (err) {
        showToast('PDF error: ' + err.message, 'error');
        pdfWrap.style.display = 'none';
    }
}

/**
 * Heuristic table extraction from PDF text items.
 * Groups items by Y coordinate into rows, then by X into columns.
 */
function extractTablesFromPDF(pageTexts) {
    const tables = [];

    for (const { page, items } of pageTexts) {
        if (!items.length) continue;

        // Group by rounded Y (line)
        const lineMap = {};
        for (const it of items) {
            const key = it.y;
            if (!lineMap[key]) lineMap[key] = [];
            lineMap[key].push(it);
        }

        const lines = Object.entries(lineMap)
            .sort((a, b) => b[0] - a[0]) // PDF Y is bottom-up
            .map(([, its]) => its.sort((a, b) => a.x - b.x));

        // Detect consistent column X positions (heuristic)
        const colXs = detectColumnPositions(lines);
        if (colXs.length < 2) continue;

        // Build rows by snapping each token to the nearest column
        const tableRows = lines.map(line => {
            const row = Array(colXs.length).fill('');
            for (const it of line) {
                const col = nearestCol(it.x, colXs);
                row[col] = (row[col] ? row[col] + ' ' : '') + it.str.trim();
            }
            return row;
        }).filter(r => r.some(c => c.trim()));

        if (tableRows.length < 3) continue;

        tables.push({ page, rows: tableRows, cols: colXs.length });
    }

    return tables;
}

function detectColumnPositions(lines) {
    // Collect all X positions across lines
    const allX = lines.flatMap(l => l.map(it => it.x));
    if (!allX.length) return [];

    // Cluster nearby X values
    const sorted  = [...new Set(allX)].sort((a, b) => a - b);
    const clusters = [];
    let cluster    = [sorted[0]];

    for (let i = 1; i < sorted.length; i++) {
        if (sorted[i] - sorted[i - 1] < 20) {
            cluster.push(sorted[i]);
        } else {
            clusters.push(Math.round(cluster.reduce((a, b) => a + b) / cluster.length));
            cluster = [sorted[i]];
        }
    }
    clusters.push(Math.round(cluster.reduce((a, b) => a + b) / cluster.length));

    return clusters;
}

function nearestCol(x, colXs) {
    return colXs.reduce((best, cx, i) =>
        Math.abs(cx - x) < Math.abs(colXs[best] - x) ? i : best, 0);
}

function loadPDFTable(idx) {
    const tbl  = _pdfTables[idx];
    if (!tbl)  return;

    const rows    = tbl.rows;
    const rawH    = rows[0];
    headers       = rawH.map((h, i) => cleanHeader(h) || `col_${i + 1}`);

    dataset = rows.slice(1).map(row => {
        const r = {};
        headers.forEach((h, i) => { r[h] = (row[i] ?? '').trim(); });
        return r;
    }).filter(r => Object.values(r).some(v => v));

    finaliseLoad({ pdfTable: idx + 1 });
}

// ─────────────────────────────────────────────
// POST-PARSE — shared finalisation
// ─────────────────────────────────────────────
function finaliseLoad(meta = {}) {
    if (!dataset.length) {
        showToast('No data rows found in this file.', 'warn');
        return;
    }

    updateBadge();
    updateSidebarMeta();
    populateAxisSelects();
    populateStatSelect();
    renderDataTable();

    // Persist to IndexedDB
    dbSaveDataset({
        fileName,
        fileType,
        rowCount: dataset.length,
        colCount: headers.length,
        headers,
        dataset,
        meta,
    }).then(() => {
        renderRecentUploads();
    }).catch(e => console.warn('[DB] save failed:', e));

    showToast(`Loaded ${dataset.length.toLocaleString()} rows × ${headers.length} columns`, 'success');
    switchTab('data', document.querySelector('[data-tab="data"]'));
}

function updateBadge() {
    const badge = document.getElementById('fileTypeBadge');
    const labels = { csv: 'CSV', excel: 'Excel', xml: 'XML', pdf: 'PDF' };
    badge.textContent  = labels[fileType] || fileType.toUpperCase();
    badge.className    = `file-type-badge ${fileType}`;
    badge.style.display = 'inline-block';
}

function updateSidebarMeta() {
    document.getElementById('sidebarMeta').innerHTML = `
        <span class="meta-label">${escapeHtml(fileName)}</span>
        <span class="meta-rows">${dataset.length.toLocaleString()} rows · ${headers.length} cols</span>
    `;
}

// ─────────────────────────────────────────────
// NUMERIC UTILITIES
// ─────────────────────────────────────────────
function getNumericColumns() {
    return headers.filter(col =>
        dataset.some(r  => !isNaN(parseFloat(r[col])) && r[col] !== '') &&
        dataset.every(r => r[col] === '' || r[col] === null || !isNaN(parseFloat(r[col])))
    );
}

function columnValues(col) {
    return dataset.map(r => parseFloat(r[col])).filter(v => !isNaN(v));
}

// ─────────────────────────────────────────────
// DATA TABLE
// ─────────────────────────────────────────────
function renderDataTable(filtered) {
    const data = filtered || dataset;
    let html   = '<thead><tr>';
    headers.forEach(h => { html += `<th>${escapeHtml(h)}</th>`; });
    html += '</tr></thead><tbody>';
    data.slice(0, 150).forEach(row => {
        html += '<tr>';
        headers.forEach(h => {
            const v = escapeHtml(row[h] ?? '');
            html += `<td title="${v}">${v}</td>`;
        });
        html += '</tr>';
    });
    html += '</tbody>';
    document.getElementById('dataTable').innerHTML = html;
    document.getElementById('rowCount').textContent =
        `${data.length.toLocaleString()} rows`;
}

// ─────────────────────────────────────────────
// STATISTICS
// ─────────────────────────────────────────────
function populateStatSelect() {
    const sel = document.getElementById('statColumn');
    sel.innerHTML = '';
    getNumericColumns().forEach(col => {
        const o = document.createElement('option');
        o.value = o.textContent = col;
        sel.appendChild(o);
    });
    showColumnStats();
}

function showColumnStats() {
    const col    = document.getElementById('statColumn').value;
    const el     = document.getElementById('statsDisplay');
    if (!col) return;

    const values = columnValues(col);
    if (!values.length) {
        el.innerHTML = '<p class="muted-note">No numeric values in this column.</p>';
        return;
    }

    const sorted   = [...values].sort((a, b) => a - b);
    const n        = values.length;
    const mean     = values.reduce((a, b) => a + b, 0) / n;
    const median   = n % 2 === 0 ? (sorted[n/2-1] + sorted[n/2])/2 : sorted[Math.floor(n/2)];
    const variance = values.reduce((a, v) => a + (v - mean)**2, 0) / n;
    const std      = Math.sqrt(variance);
    const q1       = sorted[Math.floor(n * 0.25)];
    const q3       = sorted[Math.floor(n * 0.75)];

    const stats = [
        { label: 'Count',   value: n.toLocaleString() },
        { label: 'Mean',    value: mean.toFixed(4) },
        { label: 'Median',  value: median.toFixed(4) },
        { label: 'Std Dev', value: std.toFixed(4) },
        { label: 'Min',     value: Math.min(...values).toFixed(4) },
        { label: 'Max',     value: Math.max(...values).toFixed(4) },
        { label: 'Q1',      value: q1.toFixed(4) },
        { label: 'Q3',      value: q3.toFixed(4) },
        { label: 'IQR',     value: (q3 - q1).toFixed(4) },
        { label: 'Sum',     value: values.reduce((a,b)=>a+b,0).toFixed(2) },
    ];

    el.innerHTML = stats.map(s => `
        <div class="stat-card">
            <div class="stat-label">${s.label}</div>
            <div class="stat-value">${s.value}</div>
        </div>
    `).join('');
}

// ─────────────────────────────────────────────
// CHART BUILDER
// ─────────────────────────────────────────────
function populateAxisSelects() {
    const xSel = document.getElementById('xAxis');
    const ySel = document.getElementById('yAxis');
    xSel.innerHTML = ySel.innerHTML = '';
    headers.forEach(h => {
        const o = document.createElement('option');
        o.value = o.textContent = h;
        xSel.appendChild(o.cloneNode(true));
        ySel.appendChild(o.cloneNode(true));
    });
    if (ySel.options.length > 1) ySel.selectedIndex = 1;
}

function renderChart() {
    const x    = document.getElementById('xAxis').value;
    const y    = document.getElementById('yAxis').value;
    const type = document.getElementById('chartType').value;
    if (!y) return showToast('Select a Y axis column', 'error');

    const slice  = dataset.slice(0, 100);
    const labels = slice.map(r => r[x] || '');
    const values = slice.map(r => parseFloat(r[y]) || 0);

    if (chartInstance) chartInstance.destroy();
    chartInstance = new Chart(document.getElementById('mainChart'), {
        type,
        data: {
            labels,
            datasets: [{
                label: y,
                data: values,
                borderColor: '#c8f55a',
                backgroundColor: type === 'bar' ? 'rgba(200,245,90,0.55)' : 'rgba(200,245,90,0.12)',
                pointBackgroundColor: '#c8f55a',
                tension: 0.35,
                borderWidth: 2,
                pointRadius: type === 'scatter' ? 4 : 2,
            }],
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: { labels: { color: '#e8e8e8', font: { family: 'Space Mono' } } },
            },
            scales: {
                x: { ticks: { color: '#666', font: { family: 'Space Mono', size: 10 } }, grid: { color: '#282828' } },
                y: { ticks: { color: '#666', font: { family: 'Space Mono', size: 10 } }, grid: { color: '#282828' } },
            },
        },
    });
}

// ─────────────────────────────────────────────
// CORRELATION
// ─────────────────────────────────────────────
function pearson(col1, col2) {
    const xs = columnValues(col1);
    const ys = columnValues(col2);
    const n  = Math.min(xs.length, ys.length);
    if (n < 2) return 0;
    const mx = xs.slice(0,n).reduce((a,b)=>a+b)/n;
    const my = ys.slice(0,n).reduce((a,b)=>a+b)/n;
    let num=0, dx2=0, dy2=0;
    for (let i=0; i<n; i++) {
        const dx=xs[i]-mx, dy=ys[i]-my;
        num+=dx*dy; dx2+=dx*dx; dy2+=dy*dy;
    }
    return dx2&&dy2 ? num/Math.sqrt(dx2*dy2) : 0;
}

function renderCorrelation() {
    const numCols = getNumericColumns();
    const el      = document.getElementById('corrTable');
    if (numCols.length < 2) {
        el.innerHTML = '<p class="muted-note">Need at least 2 numeric columns.</p>';
        return;
    }
    let html = '<table class="corr-table"><thead><tr><th></th>';
    numCols.forEach(c => { html += `<th>${escapeHtml(c)}</th>`; });
    html += '</tr></thead><tbody>';
    numCols.forEach(c1 => {
        html += `<tr><th>${escapeHtml(c1)}</th>`;
        numCols.forEach(c2 => {
            const self = c1 === c2;
            const r    = self ? 1 : pearson(c1, c2);
            const cls  = self ? 'corr-self' : r > 0.5 ? 'corr-pos' : r < -0.3 ? 'corr-neg' : 'corr-neutral';
            html += `<td class="${cls}">${r.toFixed(3)}</td>`;
        });
        html += '</tr>';
    });
    html += '</tbody></table>';
    el.innerHTML = html;
}

// ─────────────────────────────────────────────
// FORECAST
// ─────────────────────────────────────────────
function populateForecastSelect() {
    const sel = document.getElementById('forecastColumn');
    sel.innerHTML = '';
    getNumericColumns().forEach(col => {
        const o = document.createElement('option');
        o.value = o.textContent = col;
        sel.appendChild(o);
    });
    runForecast();
}

function runForecast() {
    const col    = document.getElementById('forecastColumn').value;
    const el     = document.getElementById('forecastResult');
    if (!col) return;

    const values = columnValues(col);
    if (values.length < 5) {
        el.innerHTML = '<span class="muted-note">Need at least 5 data points.</span>';
        return;
    }

    const n = values.length;
    let sx=0, sy=0, sxy=0, sx2=0;
    for (let i=0; i<n; i++) { sx+=i; sy+=values[i]; sxy+=i*values[i]; sx2+=i*i; }
    const slope     = (n*sxy - sx*sy) / (n*sx2 - sx*sx);
    const intercept = (sy - slope*sx) / n;
    const nextVal   = intercept + slope*n;

    const mean = sy/n;
    let ss_tot=0, ss_res=0;
    for (let i=0; i<n; i++) {
        ss_tot += (values[i]-mean)**2;
        ss_res += (values[i]-(intercept+slope*i))**2;
    }
    const r2 = ss_tot ? 1 - ss_res/ss_tot : 0;

    el.innerHTML = `
        <strong>Column:</strong> ${escapeHtml(col)}<br>
        <strong>Trend:</strong> ${slope > 0 ? '↑ Upward' : '↓ Downward'} &nbsp;|&nbsp; slope = ${slope.toFixed(4)}<br>
        <strong>R²:</strong> ${r2.toFixed(4)}<br>
        <strong>Next predicted value:</strong> <span class="forecast-val">${nextVal.toFixed(3)}</span>
    `;

    const futureLabels = Array.from({length:10},(_,i)=>`t+${i+1}`);
    const futureVals   = Array.from({length:10},(_,i)=>intercept+slope*(n+i));

    if (forecastChartInstance) forecastChartInstance.destroy();
    forecastChartInstance = new Chart(document.getElementById('forecastChart'), {
        type: 'line',
        data: {
            labels: futureLabels,
            datasets: [{
                label: `${col} forecast`,
                data: futureVals,
                borderColor: '#5a9cf5',
                backgroundColor: 'rgba(90,156,245,0.1)',
                borderDash: [6,4],
                tension: 0.4,
                borderWidth: 2,
                pointBackgroundColor: '#5a9cf5',
            }],
        },
        options: {
            responsive: true,
            plugins: { legend: { labels: { color: '#e8e8e8', font: { family: 'Space Mono' } } } },
            scales: {
                x: { ticks: { color: '#666' }, grid: { color: '#282828' } },
                y: { ticks: { color: '#666' }, grid: { color: '#282828' } },
            },
        },
    });
}

// ─────────────────────────────────────────────
// HISTORY
// ─────────────────────────────────────────────
const TYPE_BADGE_HTML = {
    csv:   '<span class="file-type-badge csv"  style="font-size:10px;padding:2px 6px">CSV</span>',
    excel: '<span class="file-type-badge excel" style="font-size:10px;padding:2px 6px">Excel</span>',
    xml:   '<span class="file-type-badge xml"  style="font-size:10px;padding:2px 6px">XML</span>',
    pdf:   '<span class="file-type-badge pdf"  style="font-size:10px;padding:2px 6px">PDF</span>',
};

function formatDate(iso) {
    const d = new Date(iso);
    return d.toLocaleDateString('en-ZA', { day: 'numeric', month: 'short', year: 'numeric' })
        + ' ' + d.toLocaleTimeString('en-ZA', { hour: '2-digit', minute: '2-digit' });
}

function buildFileCard(r, showLoad = true) {
    const badge = TYPE_BADGE_HTML[r.fileType] || '';
    return `
        <div class="file-card">
            <div class="file-card-name">${escapeHtml(r.fileName)}</div>
            <div class="file-card-meta" style="margin-top:4px">
                <span>${r.rowCount.toLocaleString()} rows</span> ·
                <span>${r.colCount} cols</span> ·
                ${formatDate(r.uploadedAt)}
            </div>
            <div class="file-card-actions">
                ${badge}
                ${showLoad ? `<button class="btn-xs" onclick="loadFromHistory(${r.id})">Load</button>` : ''}
                <button class="btn-xs danger" onclick="deleteFromHistory(${r.id})">Delete</button>
            </div>
        </div>
    `;
}

async function renderHistory() {
    const el = document.getElementById('historyList');
    el.innerHTML = '<p class="muted-note">Loading…</p>';
    try {
        const records = await dbListDatasets();
        if (!records.length) {
            el.innerHTML = '<p class="history-empty">No datasets saved yet.</p>';
            return;
        }
        el.innerHTML = records.map(r => buildFileCard(r)).join('');
    } catch (err) {
        el.innerHTML = `<p class="muted-note">Error: ${escapeHtml(err.message)}</p>`;
    }
}

async function renderRecentUploads() {
    const el = document.getElementById('recentList');
    try {
        const records = await dbListDatasets();
        if (!records.length) { el.innerHTML = '<p class="muted-note">No previous uploads yet.</p>'; return; }
        el.innerHTML = records.slice(0, 6).map(r => buildFileCard(r)).join('');
    } catch (_) { el.innerHTML = ''; }
}

async function loadFromHistory(id) {
    try {
        const r = await dbGetDataset(id);
        if (!r) return showToast('Not found.', 'error');
        headers  = r.headers;
        dataset  = r.dataset;
        fileName = r.fileName;
        fileType = r.fileType || 'csv';
        finaliseLoad(r.meta || {});
        showToast(`Reloaded "${r.fileName}" from history`, 'info');
    } catch (err) { showToast('Load error: ' + err.message, 'error'); }
}

async function deleteFromHistory(id) {
    try {
        await dbDeleteDataset(id);
        showToast('Deleted.', 'info');
        renderHistory();
        renderRecentUploads();
    } catch (err) { showToast('Delete error: ' + err.message, 'error'); }
}

// ─────────────────────────────────────────────
// RESET
// ─────────────────────────────────────────────
function resetData() {
    dataset = []; headers = []; fileName = ''; fileType = '';
    _xlsxWorkbook = null; _xmlDoc = null; _xmlPaths = []; _pdfTables = [];

    ['sheetPickerWrap','pdfPickerWrap','xmlPickerWrap'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.style.display = 'none';
    });

    ['dataTable','statsDisplay','corrTable','forecastResult'].forEach(id => {
        document.getElementById(id).innerHTML = '';
    });

    if (chartInstance)         chartInstance.destroy();
    if (forecastChartInstance) forecastChartInstance.destroy();

    const badge = document.getElementById('fileTypeBadge');
    badge.style.display = 'none';

    document.getElementById('sidebarMeta').innerHTML =
        '<span class="meta-label">No file loaded</span>';

    showToast('Data cleared.', 'info');
    switchTab('upload', document.querySelector('[data-tab="upload"]'));
}

// ─────────────────────────────────────────────
// EVENT LISTENERS
// ─────────────────────────────────────────────
document.getElementById('fileInput').addEventListener('change', e => {
    handleFile(e.target.files[0]);
    e.target.value = ''; // allow re-uploading same file
});

const dropZone = document.getElementById('dropZone');
dropZone.addEventListener('dragover',  e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', ()  => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    handleFile(e.dataTransfer.files[0]);
});

document.getElementById('searchInput').addEventListener('input', function () {
    const term = this.value.toLowerCase();
    renderDataTable(term
        ? dataset.filter(r => Object.values(r).some(v => String(v).toLowerCase().includes(term)))
        : dataset
    );
});

// ─────────────────────────────────────────────
// INIT
// ─────────────────────────────────────────────
(async function init() {
    try { await openDB(); } catch (_) {}
    renderRecentUploads();
})();