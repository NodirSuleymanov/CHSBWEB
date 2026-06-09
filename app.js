// ─── State ───────────────────────────────────────────────
const state = { files: [] };

// ─── DOM elementlar ──────────────────────────────────────
const uploadArea  = document.getElementById('uploadArea');
const fileInput   = document.getElementById('fileInput');
const fileList    = document.getElementById('fileList');
const fileItems   = document.getElementById('fileItems');
const clearBtn    = document.getElementById('clearBtn');
const calcRow     = document.getElementById('calcRow');
const calcBtn     = document.getElementById('calcBtn');
const loading     = document.getElementById('loading');
const results     = document.getElementById('results');
const summaryCards= document.getElementById('summaryCards');
const sheetResults= document.getElementById('sheetResults');

// ─── Drag & Drop ─────────────────────────────────────────
uploadArea.addEventListener('dragover', e => {
  e.preventDefault();
  uploadArea.classList.add('dragover');
});
uploadArea.addEventListener('dragleave', () => {
  uploadArea.classList.remove('dragover');
});
uploadArea.addEventListener('drop', e => {
  e.preventDefault();
  uploadArea.classList.remove('dragover');
  addFiles(Array.from(e.dataTransfer.files));
});
fileInput.addEventListener('change', () => {
  addFiles(Array.from(fileInput.files));
  fileInput.value = '';
});

// ─── Fayl qo'shish ───────────────────────────────────────
function addFiles(newFiles) {
  const allowed = ['.xlsx', '.xls', '.xlsm'];
  newFiles.forEach(f => {
    const ext = f.name.slice(f.name.lastIndexOf('.')).toLowerCase();
    if (!allowed.includes(ext)) {
      alert(`"${f.name}" — qo'llab-quvvatlanmaydigan format!`);
      return;
    }
    if (state.files.find(x => x.name === f.name)) return; // dublikat
    state.files.push(f);
  });
  renderFileList();
}

function renderFileList() {
  if (state.files.length === 0) {
    fileList.style.display = 'none';
    calcRow.style.display  = 'none';
    results.style.display  = 'none';
    return;
  }
  fileList.style.display = 'block';
  calcRow.style.display  = 'flex';
  fileItems.innerHTML = '';
  state.files.forEach((f, i) => {
    const li = document.createElement('li');
    li.innerHTML = `
      <span class="file-icon">📄</span>
      <span class="file-name">${f.name}</span>
      <span class="file-size">${formatSize(f.size)}</span>
      <button class="btn-remove" data-index="${i}">✕</button>
    `;
    fileItems.appendChild(li);
  });
  // Remove tugmachalari
  fileItems.querySelectorAll('.btn-remove').forEach(btn => {
    btn.addEventListener('click', () => {
      state.files.splice(+btn.dataset.index, 1);
      renderFileList();
    });
  });
}

clearBtn.addEventListener('click', () => {
  state.files = [];
  renderFileList();
});

// ─── Hisoblash ───────────────────────────────────────────
calcBtn.addEventListener('click', async () => {
  if (state.files.length === 0) return;

  loading.style.display  = 'flex';
  results.style.display  = 'none';
  calcBtn.disabled       = true;

  const allSheetData = [];

  for (const file of state.files) {
    const data = await readFile(file);
    const wb   = XLSX.read(data, { type: 'array' });

    for (const sheetName of wb.SheetNames) {
      const ws     = wb.Sheets[sheetName];
      const rows   = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
      const parsed = parseSheet(rows, file.name, sheetName);
      if (parsed) allSheetData.push(parsed);
    }
  }

  loading.style.display = 'none';
  calcBtn.disabled      = false;

  if (allSheetData.length === 0) {
    alert("Hech bir varaqda CHSB ustuni topilmadi!");
    return;
  }

  renderResults(allSheetData);
});

// ─── Fayl o'qish (ArrayBuffer) ───────────────────────────
function readFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload  = e => resolve(new Uint8Array(e.target.result));
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

// ─── CHSB ustunini topish ────────────────────────────────
function findChsbColumn(rows) {
  for (let r = 0; r < Math.min(10, rows.length); r++) {
    const row = rows[r];
    for (let c = 0; c < row.length; c++) {
      const val = String(row[c] ?? '').toUpperCase();
      if (val.includes('CHSB')) {
        return { chsbCol: c, headerRow: r };
      }
    }
  }
  return null;
}

// ─── Ism ustunini topish ─────────────────────────────────
function findNameColumn(headerRow) {
  for (let c = 0; c < headerRow.length; c++) {
    const val = String(headerRow[c] ?? '').toLowerCase();
    if (['ism', 'familiya', 'son', 'o\'quvchi', 'name'].some(k => val.includes(k))) {
      return c;
    }
  }
  return 1; // default: 2-ustun
}

// ─── Varaqni qayta ishlash ───────────────────────────────
function parseSheet(rows, fileName, sheetName) {
  const found = findChsbColumn(rows);
  if (!found) return null;

  const { chsbCol, headerRow } = found;
  const nameCol = findNameColumn(rows[headerRow]);

  const students = [];

  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every(c => c === null)) continue;

    const rowNum = row[0];
    const name   = row[nameCol];
    const chsb   = row[chsbCol];

    // Tartib raqami yo'q va ism ham yo'q — sarlavha yoki bo'sh
    if (!isNumeric(rowNum) && !name) continue;

    const studentName = name ? String(name).trim() : `O'quvchi #${rowNum}`;
    const score       = isNumeric(chsb) ? parseFloat(chsb) : null;

    students.push({ name: studentName, score });
  }

  if (students.length === 0) return null;

  const validScores = students.map(s => s.score).filter(s => s !== null);
  const total       = validScores.reduce((a, b) => a + b, 0);
  const average     = validScores.length ? total / validScores.length : 0;
  const max         = validScores.length ? Math.max(...validScores) : 0;
  const min         = validScores.length ? Math.min(...validScores) : 0;

  return { fileName, sheetName, students, validScores, total, average, max, min };
}

// ─── Natijalarni render qilish ───────────────────────────
function renderResults(allData) {
  results.style.display = 'block';

  // ── Umumiy xulosa ──
  const grandTotal   = allData.reduce((a, d) => a + d.total, 0);
  const grandCount   = allData.reduce((a, d) => a + d.validScores.length, 0);
  const grandAvg     = grandCount ? grandTotal / grandCount : 0;
  const grandMax     = Math.max(...allData.map(d => d.max));
  const grandMin     = Math.min(...allData.filter(d => d.validScores.length).map(d => d.min));

  summaryCards.innerHTML = `
    <div class="card card-blue">
      <div class="card-val">${grandCount}</div>
      <div class="card-label">Jami o'quvchilar</div>
    </div>
    <div class="card card-green">
      <div class="card-val">${grandTotal.toFixed(1)}</div>
      <div class="card-label">Jami ball (yig'indi)</div>
    </div>
    <div class="card card-purple">
      <div class="card-val">${grandAvg.toFixed(2)}</div>
      <div class="card-label">O'rtacha ball</div>
    </div>
    <div class="card card-orange">
      <div class="card-val">${grandMax}</div>
      <div class="card-label">Eng yuqori ball</div>
    </div>
    <div class="card card-red">
      <div class="card-val">${grandMin}</div>
      <div class="card-label">Eng past ball</div>
    </div>
  `;

  // ── Har bir varaq ──
  sheetResults.innerHTML = '';

  allData.forEach(data => {
    const section = document.createElement('div');
    section.className = 'sheet-section';

    // Sarlavha
    const header = document.createElement('div');
    header.className = 'sheet-header';
    header.innerHTML = `
      <div class="sheet-title">
        <span class="sheet-file">📄 ${data.fileName}</span>
        <span class="sheet-name">— ${data.sheetName}</span>
      </div>
      <div class="sheet-stats">
        <span class="stat">Jami: <b>${data.total.toFixed(1)}</b></span>
        <span class="stat">O'rtacha: <b>${data.average.toFixed(2)}</b></span>
        <span class="stat">Max: <b>${data.max}</b></span>
        <span class="stat">Min: <b>${data.min}</b></span>
      </div>
    `;
    section.appendChild(header);

    // Jadval
    const table = document.createElement('table');
    table.className = 'result-table';
    table.innerHTML = `
      <thead>
        <tr>
          <th>№</th>
          <th>O'quvchi ismi</th>
          <th>CHSB bali</th>
          <th>Holat</th>
        </tr>
      </thead>
    `;
    const tbody = document.createElement('tbody');

    data.students.forEach((s, i) => {
      const tr = document.createElement('tr');
      const scoreStr  = s.score !== null ? s.score.toFixed(1) : '—';
      const badgeClass = s.score === null ? 'badge-none'
                       : s.score >= 30    ? 'badge-high'
                       : s.score >= 20    ? 'badge-mid'
                       :                    'badge-low';
      const badgeText  = s.score === null ? 'Ball yo\'q'
                       : s.score >= 30    ? 'Yuqori'
                       : s.score >= 20    ? 'O\'rta'
                       :                   'Past';
      tr.innerHTML = `
        <td>${i + 1}</td>
        <td>${s.name}</td>
        <td class="score-cell">${scoreStr}</td>
        <td><span class="badge ${badgeClass}">${badgeText}</span></td>
      `;
      tbody.appendChild(tr);
    });

    table.appendChild(tbody);
    section.appendChild(table);
    sheetResults.appendChild(section);
  });

  results.scrollIntoView({ behavior: 'smooth' });
}

// ─── Yordamchi funksiyalar ────────────────────────────────
function isNumeric(val) {
  if (val === null || val === undefined || val === '') return false;
  return !isNaN(parseFloat(val)) && isFinite(val);
}

function formatSize(bytes) {
  if (bytes < 1024)       return bytes + ' B';
  if (bytes < 1024*1024)  return (bytes/1024).toFixed(1) + ' KB';
  return (bytes/1024/1024).toFixed(1) + ' MB';
}
