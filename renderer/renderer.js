let excelPath = null;
let docxPath = null;
let excelInfo = null;
let lastSavedPath = null;

const excelDrop = document.getElementById('excelDrop');
const docxDrop = document.getElementById('docxDrop');
const excelLabel = document.getElementById('excelLabel');
const docxLabel = document.getElementById('docxLabel');
const excelOptions = document.getElementById('excelOptions');
const sheetSelect = document.getElementById('sheetSelect');
const columnSelect = document.getElementById('columnSelect');
const skipHeader = document.getElementById('skipHeader');
const previewWrap = document.getElementById('excelPreview');
const previewTable = document.getElementById('previewTable');
const prefixInput = document.getElementById('prefixInput');
const fontSizeInput = document.getElementById('fontSizeInput');
const generateBtn = document.getElementById('generateBtn');
const statusEl = document.getElementById('status');
const openLocBtn = document.getElementById('openLocBtn');

function colIndexToLetter(idx) {
  let s = '';
  idx += 1;
  while (idx > 0) {
    const rem = (idx - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    idx = Math.floor((idx - 1) / 26);
  }
  return s;
}

function setStatus(msg, type) {
  statusEl.textContent = msg;
  statusEl.className = 'status' + (type ? ' ' + type : '');
}

function checkReady() {
  generateBtn.disabled = !(excelPath && docxPath);
}

// ---- Excel selection ----
async function handleExcelPath(p) {
  if (!p) return;
  excelPath = p;
  excelLabel.textContent = p.split(/[\\/]/).pop();
  excelDrop.classList.add('filled');

  excelInfo = await window.api.readExcelInfo(p);
  sheetSelect.innerHTML = '';
  excelInfo.sheets.forEach((s) => {
    const opt = document.createElement('option');
    opt.value = s.name;
    opt.textContent = `${s.name} (${s.rowCount} satır)`;
    sheetSelect.appendChild(opt);
  });
  excelOptions.hidden = false;
  populateColumns();
  renderPreview();
  checkReady();
}

function populateColumns() {
  const sheet = excelInfo.sheets.find((s) => s.name === sheetSelect.value) || excelInfo.sheets[0];
  columnSelect.innerHTML = '';
  for (let i = 0; i < Math.max(sheet.maxCols, 1); i++) {
    const opt = document.createElement('option');
    opt.value = colIndexToLetter(i);
    const headerVal = (sheet.preview[0] && sheet.preview[0][i]) || '';
    opt.textContent = `${colIndexToLetter(i)}${headerVal ? '  —  ' + String(headerVal).slice(0, 20) : ''}`;
    columnSelect.appendChild(opt);
  }
  // isim benzeri bir sütun varsa otomatik seç (son sütun genelde isim sütunu)
  columnSelect.selectedIndex = Math.max(sheet.maxCols - 1, 0);
}

function renderPreview() {
  const sheet = excelInfo.sheets.find((s) => s.name === sheetSelect.value) || excelInfo.sheets[0];
  previewTable.innerHTML = '';
  sheet.preview.forEach((row) => {
    const tr = document.createElement('tr');
    for (let i = 0; i < sheet.maxCols; i++) {
      const td = document.createElement('td');
      td.textContent = row[i] !== undefined ? row[i] : '';
      tr.appendChild(td);
    }
    previewTable.appendChild(tr);
  });
  previewWrap.hidden = false;
}

sheetSelect.addEventListener('change', () => {
  populateColumns();
  renderPreview();
});
columnSelect.addEventListener('change', renderPreview);

excelDrop.addEventListener('click', async () => {
  const p = await window.api.pickExcel();
  if (p) handleExcelPath(p);
});
excelDrop.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') excelDrop.click();
});
excelDrop.addEventListener('dragover', (e) => { e.preventDefault(); excelDrop.classList.add('drag'); });
excelDrop.addEventListener('dragleave', () => excelDrop.classList.remove('drag'));
excelDrop.addEventListener('drop', (e) => {
  e.preventDefault();
  excelDrop.classList.remove('drag');
  const f = e.dataTransfer.files[0];
  if (f) handleExcelPath(f.path);
});

// ---- Word template selection ----
function handleDocxPath(p) {
  if (!p) return;
  docxPath = p;
  docxLabel.textContent = p.split(/[\\/]/).pop();
  docxDrop.classList.add('filled');
  checkReady();
}

docxDrop.addEventListener('click', async () => {
  const p = await window.api.pickDocx();
  if (p) handleDocxPath(p);
});
docxDrop.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') docxDrop.click();
});
docxDrop.addEventListener('dragover', (e) => { e.preventDefault(); docxDrop.classList.add('drag'); });
docxDrop.addEventListener('dragleave', () => docxDrop.classList.remove('drag'));
docxDrop.addEventListener('drop', (e) => {
  e.preventDefault();
  docxDrop.classList.remove('drag');
  const f = e.dataTransfer.files[0];
  if (f) handleDocxPath(f.path);
});

// ---- Generate ----
window.api.onProgress((msg) => setStatus(msg));

generateBtn.addEventListener('click', async () => {
  generateBtn.disabled = true;
  openLocBtn.style.display = 'none';
  setStatus('Başlatılıyor...');
  try {
    const options = {
      sheetName: sheetSelect.value,
      columnLetter: columnSelect.value,
      skipFirstRow: skipHeader.checked,
      prefix: prefixInput.value,
      fontSize: parseFloat(fontSizeInput.value) || 12,
    };
    const result = await window.api.generate({ excelPath, docxPath, options });
    if (result.saved) {
      lastSavedPath = result.filePath;
      setStatus(
        `${result.count} kayıt yerleştirildi (${result.pageCount} sayfa, sayfa başı ${result.slotsPerRow * 8} etiket).\nKaydedildi: ${result.filePath}`,
        'success'
      );
      openLocBtn.style.display = 'inline';
    } else {
      setStatus('Kaydetme iptal edildi.');
    }
  } catch (err) {
    setStatus('Hata: ' + err.message, 'error');
  } finally {
    checkReady();
  }
});

openLocBtn.addEventListener('click', () => {
  if (lastSavedPath) window.api.openFileLocation(lastSavedPath);
});
