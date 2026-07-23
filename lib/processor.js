/**
 * Etiket Oluşturucu - Çekirdek İşlem Mantığı
 * Excel'den isim listesini okur, Word etiket şablonundaki (64x34mm vb.)
 * tabloya "Önek AD SOYAD" formatında otomatik yerleştirir.
 */

const JSZip = require('jszip');
const XLSX = require('xlsx');

/** XML özel karakterlerini escape eder */
function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** Sütun harfini (A, B, C...) 0-index sayıya çevirir */
function colLetterToIndex(letter) {
  let result = 0;
  const s = letter.trim().toUpperCase();
  for (let i = 0; i < s.length; i++) {
    result = result * 26 + (s.charCodeAt(i) - 64);
  }
  return result - 1;
}

/**
 * Excel dosyasından sekme bilgisi ve önizleme döner.
 * @param {Buffer} xlsxBuffer
 */
function readExcelInfo(xlsxBuffer) {
  const wb = XLSX.read(xlsxBuffer, { type: 'buffer' });
  const sheets = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    const preview = rows.slice(0, 8);
    const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
    return { name, rowCount: rows.length, maxCols, preview };
  });
  return { sheets };
}

/**
 * Excel'den belirtilen sekme + sütundaki değerleri düz metin listesi olarak döner.
 */
function extractNames(xlsxBuffer, sheetName, columnLetter, skipFirstRow) {
  const wb = XLSX.read(xlsxBuffer, { type: 'buffer' });
  const ws = wb.Sheets[sheetName];
  if (!ws) throw new Error(`Sekme bulunamadı: ${sheetName}`);
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const colIdx = colLetterToIndex(columnLetter);
  const start = skipFirstRow ? 1 : 0;
  const names = [];
  for (let i = start; i < rows.length; i++) {
    const val = rows[i][colIdx];
    if (val === undefined || val === null) continue;
    const s = String(val).trim();
    if (s.length === 0) continue;
    names.push(s);
  }
  return names;
}

/**
 * document.xml içindeki ilk tabloyu bulur, şablon satırını (w:tr) ve
 * geniş (etiket) / dar (ayraç) hücreleri tespit eder.
 */
function analyzeTemplate(documentXml) {
  const tblStart = documentXml.indexOf('<w:tbl>');
  const tblStartAlt = documentXml.indexOf('<w:tbl ');
  const realTblStart = tblStart === -1 ? tblStartAlt : (tblStartAlt === -1 ? tblStart : Math.min(tblStart, tblStartAlt));
  if (realTblStart === -1) throw new Error('Word şablonunda tablo bulunamadı. Lütfen bir tablo içeren şablon yükleyin.');

  const trMatch = /<w:tr[ >][\s\S]*?<\/w:tr>/.exec(documentXml);
  if (!trMatch) throw new Error('Word şablonunda tablo satırı (w:tr) bulunamadı.');
  const rowTemplate = trMatch[0];

  // Hücreleri ayır
  const tcMatches = rowTemplate.match(/<w:tc>[\s\S]*?<\/w:tc>/g);
  if (!tcMatches || tcMatches.length === 0) {
    throw new Error('Tablo satırında hücre (w:tc) bulunamadı.');
  }

  // Her hücrenin genişliğini oku
  const widths = tcMatches.map((tc) => {
    const m = /<w:tcW w:w="(\d+)"/.exec(tc);
    return m ? parseInt(m[1], 10) : 0;
  });
  const maxWidth = Math.max(...widths);
  // Geniş hücreler = maksimum genişliğin en az %50'si olanlar (gerçek etiket hücreleri)
  const wideIndices = widths
    .map((w, idx) => ({ w, idx }))
    .filter((x) => x.w >= maxWidth * 0.5)
    .map((x) => x.idx);

  if (wideIndices.length === 0) {
    throw new Error('Şablonda uygun etiket hücresi bulunamadı.');
  }

  // Şablondaki satır kaç kez art arda tekrarlanıyor? (tüm sayfa/tablo bloğu)
  let repeatCount = 1;
  let cursor = realTblStart;
  while (true) {
    const nextIdx = documentXml.indexOf(rowTemplate, cursor);
    if (nextIdx === -1) break;
    const afterIdx = nextIdx + rowTemplate.length;
    if (documentXml.startsWith(rowTemplate, afterIdx)) {
      repeatCount++;
      cursor = afterIdx;
    } else {
      break;
    }
  }

  return { rowTemplate, tcMatches, widths, wideIndices, repeatCount };
}

/** Boş bir hücre şablonunu, verilen metinle doldurulmuş hücreye çevirir */
function fillCell(tcTemplate, text, fontSizeHalfPoints) {
  const esc = escapeXml(text);
  const run = `<w:r><w:rPr><w:sz w:val="${fontSizeHalfPoints}"/><w:szCs w:val="${fontSizeHalfPoints}"/></w:rPr><w:t xml:space="preserve">${esc}</w:t></w:r>`;

  let tc = tcTemplate;

  // Hücreyi dikeyde ortala: CT_TcPr sırasında w:vAlign sona yakın olmalı,
  // bu yüzden </w:tcPr> kapanışından hemen önce ekleriz (tcW vb. önce gelmiş olur).
  if (/<w:tcPr>[\s\S]*?<\/w:tcPr>/.test(tc)) {
    if (!/<w:vAlign/.test(tc)) {
      tc = tc.replace('</w:tcPr>', '<w:vAlign w:val="center"/></w:tcPr>');
    }
  } else {
    tc = tc.replace('<w:tc>', '<w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr>');
  }

  // Paragrafı yatayda ortala: CT_PPrBase sırasında w:jc, w:ind'den SONRA gelmelidir.
  if (/<w:pPr>[\s\S]*?<\/w:pPr>/.test(tc)) {
    if (!/<w:jc /.test(tc)) {
      if (/<w:ind [^/]*\/>/.test(tc)) {
        tc = tc.replace(/(<w:ind [^/]*\/>)/, '$1<w:jc w:val="center"/>');
      } else {
        tc = tc.replace('<w:pPr>', '<w:pPr><w:jc w:val="center"/>');
      }
    }
    tc = tc.replace('</w:pPr>', '</w:pPr>' + run);
  } else {
    tc = tc.replace(/(<w:p[^>]*>)([\s\S]*?)(<\/w:p>)/, (m, pOpen, inner, pClose) => {
      return pOpen + '<w:pPr><w:jc w:val="center"/></w:pPr>' + inner + run + pClose;
    });
  }
  return tc;
}

/**
 * Ana fonksiyon: Excel + Word şablonunu alır, isimleri yerleştirilmiş yeni docx buffer döner.
 * @param {Buffer} xlsxBuffer
 * @param {Buffer} docxBuffer
 * @param {Object} options { sheetName, columnLetter, skipFirstRow, prefix, fontSize }
 * @param {function} onProgress optional (msg) => void
 */
async function generateLabels(xlsxBuffer, docxBuffer, options, onProgress) {
  const { sheetName, columnLetter, skipFirstRow, prefix, fontSize } = options;
  const log = onProgress || (() => {});

  log('Excel okunuyor...');
  const names = extractNames(xlsxBuffer, sheetName, columnLetter, skipFirstRow);
  if (names.length === 0) {
    throw new Error('Seçilen sütunda hiç isim bulunamadı.');
  }
  log(`${names.length} kayıt bulundu.`);

  log('Word şablonu açılıyor...');
  const zip = await JSZip.loadAsync(docxBuffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) throw new Error('Geçersiz .docx dosyası: word/document.xml bulunamadı.');
  const documentXml = await docXmlFile.async('string');

  log('Şablon tablosu analiz ediliyor...');
  const { rowTemplate, tcMatches, wideIndices, repeatCount } = analyzeTemplate(documentXml);
  const slotsPerRow = wideIndices.length;
  const fontHalfPoints = Math.round((fontSize || 12) * 2);

  log(`Sayfa başına ${slotsPerRow} etiket sütunu tespit edildi.`);

  const rows = [];
  const trOpenMatch = /^<w:tr[^>]*>/.exec(rowTemplate);
  const trOpen = trOpenMatch ? trOpenMatch[0] : '<w:tr>';
  const trPrMatch = /<w:trPr>[\s\S]*?<\/w:trPr>/.exec(rowTemplate);
  const trPr = trPrMatch ? trPrMatch[0] : '';
  const tblPrExMatch = /<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>/.exec(rowTemplate);
  const tblPrEx = tblPrExMatch ? tblPrExMatch[0] : '';

  for (let i = 0; i < names.length; i += slotsPerRow) {
    const chunk = names.slice(i, i + slotsPerRow);
    const cells = tcMatches.map((tc, idx) => {
      const wideSlot = wideIndices.indexOf(idx);
      if (wideSlot !== -1 && chunk[wideSlot]) {
        const text = `${prefix ? prefix + ' ' : ''}${chunk[wideSlot]}`;
        return fillCell(tc, text, fontHalfPoints);
      }
      return tc;
    });
    rows.push(trOpen + tblPrEx + trPr + cells.join('') + '</w:tr>');
  }

  log('Etiketler yerleştiriliyor...');
  const repeatedBlock = rowTemplate.repeat(repeatCount);
  if (!documentXml.includes(repeatedBlock)) {
    throw new Error('Şablon yapısı beklenenden farklı, otomatik yerleştirme yapılamadı.');
  }
  const newDocumentXml = documentXml.replace(repeatedBlock, rows.join(''));

  zip.file('word/document.xml', newDocumentXml);

  log('Word dosyası oluşturuluyor...');
  const outBuffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });

  return { buffer: outBuffer, count: names.length, slotsPerRow, pageCount: Math.ceil(rows.length / 8) };
}

module.exports = { readExcelInfo, extractNames, generateLabels, colLetterToIndex };
