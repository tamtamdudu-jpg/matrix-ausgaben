/**
 * Surgical XLSX Patcher for "0. Matrix 4.5.xlsx"
 * - Reads ONLY the "Ausgaben" worksheet (never touches other tabs)
 * - Strictly finds the current calendar month in Row 4 (Excel serial date or fallback text)
 * - Verifies Row 5 headers ("Kosten" & "Bezeichnung")
 * - Finds the next free row strictly within Rows 7..85 (never touches Row 86+ sums)
 * - NEVER overwrites existing data or formulas
 * - Preserves existing cell style attributes (s="..."), borders, number formats,
 *   conditional formatting, merged cells, and outline groups 100% untouched.
 */
window.XlsxPatcher = (function () {
  const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';

  const SHEET_NAME = 'Ausgaben';
  const MONTH_HEADER_ROW = 4;
  const SUB_HEADER_ROW = 5;
  const FIRST_DATA_ROW = 7;
  const MAX_DATA_ROW = 85;

  const GERMAN_MONTHS = [
    'Januar', 'Februar', 'März', 'April', 'Mai', 'Juni',
    'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'
  ];

  const MONTH_TEXT_MAP = {
    jan: 1, januar: 1, january: 1,
    feb: 2, februar: 2, february: 2,
    mrz: 3, mär: 3, märz: 3, maerz: 3, mar: 3, march: 3,
    apr: 4, april: 4,
    mai: 5, may: 5,
    jun: 6, juni: 6, june: 6,
    jul: 7, juli: 7, july: 7,
    aug: 8, august: 8,
    sep: 9, sept: 9, september: 9,
    okt: 10, oktober: 10, oct: 10, october: 10,
    nov: 11, november: 11,
    dez: 12, dezember: 12, dec: 12, december: 12
  };

  function colLettersToIndex(letters) {
    let idx = 0;
    const upper = letters.toUpperCase();
    for (let i = 0; i < upper.length; i++) {
      idx = idx * 26 + (upper.charCodeAt(i) - 64);
    }
    return idx;
  }

  function indexToColLetters(index) {
    let n = index;
    let str = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      str = String.fromCharCode(65 + rem) + str;
      n = Math.floor((n - 1) / 26);
    }
    return str;
  }

  function parseCellRef(ref) {
    const m = /^([A-Za-z]+)(\d+)$/.exec(ref || '');
    if (!m) return null;
    return {
      col: m[1].toUpperCase(),
      colIndex: colLettersToIndex(m[1]),
      row: parseInt(m[2], 10)
    };
  }

  function excelSerialToYearMonth(serial, is1904) {
    if (!Number.isFinite(serial) || serial < 1) return null;
    const days = Math.floor(serial);
    const epochMs = is1904
      ? Date.UTC(1904, 0, 1)
      : Date.UTC(1899, 11, 30); // Accounts for Excel's 1900 leap-year bug (valid for all dates >= 1900-03-01)
    const d = new Date(epochMs + days * 86400000);
    return {
      year: d.getUTCFullYear(),
      month: d.getUTCMonth() + 1
    };
  }

  function parseTextDateToYearMonth(text) {
    if (!text) return null;
    const cleaned = text.trim().replace(/\./g, ' ').replace(/\s+/g, ' ');

    // Format: 01 12 2026 or 12 2026 or 2026-12-01
    let m = /^(\d{1,2})\s+(\d{1,2})\s+(\d{4})$/.exec(cleaned);
    if (m) return { year: parseInt(m[3], 10), month: parseInt(m[2], 10) };

    m = /^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/.exec(text.trim());
    if (m) return { year: parseInt(m[1], 10), month: parseInt(m[2], 10) };

    // Format: "Dez 26" or "Dezember 2026"
    m = /^([A-Za-zÄÖÜäöü]+)\s+(\d{2,4})$/.exec(cleaned);
    if (m) {
      const mKey = m[1].toLowerCase();
      const month = MONTH_TEXT_MAP[mKey];
      if (month) {
        let year = parseInt(m[2], 10);
        if (year < 100) year += 2000;
        return { year, month };
      }
    }
    return null;
  }

  function getDirectChildrenByLocalName(parent, localName) {
    const out = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      const node = parent.childNodes[i];
      if (node.nodeType === 1 && node.localName === localName) {
        out.push(node);
      }
    }
    return out;
  }

  function getFirstDirectChild(parent, localName) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      const node = parent.childNodes[i];
      if (node.nodeType === 1 && node.localName === localName) {
        return node;
      }
    }
    return null;
  }

  function parseSharedStrings(xmlText) {
    if (!xmlText) return [];
    const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
    const sis = doc.getElementsByTagNameNS('*', 'si');
    const result = [];
    for (let i = 0; i < sis.length; i++) {
      const tNodes = sis[i].getElementsByTagNameNS('*', 't');
      let combined = '';
      for (let j = 0; j < tNodes.length; j++) {
        combined += tNodes[j].textContent || '';
      }
      result.push(combined);
    }
    return result;
  }

  function getCellRawValue(cellEl, sharedStrings) {
    if (!cellEl) return { kind: 'empty', value: '' };
    const t = cellEl.getAttribute('t');
    if (t === 's') {
      const vEl = getFirstDirectChild(cellEl, 'v');
      if (!vEl) return { kind: 'empty', value: '' };
      const idx = parseInt(vEl.textContent, 10);
      return { kind: 'string', value: sharedStrings[idx] ?? '' };
    }
    if (t === 'inlineStr') {
      const isEl = getFirstDirectChild(cellEl, 'is');
      if (!isEl) return { kind: 'empty', value: '' };
      const tNodes = isEl.getElementsByTagNameNS('*', 't');
      let text = '';
      for (let i = 0; i < tNodes.length; i++) text += tNodes[i].textContent || '';
      return { kind: 'string', value: text };
    }
    if (t === 'str') {
      const vEl = getFirstDirectChild(cellEl, 'v');
      return { kind: 'string', value: vEl ? (vEl.textContent || '') : '' };
    }
    const vEl = getFirstDirectChild(cellEl, 'v');
    if (vEl && vEl.textContent !== null && vEl.textContent.trim() !== '') {
      const num = Number(vEl.textContent.trim());
      if (!Number.isNaN(num)) {
        return { kind: 'number', value: num };
      }
      return { kind: 'string', value: vEl.textContent.trim() };
    }
    return { kind: 'empty', value: '' };
  }

  function isCellOccupied(cellEl) {
    if (!cellEl) return false;
    if (getFirstDirectChild(cellEl, 'f')) return true;
    const vEl = getFirstDirectChild(cellEl, 'v');
    if (vEl && vEl.textContent && vEl.textContent.trim() !== '') return true;
    const isEl = getFirstDirectChild(cellEl, 'is');
    if (isEl && isEl.textContent && isEl.textContent.trim() !== '') return true;
    return false;
  }

  function findRowElement(sheetData, rowNum) {
    const rows = getDirectChildrenByLocalName(sheetData, 'row');
    for (let i = 0; i < rows.length; i++) {
      if (parseInt(rows[i].getAttribute('r'), 10) === rowNum) {
        return rows[i];
      }
    }
    return null;
  }

  function findCellInRow(rowEl, colIdx) {
    if (!rowEl) return null;
    const cells = getDirectChildrenByLocalName(rowEl, 'c');
    for (let i = 0; i < cells.length; i++) {
      const parsed = parseCellRef(cells[i].getAttribute('r'));
      if (parsed && parsed.colIndex === colIdx) {
        return cells[i];
      }
    }
    return null;
  }

  function getOrCreateRow(doc, sheetData, rowNum) {
    const rows = getDirectChildrenByLocalName(sheetData, 'row');
    for (let i = 0; i < rows.length; i++) {
      const r = parseInt(rows[i].getAttribute('r'), 10);
      if (r === rowNum) return rows[i];
      if (r > rowNum) {
        const newRow = doc.createElementNS(MAIN_NS, 'row');
        newRow.setAttribute('r', String(rowNum));
        sheetData.insertBefore(newRow, rows[i]);
        return newRow;
      }
    }
    const newRow = doc.createElementNS(MAIN_NS, 'row');
    newRow.setAttribute('r', String(rowNum));
    sheetData.appendChild(newRow);
    return newRow;
  }

  function getOrCreateCell(doc, sheetData, rowEl, colIdx, rowNum) {
    const targetRef = indexToColLetters(colIdx) + rowNum;
    const cells = getDirectChildrenByLocalName(rowEl, 'c');

    for (let i = 0; i < cells.length; i++) {
      const parsed = parseCellRef(cells[i].getAttribute('r'));
      if (!parsed) continue;
      if (parsed.colIndex === colIdx) {
        // Existing cell found: keep its exact style attribute (s="...")!
        return cells[i];
      }
      if (parsed.colIndex > colIdx) {
        const newCell = createStyledCell(doc, sheetData, targetRef, colIdx, rowNum);
        rowEl.insertBefore(newCell, cells[i]);
        return newCell;
      }
    }

    const newCell = createStyledCell(doc, sheetData, targetRef, colIdx, rowNum);
    rowEl.appendChild(newCell);
    return newCell;
  }

  function createStyledCell(doc, sheetData, targetRef, colIdx, rowNum) {
    const newCell = doc.createElementNS(MAIN_NS, 'c');
    newCell.setAttribute('r', targetRef);

    // If the empty cell wasn't pre-created in XML, inherit style from an empty row below or the row above
    let styleAttr = null;
    const nextRowEl = rowNum < MAX_DATA_ROW ? findRowElement(sheetData, rowNum + 1) : null;
    const nextCell = findCellInRow(nextRowEl, colIdx);
    if (nextCell && !isCellOccupied(nextCell) && nextCell.getAttribute('s')) {
      styleAttr = nextCell.getAttribute('s');
    } else if (rowNum > FIRST_DATA_ROW) {
      const prevRowEl = findRowElement(sheetData, rowNum - 1);
      const prevCell = findCellInRow(prevRowEl, colIdx);
      if (prevCell && prevCell.getAttribute('s')) {
        styleAttr = prevCell.getAttribute('s');
      }
    }
    if (styleAttr) {
      newCell.setAttribute('s', styleAttr);
    }
    return newCell;
  }

  function serializeXmlPreservingHeader(doc, originalXmlText) {
    const serializer = new XMLSerializer();
    let out = serializer.serializeToString(doc);

    // Guard against stray empty xmlns attributes
    if (out.includes('xmlns=""')) {
      throw new Error('Interner XML-Sicherheitsfehler (xmlns). Datei wurde aus Sicherheitsgründen nicht gespeichert.');
    }

    const declMatch = /^<\?xml[^?]*\?>/.exec(originalXmlText.trimStart());
    const hasDecl = /^<\?xml/.test(out.trimStart());
    if (!hasDecl) {
      const decl = declMatch ? declMatch[0] : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
      out = decl + '\n' + out;
    }
    return out;
  }

  /**
   * Main entry point: appends (amount, label) into current month of "Ausgaben".
   * @param {ArrayBuffer} arrayBuffer - Raw .xlsx bytes from Dropbox
   * @param {number} amount - Numeric value (positive or negative)
   * @param {string} label - Text description
   * @param {Date} [referenceDate] - Defaults to current local date
   * @returns {Promise<{ buffer: ArrayBuffer, info: Object }>}
   */

  function readRemainingForMonth(sheetDoc, sheetData, sharedStrings, kostenColIdx, bezColIdx, targetYear, targetMonth, monthNameDe) {
    const rows = getDirectChildrenByLocalName(sheetData, 'row');
    let uebrigRowEl = null;
    let uebrigRowNum = null;

    // Search row-by-row for a label cell matching "Übrig" (exact or starts with "übrig")
    for (let i = 0; i < rows.length; i++) {
      const rEl = rows[i];
      const rNum = parseInt(rEl.getAttribute('r'), 10);
      if (!Number.isFinite(rNum) || rNum <= SUB_HEADER_ROW) continue;

      const cells = getDirectChildrenByLocalName(rEl, 'c');
      for (let j = 0; j < cells.length; j++) {
        const raw = getCellRawValue(cells[j], sharedStrings);
        if (raw.kind === 'string') {
          const txt = String(raw.value || '').trim().toLowerCase();
          if (txt === 'übrig' || txt === 'uebrig' || txt.startsWith('übrig ') || txt.startsWith('übrig:')) {
            uebrigRowEl = rEl;
            uebrigRowNum = rNum;
            break;
          }
        }
      }
      if (uebrigRowEl) break;
    }

    if (!uebrigRowEl) {
      return {
        found: false,
        value: null,
        reason: `Zeile „Übrig“ im Reiter „${SHEET_NAME}“ nicht gefunden.`
      };
    }

    // Candidate columns for this month: Kosten col, Bezeichnung col, or neighbors
    const candidateCols = [kostenColIdx, bezColIdx, kostenColIdx - 1, bezColIdx + 1].filter(
      (c, idx, arr) => Number.isFinite(c) && c >= 1 && arr.indexOf(c) === idx
    );

    // First look for a numeric or cached formula value in the month's own columns
    for (let i = 0; i < candidateCols.length; i++) {
      const colIdx = candidateCols[i];
      const cell = findCellInRow(uebrigRowEl, colIdx);
      if (!cell) continue;
      const raw = getCellRawValue(cell, sharedStrings);
      if (raw.kind === 'number' && Number.isFinite(raw.value)) {
        const hasFormula = Boolean(getFirstDirectChild(cell, 'f'));
        return {
          found: true,
          value: Math.round(raw.value * 100) / 100,
          cellRef: indexToColLetters(colIdx) + uebrigRowNum,
          row: uebrigRowNum,
          hasFormula,
          reason: ''
        };
      }
    }

    // Check if a formula cell exists in the month's columns without a cached <v> value yet
    for (let i = 0; i < candidateCols.length; i++) {
      const colIdx = candidateCols[i];
      const cell = findCellInRow(uebrigRowEl, colIdx);
      if (cell && getFirstDirectChild(cell, 'f')) {
        return {
          found: false,
          value: null,
          cellRef: indexToColLetters(colIdx) + uebrigRowNum,
          row: uebrigRowNum,
          hasFormula: true,
          reason: `„Übrig“ in Zelle ${indexToColLetters(colIdx)}${uebrigRowNum} hat noch keinen berechneten Wert (erst einmal in Excel öffnen und speichern).`
        };
      }
    }

    return {
      found: false,
      value: null,
      row: uebrigRowNum,
      reason: `Kein Wert unter „Übrig“ für ${monthNameDe} ${targetYear} (Zeile ${uebrigRowNum}) gefunden.`
    };
  }

  /**
   * Reads the current "Übrig" value for the active calendar month without modifying the file.
   */
  async function readCurrentMonthRemaining(arrayBuffer, referenceDate) {
    if (typeof JSZip === 'undefined') {
      throw new Error('Excel-Modul (JSZip) konnte nicht geladen werden.');
    }

    const now = referenceDate || new Date();
    const targetYear = now.getFullYear();
    const targetMonth = now.getMonth() + 1;
    const monthNameDe = GERMAN_MONTHS[targetMonth - 1];
    const pad2 = (n) => String(n).padStart(2, '0');
    const expectedDateStr = `01.${pad2(targetMonth)}.${targetYear}`;

    const zip = await JSZip.loadAsync(arrayBuffer);
    const wbFile = zip.file('xl/workbook.xml');
    const relsFile = zip.file('xl/_rels/workbook.xml.rels');
    if (!wbFile || !relsFile) {
      throw new Error('Ungültige Excel-Struktur: workbook.xml fehlt.');
    }

    const wbDoc = new DOMParser().parseFromString(await wbFile.async('string'), 'application/xml');
    const relsDoc = new DOMParser().parseFromString(await relsFile.async('string'), 'application/xml');

    const wbPrNodes = wbDoc.getElementsByTagNameNS('*', 'workbookPr');
    const is1904 = wbPrNodes.length > 0 && (wbPrNodes[0].getAttribute('date1904') === '1' || wbPrNodes[0].getAttribute('date1904') === 'true');

    const sheets = wbDoc.getElementsByTagNameNS('*', 'sheet');
    let targetRid = null;
    for (let i = 0; i < sheets.length; i++) {
      const name = (sheets[i].getAttribute('name') || '').trim();
      if (name.toLowerCase() === SHEET_NAME.toLowerCase()) {
        targetRid = sheets[i].getAttributeNS(REL_NS, 'id') || sheets[i].getAttribute('r:id');
        break;
      }
    }
    if (!targetRid) {
      throw new Error(`Der Reiter „${SHEET_NAME}“ wurde in deiner Excel-Datei nicht gefunden.`);
    }

    const rels = relsDoc.getElementsByTagNameNS('*', 'Relationship');
    let sheetPath = null;
    for (let i = 0; i < rels.length; i++) {
      if (rels[i].getAttribute('Id') === targetRid) {
        const target = (rels[i].getAttribute('Target') || '').replace(/^\.\//, '');
        sheetPath = target.startsWith('/') ? target.slice(1) : (target.startsWith('xl/') ? target : 'xl/' + target);
        break;
      }
    }
    if (!sheetPath || !zip.file(sheetPath)) {
      throw new Error(`Das Tabellenblatt „${SHEET_NAME}“ konnte nicht geöffnet werden.`);
    }

    const ssFile = zip.file('xl/sharedStrings.xml');
    const sharedStrings = ssFile ? parseSharedStrings(await ssFile.async('string')) : [];

    const sheetDoc = new DOMParser().parseFromString(await zip.file(sheetPath).async('string'), 'application/xml');
    const sheetDataNodes = sheetDoc.getElementsByTagNameNS('*', 'sheetData');
    if (sheetDataNodes.length === 0) {
      throw new Error('Keine Tabellendaten im Reiter „Ausgaben“ gefunden.');
    }
    const sheetData = sheetDataNodes[0];

    const row4 = findRowElement(sheetData, MONTH_HEADER_ROW);
    if (!row4) {
      throw new Error(`Zeile ${MONTH_HEADER_ROW} fehlt im Reiter „${SHEET_NAME}“.`);
    }

    let matchedColIdx = null;
    const row4Cells = getDirectChildrenByLocalName(row4, 'c');
    for (let i = 0; i < row4Cells.length; i++) {
      const parsedRef = parseCellRef(row4Cells[i].getAttribute('r'));
      if (!parsedRef) continue;
      const raw = getCellRawValue(row4Cells[i], sharedStrings);
      let ym = null;
      if (raw.kind === 'number') ym = excelSerialToYearMonth(raw.value, is1904);
      else if (raw.kind === 'string') ym = parseTextDateToYearMonth(raw.value);

      if (ym && ym.year === targetYear && ym.month === targetMonth) {
        matchedColIdx = parsedRef.colIndex;
        break;
      }
    }

    if (matchedColIdx === null) {
      throw new Error(
        `Aktueller Monat fehlt in Excel: Für „${monthNameDe} ${targetYear}“ (Datum ${expectedDateStr}) wurde in Zeile 4 des Reiters „${SHEET_NAME}“ noch keine Spalte gefunden.`
      );
    }

    const row5 = findRowElement(sheetData, SUB_HEADER_ROW);
    const readRow5Text = (colIdx) => {
      const c = findCellInRow(row5, colIdx);
      return String(getCellRawValue(c, sharedStrings).value || '').trim().toLowerCase();
    };
    const hMatched = readRow5Text(matchedColIdx);
    const hNext = readRow5Text(matchedColIdx + 1);
    const hPrev = matchedColIdx > 1 ? readRow5Text(matchedColIdx - 1) : '';

    let kostenColIdx = matchedColIdx;
    let bezColIdx = matchedColIdx + 1;
    if (hMatched.includes('kosten') && hNext.includes('bezeichnung')) {
      kostenColIdx = matchedColIdx;
      bezColIdx = matchedColIdx + 1;
    } else if (hMatched.includes('bezeichnung') && hPrev.includes('kosten')) {
      kostenColIdx = matchedColIdx - 1;
      bezColIdx = matchedColIdx;
    }

    const remaining = readRemainingForMonth(
      sheetDoc, sheetData, sharedStrings, kostenColIdx, bezColIdx, targetYear, targetMonth, monthNameDe
    );

    return {
      monthLabel: `${monthNameDe} ${targetYear}`,
      remaining
    };
  }

  async function appendExpense(arrayBuffer, amount, label, referenceDate) {
    if (typeof JSZip === 'undefined') {
      throw new Error('Excel-Modul (JSZip) konnte nicht geladen werden. Bitte prüfe deine Internetverbindung und lade die App neu.');
    }

    if (typeof amount !== 'number' || !Number.isFinite(amount) || amount === 0) {
      throw new Error('Ungültiger Betrag. Bitte gib eine Zahl ungleich 0 ein.');
    }

    const cleanLabel = String(label || '').trim();
    if (!cleanLabel) {
      throw new Error('Bitte gib eine Bezeichnung ein.');
    }

    const now = referenceDate || new Date();
    const targetYear = now.getFullYear();
    const targetMonth = now.getMonth() + 1;
    const monthNameDe = GERMAN_MONTHS[targetMonth - 1];
    const pad2 = (n) => String(n).padStart(2, '0');
    const expectedDateStr = `01.${pad2(targetMonth)}.${targetYear}`;

    let zip;
    try {
      zip = await JSZip.loadAsync(arrayBuffer);
    } catch (e) {
      throw new Error('Die Excel-Datei konnte nicht gelesen werden (ungültiges .xlsx-Format oder beschädigter Download).');
    }

    // 1. Read workbook.xml & workbook.xml.rels
    const wbFile = zip.file('xl/workbook.xml');
    const relsFile = zip.file('xl/_rels/workbook.xml.rels');
    if (!wbFile || !relsFile) {
      throw new Error('Ungültige Excel-Struktur: workbook.xml fehlt.');
    }

    const wbXmlText = await wbFile.async('string');
    const relsXmlText = await relsFile.async('string');

    const wbDoc = new DOMParser().parseFromString(wbXmlText, 'application/xml');
    const relsDoc = new DOMParser().parseFromString(relsXmlText, 'application/xml');

    // Check 1904 date system
    const wbPrNodes = wbDoc.getElementsByTagNameNS('*', 'workbookPr');
    let is1904 = false;
    if (wbPrNodes.length > 0) {
      const d1904 = wbPrNodes[0].getAttribute('date1904');
      is1904 = (d1904 === '1' || d1904 === 'true');
    }

    // Find "Ausgaben" sheet
    const sheets = wbDoc.getElementsByTagNameNS('*', 'sheet');
    let targetRid = null;
    for (let i = 0; i < sheets.length; i++) {
      const name = (sheets[i].getAttribute('name') || '').trim();
      if (name.toLowerCase() === SHEET_NAME.toLowerCase()) {
        targetRid = sheets[i].getAttributeNS(REL_NS, 'id') || sheets[i].getAttribute('r:id');
        break;
      }
    }
    if (!targetRid) {
      throw new Error(`Der Reiter „${SHEET_NAME}“ wurde in deiner Excel-Datei nicht gefunden.`);
    }

    // Resolve worksheet XML path
    const rels = relsDoc.getElementsByTagNameNS('*', 'Relationship');
    let sheetPath = null;
    for (let i = 0; i < rels.length; i++) {
      if (rels[i].getAttribute('Id') === targetRid) {
        const target = (rels[i].getAttribute('Target') || '').replace(/^\.\//, '');
        sheetPath = target.startsWith('/') ? target.slice(1) : (target.startsWith('xl/') ? target : 'xl/' + target);
        break;
      }
    }
    if (!sheetPath || !zip.file(sheetPath)) {
      throw new Error(`Das Tabellenblatt „${SHEET_NAME}“ (${sheetPath || '?'}) konnte in der Datei nicht geöffnet werden.`);
    }

    // 2. Read sharedStrings.xml (read-only!)
    const ssFile = zip.file('xl/sharedStrings.xml');
    const sharedStrings = ssFile ? parseSharedStrings(await ssFile.async('string')) : [];

    // 3. Parse target worksheet XML
    const sheetXmlText = await zip.file(sheetPath).async('string');
    const sheetDoc = new DOMParser().parseFromString(sheetXmlText, 'application/xml');
    const parserErr = sheetDoc.getElementsByTagName('parsererror');
    if (parserErr && parserErr.length > 0) {
      throw new Error('Fehler beim Lesen des Reiters „Ausgaben“ (XML-Parserfehler).');
    }

    const sheetDataNodes = sheetDoc.getElementsByTagNameNS('*', 'sheetData');
    if (sheetDataNodes.length === 0) {
      throw new Error('Keine Tabellendaten im Reiter „Ausgaben“ gefunden.');
    }
    const sheetData = sheetDataNodes[0];

    // 4. Strictly find current calendar month in Row 4
    const row4 = findRowElement(sheetData, MONTH_HEADER_ROW);
    if (!row4) {
      throw new Error(`Zeile ${MONTH_HEADER_ROW} (Monatsüberschriften) fehlt im Reiter „${SHEET_NAME}“.`);
    }

    const row4Cells = getDirectChildrenByLocalName(row4, 'c');
    let matchedColIdx = null;
    for (let i = 0; i < row4Cells.length; i++) {
      const cell = row4Cells[i];
      const parsedRef = parseCellRef(cell.getAttribute('r'));
      if (!parsedRef) continue;

      const raw = getCellRawValue(cell, sharedStrings);
      let ym = null;
      if (raw.kind === 'number') {
        ym = excelSerialToYearMonth(raw.value, is1904);
      } else if (raw.kind === 'string') {
        ym = parseTextDateToYearMonth(raw.value);
      }

      if (ym && ym.year === targetYear && ym.month === targetMonth) {
        matchedColIdx = parsedRef.colIndex;
        break;
      }
    }

    if (matchedColIdx === null) {
      throw new Error(
        `Aktueller Monat fehlt in Excel: Für „${monthNameDe} ${targetYear}“ (Datum ${expectedDateStr}) wurde in Zeile 4 des Reiters „${SHEET_NAME}“ noch keine Spalte gefunden. Bitte lege den Monat zuerst manuell in Excel an.`
      );
    }

    // 5. Verify Row 5 headers ("Kosten" & "Bezeichnung")
    const row5 = findRowElement(sheetData, SUB_HEADER_ROW);
    if (!row5) {
      throw new Error(`Zeile ${SUB_HEADER_ROW} („Kosten“ / „Bezeichnung“) fehlt im Reiter „${SHEET_NAME}“.`);
    }

    const readRow5Text = (colIdx) => {
      const c = findCellInRow(row5, colIdx);
      const raw = getCellRawValue(c, sharedStrings);
      return String(raw.value || '').trim().toLowerCase();
    };

    const hMatched = readRow5Text(matchedColIdx);
    const hNext = readRow5Text(matchedColIdx + 1);
    const hPrev = matchedColIdx > 1 ? readRow5Text(matchedColIdx - 1) : '';

    let kostenColIdx = null;
    let bezColIdx = null;

    if (hMatched.includes('kosten') && hNext.includes('bezeichnung')) {
      kostenColIdx = matchedColIdx;
      bezColIdx = matchedColIdx + 1;
    } else if (hMatched.includes('bezeichnung') && hPrev.includes('kosten')) {
      kostenColIdx = matchedColIdx - 1;
      bezColIdx = matchedColIdx;
    } else {
      throw new Error(
        `Spaltenstruktur für ${monthNameDe} ${targetYear} nicht eindeutig: In Zeile 5 unter Spalte ${indexToColLetters(matchedColIdx)} wurden „Kosten“ und „Bezeichnung“ erwartet, aber „${hMatched || 'leer'}“ / „${hNext || 'leer'}“ gefunden. Es wurde nichts geändert.`
      );
    }

    // 6. Find next free row strictly within Rows 7..85 (append below last occupied row)
    let lastOccupiedRow = FIRST_DATA_ROW - 1;
    const allRows = getDirectChildrenByLocalName(sheetData, 'row');
    for (let i = 0; i < allRows.length; i++) {
      const rNum = parseInt(allRows[i].getAttribute('r'), 10);
      if (rNum < FIRST_DATA_ROW || rNum > MAX_DATA_ROW) continue;
      const kCell = findCellInRow(allRows[i], kostenColIdx);
      const bCell = findCellInRow(allRows[i], bezColIdx);
      if (isCellOccupied(kCell) || isCellOccupied(bCell)) {
        if (rNum > lastOccupiedRow) lastOccupiedRow = rNum;
      }
    }

    const targetRowNum = lastOccupiedRow + 1;
    if (targetRowNum > MAX_DATA_ROW) {
      throw new Error(
        `Kein freier Platz mehr: Im Monat ${monthNameDe} ${targetYear} sind bereits alle Zeilen bis Zeile ${MAX_DATA_ROW} belegt. Die Summen ab Zeile ${MAX_DATA_ROW + 1} werden nicht überschrieben.`
      );
    }

    // 7. Double-check target row cells are strictly empty before writing
    const targetRowEl = getOrCreateRow(sheetDoc, sheetData, targetRowNum);
    const existingK = findCellInRow(targetRowEl, kostenColIdx);
    const existingB = findCellInRow(targetRowEl, bezColIdx);
    if (isCellOccupied(existingK) || isCellOccupied(existingB)) {
      throw new Error(
        `Sicherheitsstopp: Zeile ${targetRowNum} ist nicht leer. Es wurde nichts überschrieben.`
      );
    }

    // 8. Write pure numeric value to Kosten cell (preserving s="...")
    const kostenCell = getOrCreateCell(sheetDoc, sheetData, targetRowEl, kostenColIdx, targetRowNum);
    kostenCell.removeAttribute('t');
    while (kostenCell.firstChild) kostenCell.removeChild(kostenCell.firstChild);
    const vEl = sheetDoc.createElementNS(MAIN_NS, 'v');
    // Round to max 2 decimals to prevent floating-point noise (e.g. 18.500000000001)
    const cleanNum = Math.round(amount * 100) / 100;
    vEl.textContent = String(cleanNum);
    kostenCell.appendChild(vEl);

    // 9. Write pure text value to Bezeichnung cell via inlineStr (preserving s="...")
    const bezCell = getOrCreateCell(sheetDoc, sheetData, targetRowEl, bezColIdx, targetRowNum);
    bezCell.setAttribute('t', 'inlineStr');
    while (bezCell.firstChild) bezCell.removeChild(bezCell.firstChild);
    const isEl = sheetDoc.createElementNS(MAIN_NS, 'is');
    const tEl = sheetDoc.createElementNS(MAIN_NS, 't');
    if (/^\s|\s$/.test(cleanLabel)) {
      tEl.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    }
    tEl.textContent = cleanLabel;
    isEl.appendChild(tEl);
    bezCell.appendChild(isEl);

    // 10. Set fullCalcOnLoad="1" in workbook.xml so Excel recalculates Row 86+ sums on open
    const calcPrNodes = wbDoc.getElementsByTagNameNS('*', 'calcPr');
    if (calcPrNodes.length > 0) {
      calcPrNodes[0].setAttribute('fullCalcOnLoad', '1');
    } else {
      const calcPr = wbDoc.createElementNS(MAIN_NS, 'calcPr');
      calcPr.setAttribute('fullCalcOnLoad', '1');
      wbDoc.documentElement.appendChild(calcPr);
    }

    // 11. Serialize ONLY the modified worksheet XML and workbook.xml back into ZIP
    const newSheetXml = serializeXmlPreservingHeader(sheetDoc, sheetXmlText);
    const newWbXml = serializeXmlPreservingHeader(wbDoc, wbXmlText);

    zip.file(sheetPath, newSheetXml);
    zip.file('xl/workbook.xml', newWbXml);

    const outBuffer = await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    const kostenRef = indexToColLetters(kostenColIdx) + targetRowNum;
    const bezRef = indexToColLetters(bezColIdx) + targetRowNum;
    const remaining = readRemainingForMonth(
      sheetDoc, sheetData, sharedStrings, kostenColIdx, bezColIdx, targetYear, targetMonth, monthNameDe
    );

    return {
      buffer: outBuffer,
      info: {
        sheetName: SHEET_NAME,
        monthLabel: `${monthNameDe} ${targetYear}`,
        row: targetRowNum,
        kostenRef,
        bezRef,
        amount: cleanNum,
        label: cleanLabel,
        remaining
      }
    };
  }

  return {
    appendExpense,
    readCurrentMonthRemaining,
    GERMAN_MONTHS
  };
})();
