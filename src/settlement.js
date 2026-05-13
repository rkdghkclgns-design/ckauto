// 결산보고 생성기 (브라우저 버전)
// - 결산보고_템플릿.xlsx의 행/열 구조·라벨을 그대로 유지
// - C열 분류 라벨 스캔 → 매핑된 계정항목 합산 → E열에 값 입력
// - 빈 셀에 fill/border 미적용 (깔끔한 시각화)

import ExcelJS from 'exceljs';

const COLOR = {
  navy:       'FF1F4E78',
  navyText:   'FFFFFFFF',
  headerBg:   'FFDDEBF7',
  sectionA:   'FFF2F7FB',
  sosokB:     'FFFFF8E1',
  sosokH:     'FFEFF4FB',
  borderGray: 'FFD9D9D9',
};

const LABEL_MAP = {
  매출_보령: {
    차량매각: { dir: '입금', cats: ['폐차매각대금', '폐차매각예치금', '이전매각대금', '이전매각예치금'] },
    부품매각: { dir: '입금', cats: ['차량부품대'] },
    기타:     { dir: '입금', cats: ['잡수익', '이자소득', '환입', '환급'] },
  },
  매출_본사: {
    차량매각: { dir: '입금', cats: ['이전매각대금', '폐차매각대금'] },
    부품매각: { dir: '입금', cats: ['차량부품대'] },
    기타:     { dir: '입금', cats: ['환입', '잡수익', '이자소득', '환급'] },
  },
  지출_보령: {
    차량매입비:      { dir: '출금', cats: ['폐차매입', '이전매입'] },
    급여:            { dir: '출금', cats: ['급여'] },
    임차료:          { dir: '출금', cats: ['임차료'] },
    복리후생:        { dir: '출금', cats: ['보험료', '복리후생비'] },
    신용카드:        { dir: '출금', cats: ['신용카드'] },
    법인카드:        { dir: '출금', cats: ['신용카드'] },
    지급수수료:      { dir: '출금', cats: ['지급수수료'] },
    소모품비:        { dir: '출금', cats: ['소모품비'] },
    운반비:          { dir: '출금', cats: ['운반비'] },
    세금과공과:      { dir: '출금', cats: ['세금과공과', '사업소득세'] },
    부품매입비:      { dir: '출금', cats: ['차량부품대', '단품매입비'] },
    차량수리비:      { dir: '출금', cats: ['차량유지비'] },
    '컨테이너 비용': { dir: '출금', cats: [] },
    통신비:          { dir: '출금', cats: ['통신비', '수도광열비'] },
  },
  지출_본사: {
    차량매입비:      { dir: '출금', cats: ['차량매입비', '이전매입', '폐차매입'] },
    인건비:          { dir: '출금', cats: ['급여'] },
    급여:            { dir: '출금', cats: ['급여'] },
    임대료:          { dir: '출금', cats: ['임차료'] },
    임차료:          { dir: '출금', cats: ['임차료'] },
    복리후생:        { dir: '출금', cats: ['복리후생비'] },
    신용카드:        { dir: '출금', cats: ['신용카드'] },
    법인카드:        { dir: '출금', cats: ['신용카드'] },
    지급수수료:      { dir: '출금', cats: ['지급수수료'] },
    소모품비:        { dir: '출금', cats: ['소모품비'] },
    운반비:          { dir: '출금', cats: ['운반비'] },
    세금과공과:      { dir: '출금', cats: ['세금과공과', '사업소득세'] },
    부품매입비:      { dir: '출금', cats: ['차량부품대', '단품매입비'] },
    차량수리비:      { dir: '출금', cats: ['차량유지비'] },
    '컨테이너 비용': { dir: '출금', cats: [] },
    통신비:          { dir: '출금', cats: ['통신비', '수도광열비'] },
  },
};

const TX_END_KEYWORDS = ['전월이월금', '합계금액'];

function isDailyTxRow(values) {
  if (!values || values.length === 0) return false;
  const a = values[1], b = values[2];
  if (typeof a === 'string' && TX_END_KEYWORDS.includes(a.trim())) return false;
  if (typeof b === 'string' && TX_END_KEYWORDS.includes(b.trim())) return false;
  return b !== null && b !== undefined && b !== '';
}

function aggregateByCategory(wb, sheetMatcher) {
  const acc = {};
  for (const ws of wb.worksheets) {
    if (!sheetMatcher(ws.name)) continue;
    const maxRow = ws.actualRowCount || ws.rowCount;
    for (let r = 4; r <= maxRow; r++) {
      const values = ws.getRow(r).values;
      if (!isDailyTxRow(values)) continue;
      const cat = (values[2] ?? '').toString().trim();
      const out = Number(values[4]) || 0;
      const inn = Number(values[5]) || 0;
      if (!acc[cat]) acc[cat] = { 출금: 0, 입금: 0 };
      acc[cat].출금 += out;
      acc[cat].입금 += inn;
    }
  }
  return acc;
}

function normalizeLabel(s) {
  if (!s) return '';
  return String(s).replace(/^\s*\d{1,2}월\s+/, '').replace(/\s+/g, ' ').trim();
}

function lookupMapping(section, sosok, label) {
  const key = `${section}_${sosok}`;
  const norm = normalizeLabel(label);
  const submap = LABEL_MAP[key];
  if (!submap) return null;
  if (submap[norm]) return submap[norm];
  const compact = norm.replace(/\s/g, '');
  for (const k of Object.keys(submap)) {
    if (k.replace(/\s/g, '') === compact) return submap[k];
  }
  return null;
}

function sumForRule(rule, src) {
  if (!rule || !rule.cats) return 0;
  let total = 0;
  for (const cat of rule.cats) {
    if (src[cat]) total += src[cat][rule.dir] || 0;
  }
  return total;
}

function thinBorder() {
  const s = { style: 'thin', color: { argb: COLOR.borderGray } };
  return { top: s, bottom: s, left: s, right: s };
}

/**
 * @param {ArrayBuffer} boryeongBuffer
 * @param {ArrayBuffer} hqBuffer
 * @param {ArrayBuffer} templateBuffer
 * @param {string} monthLabel
 * @returns {Promise<{buffer: ArrayBuffer, stats: object}>}
 */
export async function buildSettlementReport({ boryeongBuffer, hqBuffer, templateBuffer, monthLabel }) {
  if (!boryeongBuffer || !hqBuffer) {
    throw new Error('보령·본사 일일마감 파일이 모두 등록되어야 결산보고를 생성할 수 있습니다.');
  }
  if (!templateBuffer) {
    throw new Error('결산보고 템플릿이 없습니다.');
  }

  const wbB = new ExcelJS.Workbook();
  await wbB.xlsx.load(boryeongBuffer);
  const wbH = new ExcelJS.Workbook();
  await wbH.xlsx.load(hqBuffer);

  const sheetPat = /^\d{1,2}월\d{1,2}일$/;
  const boryeongSheets = wbB.worksheets.filter((ws) => sheetPat.test(ws.name));
  if (boryeongSheets.length === 0) {
    throw new Error('보령 일일마감 파일에서 일일 시트(예: 4월1일)를 찾을 수 없습니다.');
  }
  const hqSheet = wbH.worksheets.find((ws) => /본사/.test(ws.name)) || wbH.worksheets[0];
  if (!hqSheet) throw new Error('본사 일일마감 파일에서 본사 시트를 찾을 수 없습니다.');

  const aggB = aggregateByCategory(wbB, (n) => sheetPat.test(n));
  const aggH = aggregateByCategory(wbH, (n) => n === hqSheet.name);

  if (Object.keys(aggB).length === 0) throw new Error('보령 일일마감에 거래내역이 없습니다.');
  if (Object.keys(aggH).length === 0) throw new Error('본사 일일마감에 거래내역이 없습니다.');

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer);
  const ws = wb.worksheets[0];
  const maxRow = Math.max(ws.actualRowCount || 0, ws.rowCount || 0, 45);

  // 모든 셀 스타일 초기화 (각 셀 독립 스타일 객체)
  for (let r = 1; r <= maxRow + 3; r++) {
    for (let c = 1; c <= 6; c++) {
      ws.getCell(r, c).style = {};
    }
  }

  // 섹션/소속/매핑 스캔
  let currentSection = null;
  let currentSosok = null;
  const filledRows = [];
  let salesStartRow = null, salesEndRow = null;
  let expenseStartRow = null, expenseEndRow = null;
  let salesSumRow = null, finalRow = null;

  for (let r = 1; r <= maxRow; r++) {
    const aStr = (ws.getCell(r, 1).value ?? '').toString().trim();
    const bStr = (ws.getCell(r, 2).value ?? '').toString().trim();
    const cStr = (ws.getCell(r, 3).value ?? '').toString().trim();

    if (aStr === '매출') {
      currentSection = '매출';
      currentSosok = bStr || currentSosok;
      salesStartRow = r;
    } else if (aStr === '지출') {
      currentSection = '지출';
      currentSosok = bStr || currentSosok;
      if (salesEndRow == null) salesEndRow = r - 1;
      expenseStartRow = r;
    } else if (aStr === '매출합계') {
      salesSumRow = r;
      if (salesEndRow == null) salesEndRow = r - 1;
    } else if (aStr === '결산금액') {
      finalRow = r;
      if (expenseEndRow == null) expenseEndRow = r - 1;
    } else if (bStr) {
      currentSosok = bStr;
    }

    if (cStr && currentSection && currentSosok) {
      const rule = lookupMapping(currentSection, currentSosok, cStr);
      const src = currentSosok === '보령' ? aggB : aggH;
      const value = rule ? sumForRule(rule, src) : null;
      filledRows.push({ row: r, section: currentSection, sosok: currentSosok, label: cStr, value, matched: !!rule, rule });
    }
  }

  const numberFormat = '#,##0;[Red]-#,##0;""';
  const border = thinBorder();

  // 제목
  const titleCell = ws.getCell('A1');
  if (titleCell.value && typeof titleCell.value === 'string') {
    titleCell.value = titleCell.value.replace(/\d{1,2}월/, monthLabel);
  }
  titleCell.font = { bold: true, size: 18, color: { argb: COLOR.navy }, name: '맑은 고딕' };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
  try { ws.unMergeCells('A1:F1'); } catch (e) {}
  try { ws.mergeCells('A1:F1'); } catch (e) {}
  ws.getRow(1).height = 36;

  // 헤더 행 (D2/E2/F2)
  ['D2', 'E2', 'F2'].forEach((coord) => {
    const c = ws.getCell(coord);
    if (c.value) {
      c.font = { bold: true, size: 11, color: { argb: COLOR.navy }, name: '맑은 고딕' };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.headerBg } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = border;
    }
  });
  ws.getRow(2).height = 26;

  // 내용 행
  for (const fr of filledRows) {
    const r = fr.row;
    const aCell = ws.getCell(r, 1);
    const bCell = ws.getCell(r, 2);
    const cCell = ws.getCell(r, 3);
    const dCell = ws.getCell(r, 4);
    const eCell = ws.getCell(r, 5);
    const fCell = ws.getCell(r, 6);

    if (aCell.value && (String(aCell.value).trim() === '매출' || String(aCell.value).trim() === '지출')) {
      aCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.sectionA } };
      aCell.font = { bold: true, size: 12, color: { argb: COLOR.navy }, name: '맑은 고딕' };
      aCell.alignment = { horizontal: 'center', vertical: 'middle' };
      aCell.border = border;
    }

    if (bCell.value) {
      const bStr = String(bCell.value).trim();
      if (bStr === '보령' || bStr === '본사') {
        bCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bStr === '보령' ? COLOR.sosokB : COLOR.sosokH } };
        bCell.font = { bold: true, size: 11, color: { argb: bStr === '보령' ? 'FF6D4C00' : COLOR.navy }, name: '맑은 고딕' };
        bCell.alignment = { horizontal: 'center', vertical: 'middle' };
        bCell.border = border;
      }
    }

    if (cCell.value) {
      cCell.font = { size: 11, name: '맑은 고딕' };
      cCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cCell.border = border;
    }

    if (dCell.value == null || dCell.value === '') dCell.value = fr.label;
    dCell.font = { size: 11, name: '맑은 고딕' };
    dCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    dCell.border = border;

    eCell.value = fr.matched ? fr.value : null;
    eCell.numFmt = numberFormat;
    eCell.font = { size: 11, name: '맑은 고딕' };
    eCell.alignment = { horizontal: 'right', vertical: 'middle', indent: 1 };
    eCell.border = border;

    if (fr.matched && fr.rule.cats.length > 0) {
      fCell.value = fr.rule.cats.join(', ');
      fCell.font = { size: 9, italic: true, color: { argb: 'FF7F7F7F' }, name: '맑은 고딕' };
    } else if (!fr.matched) {
      fCell.value = '(매칭 없음)';
      fCell.font = { size: 9, italic: true, color: { argb: 'FFB0B0B0' }, name: '맑은 고딕' };
    } else {
      fCell.value = null;
    }
    fCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true, indent: 1 };
    fCell.border = border;
  }

  // 매출합계 행
  if (salesSumRow != null && salesStartRow != null && salesEndRow != null) {
    for (let c = 1; c <= 4; c++) {
      const cell = ws.getCell(salesSumRow, c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.navy } };
      cell.font = { bold: true, color: { argb: COLOR.navyText }, size: 12, name: '맑은 고딕' };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = border;
    }
    const eCell = ws.getCell(salesSumRow, 5);
    eCell.value = { formula: `SUM(E${salesStartRow}:E${salesEndRow})` };
    eCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.navy } };
    eCell.font = { bold: true, color: { argb: COLOR.navyText }, size: 12, name: '맑은 고딕' };
    eCell.numFmt = numberFormat;
    eCell.alignment = { horizontal: 'right', vertical: 'middle', indent: 1 };
    eCell.border = border;
    ws.getCell(salesSumRow, 6).style = {};

    try { ws.unMergeCells(`A${salesSumRow}:D${salesSumRow}`); } catch (e) {}
    try { ws.mergeCells(`A${salesSumRow}:D${salesSumRow}`); } catch (e) {}
    ws.getRow(salesSumRow).height = 28;
  }

  // 결산금액 행
  if (finalRow != null) {
    for (let c = 1; c <= 4; c++) {
      const cell = ws.getCell(finalRow, c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.navy } };
      cell.font = { bold: true, color: { argb: COLOR.navyText }, size: 13, name: '맑은 고딕' };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = border;
    }
    const eCell = ws.getCell(finalRow, 5);
    if (salesSumRow != null && expenseStartRow != null && expenseEndRow != null) {
      eCell.value = { formula: `E${salesSumRow}-SUM(E${expenseStartRow}:E${expenseEndRow})` };
    } else {
      eCell.value = 0;
    }
    eCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.navy } };
    eCell.font = { bold: true, color: { argb: COLOR.navyText }, size: 13, name: '맑은 고딕' };
    eCell.numFmt = numberFormat;
    eCell.alignment = { horizontal: 'right', vertical: 'middle', indent: 1 };
    eCell.border = border;
    ws.getCell(finalRow, 6).style = {};

    try { ws.unMergeCells(`A${finalRow}:D${finalRow}`); } catch (e) {}
    try { ws.mergeCells(`A${finalRow}:D${finalRow}`); } catch (e) {}
    ws.getRow(finalRow).height = 32;
  }

  ws.getColumn(1).width = 11;
  ws.getColumn(2).width = 11;
  ws.getColumn(3).width = 18;
  ws.getColumn(4).width = 22;
  ws.getColumn(5).width = 20;
  ws.getColumn(6).width = 30;
  ws.views = [{ showGridLines: false, state: 'normal' }];
  ws.pageSetup = {
    paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
    margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
  };
  ws.headerFooter = {
    oddHeader: `&L&"맑은 고딕,Bold"&14씨케이오토(주)&R&"맑은 고딕"&10${monthLabel} 결산보고`,
    oddFooter: '&C&P / &N',
  };

  // 매핑 시트
  if (wb.getWorksheet('매핑')) wb.removeWorksheet(wb.getWorksheet('매핑').id);
  const wsMap = wb.addWorksheet('매핑');
  for (let r = 1; r <= 50; r++) for (let c = 1; c <= 7; c++) wsMap.getCell(r, c).style = {};
  wsMap.getCell('A1').value = '결산보고 매핑 (참고)';
  wsMap.getCell('A1').font = { bold: true, size: 14, color: { argb: COLOR.navy }, name: '맑은 고딕' };
  wsMap.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle' };
  try { wsMap.mergeCells('A1:F1'); } catch (e) {}
  ['행', '섹션', '소속', '분류', '매칭 계정항목', '집계값'].forEach((h, i) => {
    const c = wsMap.getCell(2, i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: COLOR.navy }, name: '맑은 고딕' };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.headerBg } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = border;
  });
  filledRows.forEach((fr, idx) => {
    const r = idx + 3;
    const vals = [fr.row, fr.section, fr.sosok, fr.label,
      fr.matched && fr.rule.cats.length > 0 ? fr.rule.cats.join(', ') : '(매칭 없음)',
      fr.matched ? fr.value : null];
    vals.forEach((v, ci) => {
      const cell = wsMap.getCell(r, ci + 1);
      cell.value = v;
      cell.border = border;
      cell.font = { size: 11, name: '맑은 고딕', color: { argb: fr.matched ? 'FF222222' : 'FFB0B0B0' } };
      const horiz = ci === 4 ? 'left' : (ci === 5 ? 'right' : 'center');
      cell.alignment = { horizontal: horiz, vertical: 'middle', wrapText: true, indent: ci === 4 || ci === 5 ? 1 : 0 };
      if (ci === 5) cell.numFmt = numberFormat;
    });
  });
  [6, 10, 8, 22, 50, 16].forEach((w, i) => { wsMap.getColumn(i + 1).width = w; });
  wsMap.views = [{ showGridLines: false, state: 'normal' }];

  // 집계 시트
  if (wb.getWorksheet('집계')) wb.removeWorksheet(wb.getWorksheet('집계').id);
  const wsSum = wb.addWorksheet('집계');
  for (let r = 1; r <= 60; r++) for (let c = 1; c <= 8; c++) wsSum.getCell(r, c).style = {};
  wsSum.getCell('A1').value = '계정항목별 집계';
  wsSum.getCell('A1').font = { bold: true, size: 14, color: { argb: COLOR.navy }, name: '맑은 고딕' };
  wsSum.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle' };
  try { wsSum.mergeCells('A1:G1'); } catch (e) {}

  wsSum.getCell('A3').value = '[ 보령 ]';
  wsSum.getCell('A3').font = { bold: true, color: { argb: COLOR.navy }, name: '맑은 고딕' };
  ['계정항목', '출금합계', '입금합계'].forEach((h, i) => {
    const c = wsSum.getCell(4, i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: COLOR.navy }, name: '맑은 고딕' };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.headerBg } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = border;
  });
  Object.keys(aggB).sort().forEach((cat, i) => {
    const r = 5 + i;
    [cat, aggB[cat].출금, aggB[cat].입금].forEach((v, ci) => {
      const cell = wsSum.getCell(r, ci + 1);
      cell.value = v;
      cell.border = border;
      cell.font = { size: 11, name: '맑은 고딕' };
      cell.alignment = { horizontal: ci === 0 ? 'center' : 'right', vertical: 'middle', indent: ci === 0 ? 0 : 1 };
      if (ci > 0) cell.numFmt = numberFormat;
    });
  });

  wsSum.getCell('E3').value = '[ 본사 ]';
  wsSum.getCell('E3').font = { bold: true, color: { argb: COLOR.navy }, name: '맑은 고딕' };
  ['계정항목', '출금합계', '입금합계'].forEach((h, i) => {
    const c = wsSum.getCell(4, i + 5);
    c.value = h;
    c.font = { bold: true, color: { argb: COLOR.navy }, name: '맑은 고딕' };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLOR.headerBg } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = border;
  });
  Object.keys(aggH).sort().forEach((cat, i) => {
    const r = 5 + i;
    [cat, aggH[cat].출금, aggH[cat].입금].forEach((v, ci) => {
      const cell = wsSum.getCell(r, ci + 5);
      cell.value = v;
      cell.border = border;
      cell.font = { size: 11, name: '맑은 고딕' };
      cell.alignment = { horizontal: ci === 0 ? 'center' : 'right', vertical: 'middle', indent: ci === 0 ? 0 : 1 };
      if (ci > 0) cell.numFmt = numberFormat;
    });
  });
  [20, 16, 16, 3, 20, 16, 16].forEach((w, i) => { wsSum.getColumn(i + 1).width = w; });
  wsSum.views = [{ showGridLines: false, state: 'normal' }];

  const buffer = await wb.xlsx.writeBuffer();

  let totalSales = 0, totalExpense = 0;
  for (const fr of filledRows) {
    if (!fr.matched) continue;
    if (fr.section === '매출') totalSales += fr.value;
    if (fr.section === '지출') totalExpense += fr.value;
  }

  return {
    buffer,
    stats: {
      '매출합계': totalSales,
      '지출합계': totalExpense,
      '결산금액': totalSales - totalExpense,
      '매핑된 항목수': filledRows.filter((f) => f.matched).length,
      '미매핑 항목수': filledRows.filter((f) => !f.matched).length,
      '보령 거래종류': Object.keys(aggB).length,
      '본사 거래종류': Object.keys(aggH).length,
    },
  };
}
