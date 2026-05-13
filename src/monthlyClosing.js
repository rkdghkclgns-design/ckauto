// 월마감 생성기 (브라우저 버전)
// - 월마감_템플릿.xlsx 헤더 구조 기반으로 보령월/본사월 시트 생성
// - 일일마감 데이터를 라벨 매칭으로 컬럼에 채워 넣음

import ExcelJS from 'exceljs';

const TX_END_KEYWORDS = ['전월이월금', '합계금액'];

function isDailyTxRow(values) {
  if (!values || values.length === 0) return false;
  const a = values[1], b = values[2];
  if (typeof a === 'string' && TX_END_KEYWORDS.includes(a.trim())) return false;
  if (typeof b === 'string' && TX_END_KEYWORDS.includes(b.trim())) return false;
  return b !== null && b !== undefined && b !== '';
}

function normalize(s) {
  if (s == null) return '';
  return String(s).replace(/\s+/g, '').toLowerCase();
}

function getTemplateHeaders(ws) {
  const headers = [];
  for (let c = 1; c <= ws.columnCount; c++) {
    const v = ws.getCell(1, c).value;
    headers.push({ col: c, label: v != null ? String(v).trim() : '', norm: normalize(v) });
  }
  return headers;
}

function buildColumnMap(dailyHeaderRow, templateHeaders) {
  const map = {};
  for (const th of templateHeaders) {
    if (!th.label) continue;
    const norm = th.norm;
    for (let dc = 1; dc < dailyHeaderRow.length; dc++) {
      const dv = dailyHeaderRow[dc];
      if (!dv) continue;
      if (normalize(dv) === norm) { map[th.col] = dc; break; }
    }
  }
  return map;
}

function copyCellValue(srcCell, dstCell) {
  if (srcCell.value == null) return;
  const v = srcCell.value;
  if (typeof v === 'object' && v.formula != null) {
    dstCell.value = (v.result != null) ? v.result : null;
  } else {
    dstCell.value = v;
  }
}

function applyDataCellStyle(cell, isAmountCol, isDateCol) {
  cell.font = { size: 10, name: '맑은 고딕' };
  cell.border = {
    top:    { style: 'thin', color: { argb: 'FFD9D9D9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    left:   { style: 'thin', color: { argb: 'FFD9D9D9' } },
    right:  { style: 'thin', color: { argb: 'FFD9D9D9' } },
  };
  if (isAmountCol) {
    cell.numFmt = '#,##0;[Red]-#,##0;""';
    cell.alignment = { horizontal: 'right', vertical: 'middle', indent: 1 };
  } else if (isDateCol) {
    cell.numFmt = 'yyyy-mm-dd';
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  } else {
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  }
}

function applyHeaderCellStyle(cell) {
  cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: '맑은 고딕' };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
  cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  cell.border = {
    top:    { style: 'thin', color: { argb: 'FF7F7F7F' } },
    bottom: { style: 'thin', color: { argb: 'FF7F7F7F' } },
    left:   { style: 'thin', color: { argb: 'FF7F7F7F' } },
    right:  { style: 'thin', color: { argb: 'FF7F7F7F' } },
  };
}

/**
 * @param {ArrayBuffer} boryeongBuffer
 * @param {ArrayBuffer} hqBuffer
 * @param {ArrayBuffer} templateBuffer
 * @param {string} monthLabel
 * @returns {Promise<{buffer: ArrayBuffer, stats: object}>}
 */
export async function buildMonthlyClosing({ boryeongBuffer, hqBuffer, templateBuffer, monthLabel }) {
  if (!templateBuffer) throw new Error('월마감 템플릿이 없습니다.');

  const wbB = new ExcelJS.Workbook();
  await wbB.xlsx.load(boryeongBuffer);
  const wbH = new ExcelJS.Workbook();
  await wbH.xlsx.load(hqBuffer);

  const sheetPat = /^\d{1,2}월\d{1,2}일$/;
  const boryeongSheets = wbB.worksheets.filter((ws) => sheetPat.test(ws.name));
  if (boryeongSheets.length === 0) throw new Error('보령 일일마감에서 일일 시트(예: 4월1일)를 찾을 수 없습니다.');
  const hqSheet = wbH.worksheets.find((ws) => /본사/.test(ws.name)) || wbH.worksheets[0];

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(templateBuffer);

  const boryeongTplSheet = wb.worksheets[0];

  function clearDataRows(ws) {
    const rowCount = ws.actualRowCount || ws.rowCount;
    if (rowCount <= 1) return;
    for (let r = rowCount; r >= 2; r--) ws.getRow(r).values = [];
    if (rowCount > 1) {
      try { ws.spliceRows(2, rowCount - 1); } catch (e) {}
    }
  }
  clearDataRows(boryeongTplSheet);
  boryeongTplSheet.name = `${monthLabel} 보령`;

  const boryeongTemplateHeaders = getTemplateHeaders(boryeongTplSheet);
  const boryeongMaxCol = boryeongTemplateHeaders.length;

  const sampleDailySheet = boryeongSheets[0];
  const dailyHeaderRow = sampleDailySheet.getRow(3).values;
  const colMapBoryeong = buildColumnMap(dailyHeaderRow, boryeongTemplateHeaders);

  for (let c = 1; c <= boryeongMaxCol; c++) {
    const cell = boryeongTplSheet.getCell(1, c);
    if (cell.value != null && cell.value !== '') applyHeaderCellStyle(cell);
  }
  boryeongTplSheet.getRow(1).height = 36;
  boryeongTplSheet.views = [{ state: 'frozen', ySplit: 1, showGridLines: false }];

  let outRow = 2;
  let bRowCount = 0, bOut = 0, bIn = 0;
  for (const ws of boryeongSheets) {
    const maxRow = ws.actualRowCount || ws.rowCount;
    for (let r = 4; r <= maxRow; r++) {
      const values = ws.getRow(r).values;
      if (!isDailyTxRow(values)) continue;
      for (let c = 1; c <= boryeongMaxCol; c++) {
        const dailyCol = colMapBoryeong[c];
        const dst = boryeongTplSheet.getCell(outRow, c);
        if (dailyCol != null) copyCellValue(ws.getCell(r, dailyCol), dst);
        const label = boryeongTemplateHeaders.find((h) => h.col === c)?.label || '';
        const isAmount = /출금|입금|매입금액|매입액/.test(label);
        const isDate = /일시|매입일|매각일/.test(label);
        applyDataCellStyle(dst, isAmount, isDate);
      }
      if (outRow % 2 === 0) {
        for (let c = 1; c <= boryeongMaxCol; c++) {
          const cell = boryeongTplSheet.getCell(outRow, c);
          if (!cell.fill || cell.fill.type !== 'pattern' || cell.fill.pattern === 'none') {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF9FAFB' } };
          }
        }
      }
      bRowCount++;
      bOut += Number(values[4]) || 0;
      bIn += Number(values[5]) || 0;
      outRow++;
    }
  }

  for (const th of boryeongTemplateHeaders) {
    let width = 12;
    if (/거래일시|매입일|매각일/.test(th.label)) width = 12;
    else if (/거래내용|예금주명|차종|차대번호|변경사항|비고/.test(th.label)) width = 22;
    else if (/계정항목/.test(th.label)) width = 14;
    else if (/출금|입금|매입금액|매입액/.test(th.label)) width = 14;
    else if (/이름|주민번호|차량번호/.test(th.label)) width = 14;
    else if (/유형|소유형태/.test(th.label)) width = 12;
    boryeongTplSheet.getColumn(th.col).width = width;
  }
  boryeongTplSheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: boryeongMaxCol } };

  // 본사 시트
  const hqDailyHeaderRow = hqSheet.getRow(3).values;
  const wsHqOut = wb.addWorksheet(`${monthLabel} 본사`);
  const hqHeaders = [];
  for (let c = 1; c < hqDailyHeaderRow.length; c++) {
    const v = hqDailyHeaderRow[c];
    hqHeaders.push({ col: c, label: v != null ? String(v).trim() : '', norm: normalize(v) });
  }
  for (const th of hqHeaders) {
    const cell = wsHqOut.getCell(1, th.col);
    cell.value = th.label || '';
    if (th.label) applyHeaderCellStyle(cell);
  }
  wsHqOut.getRow(1).height = 36;
  wsHqOut.views = [{ state: 'frozen', ySplit: 1, showGridLines: false }];

  let hOutRow = 2;
  let hRowCount = 0, hOut = 0, hIn = 0;
  const maxRowHq = hqSheet.actualRowCount || hqSheet.rowCount;
  for (let r = 4; r <= maxRowHq; r++) {
    const values = hqSheet.getRow(r).values;
    if (!isDailyTxRow(values)) continue;
    for (let c = 1; c <= hqHeaders.length; c++) {
      const dst = wsHqOut.getCell(hOutRow, c);
      copyCellValue(hqSheet.getCell(r, c), dst);
      const label = hqHeaders[c - 1]?.label || '';
      const isAmount = /출금|입금|매입금액|매입액/.test(label);
      const isDate = /일시|매입일|매각일/.test(label);
      applyDataCellStyle(dst, isAmount, isDate);
    }
    if (hOutRow % 2 === 0) {
      for (let c = 1; c <= hqHeaders.length; c++) {
        const cell = wsHqOut.getCell(hOutRow, c);
        if (!cell.fill || cell.fill.type !== 'pattern' || cell.fill.pattern === 'none') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF9FAFB' } };
        }
      }
    }
    hRowCount++;
    hOut += Number(values[4]) || 0;
    hIn += Number(values[5]) || 0;
    hOutRow++;
  }
  for (const th of hqHeaders) {
    let width = 12;
    if (/거래일시|매입일|매각일/.test(th.label)) width = 12;
    else if (/거래내용|예금주명|차종|차대번호|변경사항|비고/.test(th.label)) width = 22;
    else if (/계정항목/.test(th.label)) width = 14;
    else if (/출금|입금|매입금액|매입액/.test(th.label)) width = 14;
    else if (/이름|차량번호/.test(th.label)) width = 14;
    else if (/유형/.test(th.label)) width = 12;
    wsHqOut.getColumn(th.col).width = width;
  }
  wsHqOut.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: hqHeaders.length } };

  // 요약 시트
  if (wb.getWorksheet('요약')) wb.removeWorksheet(wb.getWorksheet('요약').id);
  const wsSum = wb.addWorksheet('요약');
  wsSum.getCell('A1').value = `${monthLabel} 월마감 요약`;
  wsSum.getCell('A1').font = { bold: true, size: 16, color: { argb: 'FF1F4E78' }, name: '맑은 고딕' };
  wsSum.mergeCells('A1:C1');
  wsSum.getRow(1).height = 32;

  const rows = [
    ['', '', ''],
    ['구분', '항목', '값'],
    ['보령', '거래 건수', bRowCount],
    ['보령', '출금 합계', bOut],
    ['보령', '입금 합계', bIn],
    ['본사', '거래 건수', hRowCount],
    ['본사', '출금 합계', hOut],
    ['본사', '입금 합계', hIn],
    ['전체', '거래 건수', bRowCount + hRowCount],
    ['전체', '출금 합계', bOut + hOut],
    ['전체', '입금 합계', bIn + hIn],
  ];
  rows.forEach((row, i) => {
    const r = i + 2;
    [1, 2, 3].forEach((c, idx) => {
      const cell = wsSum.getCell(r, c);
      cell.value = row[idx];
      cell.alignment = { horizontal: c === 3 ? 'right' : 'center', vertical: 'middle', indent: c === 3 ? 1 : 0 };
      cell.border = {
        top:    { style: 'thin', color: { argb: 'FFD0D0D0' } },
        bottom: { style: 'thin', color: { argb: 'FFD0D0D0' } },
        left:   { style: 'thin', color: { argb: 'FFD0D0D0' } },
        right:  { style: 'thin', color: { argb: 'FFD0D0D0' } },
      };
      if (i === 0) {
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
      }
      if (typeof row[idx] === 'number') cell.numFmt = '#,##0;[Red]-#,##0;""';
      if (row[0] === '보령' && c === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
        cell.font = { bold: true };
      } else if (row[0] === '본사' && c === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
        cell.font = { bold: true };
      } else if (row[0] === '전체' && c === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
        cell.font = { bold: true };
      }
    });
  });
  wsSum.getColumn(1).width = 12;
  wsSum.getColumn(2).width = 18;
  wsSum.getColumn(3).width = 22;
  wsSum.views = [{ showGridLines: false, state: 'normal' }];

  const buffer = await wb.xlsx.writeBuffer();
  return {
    buffer,
    stats: {
      '보령 거래 건수': bRowCount,
      '본사 거래 건수': hRowCount,
      '보령 입금합계': bIn,
      '본사 입금합계': hIn,
      '전체 입금합계': bIn + hIn,
    },
  };
}
