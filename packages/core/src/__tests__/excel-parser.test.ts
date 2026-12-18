/**
 * Excel Parser Number Format Tests
 *
 * 验证单元格数字格式的显示，特别是多段/含颜色括号等复杂格式。
 */

import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { parseExcel } from '../parser/excel-parser';

async function parseWithFormats(cells: Array<{ row: number; col: number; value: number; numFmt: string }>) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Sheet1');

  for (const { row, col, value, numFmt } of cells) {
    const cell = sheet.getCell(row, col);
    cell.value = value;
    cell.numFmt = numFmt;
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const parsed = await parseExcel(buffer as ArrayBuffer);
  return parsed.sheets[0];
}

describe('formatNumberValue', () => {
  it('应用带括号与颜色段的单小数格式 0.0_);[Red](0.0)', async () => {
    const sheet = await parseWithFormats([
      { row: 1, col: 1, value: 3979.4210526315787, numFmt: '0.0_);[Red](0.0)' },
      { row: 2, col: 1, value: 13661.57894736842, numFmt: '0.0_);[Red](0.0)' },
    ]);
    expect(sheet.rows[0][0].text).toBe('3979.4');
    expect(sheet.rows[1][0].text).toBe('13661.6');
  });

  it('应用千分位与两位小数格式 #,##0.00', async () => {
    const sheet = await parseWithFormats([
      { row: 1, col: 1, value: 1234567.891, numFmt: '#,##0.00;[Red](#,##0.00)' },
    ]);
    expect(sheet.rows[0][0].text).toBe('1,234,567.89');
  });

  it('应用百分比格式 0.00%', async () => {
    const sheet = await parseWithFormats([
      { row: 1, col: 1, value: 0.375, numFmt: '0.00%' },
    ]);
    expect(sheet.rows[0][0].text).toBe('37.50%');
  });

  it('无格式时去除浮点误差（15 位有效数字）', async () => {
    const sheet = await parseWithFormats([
      { row: 1, col: 1, value: 37.057000000000002, numFmt: 'General' },
    ]);
    expect(sheet.rows[0][0].text).toBe('37.057');
  });
});

describe('cross-sheet formulas', () => {
  it('recalculates unquoted Chinese sheet references and preserves quoted text', async () => {
    const workbook = new ExcelJS.Workbook();
    const report = workbook.addWorksheet('总部成本分摊报表');
    const source = workbook.addWorksheet('尖峰平谷修正');
    source.getCell('C4').value = 31923.83009;
    source.getCell('D4').value = 1;
    source.getCell('E4').value = 9;
    source.getCell('H4').value = { formula: 'D4/SUM(D4:G4)*C4' };
    report.getCell('K11').value = { formula: '尖峰平谷修正!H4', result: { error: '#VALUE!' } };
    report.getCell('K12').value = { formula: "'尖峰平谷修正'!H4" };
    report.getCell('K13').value = { formula: '"尖峰平谷修正!H4"' };
    source.getCell('A1').value = { formula: '总部成本分摊报表!K11' };

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[10][10].value).toBeCloseTo(3192.383009);
    expect(sheets[0].rows[11][10].value).toBeCloseTo(3192.383009);
    expect(sheets[0].rows[12][10].value).toBe('尖峰平谷修正!H4');
    expect(sheets[1].rows[0][0].value).toBeCloseTo(3192.383009);
  });

  it('quotes complete unquoted sheet names containing punctuation', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('总部、产业园分摊');
    const report = workbook.addWorksheet('RE100电量统计');
    source.getCell('N4').value = 10;
    source.getCell('N9').value = 20;
    source.getCell('N10').value = 30;
    source.getCell('N19').value = { formula: 'N9+N10-N4' };
    report.getCell('E4').value = { formula: '总部、产业园分摊!N19' };

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[18][13].value).toBe(40);
    expect(sheets[1].rows[3][4].value).toBe(40);
  });

  it('supports sheet names with spaces and apostrophes in quoted and unquoted references', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet("O'Brien Data");
    const report = workbook.addWorksheet('Sheet 2');
    source.getCell('A1').value = 7;
    report.getCell('A1').value = { formula: "O'Brien Data!A1" };
    report.getCell('A2').value = { formula: "'O''Brien Data'!A1" };
    report.getCell('A3').value = { formula: '"O\'Brien Data!A1"' };

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[1].rows[0][0].value).toBe(7);
    expect(sheets[1].rows[1][0].value).toBe(7);
    expect(sheets[1].rows[2][0].value).toBe("O'Brien Data!A1");
  });

  it('preserves punctuation inside already quoted sheet names and resolves forward references case-insensitively', async () => {
    const workbook = new ExcelJS.Workbook();
    const report = workbook.addWorksheet('Report');
    const source = workbook.addWorksheet('Data!2026');
    const hidden = workbook.addWorksheet('Hidden、Data');
    hidden.state = 'hidden';
    source.getCell('A1').value = 7;
    hidden.getCell('A1').value = 11;
    report.getCell('A1').value = { formula: "'Data!2026'!A1" };
    report.getCell('A2').value = { formula: 'hidden、data!A1' };
    report.getCell('A3').value = { formula: '"hidden、data!A1"' };
    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows.slice(0, 3).map(row => row[0].value)).toEqual([7, 11, 'hidden、data!A1']);
  });
});

describe('formula caches', () => {
  it('uses saved values for unsupported formulas and their cached dependents', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Report');
    sheet.getCell('A1').value = { formula: 'UNSUPPORTED_PREVIEW_FUNCTION(1)', result: 42 };
    sheet.getCell('B1').value = { formula: 'A1+1', result: 43 };
    sheet.getCell('C1').value = { formula: '_xlfn.UNSUPPORTED(0)', result: 0 };
    sheet.getCell('D1').value = { formula: '_xlfn.UNSUPPORTED(FALSE)', result: false };
    sheet.getCell('E1').value = { formula: '_xlfn.UNSUPPORTED("x")', result: 'saved text' };
    sheet.getCell('F1').value = { formula: 'SUM(', result: 1.25 };
    sheet.getCell('F1').numFmt = '0.00%';
    sheet.getCell('G1').value = { formula: 'UNSUPPORTED_PREVIEW_FUNCTION(1)' };

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    const cells = sheets[0].rows[0].slice(0, 7);
    expect(cells.map(cell => cell.value)).toEqual([42, 43, 0, false, 'saved text', 1.25, '#NAME?']);
    expect(cells.map(cell => cell.text)).toEqual(['42', '43', '0', 'false', 'saved text', '125.00%', '#NAME?']);
  });

  it('prefers recalculated results and preserves calculation errors over stale caches', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Report');
    sheet.getCell('A1').value = 3;
    sheet.getCell('B1').value = { formula: 'A1*2', result: 20 };
    sheet.getCell('C1').value = { formula: 'A1/0', result: 20 };
    sheet.getCell('D1').value = { formula: '#REF!+1', result: 20 };

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[0].slice(1, 4).map(cell => cell.value)).toEqual([6, '#DIV/0!', '#REF!']);
  });

  it('recalculates dependents of unsupported formulas using cached inputs and marks their provenance', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Source');
    const report = workbook.addWorksheet('Report');
    sheet.getCell('A1').value = { formula: 'UNSUPPORTED_FUNCTION(1)', result: 42 };
    sheet.getCell('A2').value = { formula: 'A1+1', result: 999 };
    sheet.getCell('A3').value = { formula: 'A2*2' };
    report.getCell('A1').value = { formula: 'SUM(Source!A1:A3)' };
    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[0][0]).toMatchObject({ value: 42, calculation: { source: 'cache', error: { code: '#NAME?' } } });
    expect(sheets[0].rows[1][0]).toMatchObject({ value: 43, calculation: { source: 'calculated', usesCachedValues: true } });
    expect(sheets[0].rows[2][0]).toMatchObject({ value: 86, calculation: { source: 'calculated', usesCachedValues: true } });
    expect(sheets[1].rows[0][0]).toMatchObject({ value: 171, calculation: { source: 'calculated', usesCachedValues: true } });
  });

  it('keeps genuine calculation errors, their origin and raw Excel error cells', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('Source');
    const report = workbook.addWorksheet('Report');
    source.getCell('A1').value = { formula: '1/0', result: 40 };
    source.getCell('A2').value = { formula: '#REF!+1', result: 50 };
    source.getCell('A3').value = { error: '#N/A' };
    source.getCell('A4').value = { formula: 'DOES_NOT_EXIST+1', result: 60 };
    report.getCell('A1').value = { formula: 'Source!A1+1', result: 70 };
    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[0][0]).toMatchObject({ value: '#DIV/0!', calculation: { error: { code: '#DIV/0!', address: 'Source!A1' } } });
    expect(sheets[0].rows[1][0]).toMatchObject({ value: '#REF!', calculation: { error: { code: '#REF!' } } });
    expect(sheets[0].rows[2][0]).toMatchObject({ value: '#N/A', text: '#N/A', calculation: { source: 'cell', error: { code: '#N/A' } } });
    expect(sheets[0].rows[3][0]).toMatchObject({ value: '#NAME?', calculation: { source: 'calculated' } });
    expect(sheets[1].rows[0][0]).toMatchObject({ value: '#DIV/0!', calculation: { error: { address: 'Source!A1' } } });
  });

  it('does not count merged cell children as duplicated numeric inputs', async () => {
    const workbook = new ExcelJS.Workbook();
    const source = workbook.addWorksheet('Source');
    source.getCell('A1').value = 5;
    source.mergeCells('A1:B1');
    source.getCell('C1').value = { formula: 'SUM(A1:B1)' };
    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(sheets[0].rows[0][2].value).toBe(5);
  });
});

describe('elapsed time formats', () => {
  it.each([false, true])('keeps elapsed day counts and formats them with date1904=%s', async date1904 => {
    const workbook = new ExcelJS.Workbook();
    workbook.properties.date1904 = date1904;
    const sheet = workbook.addWorksheet('Report');
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').numFmt = '[h]:mm;@';
    sheet.getCell('B1').value = { formula: 'A1*1.5', result: 1 };
    sheet.getCell('B1').numFmt = '[h]:mm:ss';
    sheet.getCell('C1').value = { formula: '_xlfn.UNSUPPORTED(1)', result: 1.25 };
    sheet.getCell('C1').numFmt = '[mm]:ss';
    sheet.getCell('D1').value = 3735.8 / 86400;
    sheet.getCell('D1').numFmt = '[ss].00';
    sheet.getCell('E1').value = { formula: '0' };
    sheet.getCell('E1').numFmt = '[hh]:mm:ss';
    sheet.getCell('F1').value = 1.5 / 24;
    sheet.getCell('F1').numFmt = '[h]" 小时 "mm" 分"';
    sheet.getCell('G1').value = { formula: '59.999/86400' };
    sheet.getCell('G1').numFmt = '[mm]:ss.00';
    sheet.getCell('H1').value = { formula: '-1.5' };
    sheet.getCell('H1').numFmt = '[h]:mm;[Red]([h]:mm)';

    const { sheets } = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    const cells = sheets[0].rows[0].slice(0, 6);
    expect(cells.map(cell => cell.text)).toEqual(['24:00', '36:00:00', '1800:00', '3735.80', '00:00:00', '1 小时 30 分']);
    expect(cells.map(cell => cell.value)).toEqual([1, 1.5, 1.25, 3735.8 / 86400, 0, 1.5 / 24]);
    expect(cells[0].type).toBe('number');
    expect(sheets[0].rows[0].slice(6, 8).map(cell => cell.text)).toEqual(['01:00.00', '(36:00)']);
  });
});

describe('OOXML theme colors', () => {
  it('maps theme index 1 to the workbook dark text colour, not a light neutral', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    const cell = sheet.getCell('A1');
    cell.value = '主题文字';
    cell.font = { name: '微软雅黑', size: 11, color: { theme: 1 } };

    const parsed = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(parsed.sheets[0].rows[0][0].style.font?.color).toBe('#000000');
  });

  it('resolves theme accents, OOXML tint, and indexed colours through the same path', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = 'accent';
    sheet.getCell('A1').font = { color: { theme: 4 } };
    sheet.getCell('A2').value = 'tint';
    // ExcelJS supports these OOXML fields at runtime but omits them from Color.
    sheet.getCell('A2').font = { color: { theme: 4, tint: 0.5 } as Partial<ExcelJS.Color> & { tint: number } };
    sheet.getCell('A3').value = 'indexed';
    sheet.getCell('A3').font = { color: { indexed: 30 } as Partial<ExcelJS.Color> & { indexed: number } };

    const parsed = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(parsed.sheets[0].rows[0][0].style.font?.color).toBe('#4F81BD');
    expect(parsed.sheets[0].rows[1][0].style.font?.color).toBe('#a7c0de');
    expect(parsed.sheets[0].rows[2][0].style.font?.color).toBe('#0066CC');
  });
});

describe('font size fidelity', () => {
  it('preserves Excel font sizes instead of applying an extra pt-to-px multiplier', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '11pt';
    sheet.getCell('A1').font = { name: '微软雅黑', size: 11 };

    const parsed = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(parsed.sheets[0].rows[0][0].style.font?.size).toBe(11);
  });
});

describe('row height fidelity', () => {
  it('preserves the workbook row height without adding a pt-to-px multiplier', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getRow(1).height = 25;
    sheet.getCell('A1').value = '25 height';

    const parsed = await parseExcel(await workbook.xlsx.writeBuffer() as ArrayBuffer);
    expect(parsed.sheets[0].rowHeights[0]).toBe(25);
  });
});
