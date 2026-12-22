import { expect, test } from 'vitest';
import { DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS } from "../../../packages/core/src/index.js";
import { createWorkbookCalculator, openDocument, readWorkbookRowVisibility } from "../../../packages/core/src/internal.js";
import type { WorkbookValue } from '../../../packages/core/src/index.js';
import { scalarWorkbook } from '../shared/workbook-scalar-fixture.js';

const point = (row: number, column: number) => ({ from: { row, column }, to: { row, column } });
const number = (value: number): WorkbookValue => ({ type: 'number', value });
function setup(code: string, value: WorkbookValue, selected: string, table = false, stop = false, locale?: string, dateSystem: '1900' | '1904' = '1900') {
  return (scalarWorkbook([
    { row: 0, column: 0, value: { type: 'text', value: 'Key' } }, { row: 0, column: 1, value: { type: 'text', value: 'Amount' } },
    { row: 1, column: 0, value }, { row: 1, column: 1, value: number(10) }, { row: 0, column: 3, value: number(999), formula: '=SUBTOTAL(9,B2:B2)' },
  ], metadata => {
    if (locale) metadata.locale = locale; const workbook = metadata.workbook; workbook.dateSystem = dateSystem;
    workbook.numberFormats.push({ formatId: 'display', code }, { formatId: 'other', code: '0.0' }); const sheet = workbook.sheets[0]!;
    sheet.columnDimensions = [{ from: 0, to: 0, unit: 'characters', numberFormatId: 'display' }];
    const filter = { range: { from: { row: 0, column: 0 }, to: { row: 1, column: 1 } }, columns: [{ column: 0, hiddenButton: false, showButton: true, criterion: { kind: 'values' as const, values: [selected], dates: [], blank: false } }] };
    if (table) sheet.tables = [{ tableId: 'sales', name: 'Sales', range: filter.range, autoFilter: filter, header: true, totals: false, totalsPreviouslyShown: false,
      columns: [{ columnId: 'key', name: 'Key', totalFunction: 'none' }, { columnId: 'amount', name: 'Amount', totalFunction: 'none' }], rowStripes: true, columnStripes: false, showFirstColumn: false, showLastColumn: false }];
    else sheet.autoFilter = filter;
    if (stop) sheet.dataValidations = [{ ruleId: 'subtotal-positive', ranges: [point(0, 3)], origin: { row: 0, column: 3 }, kind: 'whole', operator: 'greaterThan', formulas: ['=0'], allowBlank: false,
      showErrorMessage: true, showInputMessage: false, errorStyle: 'stop', error: 'positive subtotal', errorTitle: '', prompt: '', promptTitle: '' }];
  }));
}
for (const table of [false, true]) test.each([
  ['0.00', number(1), '1.00', undefined, '1900'], ['0.00', number(1.004), '1.00', undefined, '1900'],
  ['0%', number(.5), '50%', undefined, '1900'], ['yyyy-mm-dd', number(45351), '2024-02-29', undefined, '1900'],
  ['yyyy-mm-dd', number(59), '1904-02-29', undefined, '1904'], ['0.00', number(1.5), '1,50', 'de-DE', '1900'],
  ['[$-409]0.00', number(1.5), '1.50', 'de-DE', '1900'], ['"ID-"@', { type: 'text', value: '001' }, 'ID-001', undefined, '1900'],
] as const)(`${table ? 'table' : 'ordinary'} list filter matches current display format: %s %j %s`, async (code, value, selected, locale, system) => {
  const s = setup(code, value, selected, table, false, locale, system), calculator = createWorkbookCalculator(s);
  try {
    const source = s.serialize(), calculation = calculator.calculateSync(); expect(calculator.getCell({ sheetId: 'sheet-1', row: 0, column: 3 })).toMatchObject({ value: number(10) });
    const rows = await readWorkbookRowVisibility(s, { ...DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS, documentId: 'scalar-kernel', revision: 0, sheetId: 'sheet-1', from: 1, to: 1 }, { calculation });
    expect(rows.rows).toEqual([{ row: 1, hidden: false, filtered: false }]); expect(s.serialize()).toEqual(source);
  } finally { calculator.dispose(); }
});
test('retains native scalar spellings and rejects unrelated display labels', () => {
  for (const [selected, expected] of [['1', 10], ['1.01', 0]] as const) {
    const s = setup('0.00', number(1), selected), calculator = createWorkbookCalculator(s); try { calculator.calculateSync(); expect(calculator.getCell({ sheetId: 'sheet-1', row: 0, column: 3 })).toMatchObject({ value: number(expected) }); } finally { calculator.dispose(); }
  }
});
test('format lookup work obeys the row-query step budget instead of building an unaccounted catalog', async () => {
  const s = setup('0.00', number(1), '1.00');
  {
    const files = new Map(s.serialize()), metadata = JSON.parse(new TextDecoder().decode(files.get('metadata.json')!));
    metadata.workbook.numberFormats.unshift(...Array.from({ length: 150 }, (_, index) => ({ formatId: 'unused-' + index, code: '0.000' })));
    files.set('metadata.json', new TextEncoder().encode(JSON.stringify(metadata))); const model = openDocument(files, { kind: 'workbook' });
    await expect(readWorkbookRowVisibility(model, { ...DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS, maxSteps: 100, documentId: 'scalar-kernel', revision: 0, sheetId: 'sheet-1', from: 1, to: 1 })).rejects.toMatchObject({ code: 'ResourceLimitExceeded' });
    const result = await readWorkbookRowVisibility(model, { ...DEFAULT_WORKBOOK_ROW_VISIBILITY_LIMITS, documentId: 'scalar-kernel', revision: 0, sheetId: 'sheet-1', from: 1, to: 1 });
    expect(result.rows[0]!.filtered).toBe(false); expect(result.steps).toBeGreaterThan(150);
  }
});
