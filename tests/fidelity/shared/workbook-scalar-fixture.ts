import { createHash } from 'node:crypto';
import { openDocument } from "../../../packages/core/src/internal.js";
import type { WorkbookDocumentMetadata, WorkbookManifest, WorkbookValue } from '../../../packages/core/src/index.js';

const encoder = new TextEncoder();
const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');
type Cell = { row: number; column: number; value: WorkbookValue; formula?: string; cacheState?: 'imported' | 'valid' | 'stale' | 'unavailable' };
export function scalarWorkbook(cells: readonly Cell[], edit: (metadata: WorkbookDocumentMetadata) => void = () => {}) {
  const manifest: WorkbookManifest = { format: 'doffi', formatVersion: 1, documentId: 'scalar-kernel', kind: 'workbook', revision: 0, chunks: [], styles: ['styles.css'], metadata: 'metadata.json', annotations: 'annotations.json', assets: [] };
  const metadata: WorkbookDocumentMetadata = { title: 'Scalar fixture', locale: 'zh-CN', workbook: { dateSystem: '1900', calculationMode: 'auto', activeSheetId: 'sheet-1', sheets: [{ sheetId: 'sheet-1', name: 'Sheet1', visibility: 'visible', defaultRowHeightPt: 15, defaultColumnWidth: 8.43, defaultCssClass: 'cell-default', rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false }], numberFormats: [{ formatId: 'general', code: 'General' }] } };
  const files = new Map<string, Uint8Array>([['annotations.json', encoder.encode('[]')], ['styles.css', encoder.encode('.cell-default{font-size:11pt}')]]); edit(metadata);
  files.set('metadata.json', encoder.encode(JSON.stringify(metadata)));
  const chunks = new Map<number, Cell[]>();
  for (const cell of cells) { const key = Math.floor(cell.row / 256) * 512 + Math.floor(cell.column / 32); chunks.set(key, [...chunks.get(key) ?? [], cell]); }
  for (const [key, values] of [...chunks].sort((a, b) => a[0] - b[0])) {
    const row = Math.floor(key / 512) * 256, column = key % 512 * 32, path = `sheets/sheet-1/${row}-${column}.html`, rows = new Map<number, Cell[]>();
    for (const cell of values) rows.set(cell.row, [...rows.get(cell.row) ?? [], cell]);
    const html = '<!doctype html><html><head></head><body><table data-sheet-id="sheet-1" data-row="' + row + '" data-column="' + column + '"><tbody>'
      + [...rows].sort((a, b) => a[0] - b[0]).map(([row, values]) => '<tr data-row="' + row + '">' + values.sort((a, b) => a.column - b.column).map(cell => {
        const value = cell.value, scalar = value.type === 'number' || value.type === 'boolean' || value.type === 'error' ? ` data-value="${escape(String(value.value))}"` : '';
        return `<td data-column="${cell.column}" data-value-type="${value.type}"${scalar}${cell.formula ? ` data-formula="${escape(cell.formula)}" data-cache-state="${cell.cacheState ?? 'imported'}"` : ''}>${value.type === 'blank' ? '' : escape(String(value.value))}</td>`;
      }).join('') + '</tr>').join('') + '</tbody></table></body></html>';
    const bytes = encoder.encode(html); files.set(path, bytes); manifest.chunks.push({ path, sheetId: 'sheet-1', row, column, sha256: createHash('sha256').update(bytes).digest('hex') });
  }
  files.set('manifest.json', encoder.encode(JSON.stringify(manifest))); return openDocument(files, { kind: 'workbook' });
}
