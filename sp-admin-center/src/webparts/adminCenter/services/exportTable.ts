import { downloadCsv } from './exportCsv';
import { downloadXlsx } from './xlsx';

export type FileFormat = 'csv' | 'xlsx';

/** Downloads `rows` as `<base>.csv` or `<base>.xlsx`. */
export async function downloadTable(base: string, format: FileFormat, headers: string[], rows: unknown[][], sheetName?: string): Promise<void> {
  if (format === 'xlsx') {
    await downloadXlsx(`${base}.xlsx`, headers, rows, sheetName);
  } else {
    downloadCsv(`${base}.csv`, headers, rows);
  }
}
