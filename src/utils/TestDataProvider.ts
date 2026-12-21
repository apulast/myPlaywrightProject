import * as fs from 'fs';
import * as path from 'path';
import { PATHS } from '../constants/AppConstants';
import { toBoolean } from './Helpers';

export type DataRow = Record<string, string | number | boolean | null>;

/**
 * Synchronous test-data provider used for parameterizing tests at collection
 * time.
 *
 * Playwright discovers tests synchronously, so it cannot `await` the async
 * exceljs reader while building the test tree. To bridge that, the Excel
 * workbook is compiled to a JSON snapshot (see scripts/generateTestData.ts),
 * which this provider reads synchronously.
 *
 * For data needed *inside* a running test (where async is fine), use
 * ExcelReader to read the .xlsx directly.
 */
export class TestDataProvider {
  private static cache = new Map<string, Record<string, DataRow[]>>();

  private static loadSnapshot(fileName: string): Record<string, DataRow[]> {
    if (this.cache.has(fileName)) {
      return this.cache.get(fileName)!;
    }
    const filePath = path.resolve(process.cwd(), PATHS.TEST_DATA_DIR, fileName);
    if (!fs.existsSync(filePath)) {
      throw new Error(
        `Test data snapshot not found: ${filePath}. ` +
          `Run "npm run data:generate" to build it from the Excel source.`,
      );
    }
    const parsed = JSON.parse(fs.readFileSync(filePath, 'utf-8')) as Record<string, DataRow[]>;
    this.cache.set(fileName, parsed);
    return parsed;
  }

  /** Returns all rows of a named sheet from the JSON snapshot. */
  static getRows(snapshotFile: string, sheetName: string): DataRow[] {
    const snapshot = this.loadSnapshot(snapshotFile);
    const rows = snapshot[sheetName];
    if (!rows) {
      throw new Error(
        `Sheet "${sheetName}" not found in ${snapshotFile}. Available: ${Object.keys(snapshot).join(', ')}`,
      );
    }
    return rows;
  }

  /** Returns only rows flagged to run (run column truthy). */
  static getActiveRows(snapshotFile: string, sheetName: string): DataRow[] {
    return this.getRows(snapshotFile, sheetName).filter((row) => toBoolean(row.run));
  }
}
