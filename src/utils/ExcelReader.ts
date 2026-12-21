import * as path from 'path';
import * as fs from 'fs';
import ExcelJS from 'exceljs';
import { PATHS } from '../constants/AppConstants';
import logger from './Logger';

export type ExcelRow = Record<string, string | number | boolean | null>;

/**
 * Utility for reading (and writing) tabular test data from Excel workbooks.
 *
 * Convention: the first row of each sheet contains column headers, which
 * become the keys of every returned row object. This keeps test data
 * declarative and lets non-developers maintain data files.
 *
 * exceljs is async, so all read methods return promises.
 */
export class ExcelReader {
  private readonly workbookPath: string;

  /**
   * @param fileName Workbook file name located under src/data/testdata,
   *                 or an absolute path to a workbook.
   */
  constructor(fileName: string) {
    this.workbookPath = path.isAbsolute(fileName)
      ? fileName
      : path.resolve(process.cwd(), PATHS.TEST_DATA_DIR, fileName);

    if (!fs.existsSync(this.workbookPath)) {
      throw new Error(`Excel workbook not found: ${this.workbookPath}`);
    }
  }

  private async loadWorkbook(): Promise<ExcelJS.Workbook> {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(this.workbookPath);
    return workbook;
  }

  private getSheet(workbook: ExcelJS.Workbook, sheetName: string): ExcelJS.Worksheet {
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) {
      const available = workbook.worksheets.map((w) => w.name).join(', ');
      throw new Error(
        `Sheet "${sheetName}" not found in ${this.workbookPath}. Available sheets: ${available}`,
      );
    }
    return sheet;
  }

  private extractHeaders(sheet: ExcelJS.Worksheet): string[] {
    const headerRow = sheet.getRow(1);
    const headers: string[] = [];
    headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      headers[colNumber - 1] = String(cell.value ?? '').trim();
    });
    return headers;
  }

  private cellValue(cell: ExcelJS.Cell): string | number | boolean | null {
    const v = cell.value;
    if (v === null || v === undefined) return null;
    if (typeof v === 'object' && 'text' in v) return String((v as { text: string }).text);
    if (typeof v === 'object' && 'result' in v) {
      return (v as { result: string | number | boolean }).result;
    }
    return v as string | number | boolean;
  }

  /**
   * Returns every data row of a sheet as an array of objects keyed by header.
   */
  public async getSheetData(sheetName: string): Promise<ExcelRow[]> {
    const workbook = await this.loadWorkbook();
    const sheet = this.getSheet(workbook, sheetName);
    const headers = this.extractHeaders(sheet);
    const rows: ExcelRow[] = [];

    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return; // skip header
      const record: ExcelRow = {};
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const key = headers[colNumber - 1];
        if (key) record[key] = this.cellValue(cell);
      });
      // Ignore fully empty rows.
      if (Object.values(record).some((val) => val !== null && val !== '')) {
        rows.push(record);
      }
    });

    logger.info(`Read ${rows.length} row(s) from "${sheetName}" in ${path.basename(this.workbookPath)}`);
    return rows;
  }

  /**
   * Returns rows filtered by an exact match on a column value.
   * Handy for selecting a scenario, e.g. testCase === "TC_LOGIN_01".
   */
  public async getRowsWhere(
    sheetName: string,
    column: string,
    value: string | number | boolean,
  ): Promise<ExcelRow[]> {
    const data = await this.getSheetData(sheetName);
    return data.filter((row) => row[column] === value);
  }

  /**
   * Returns the first row matching the given column value, or undefined.
   */
  public async getRowWhere(
    sheetName: string,
    column: string,
    value: string | number | boolean,
  ): Promise<ExcelRow | undefined> {
    const matches = await this.getRowsWhere(sheetName, column, value);
    return matches[0];
  }
}

/**
 * Convenience factory to load a full sheet in one call.
 */
export async function readExcelSheet(fileName: string, sheetName: string): Promise<ExcelRow[]> {
  const reader = new ExcelReader(fileName);
  return reader.getSheetData(sheetName);
}
