/**
 * Seed-data generator.
 *
 * Excel workbooks are binary, so instead of committing an opaque .xlsx we
 * generate it deterministically from this script. Run with:
 *   npx ts-node scripts/generateTestData.ts
 * (or the `npm run data:generate` script).
 *
 * Edit the arrays below to change the seed data, then regenerate.
 */
import * as path from 'path';
import * as fs from 'fs';
import ExcelJS from 'exceljs';

const OUTPUT_DIR = path.resolve(__dirname, '..', 'src', 'data', 'testdata');
const OUTPUT_FILE = path.join(OUTPUT_DIR, 'loginData.xlsx');

interface SheetSpec {
  name: string;
  headers: string[];
  rows: Array<Array<string | number | boolean>>;
}

const sheets: SheetSpec[] = [
  {
    name: 'Login',
    headers: ['testCase', 'username', 'password', 'expectedResult', 'expectedError', 'run'],
    rows: [
      ['TC_LOGIN_01', 'standard_user', 'secret_sauce', 'success', '', true],
      ['TC_LOGIN_02', 'locked_out_user', 'secret_sauce', 'failure', 'Epic sadface: Sorry, this user has been locked out.', true],
      ['TC_LOGIN_03', 'standard_user', 'wrong_password', 'failure', 'Epic sadface: Username and password do not match any user in this service', true],
      ['TC_LOGIN_04', '', 'secret_sauce', 'failure', 'Epic sadface: Username is required', true],
      ['TC_LOGIN_05', 'standard_user', '', 'failure', 'Epic sadface: Password is required', true],
      ['TC_LOGIN_06', 'problem_user', 'secret_sauce', 'success', '', false],
    ],
  },
  {
    name: 'Checkout',
    headers: ['testCase', 'username', 'password', 'product', 'firstName', 'lastName', 'postalCode', 'expectedConfirmation', 'run'],
    rows: [
      ['TC_CHECKOUT_01', 'standard_user', 'secret_sauce', 'Sauce Labs Backpack', 'Alex', 'Smith', '10001', 'Thank you for your order!', true],
      ['TC_CHECKOUT_02', 'standard_user', 'secret_sauce', 'Sauce Labs Bike Light', 'Jordan', 'Lee', '94107', 'Thank you for your order!', true],
    ],
  },
];

async function generate(): Promise<void> {
  if (!fs.existsSync(OUTPUT_DIR)) {
    fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Enterprise Playwright Framework';
  workbook.created = new Date();

  for (const spec of sheets) {
    const sheet = workbook.addWorksheet(spec.name);
    sheet.addRow(spec.headers);
    // Bold header row.
    sheet.getRow(1).font = { bold: true };
    spec.rows.forEach((row) => sheet.addRow(row));
    // Auto-ish width based on header length.
    sheet.columns.forEach((col, i) => {
      col.width = Math.max(spec.headers[i].length + 4, 16);
    });
  }

  await workbook.xlsx.writeFile(OUTPUT_FILE);
  console.log(`Test data workbook generated at: ${OUTPUT_FILE}`);

  // Also emit a JSON snapshot so tests can parameterize synchronously at
  // collection time (Playwright collects tests without awaiting).
  const snapshot: Record<string, Array<Record<string, string | number | boolean>>> = {};
  for (const spec of sheets) {
    snapshot[spec.name] = spec.rows.map((row) => {
      const obj: Record<string, string | number | boolean> = {};
      spec.headers.forEach((h, i) => (obj[h] = row[i]));
      return obj;
    });
  }
  const jsonFile = path.join(OUTPUT_DIR, 'loginData.json');
  fs.writeFileSync(jsonFile, JSON.stringify(snapshot, null, 2));
  console.log(`JSON snapshot generated at: ${jsonFile}`);
}

generate().catch((err) => {
  console.error('Failed to generate test data:', err);
  process.exit(1);
});
