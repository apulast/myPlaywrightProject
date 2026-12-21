import { test, expect } from '../src/fixtures';
import { TestDataProvider } from '../src/utils/TestDataProvider';
import { EXCEL } from '../src/constants/AppConstants';
import { allure } from 'allure-playwright';

/**
 * Data-driven login tests.
 *
 * Scenarios come from the Login sheet (compiled to a JSON snapshot from the
 * Excel workbook). Each row with run=true becomes an individual, independently
 * reported test.
 */
const activeRows = TestDataProvider.getActiveRows(EXCEL.LOGIN_SNAPSHOT, EXCEL.SHEETS.LOGIN);

test.describe('Login @regression', () => {
  for (const data of activeRows) {
    const testCase = String(data.testCase);
    const username = String(data.username ?? '');
    const password = String(data.password ?? '');
    const expectedResult = String(data.expectedResult);
    const expectedError = String(data.expectedError ?? '');

    test(`${testCase}: login as "${username || '(empty)'}" -> ${expectedResult}`, async ({
      loginPage,
      productsPage,
    }) => {
      await allure.owner('QA');
      await allure.tag('login');
      await allure.parameter('testCase', testCase);

      await test.step('Open login page', async () => {
        await loginPage.open();
      });

      await test.step('Submit credentials', async () => {
        await loginPage.login(username, password);
      });

      if (expectedResult === 'success') {
        await test.step('Verify products page is shown', async () => {
          expect(await productsPage.isLoaded()).toBe(true);
        });
      } else {
        await test.step('Verify error message', async () => {
          expect(await loginPage.isErrorVisible()).toBe(true);
          expect(await loginPage.getErrorMessage()).toBe(expectedError);
        });
      }
    });
  }
});
