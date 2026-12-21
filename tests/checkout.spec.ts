import { test, expect } from '../src/fixtures';
import { TestDataProvider } from '../src/utils/TestDataProvider';
import { EXCEL } from '../src/constants/AppConstants';
import { allure } from 'allure-playwright';

/**
 * Data-driven end-to-end checkout flow.
 * Each row exercises: login -> add product -> cart -> checkout -> confirmation.
 */
const activeRows = TestDataProvider.getActiveRows(EXCEL.LOGIN_SNAPSHOT, EXCEL.SHEETS.CHECKOUT);

test.describe('Checkout @e2e', () => {
  for (const data of activeRows) {
    const testCase = String(data.testCase);
    const product = String(data.product);

    test(`${testCase}: purchase "${product}"`, async ({
      loginPage,
      productsPage,
      cartPage,
      checkoutPage,
    }) => {
      await allure.tag('checkout');
      await allure.parameter('testCase', testCase);
      await allure.parameter('product', product);

      await test.step('Login', async () => {
        await loginPage.open();
        await loginPage.login(String(data.username), String(data.password));
        expect(await productsPage.isLoaded()).toBe(true);
      });

      await test.step('Add product and open cart', async () => {
        await productsPage.addProductToCart(product);
        expect(await productsPage.getCartCount()).toBe(1);
        await productsPage.goToCart();
        expect(await cartPage.isLoaded()).toBe(true);
        expect(await cartPage.getItemNames()).toContain(product);
      });

      await test.step('Complete checkout', async () => {
        await cartPage.proceedToCheckout();
        await checkoutPage.fillCustomerInfo(
          String(data.firstName),
          String(data.lastName),
          String(data.postalCode),
        );
        await checkoutPage.finishOrder();
      });

      await test.step('Verify confirmation', async () => {
        expect(await checkoutPage.getConfirmationMessage()).toBe(
          String(data.expectedConfirmation),
        );
      });
    });
  }
});
