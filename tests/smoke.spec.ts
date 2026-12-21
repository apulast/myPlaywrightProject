import { test, expect } from '../src/fixtures';
import { config } from '../src/config/ConfigManager';

/**
 * Minimal smoke suite: verifies the app under test is reachable and the
 * login page renders. Fast gate to run before the heavier suites.
 */
test.describe('Smoke @smoke', () => {
  test('login page loads and is interactive', async ({ loginPage, page }) => {
    await loginPage.open();
    await expect(page).toHaveTitle(/Swag Labs/i);
    expect(page.url()).toContain(new URL(config.getBaseUrl()).host);
  });
});
