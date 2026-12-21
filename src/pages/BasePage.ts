import { Page, Locator, expect } from '@playwright/test';
import { config } from '../config/ConfigManager';
import logger from '../utils/Logger';

/**
 * Abstract base for all page objects.
 *
 * Encapsulates the Playwright `page` handle and provides a set of resilient,
 * logged interaction primitives (click, type, navigate, assertions) that
 * concrete page objects reuse. Concrete pages should expose intent-revealing
 * methods (e.g. login(user, pass)) and keep locators private.
 */
export abstract class BasePage {
  protected readonly page: Page;

  constructor(page: Page) {
    this.page = page;
  }

  /** Navigate to a path relative to the configured baseUrl (or absolute URL). */
  async goto(pathOrUrl = ''): Promise<void> {
    const url = pathOrUrl.startsWith('http')
      ? pathOrUrl
      : `${config.getBaseUrl().replace(/\/$/, '')}/${pathOrUrl.replace(/^\//, '')}`;
    logger.info(`Navigating to: ${url}`);
    await this.page.goto(url, { waitUntil: 'domcontentloaded' });
  }

  async click(locator: Locator, description = 'element'): Promise<void> {
    logger.info(`Clicking ${description}`);
    await locator.waitFor({ state: 'visible' });
    await locator.click();
  }

  async type(locator: Locator, value: string, description = 'field'): Promise<void> {
    logger.info(`Typing into ${description}`);
    await locator.waitFor({ state: 'visible' });
    await locator.fill(value);
  }

  async getText(locator: Locator): Promise<string> {
    await locator.waitFor({ state: 'visible' });
    return (await locator.textContent())?.trim() ?? '';
  }

  async isVisible(locator: Locator): Promise<boolean> {
    return locator.isVisible();
  }

  async waitForVisible(locator: Locator, description = 'element'): Promise<void> {
    logger.info(`Waiting for ${description} to be visible`);
    await locator.waitFor({ state: 'visible' });
  }

  async getTitle(): Promise<string> {
    return this.page.title();
  }

  async currentUrl(): Promise<string> {
    return this.page.url();
  }

  /** Web-first assertion wrappers so page objects can self-verify. */
  async expectVisible(locator: Locator): Promise<void> {
    await expect(locator).toBeVisible();
  }

  async expectText(locator: Locator, expected: string | RegExp): Promise<void> {
    await expect(locator).toHaveText(expected);
  }

  async expectUrlContains(fragment: string): Promise<void> {
    await expect(this.page).toHaveURL(new RegExp(fragment.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  }
}
