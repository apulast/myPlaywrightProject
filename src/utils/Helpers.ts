import { Page, TestInfo } from '@playwright/test';

/**
 * Small cross-cutting helpers shared by pages and tests.
 */

/** Pause helper; prefer web-first assertions over sleeps where possible. */
export async function wait(ms: number): Promise<void> {
  await new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Captures a full-page screenshot and attaches it to the Allure/Playwright
 * report via the current TestInfo. Returns the buffer for further use.
 */
export async function captureScreenshot(
  page: Page,
  testInfo: TestInfo,
  name: string,
): Promise<Buffer> {
  const buffer = await page.screenshot({ fullPage: true });
  await testInfo.attach(name, { body: buffer, contentType: 'image/png' });
  return buffer;
}

/** Parses a currency-formatted string (e.g. "$29.99") into a number. */
export function parsePrice(text: string): number {
  const cleaned = text.replace(/[^0-9.]/g, '');
  return Number.parseFloat(cleaned);
}

/** Converts a truthy/falsy Excel cell into a real boolean. */
export function toBoolean(value: unknown): boolean {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  const s = String(value).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1' || s === 'y';
}
