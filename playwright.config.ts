import { defineConfig, devices } from '@playwright/test';
import { config as envConfig } from './src/config/ConfigManager';

/**
 * Playwright runner configuration.
 *
 * Environment-aware: base URL, timeouts and retries are sourced from the
 * active environment profile (ENV=qa|staging|prod) via ConfigManager.
 * Reporting: Allure (rich HTML), Playwright HTML, plus list/JUnit for CI.
 */
const timeouts = envConfig.getTimeouts();

export default defineConfig({
  testDir: './tests',
  outputDir: './test-results',

  fullyParallel: true,
  forbidOnly: envConfig.isCI(),
  retries: envConfig.isCI() ? envConfig.getRetries() : 0,
  workers: envConfig.isCI() ? 2 : undefined,

  timeout: 60_000,
  expect: {
    timeout: timeouts.expect,
  },

  reporter: [
    ['list'],
    ['html', { outputFolder: 'playwright-report', open: 'never' }],
    ['junit', { outputFile: 'test-results/junit-results.xml' }],
    [
      'allure-playwright',
      {
        resultsDir: 'allure-results',
        detail: true,
        suiteTitle: true,
        environmentInfo: {
          Environment: envConfig.getEnvironment(),
          BaseURL: envConfig.getBaseUrl(),
          Node: process.version,
          OS: process.platform,
        },
      },
    ],
  ],

  use: {
    baseURL: envConfig.getBaseUrl(),
    actionTimeout: timeouts.action,
    navigationTimeout: timeouts.navigation,
    trace: 'on-first-retry',
    screenshot: 'only-on-failure',
    video: 'retain-on-failure',
  },

  projects: [
    {
      name: 'chromium',
      use: { ...devices['Desktop Chrome'] },
    },
    {
      name: 'firefox',
      use: { ...devices['Desktop Firefox'] },
    },
    {
      name: 'webkit',
      use: { ...devices['Desktop Safari'] },
    },
  ],
});
