/**
 * Application-wide constant values.
 * Keep magic strings/numbers here so they are defined once and reused.
 */
export const TIMEOUTS = {
  SHORT: 5_000,
  MEDIUM: 15_000,
  LONG: 30_000,
} as const;

export const TEST_TAGS = {
  SMOKE: '@smoke',
  REGRESSION: '@regression',
  SANITY: '@sanity',
  E2E: '@e2e',
} as const;

/** Paths used across the framework, relative to the project root. */
export const PATHS = {
  TEST_DATA_DIR: 'src/data/testdata',
  DOWNLOADS: 'downloads',
  LOGS: 'logs',
} as const;

/** Excel workbook + sheet references, centralized for easy maintenance. */
export const EXCEL = {
  LOGIN_WORKBOOK: 'loginData.xlsx',
  /** JSON snapshot compiled from the workbook for sync collection-time reads. */
  LOGIN_SNAPSHOT: 'loginData.json',
  SHEETS: {
    LOGIN: 'Login',
    CHECKOUT: 'Checkout',
  },
} as const;
