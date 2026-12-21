/**
 * Single import surface for tests.
 *
 * Tests should import { test, expect } from this module rather than directly
 * from @playwright/test, so they automatically receive the custom page-object
 * fixtures.
 */
export { test, expect } from './pageFixtures';
export type { PageFixtures } from './pageFixtures';
