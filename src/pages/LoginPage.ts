import { Page, Locator } from '@playwright/test';
import { BasePage } from './BasePage';
import logger from '../utils/Logger';

/**
 * Page object for the SauceDemo login screen.
 * Locators are private; the public API expresses user intent.
 */
export class LoginPage extends BasePage {
  private readonly usernameInput: Locator;
  private readonly passwordInput: Locator;
  private readonly loginButton: Locator;
  private readonly errorMessage: Locator;

  constructor(page: Page) {
    super(page);
    this.usernameInput = page.locator('#user-name');
    this.passwordInput = page.locator('#password');
    this.loginButton = page.locator('#login-button');
    this.errorMessage = page.locator('[data-test="error"]');
  }

  async open(): Promise<void> {
    await this.goto('/');
    await this.waitForVisible(this.loginButton, 'login button');
  }

  async login(username: string, password: string): Promise<void> {
    logger.info(`Attempting login as "${username}"`);
    await this.type(this.usernameInput, username, 'username');
    await this.type(this.passwordInput, password, 'password');
    await this.click(this.loginButton, 'login button');
  }

  async getErrorMessage(): Promise<string> {
    return this.getText(this.errorMessage);
  }

  async isErrorVisible(): Promise<boolean> {
    return this.isVisible(this.errorMessage);
  }
}
