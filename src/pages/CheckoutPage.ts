import { Page, Locator } from '@playwright/test';
import { BasePage } from './BasePage';
import logger from '../utils/Logger';

/**
 * Page object covering the checkout flow: customer info, overview and
 * completion confirmation.
 */
export class CheckoutPage extends BasePage {
  private readonly firstNameInput: Locator;
  private readonly lastNameInput: Locator;
  private readonly postalCodeInput: Locator;
  private readonly continueButton: Locator;
  private readonly finishButton: Locator;
  private readonly completeHeader: Locator;
  private readonly totalLabel: Locator;
  private readonly errorMessage: Locator;

  constructor(page: Page) {
    super(page);
    this.firstNameInput = page.locator('[data-test="firstName"]');
    this.lastNameInput = page.locator('[data-test="lastName"]');
    this.postalCodeInput = page.locator('[data-test="postalCode"]');
    this.continueButton = page.locator('[data-test="continue"]');
    this.finishButton = page.locator('[data-test="finish"]');
    this.completeHeader = page.locator('.complete-header');
    this.totalLabel = page.locator('.summary_total_label');
    this.errorMessage = page.locator('[data-test="error"]');
  }

  async fillCustomerInfo(firstName: string, lastName: string, postalCode: string): Promise<void> {
    logger.info(`Filling checkout info: ${firstName} ${lastName}, ${postalCode}`);
    await this.type(this.firstNameInput, firstName, 'first name');
    await this.type(this.lastNameInput, lastName, 'last name');
    await this.type(this.postalCodeInput, postalCode, 'postal code');
    await this.click(this.continueButton, 'continue button');
  }

  async finishOrder(): Promise<void> {
    await this.click(this.finishButton, 'finish button');
  }

  async getConfirmationMessage(): Promise<string> {
    return this.getText(this.completeHeader);
  }

  async getOrderTotal(): Promise<string> {
    return this.getText(this.totalLabel);
  }

  async getErrorMessage(): Promise<string> {
    return this.getText(this.errorMessage);
  }
}
