import { Page, Locator } from '@playwright/test';
import { BasePage } from './BasePage';
import logger from '../utils/Logger';

/**
 * Page object for the shopping cart page.
 */
export class CartPage extends BasePage {
  private readonly title: Locator;
  private readonly cartItems: Locator;
  private readonly checkoutButton: Locator;
  private readonly continueShopping: Locator;

  constructor(page: Page) {
    super(page);
    this.title = page.locator('.title');
    this.cartItems = page.locator('.cart_item');
    this.checkoutButton = page.locator('[data-test="checkout"]');
    this.continueShopping = page.locator('[data-test="continue-shopping"]');
  }

  async isLoaded(): Promise<boolean> {
    return (await this.getText(this.title)) === 'Your Cart';
  }

  async getItemCount(): Promise<number> {
    return this.cartItems.count();
  }

  async getItemNames(): Promise<string[]> {
    const names = await this.page.locator('.cart_item .inventory_item_name').allTextContents();
    return names.map((n) => n.trim());
  }

  async proceedToCheckout(): Promise<void> {
    logger.info('Proceeding to checkout');
    await this.click(this.checkoutButton, 'checkout button');
  }

  async continueShoppingClick(): Promise<void> {
    await this.click(this.continueShopping, 'continue shopping');
  }
}
