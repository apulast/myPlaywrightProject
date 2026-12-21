import { Page, Locator } from '@playwright/test';
import { BasePage } from './BasePage';
import logger from '../utils/Logger';

/**
 * Page object for the SauceDemo inventory (products) page.
 */
export class ProductsPage extends BasePage {
  private readonly title: Locator;
  private readonly cartBadge: Locator;
  private readonly cartLink: Locator;
  private readonly sortDropdown: Locator;
  private readonly menuButton: Locator;
  private readonly logoutLink: Locator;

  constructor(page: Page) {
    super(page);
    this.title = page.locator('.title');
    this.cartBadge = page.locator('.shopping_cart_badge');
    this.cartLink = page.locator('.shopping_cart_link');
    this.sortDropdown = page.locator('[data-test="product-sort-container"]');
    this.menuButton = page.locator('#react-burger-menu-btn');
    this.logoutLink = page.locator('#logout_sidebar_link');
  }

  async isLoaded(): Promise<boolean> {
    return (await this.getText(this.title)) === 'Products';
  }

  private addToCartButton(productName: string): Locator {
    const id = productName.toLowerCase().replace(/\s+/g, '-');
    return this.page.locator(`[data-test="add-to-cart-${id}"]`);
  }

  async addProductToCart(productName: string): Promise<void> {
    logger.info(`Adding product to cart: ${productName}`);
    await this.click(this.addToCartButton(productName), `add-to-cart (${productName})`);
  }

  async getCartCount(): Promise<number> {
    if (!(await this.isVisible(this.cartBadge))) return 0;
    return Number.parseInt(await this.getText(this.cartBadge), 10);
  }

  async goToCart(): Promise<void> {
    await this.click(this.cartLink, 'cart link');
  }

  async sortBy(optionValue: string): Promise<void> {
    logger.info(`Sorting products by: ${optionValue}`);
    await this.sortDropdown.selectOption(optionValue);
  }

  async logout(): Promise<void> {
    await this.click(this.menuButton, 'menu button');
    await this.click(this.logoutLink, 'logout link');
  }
}
