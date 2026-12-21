/**
 * Lightweight, dependency-free generators for dynamic test data.
 * Useful when a test needs unique values (emails, names) that Excel
 * seed data should not hardcode.
 */
export class DataGenerator {
  private static readonly FIRST_NAMES = ['Alex', 'Sam', 'Jordan', 'Taylor', 'Riley', 'Casey'];
  private static readonly LAST_NAMES = ['Smith', 'Johnson', 'Lee', 'Patel', 'Garcia', 'Brown'];

  static randomInt(min: number, max: number): number {
    return Math.floor(Math.random() * (max - min + 1)) + min;
  }

  static pick<T>(items: readonly T[]): T {
    return items[this.randomInt(0, items.length - 1)];
  }

  static uniqueSuffix(): string {
    return `${Date.now()}${this.randomInt(100, 999)}`;
  }

  static firstName(): string {
    return this.pick(this.FIRST_NAMES);
  }

  static lastName(): string {
    return this.pick(this.LAST_NAMES);
  }

  static email(domain = 'example.com'): string {
    return `qa.user.${this.uniqueSuffix()}@${domain}`;
  }

  static zipCode(): string {
    return String(this.randomInt(10000, 99999));
  }
}
