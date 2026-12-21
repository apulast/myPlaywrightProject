import * as fs from 'fs';
import * as path from 'path';
import * as dotenv from 'dotenv';

// Load environment variables from .env (if present) before anything else.
dotenv.config();

export interface EnvTimeouts {
  action: number;
  navigation: number;
  expect: number;
}

export interface EnvironmentConfig {
  name: string;
  baseUrl: string;
  apiBaseUrl: string;
  timeouts: EnvTimeouts;
  retries: number;
}

export interface Credentials {
  username: string;
  password: string;
}

/**
 * Centralized configuration manager.
 *
 * Resolves the active environment from the ENV variable (defaults to "qa"),
 * loads the matching JSON profile from src/config/environments, and exposes
 * typed accessors for URLs, timeouts and credentials.
 *
 * Implemented as a singleton so configuration is parsed only once per run.
 */
export class ConfigManager {
  private static instance: ConfigManager;
  private readonly config: EnvironmentConfig;
  private readonly environment: string;

  private constructor() {
    this.environment = (process.env.ENV || 'qa').toLowerCase().trim();
    this.config = this.loadEnvironmentConfig(this.environment);
  }

  public static getInstance(): ConfigManager {
    if (!ConfigManager.instance) {
      ConfigManager.instance = new ConfigManager();
    }
    return ConfigManager.instance;
  }

  private loadEnvironmentConfig(env: string): EnvironmentConfig {
    const filePath = path.resolve(__dirname, 'environments', `${env}.json`);
    if (!fs.existsSync(filePath)) {
      throw new Error(
        `Environment config not found for "${env}". Expected file: ${filePath}. ` +
          `Available: create src/config/environments/${env}.json or set ENV to a valid value.`,
      );
    }
    const raw = fs.readFileSync(filePath, 'utf-8');
    return JSON.parse(raw) as EnvironmentConfig;
  }

  public getEnvironment(): string {
    return this.environment;
  }

  public getConfig(): EnvironmentConfig {
    return this.config;
  }

  public getBaseUrl(): string {
    return this.config.baseUrl;
  }

  public getApiBaseUrl(): string {
    return this.config.apiBaseUrl;
  }

  public getTimeouts(): EnvTimeouts {
    return this.config.timeouts;
  }

  public getRetries(): number {
    return this.config.retries;
  }

  /**
   * Reads a value from process.env, throwing when the variable is required
   * but missing. Keeps secrets out of source control and JSON profiles.
   */
  public getEnvVar(key: string, required = true): string {
    const value = process.env[key];
    if (required && (value === undefined || value === '')) {
      throw new Error(`Required environment variable "${key}" is not set. Add it to your .env file.`);
    }
    return value ?? '';
  }

  public isCI(): boolean {
    return String(process.env.CI).toLowerCase() === 'true';
  }
}

export const config = ConfigManager.getInstance();
