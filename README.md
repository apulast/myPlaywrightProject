# Enterprise Playwright Automation Framework

A production-style test automation framework built with **Playwright + TypeScript**, following the **Page Object Model (POM)**, driven by **Excel test data**, and reporting through **Allure**.

The sample tests target the public [SauceDemo](https://www.saucedemo.com) application so the framework is runnable out of the box.

---

## Key Features

- **Page Object Model** with a shared `BasePage` providing logged, resilient interaction primitives.
- **Excel-driven test data** (`.xlsx` via [exceljs](https://github.com/exceljs/exceljs)) with a synchronous JSON snapshot for collection-time parameterization.
- **Allure reporting** with steps, parameters, environment info, plus Playwright HTML and JUnit reports for CI.
- **Multi-environment** support (`qa` / `staging` / `prod`) via JSON profiles and the `ENV` variable.
- **Multi-browser** projects (Chromium, Firefox, WebKit).
- **Custom fixtures** injecting page objects into tests, removing boilerplate.
- **Structured logging** with Winston (console + rotating file logs).
- **Tagging** (`@smoke`, `@regression`, `@e2e`) for selective execution.
- Traces, screenshots, and video captured automatically on failure.

---

## Project Structure

```
myPlaywrightProject/
├─ playwright.config.ts          # Runner config: reporters, projects, env-driven timeouts
├─ tsconfig.json                 # TypeScript config with path aliases
├─ package.json                  # Scripts and dependencies
├─ .env.example                  # Template for secrets/credentials
├─ scripts/
│  └─ generateTestData.ts        # Compiles seed data -> loginData.xlsx + loginData.json
├─ src/
│  ├─ config/
│  │  ├─ ConfigManager.ts        # Singleton env/config/secrets accessor
│  │  └─ environments/           # qa.json | staging.json | prod.json
│  ├─ constants/
│  │  └─ AppConstants.ts         # Timeouts, tags, paths, Excel refs
│  ├─ fixtures/
│  │  ├─ pageFixtures.ts         # Page objects as injectable fixtures
│  │  └─ index.ts                # test/expect entry point for specs
│  ├─ pages/
│  │  ├─ BasePage.ts             # Base with shared actions + assertions
│  │  ├─ LoginPage.ts
│  │  ├─ ProductsPage.ts
│  │  ├─ CartPage.ts
│  │  └─ CheckoutPage.ts
│  ├─ utils/
│  │  ├─ ExcelReader.ts          # Async .xlsx reader (runtime reads)
│  │  ├─ TestDataProvider.ts     # Sync JSON snapshot reader (collection time)
│  │  ├─ Logger.ts               # Winston logger
│  │  ├─ Helpers.ts              # Screenshot, price parsing, boolean coercion
│  │  └─ DataGenerator.ts        # Dynamic data (emails, names, zip)
│  └─ data/
│     └─ testdata/               # loginData.xlsx + loginData.json (generated)
└─ tests/
   ├─ smoke.spec.ts
   ├─ login.spec.ts              # Data-driven from Login sheet
   └─ checkout.spec.ts           # Data-driven from Checkout sheet
```

---

## Getting Started

### Prerequisites
- Node.js 18+ (tested on Node 24)
- [Allure CLI](https://allurereport.org/docs/install/) is bundled via `allure-commandline`; a Java runtime is required to generate/open Allure reports.

### Install

```bash
npm install
npx playwright install        # download browser binaries
cp .env.example .env          # then edit credentials as needed
```

### Generate test data

The Excel workbook and its JSON snapshot are generated from `scripts/generateTestData.ts`:

```bash
npm run data:generate
```

This runs automatically before `npm test` via the `pretest` hook.

---

## Running Tests

```bash
npm test                      # all tests, ENV=qa (default)
npm run test:headed           # headed mode
npm run test:smoke            # only @smoke tagged
npm run test:regression       # only @regression tagged
npm run test:chromium         # single browser project
npm run test:staging          # against staging environment
npm run test:prod             # against prod environment
npm run test:ui               # Playwright UI mode
npm run test:debug            # step-through debug
```

Select environment explicitly:

```bash
# Windows PowerShell
$env:ENV="staging"; npx playwright test
```

---

## Reporting

```bash
npm run report:allure             # generate + open Allure report
npm run report:allure:generate    # generate only (CI-friendly)
npm run report:html               # open Playwright HTML report
```

Allure results are written to `./allure-results` and the report to `./allure-report`. Environment info (env name, base URL, Node, OS) is embedded automatically.

---

## Test Data Model

`loginData.xlsx` contains two sheets. The first row of each sheet is the header, and each header becomes a key on the row object.

**Login sheet**

| testCase | username | password | expectedResult | expectedError | run |
|----------|----------|----------|----------------|---------------|-----|

**Checkout sheet**

| testCase | username | password | product | firstName | lastName | postalCode | expectedConfirmation | run |
|----------|----------|----------|---------|-----------|----------|------------|----------------------|-----|

Set `run` to `false` to skip a row without deleting it. After editing the data source in `scripts/generateTestData.ts`, run `npm run data:generate`.

> Note: To edit data directly in Excel, update `loginData.xlsx`, then re-export the JSON snapshot (or extend `TestDataProvider` to read the `.xlsx` synchronously). The JSON snapshot exists because Playwright collects tests synchronously and cannot `await` the async Excel reader while building the test tree.

---

## Extending the Framework

- **New page:** create a class under `src/pages` extending `BasePage`, then expose it as a fixture in `src/fixtures/pageFixtures.ts`.
- **New data-driven suite:** add a sheet in `scripts/generateTestData.ts`, regenerate, and read it via `TestDataProvider.getActiveRows(...)`.
- **New environment:** add `src/config/environments/<name>.json` and run with `ENV=<name>`.

---

## Conventions

- Locators are private; page objects expose intent-revealing methods.
- Prefer web-first assertions (`expect(locator).toBeVisible()`) over sleeps.
- Keep credentials in `.env`, never in JSON profiles or source.
- Tag tests for selective runs: `@smoke`, `@regression`, `@e2e`.
