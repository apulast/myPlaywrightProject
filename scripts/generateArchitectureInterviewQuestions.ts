/**
 * Generates "Test Architecture - Framework, Git, Docker & Cloud - Interview Questions.docx" in knowledge-repo/.
 * Companion to Phase 1 (Weeks 1 to 5) of the AI Automation Architect 3-month learning plan.
 * Basics already covered in Playwright-Interview-Questions.docx and Git and CICD Integrations.docx
 * are not repeated; these questions are at architect level.
 *
 * Run: npx ts-node scripts/generateArchitectureInterviewQuestions.ts
 */
import { Document, HeadingLevel, Packer, Paragraph, Table, TextRun } from 'docx';
import * as fs from 'fs';
import * as path from 'path';
import { bullet, code, h1, p, pageNumberFooter, title } from './docxHelpers';

type Block = { type: 'text' | 'bullet' | 'code'; text: string };
interface QA {
  q: string;
  a: Block[];
}
interface Section {
  title: string;
  intro: string;
  items: QA[];
}

const t = (text: string): Block => ({ type: 'text', text });
const b = (text: string): Block => ({ type: 'bullet', text });
const c = (text: string): Block => ({ type: 'code', text });

const sections: Section[] = [
  {
    title: '1. Git and Branching for Automation Teams',
    intro: 'Plan Week 1. Basic Git commands are in Git and CICD Integrations.docx; these questions are about running a team.',
    items: [
      {
        q: 'Merge, rebase or squash: which do you use and why?',
        a: [
          b('Merge keeps the true history and adds a merge commit. Safe on shared branches.'),
          b('Rebase replays your commits on top of the target for a linear history. Use it on your own branch before a PR; never rebase a branch others have pulled.'),
          b('Squash merge turns a PR into one commit on main. Clean history, easy revert of a whole change.'),
          t('For a test team I set squash merge into main with conventional commit titles, and allow rebasing of personal feature branches. One PR equals one revertable commit.'),
        ],
      },
      {
        q: 'Which branching strategy do you recommend for test automation code?',
        a: [
          t('Trunk-based development with short-lived feature branches and protected main. Tests should change together with the feature they test, so long-lived branches create drift and painful merges.'),
          b('If tests live in the application repo, follow the developers\u2019 strategy and add the tests in the same PR as the feature.'),
          b('If tests live in a separate repo, tag test releases that match application releases so you can re-run the right version of the suite.'),
          t('GitFlow only makes sense when the product itself ships versioned releases with long support windows.'),
        ],
      },
      {
        q: 'Should automated tests live in the application repository or a separate one?',
        a: [
          b('Same repo: tests and features change in one PR, CI runs the right tests for each commit, developers own tests too. Best for UI and API tests of one service.'),
          b('Separate repo: suits end-to-end tests that cover many services, a central QE team, or a different release cadence.'),
          t('A common setup: component and API tests in each service repo, cross-service end-to-end tests in a dedicated repo, and a shared framework core published as a versioned npm package that both use.'),
        ],
      },
      {
        q: 'A test started failing sometime in the last 50 commits. How do you find the cause quickly?',
        a: [
          t('Use git bisect, which binary-searches the history. With a script it runs unattended:'),
          c('git bisect start\ngit bisect bad HEAD\ngit bisect good v2.3.0\ngit bisect run npx playwright test tests/checkout.spec.ts --project=chromium\ngit bisect reset'),
          t('50 commits need about 6 test runs. For a flaky test, make the script run it several times (--repeat-each) so a false "good" is unlikely.'),
        ],
      },
      {
        q: 'What guardrails do you put on an automation repository?',
        a: [
          b('Protected main via rulesets: PR required, at least one review, required status checks (lint, type-check, smoke).'),
          b('CODEOWNERS for the framework core, config and shared page objects.'),
          b('Pre-commit hooks: lint, format, type-check, secret scan.'),
          b('Secret scanning and push protection on the server side, because local hooks can be skipped.'),
          b('PR template asking for test evidence (report link or trace) and the tags affected.'),
          b('Dependabot or Renovate for Playwright and browser updates, tested in CI before merge.'),
        ],
      },
      {
        q: 'Someone committed a password to the test repo. What do you do?',
        a: [
          t('Treat the secret as leaked: rotate it first, because removing it from Git does not remove it from clones, forks or CI logs. Then remove it from history (git filter-repo or BFG), force-push with the team informed, and add scanning and push protection so it cannot happen again. Finally, move the value to a secret store and read it from environment variables.'),
        ],
      },
    ],
  },
  {
    title: '2. Playwright Framework Architecture',
    intro: 'Plan Week 2. Fundamentals are in Playwright-Interview-Questions.docx Sections 4 to 7; these focus on design decisions.',
    items: [
      {
        q: 'Walk me through the layers of your Playwright framework.',
        a: [
          b('Tests: describe behaviour only. No raw locators, no waits, no data setup details.'),
          b('Fixtures: give tests what they need (logged-in page, API client, test data) with the right scope and cleanup.'),
          b('Page objects and components: locators and user actions for one page or widget.'),
          b('Clients and utilities: API clients, data builders, logging, reporting helpers.'),
          b('Configuration: environments, projects, timeouts, reporters; secrets from environment variables only.'),
          t('Each layer depends only on the layers below it, so a UI change touches one page object and a new environment touches only config.'),
        ],
      },
      {
        q: 'Why fixtures instead of base test classes or beforeEach hooks?',
        a: [
          t('Fixtures are on-demand, composable and typed. A test receives only the fixtures it names, each fixture handles its own setup and teardown, and fixtures can depend on each other. Hooks run for every test in a file whether needed or not, and base classes create deep inheritance that is hard to change.'),
          c("type Fixtures = { cartPage: CartPage; userRole: 'standard' | 'problem' };\ntype WorkerFixtures = { api: ApiClient };\n\nexport const test = base.extend<Fixtures, WorkerFixtures>({\n  userRole: ['standard', { option: true }],\n  api: [async ({}, use) => {\n    const api = await ApiClient.create();\n    await use(api);\n    await api.dispose();\n  }, { scope: 'worker' }],\n  cartPage: async ({ page }, use) => { await use(new CartPage(page)); },\n});"),
        ],
      },
      {
        q: 'How do you handle login for hundreds of tests?',
        a: [
          t('Log in once per role in a setup project, save the storageState file, and make the browser projects depend on the setup project. Tests then start already authenticated.'),
          c("projects: [\n  { name: 'setup', testMatch: /auth\\.setup\\.ts/ },\n  {\n    name: 'chromium',\n    use: { ...devices['Desktop Chrome'], storageState: '.auth/standard.json' },\n    dependencies: ['setup'],\n  },\n]"),
          b('Keep one or two tests that exercise the real login UI.'),
          b('Add .auth/ to .gitignore; the files contain session tokens.'),
          b('For per-worker accounts, create the account in a worker fixture and save a state file per parallelIndex.'),
        ],
      },
      {
        q: 'When do you mock the network, use WireMock, or call the real service?',
        a: [
          b('page.route() mocking: UI behaviour for edge cases (errors, empty lists, slow responses) that are hard to produce for real. Fast and local to one test.'),
          b('WireMock or another service virtualisation tool: a shared, stateful fake of a downstream system for a whole environment, used by many teams and tools.'),
          b('Real service: end-to-end confidence and contract checks. Keep a smaller set of these.'),
          t('The risk with mocks is drift from the real API, so I pair them with contract tests or periodic runs against the real service.'),
        ],
      },
      {
        q: 'How do you manage test data so tests can run in parallel?',
        a: [
          b('Each test creates the data it needs through the API (fast) and cleans it up, instead of sharing fixed records.'),
          b('Where shared accounts are unavoidable, partition them by testInfo.parallelIndex so two workers never use the same one.'),
          b('Builders generate unique values (timestamps or UUIDs) to avoid collisions.'),
          b('Read-only reference data can be shared safely.'),
        ],
      },
      {
        q: 'How do you share one framework across many teams?',
        a: [
          t('Publish the core (fixtures, base clients, reporters, lint config) as an internal npm package with semantic versioning and a changelog. Teams keep their own page objects and tests and upgrade the core on their schedule. A small platform team owns the core, reviews contributions, and runs a sample suite against every release candidate.'),
        ],
      },
    ],
  },
  {
    title: '3. Parallel Execution, Sharding and Flaky Tests',
    intro: 'Plan Week 3. Answer with numbers from your own measurements.',
    items: [
      {
        q: 'How do you choose the number of workers?',
        a: [
          t('Measure. I run the suite with 1, 2, 4 and 8 workers and plot wall time against CPU and memory. Time drops until the machine or the test environment saturates, then flattens or gets worse because of contention and more flaky failures.'),
          b('On CI, start around the number of vCPUs, or half of them for heavy pages.'),
          b('Watch the application under test too: rate limits, a shared database or a small test environment often set the ceiling before the runner does.'),
        ],
      },
      {
        q: 'What is the difference between fullyParallel, parallel mode and serial mode?',
        a: [
          b('Default: files run in parallel across workers; tests inside a file run in order in one worker.'),
          b('fullyParallel: true, or describe.configure({ mode: "parallel" }): individual tests run in parallel, which also balances shards better.'),
          b('describe.configure({ mode: "serial" }): tests in the group run in order and the rest are skipped after a failure.'),
          t('Serial mode is a sign that tests depend on each other. I prefer to make each test independent by preparing its state through the API.'),
        ],
      },
      {
        q: 'How does sharding work, and how do you get one report at the end?',
        a: [
          t('Each CI job runs a slice of the suite with --shard=i/n and writes a blob report. A final job downloads all blobs and merges them.'),
          c("jobs:\n  test:\n    runs-on: ubuntu-latest\n    container: mcr.microsoft.com/playwright:v1.63.0-noble\n    strategy:\n      fail-fast: false\n      matrix: { shard: [1, 2, 3, 4] }\n    steps:\n      - uses: actions/checkout@v4\n      - run: npm ci\n      - run: npx playwright test --shard=${{ matrix.shard }}/4 --reporter=blob\n      - uses: actions/upload-artifact@v4\n        if: always()\n        with: { name: blob-${{ matrix.shard }}, path: blob-report }\n  merge:\n    needs: test\n    if: always()\n    runs-on: ubuntu-latest\n    steps:\n      - uses: actions/checkout@v4\n      - run: npm ci\n      - uses: actions/download-artifact@v4\n        with: { pattern: blob-*, path: all-blob, merge-multiple: true }\n      - run: npx playwright merge-reports --reporter=html ./all-blob"),
          t('Match the container tag to your @playwright/test version. fail-fast: false makes every shard finish so the report is complete.'),
        ],
      },
      {
        q: 'The regression suite takes 3 hours. How do you bring it to 20 minutes?',
        a: [
          b('Measure first: the slowest tests, setup time, and how much is waiting.'),
          b('Remove repeated UI login with storageState; move data setup to the API.'),
          b('Push checks down: what can be an API or component test should not be an end-to-end UI test.'),
          b('Make tests independent, turn on fullyParallel, tune workers.'),
          b('Shard across machines or cloud containers; 3 hours of test time on 9 shards with 4 workers each is roughly 5 minutes of pure test time plus overhead.'),
          b('Split run levels: smoke and changed tests on each PR, full suite nightly or before release.'),
          b('Fix or quarantine flaky tests so retries do not inflate run time.'),
        ],
      },
      {
        q: 'What is your flaky-test policy?',
        a: [
          b('Detect: CI retries once; a test that passes on retry is marked flaky and tracked over runs.'),
          b('Block or not: failOnFlakyTests on main so flakiness is visible; quarantine with a tag in a non-blocking job.'),
          b('Own: every quarantined test has an owner and a fix-by date; after that it is fixed or deleted.'),
          b('Fix root causes: missing web-first assertions, shared data, order dependence, slow environments. Never add hard waits.'),
          b('Report: flaky rate per suite on a dashboard, reviewed each sprint.'),
        ],
      },
      {
        q: 'Explain the Playwright timeout hierarchy.',
        a: [
          b('globalTimeout: the whole run.'),
          b('timeout: each test, including its fixtures and hooks (default 30 seconds).'),
          b('expect.timeout: how long web-first assertions retry (default 5 seconds).'),
          b('actionTimeout and navigationTimeout: individual actions and page loads (no limit by default).'),
          t('I set action and navigation timeouts so a stuck step fails with a clear message instead of using up the whole test timeout.'),
        ],
      },
    ],
  },
  {
    title: '4. Docker for Test Execution',
    intro: 'Plan Week 4. Expect to write or review a Dockerfile in the interview.',
    items: [
      {
        q: 'Why run tests in containers?',
        a: [
          b('Same OS, browsers, fonts and dependencies everywhere, so "works on my machine" and screenshot differences go away.'),
          b('CI agents need only Docker, not Node, browsers and system libraries.'),
          b('Dependencies (WireMock, databases, the app) start next to the tests with compose.'),
          b('Containers scale out easily for parallel shards on Kubernetes or serverless container services.'),
        ],
      },
      {
        q: 'Write a Dockerfile for a Playwright TypeScript framework.',
        a: [
          c('FROM mcr.microsoft.com/playwright:v1.63.0-noble\nWORKDIR /app\nRUN chown pwuser:pwuser /app\nUSER pwuser\nCOPY --chown=pwuser:pwuser package*.json ./\nRUN npm ci\nCOPY --chown=pwuser:pwuser . .\nENTRYPOINT ["npx", "playwright", "test"]'),
          c('docker build -t pw-tests:1.0.0 .\ndocker run --rm --ipc=host --init -e ENV=qa \\\n  -v "$PWD/playwright-report:/app/playwright-report" pw-tests:1.0.0 --grep @smoke'),
          b('The image tag matches the installed @playwright/test version, so browsers and library agree.'),
          b('package files are copied before the source, so npm ci is cached until dependencies change.'),
          b('Runs as the non-root pwuser; secrets come in with -e at run time, never in the image.'),
          b('--ipc=host stops Chromium running out of shared memory; --init reaps zombie processes.'),
          b('A .dockerignore excludes node_modules, reports, .env and .git.'),
        ],
      },
      {
        q: 'How do you run tests with their dependencies using docker compose?',
        a: [
          c("services:\n  wiremock:\n    image: wiremock/wiremock:3.9.1\n    volumes: ['./wiremock:/home/wiremock']\n    healthcheck:\n      test: ['CMD', 'curl', '-f', 'http://localhost:8080/__admin/health']\n      interval: 5s\n  tests:\n    build: .\n    ipc: host\n    environment: { ENV: qa, API_BASE_URL: 'http://wiremock:8080' }\n    depends_on: { wiremock: { condition: service_healthy } }\n    volumes: ['./playwright-report:/app/playwright-report']"),
          t('Run with `docker compose up --build --exit-code-from tests` so the pipeline gets the test exit code. Services talk by name on the compose network.'),
        ],
      },
      {
        q: 'How do you run Selenium tests in Docker?',
        a: [
          t('Use the official docker-selenium images: a Selenium Grid 4 hub with Chrome, Firefox and Edge nodes, or the dynamic grid that starts a fresh browser container per session. Tests use RemoteWebDriver pointed at the hub. Set shm_size (for example 2gb) for browser nodes, and scale nodes to match the parallel thread count in TestNG or JUnit.'),
        ],
      },
      {
        q: 'Can Playwright browsers run in a separate container from the tests?',
        a: [
          t('Yes. Start `npx playwright run-server` in a container built from the same Playwright version, and point tests at it with connectOptions: { wsEndpoint }. This keeps CI runners thin and lets you centralise browsers, but it adds a network hop and a service to run. Managed cloud browser services use the same idea.'),
        ],
      },
      {
        q: 'How do you keep test images secure and up to date?',
        a: [
          b('Pin base image tags; update them through Dependabot or Renovate together with @playwright/test.'),
          b('Scan images in CI (Trivy, Docker Scout) and fail on critical findings.'),
          b('Store images in a private registry (GHCR, ACR, ECR) and tag them with the Git commit.'),
          b('No secrets in layers; check with `docker history` and the scanner.'),
        ],
      },
    ],
  },
  {
    title: '5. Cloud Test Execution',
    intro: 'Plan Week 5. You do not need to be a cloud engineer, but you must design how tests run in the cloud.',
    items: [
      {
        q: 'Which cloud concepts does a test automation architect need?',
        a: [
          b('Identity: roles, least privilege, OIDC federation from CI instead of stored keys.'),
          b('Networking: how runners reach test environments that sit in a private network (VNet or VPC, private endpoints, self-hosted runners inside the network).'),
          b('Compute: VMs, serverless containers (Azure Container Apps jobs, ECS on Fargate), Kubernetes.'),
          b('Storage: object storage for reports, traces and videos, with retention rules.'),
          b('Secrets: Key Vault or Secrets Manager.'),
          b('Observability and cost: logs, metrics, budgets and alerts.'),
        ],
      },
      {
        q: 'Why use OIDC instead of storing cloud keys in CI?',
        a: [
          t('With OIDC the CI job gets a short-lived token from the cloud by proving its identity (repository, branch, environment). No long-lived secret exists to leak or rotate, and the cloud role can be limited to, for example, only the main branch of one repository.'),
        ],
      },
      {
        q: 'How would you run 20 shards in the cloud?',
        a: [
          b('Build one test image per commit and push it to the registry.'),
          b('Start 20 parallel tasks (Container Apps job, ECS tasks, or a Kubernetes Indexed Job), each with its shard number as an environment variable.'),
          b('Each task writes a blob report to object storage under the run ID.'),
          b('A final step merges the blobs, publishes the HTML report, and sends results to the pipeline and dashboards.'),
          c('apiVersion: batch/v1\nkind: Job\nmetadata: { name: e2e-run }\nspec:\n  completions: 20\n  parallelism: 20\n  completionMode: Indexed\n  template:\n    spec:\n      restartPolicy: Never\n      containers:\n        - name: tests\n          image: myregistry.azurecr.io/pw-tests:<commit-sha>\n          command: ["sh", "-c", "npx playwright test --shard=$((JOB_COMPLETION_INDEX + 1))/20 --reporter=blob"]\n          volumeMounts: [{ name: dshm, mountPath: /dev/shm }]\n      volumes:\n        - name: dshm\n          emptyDir: { medium: Memory, sizeLimit: 1Gi }'),
          t('The memory-backed /dev/shm volume does the job of --ipc=host on Kubernetes.'),
        ],
      },
      {
        q: 'Self-hosted cloud execution or a managed browser grid?',
        a: [
          b('Managed (Azure App Testing Playwright Workspaces, BrowserStack, LambdaTest, Sauce Labs): fast to start, many browser and OS combinations, real devices, no maintenance. Costs scale with parallel sessions; data and network access need security review.'),
          b('Self-hosted containers: cheapest at high, steady volume, full control and private network access; you own maintenance and capacity.'),
          t('I usually run Linux Chromium/Firefox/WebKit in our own containers for the bulk of the suite, and use a managed grid for real devices, Safari on macOS, Windows-only browsers, or burst capacity. Note: Microsoft Playwright Testing was retired on 8 March 2026; its successor is Playwright Workspaces in Azure App Testing.'),
        ],
      },
      {
        q: 'The test environment is behind the corporate firewall. How do cloud runners reach it?',
        a: [
          b('Run self-hosted runners or container jobs inside the same private network (VNet/VPC integration).'),
          b('Use private endpoints or peering between the test network and the runner network.'),
          b('For managed grids, use the vendor\u2019s secure tunnel or their private-network option, approved by security.'),
          t('Avoid opening test environments to the internet just for testing.'),
        ],
      },
      {
        q: 'How do you estimate and control the cost of cloud test execution?',
        a: [
          b('Model it: tests x average duration x browsers x runs per day gives compute minutes; compare runner minutes, container vCPU-seconds and per-parallel licence prices.'),
          b('Cut waste: run only affected tests on PRs, stop on obvious failure for smoke, right-size containers, use spot or low-priority capacity for nightly runs.'),
          b('Control: budgets and alerts, report retention limits (videos and traces are large), tags per team for chargeback.'),
        ],
      },
    ],
  },
  {
    title: '6. Execution Platform Design Scenarios',
    intro: 'Plan Weeks 5 and 13. Practise as 45-minute whiteboard discussions.',
    items: [
      {
        q: 'Design a platform that runs 10,000 Playwright tests across 3 browsers in under 20 minutes.',
        a: [
          b('Numbers first: 30,000 test runs; at 30 seconds each that is 250 hours of test time, so you need roughly 750 to 900 parallel workers including overhead.'),
          b('Reduce before scaling: deduplicate, push checks to API level, run only affected tests on PRs; the 20-minute target applies to the release run.'),
          b('Execution: one image per commit; sharded container jobs across a Kubernetes cluster or serverless containers, plus a managed grid for Safari and devices.'),
          b('Environment: the application must handle the load; use ephemeral or scaled test environments and isolated data per worker.'),
          b('Results: blob reports to object storage, merged report, results database for trends, flaky detection and dashboards.'),
          b('Reliability and cost: retries once, quarantine flow, autoscaling with budget limits.'),
        ],
      },
      {
        q: 'How do you set up ephemeral test environments per pull request?',
        a: [
          t('The pipeline deploys the PR build to a short-lived environment (a Kubernetes namespace or preview app) created with IaC, seeds test data through APIs, runs the suite against its URL, publishes results to the PR, and destroys the environment on merge or after a time limit. Downstream systems that cannot be duplicated are replaced with WireMock stubs.'),
        ],
      },
      {
        q: 'Plan a migration from VMs and a static Selenium Grid to containers in the cloud.',
        a: [
          b('Assess: suite size, run times, flaky rate, browser matrix, network constraints, current cost.'),
          b('Containerise the framework and run it in parallel with the old setup on the same commits; compare results and times.'),
          b('Move in waves: smoke first, then regression, team by team.'),
          b('Keep the old grid as rollback until the new platform has been stable for an agreed period.'),
          b('Measure: run time, flaky rate, cost, maintenance hours before and after.'),
        ],
      },
      {
        q: 'What do you monitor on a test execution platform?',
        a: [
          b('Run duration (p50 and p95) and queue time.'),
          b('Pass rate, flaky rate and top failing tests.'),
          b('Time to triage and fix failures.'),
          b('Infrastructure: container start time, failures caused by the platform rather than tests, cost per run and per team.'),
          t('These numbers make the case for investment and show where to focus next.'),
        ],
      },
    ],
  },
];

function buildDocument(): Document {
  const children: (Paragraph | Table)[] = [];
  children.push(
    ...title(
      'Test Architecture - Framework, Git, Docker & Cloud - Interview Questions',
      'Architect-level questions for Phase 1 (Weeks 1 to 5) of the 3-month learning plan. Basics are in Playwright-Interview-Questions.docx and Git and CICD Integrations.docx.'
    )
  );
  let n = 0;
  for (const s of sections) {
    children.push(h1(s.title));
    children.push(p(s.intro, { italics: true, color: '555555' }));
    for (const item of s.items) {
      n += 1;
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 200, after: 80 },
          children: [new TextRun({ text: `Q${n}. ${item.q}`, bold: true, size: 24 })],
        })
      );
      for (const blk of item.a) {
        if (blk.type === 'code') children.push(...code(blk.text));
        else if (blk.type === 'bullet') children.push(bullet(blk.text));
        else children.push(p(blk.text));
      }
    }
  }
  children.push(h1('Preparation Tips'));
  [
    'Bring your own numbers: workers vs time, shard counts, run times before and after.',
    'Draw the execution flow: commit, CI, image, shards, storage, report, notification.',
    'Name the bottleneck honestly: often it is the test environment, not the runners.',
    'Know the cost model; architects are expected to justify spend.',
    'Version facts change: check Playwright, image tags and cloud services before interviews.',
  ].forEach((tip) => children.push(bullet(tip)));
  children.push(
    p(`Total questions: ${n}. Facts reflect December 2026 (Playwright 1.6x).`, { italics: true, color: '777777' })
  );
  return new Document({
    creator: 'Kiro',
    title: 'Test Architecture - Framework, Git, Docker & Cloud - Interview Questions',
    sections: [
      {
        properties: {},
        footers: { default: pageNumberFooter('Test Architecture - Interview Questions') },
        children,
      },
    ],
  });
}

async function main(): Promise<void> {
  const buffer = await Packer.toBuffer(buildDocument());
  const outPath = path.resolve(
    process.cwd(),
    'knowledge-repo',
    'Test Architecture - Framework, Git, Docker & Cloud - Interview Questions.docx'
  );
  fs.writeFileSync(outPath, buffer);
  const total = sections.reduce((a, s) => a + s.items.length, 0);
  console.log('Wrote:', outPath, 'Sections:', sections.length, 'Questions:', total, 'Bytes:', buffer.length);
}

main().catch((err) => {
  console.error('ERROR:', err);
  process.exit(1);
});
