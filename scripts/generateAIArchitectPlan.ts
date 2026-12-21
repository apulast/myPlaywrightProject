/**
 * Generates "AI Automation Architect - 3 Month Learning Plan.docx" in knowledge-repo/.
 * Companion Q&A: scripts/generateAIInterviewQuestions.ts and scripts/generateArchitectureInterviewQuestions.ts
 *
 * Run: npx ts-node scripts/generateAIArchitectPlan.ts
 */
import { Document, Packer, Paragraph, Table } from 'docx';
import * as fs from 'fs';
import * as path from 'path';
import { bullet, callout, code, h1, h2, h3, link, p, pageNumberFooter, spacer, table, title } from './docxHelpers';

type Block = Paragraph | Table;

interface Week {
  num: number;
  title: string;
  objective: string;
  learn: string[];
  days: [string, string, string][]; // [day, focus, tasks]
  done: string[];
  drill: string;
  resources: [string, string][];
}

const QA_DOC = 'AI in Testing & Testing AI - Interview Questions.docx';
const ARCH_DOC = 'Test Architecture - Framework, Git, Docker & Cloud - Interview Questions.docx';
const PLAN_FILE = 'AI Automation Architect - 3 Month Learning Plan.docx';

/** Phase 1 (Weeks 1 to 5): engineering foundation that product companies test first. */
const foundationWeeks: Week[] = [
  {
    num: 1,
    title: 'Git and GitHub enablement for an automation team',
    objective:
      'Put this framework under Git with the workflow you would mandate for a team of 15: branching, pull-request review, protected main, commit hooks, secret hygiene and a first CI run.',
    learn: [
      'Git model: working tree, staging area, commits, branches, HEAD, remotes. Merge vs rebase vs squash; fast-forward; resolving conflicts.',
      'Recovery: revert vs reset, reflog, cherry-pick, stash, and git bisect to find the commit that broke a test.',
      'Branching strategies: trunk-based with short-lived branches vs GitFlow. Which one suits test code and why.',
      'Repository layout: tests in the application repo (mono-repo) vs a separate automation repo. Ownership, versioning and CI triggers for each.',
      'Team guardrails: protected branches / rulesets, required reviews and status checks, CODEOWNERS, PR templates, conventional commits.',
      'Hygiene: .gitignore for reports and traces, Git LFS for large test data, pre-commit hooks (husky + lint-staged), secret scanning (gitleaks, GitHub push protection).',
    ],
    days: [
      ['Day 1', 'Install and first push', 'Install Git and GitHub CLI (`winget install Git.Git` and `winget install GitHub.cli`), configure name, email and authentication. Run gitleaks on the folder first: a .env file exists locally and must never be pushed (it is already in .gitignore). Then `git init`, first commit, and push to a new GitHub repository.'],
      ['Day 2', 'Branch and PR flow', 'Create a feature branch, change a page object, open a PR with `gh pr create`, review and merge it. On a scratch repo, try merge, rebase and squash and compare the history. Create a conflict in LoginPage.ts on purpose and resolve it.'],
      ['Day 3', 'Recovery lab', 'Practise revert, reset --soft, reflog to recover a "lost" commit, cherry-pick and stash. Introduce a bug across 10 commits and find it with `git bisect run npx playwright test tests/login.spec.ts`. Bisect makes a strong interview story.'],
      ['Day 4', 'Commit guardrails', 'Add husky + lint-staged to run eslint, prettier and `npx tsc --noEmit` on commit. Add commitlint for conventional commits and a gitleaks pre-commit check.'],
      ['Day 5', 'Repository governance', 'Protect main with a ruleset: PR required, 1 review, status checks required. Add CODEOWNERS for src/pages and playwright.config.ts, a PR template with a test-evidence checklist, and Dependabot for @playwright/test.'],
      ['Day 6', 'First CI run', 'GitHub Actions workflow on pull_request: npm ci, `npx playwright install --with-deps`, run @smoke on Chromium, upload the HTML report as an artifact, cache npm. Write the equivalent azure-pipelines.yml (you use Azure DevOps at work) and note the differences.'],
      ['Day 7', 'Review', 'Write a one-page "Git standards for automation teams": branching, PR rules, commit format, review checklist. Drill.'],
    ],
    done: [
      'Repository on GitHub with protected main, commit hooks and a green smoke run in CI.',
      'You can explain merge vs rebase, recover lost commits and use bisect.',
      'A Git standards one-pager you could hand to a team.',
    ],
    drill: `Git and CICD Integrations.docx (Q1 to Q20) and ${ARCH_DOC}: Section 1.`,
    resources: [
      ['Pro Git book (free)', 'https://git-scm.com/book/en/v2'],
      ['GitHub rulesets', 'https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-rulesets/about-rulesets'],
      ['Husky (Git hooks)', 'https://typicode.github.io/husky/'],
      ['gitleaks (secret scanning)', 'https://github.com/gitleaks/gitleaks'],
      ['Playwright: CI getting started', 'https://playwright.dev/docs/ci-intro'],
    ],
  },
  {
    num: 2,
    title: 'Playwright framework architecture: build it the way you would defend it',
    objective:
      'Review and upgrade this framework into an architect-grade design: clear layers, typed fixtures, authentication, an API layer, test-data strategy, configuration and reporting.',
    learn: [
      'Layers: tests, fixtures, page objects and components, core clients and utilities, configuration. Why tests never contain raw locators.',
      'Fixtures: test vs worker scope, auto fixtures, fixture dependencies, option fixtures overridden with test.use(), typed test.extend<>(). Fixtures vs beforeEach hooks.',
      'Authentication: setup projects, project dependencies and storageState per role, so tests do not log in through the UI each time.',
      'API layer: APIRequestContext for API tests and for fast setup and teardown; hybrid UI + API tests; network mocking with page.route() and HAR replay.',
      'Test data: builders and factories, unique data per worker, cleanup, environment config and secrets.',
      'Locators and assertions: getByRole and test ids, web-first assertions, soft assertions, test.step, annotations and tags.',
      'Reporting and sharing: HTML, Allure, JUnit, trace viewer, custom reporters; shipping the framework core as a versioned internal npm package.',
    ],
    days: [
      ['Day 1', 'Architecture review', 'Draw the current layers of this repo (ConfigManager, BasePage, fixtures, ExcelReader, Logger). Write an "architect review" with 10 improvements. Upgrade @playwright/test from 1.63 (installed) to the latest release and read the release notes for breaking changes.'],
      ['Day 2', 'Fixtures', 'Move to typed fixtures with clear scopes: a worker-scoped API client, an auto fixture that captures console errors and attaches them to the report, and an option fixture such as userRole that tests override with test.use().'],
      ['Day 3', 'Authentication', 'Add a setup project that logs in once per SauceDemo role (standard_user, problem_user, performance_glitch_user) and saves storageState. Make browser projects depend on it. Measure suite time before and after.'],
      ['Day 4', 'API layer and mocking', 'Add an API client layer and API tests against a public practice API (for example restful-booker). Use page.route() to mock and abort calls and HAR to record and replay. Write down when you would mock, use WireMock, or hit the real service.'],
      ['Day 5', 'Data and configuration', 'Introduce data builders, unique data per worker using testInfo.parallelIndex, and validate environment config with zod at startup. Secrets come only from environment variables.'],
      ['Day 6', 'Framework quality', 'Add eslint-plugin-playwright (no waitForTimeout, no focused tests, prefer web-first assertions). Write a custom reporter that outputs a summary JSON (the AI triage in Week 6 will read it). Add one ARIA snapshot test and one toHaveScreenshot test, and note why screenshots differ between Windows and Linux (fixed in Week 4).'],
      ['Day 7', 'Review', 'Update the README with an architecture diagram. Write an ADR: "Fixtures instead of base test classes". Drill.'],
    ],
    done: [
      'Typed fixtures, setup-project authentication, API layer, data builders and lint rules are in place.',
      'Architecture diagram and ADR in the repo; you can explain every layer and why it exists.',
    ],
    drill: `Playwright-Interview-Questions.docx Sections 4 to 7 and ${ARCH_DOC}: Section 2.`,
    resources: [
      ['Playwright fixtures', 'https://playwright.dev/docs/test-fixtures'],
      ['Playwright authentication', 'https://playwright.dev/docs/auth'],
      ['Playwright API testing', 'https://playwright.dev/docs/api-testing'],
      ['Playwright mock APIs', 'https://playwright.dev/docs/mock'],
      ['Playwright reporters', 'https://playwright.dev/docs/test-reporters'],
      ['Playwright release notes', 'https://playwright.dev/docs/release-notes'],
    ],
  },
  {
    num: 3,
    title: 'Parallel execution, sharding and flaky-test control',
    objective:
      'Make the suite fast and stable at scale, and be able to explain every Playwright parallelism setting with numbers from your own runs.',
    learn: [
      'Workers are separate OS processes, each with its own browser. Files are spread across workers; fullyParallel makes it test-level. test.describe.configure({ mode }) for parallel or serial groups.',
      'Isolation: a fresh BrowserContext per test, no shared mutable state, worker-scoped fixtures for expensive setup, partitioning test data by parallelIndex.',
      'Sharding: --shard=x/n, the blob reporter and merge-reports; how fullyParallel improves shard balance; CI matrix jobs.',
      'Scaling limits: wall time is roughly total test time divided by (workers x shards) plus startup overhead. CPU, memory and the shared test environment (rate limits, data contention) are the real ceilings.',
      'Flakiness: retries and the "flaky" status, --repeat-each, --last-failed, --only-changed, failOnFlakyTests, quarantine tags. Root causes: timing, data, order dependence, environment.',
      'Timeout hierarchy: global, test, expect, action and navigation timeouts.',
    ],
    days: [
      ['Day 1', 'Baseline curve', 'Run the full suite with workers = 1, 2, 4, 8 and "50%". Record wall time and CPU in a table and find the point where more workers stop helping. Explain why.'],
      ['Day 2', 'Parallel modes and isolation', 'Write one example each of default, fullyParallel and describe.configure({ mode: "serial" }) for a checkout flow, and note why serial mode is a smell. Break isolation on purpose with shared data to create a race, then fix it with parallelIndex-based data.'],
      ['Day 3', 'Worker-scoped resources', 'Create a worker fixture that provisions an account per worker through the API and cleans it up. Compare globalSetup with a setup project. Measure the time saved.'],
      ['Day 4', 'Sharding in CI', 'GitHub Actions matrix with 4 shards, blob reports uploaded as artifacts, and a merge job that publishes one HTML report. Compare wall-clock time and total runner minutes against a single job.'],
      ['Day 5', 'Flaky control', 'Run a suspect test with --repeat-each=20, enable failOnFlakyTests in CI, and move @quarantine tests into a separate non-blocking job. Write a flaky-test policy: who fixes, within what time, when a test is deleted.'],
      ['Day 6', 'Fast feedback design', 'Design the run levels: --only-changed and @smoke on every PR, full regression nightly, sharded cross-browser run before release. Write the Azure DevOps version using parallel jobs and PublishTestResults.'],
      ['Day 7', 'Review', 'One-page "Execution strategy": what runs when and where, how parallel, flaky policy, with your measured numbers. Drill.'],
    ],
    done: [
      'Measured workers-vs-time table, sharded CI with one merged report, and a flaky-test policy.',
      'Execution strategy one-pager with real numbers.',
    ],
    drill: `Playwright-Interview-Questions.docx Sections 1 and 8 (workers and sharding) and ${ARCH_DOC}: Section 3.`,
    resources: [
      ['Playwright parallelism', 'https://playwright.dev/docs/test-parallel'],
      ['Playwright sharding', 'https://playwright.dev/docs/test-sharding'],
      ['Playwright retries', 'https://playwright.dev/docs/test-retries'],
      ['Playwright timeouts', 'https://playwright.dev/docs/test-timeouts'],
      ['Playwright on CI', 'https://playwright.dev/docs/ci'],
    ],
  },
  {
    num: 4,
    title: 'Docker for test execution',
    objective:
      'Run the framework identically on every laptop and CI agent with containers, and start its dependencies (WireMock, browsers, a Selenium Grid) next to it with one command.',
    learn: [
      'Containers vs virtual machines. Image, layer, container, registry, volume, network. Why containers remove "works on my machine" and screenshot drift.',
      'The official Playwright image (mcr.microsoft.com/playwright:v<version>-noble): pin it to the same version as @playwright/test; use --ipc=host and --init for Chromium; run as the non-root pwuser.',
      'Writing a Dockerfile for tests: layer caching (copy package files, npm ci, then source), .dockerignore, secrets passed at run time and never baked into the image.',
      'docker compose for test environments: test runner + WireMock + (optionally) the application, healthchecks, depends_on, networks, report volumes.',
      'Remote browsers: `npx playwright run-server` in a container with tests connecting over a WebSocket; Selenium Grid 4 in Docker for your Selenium suites.',
      'Image hygiene: size, vulnerability scanning (Trivy or Docker Scout), registries (GHCR, ACR, ECR), tagging and update cadence.',
    ],
    days: [
      ['Day 1', 'Docker basics', 'Install Docker Desktop with the WSL 2 backend. Practise run, exec, logs, volumes and networks. Run the existing suite inside the official Playwright image with the repo mounted.'],
      ['Day 2', 'Framework image', 'Write a Dockerfile: cached layers, .dockerignore, non-root user, ENTRYPOINT `npx playwright test`, ENV and tags passed as arguments, reports written to a mounted volume.'],
      ['Day 3', 'docker compose', 'Compose file with wiremock (stubs from Week 2) and tests, a healthcheck, and a shared network. One command runs everything: `docker compose up --exit-code-from tests`.'],
      ['Day 4', 'Remote browsers and Grid', 'Run a browser server container and point tests at it with connectOptions.wsEndpoint. Start Selenium Grid 4 (hub + Chrome + Firefox nodes) with compose and run a small Selenium test against it. Note when a central browser service is worth it.'],
      ['Day 5', 'Visual tests in Docker', 'Generate toHaveScreenshot baselines inside the container so they match CI. Show the diff you get when the same test runs on Windows.'],
      ['Day 6', 'Containers in CI', 'GitHub Actions: build your image, scan it with Trivy, push to GHCR, then run the Week 3 shards from that image. Write the Azure DevOps equivalent with container jobs and ACR.'],
      ['Day 7', 'Review', 'ADR: "Docker image strategy for test execution" (base image, version pinning, registry, update cadence, scanning). Drill.'],
    ],
    done: [
      '`docker compose up` runs the suite and WireMock on a clean machine.',
      'Your image is scanned, stored in GHCR and used by the sharded CI run; visual baselines come from Docker.',
    ],
    drill: `${ARCH_DOC}: Section 4 and Git and CICD Integrations.docx Q42 (Docker for CI agents).`,
    resources: [
      ['Playwright Docker guide', 'https://playwright.dev/docs/docker'],
      ['Docker get started', 'https://docs.docker.com/get-started/'],
      ['Docker Compose', 'https://docs.docker.com/compose/'],
      ['Selenium Grid in Docker (docker-selenium)', 'https://github.com/SeleniumHQ/docker-selenium'],
      ['Trivy (image scanning)', 'https://github.com/aquasecurity/trivy'],
    ],
  },
  {
    num: 5,
    title: 'Cloud test execution and infrastructure (architect view)',
    objective:
      'Design and run test execution in the cloud: scale out containers, store results, handle identity and secrets, control cost, and decide build vs buy for browser grids.',
    learn: [
      'Cloud basics for test architects: regions, identity and least privilege, private networking to test environments, object storage, container registries, serverless containers, managed secrets, logging, cost model.',
      'Azure mapping: Entra ID and managed identity, OIDC from pipelines, ACR, Azure Container Apps jobs, Blob Storage static websites for reports, Key Vault, scale-set agents for Azure DevOps.',
      'AWS mapping: IAM roles with OIDC (no long-lived keys), ECR, ECS on Fargate or CodeBuild for parallel shards, S3 for reports, Secrets Manager, CloudWatch.',
      'Kubernetes for testing: pods, Jobs with parallelism and completions, Indexed Jobs as shards, resource requests, /dev/shm for browsers. When Kubernetes is worth it vs serverless containers.',
      'Ephemeral test environments: a preview environment per PR, data seeding, teardown. Infrastructure as Code basics with Terraform or Bicep.',
      'Managed browser clouds: Azure App Testing Playwright Workspaces (Microsoft Playwright Testing was retired on 8 March 2026 and moved here), BrowserStack, LambdaTest, Sauce Labs; device clouds for Appium. Build vs buy criteria.',
      'Cost: runner minutes vs container vCPU-seconds vs per-parallel licences; right-sizing and spot capacity.',
    ],
    days: [
      ['Day 1', 'Account and identity', 'Pick a primary cloud. Azure fits your AZ-900 and Azure DevOps background; map AWS on paper as you go. Create a free or trial account and set a budget alert before anything else. Create a least-privilege role for test execution.'],
      ['Day 2', 'Keyless CI', 'Configure OIDC from GitHub Actions to the cloud so no keys are stored. Push your Week 4 test image to ACR (or ECR).'],
      ['Day 3', 'Shards as cloud containers', 'Run 4 shards as an Azure Container Apps job (or ECS Fargate tasks) with the shard number passed as an environment variable. Upload blob reports to storage, merge them, and publish the HTML report as a static site.'],
      ['Day 4', 'Kubernetes lab', 'Locally with kind or Docker Desktop Kubernetes: an Indexed Job with completions = 4 and parallelism = 4, each pod running its own shard, with a memory-backed /dev/shm. Compare the effort with Day 3.'],
      ['Day 5', 'Managed grid', 'Run the suite on Azure App Testing Playwright Workspaces or a BrowserStack trial. Compare time, flakiness, cost, and data and network posture (test environments behind a firewall need a tunnel or private access) against your self-hosted run.'],
      ['Day 6', 'IaC and cost', 'Write a small Terraform (or Bicep) module for registry + storage + job, then destroy and recreate it. Build a cost comparison for 2,000 tests x 3 browsers nightly: hosted CI runners vs cloud containers vs managed grid, using the providers\' pricing pages.'],
      ['Day 7', 'Review', 'Write "Test execution platform" architecture v1: Git, CI, registry, cloud runners or grid, storage, reports, dashboards, notifications. Week 12 extends it with the AI layer. Delete cloud resources you no longer need. Drill.'],
    ],
    done: [
      'Shards run in the cloud from your image using OIDC, with reports in cloud storage.',
      'Kubernetes Indexed Job demo, a cost comparison table and platform architecture v1.',
    ],
    drill: `${ARCH_DOC}: Sections 5 and 6.`,
    resources: [
      ['Azure App Testing: Playwright Workspaces', 'https://learn.microsoft.com/en-us/azure/app-testing/playwright-workspaces/overview-what-is-microsoft-playwright-workspaces'],
      ['Azure update: Microsoft Playwright Testing retirement', 'https://azure.microsoft.com/updates?id=499860'],
      ['Azure Container Apps jobs', 'https://learn.microsoft.com/en-us/azure/container-apps/jobs'],
      ['GitHub Actions OIDC', 'https://docs.github.com/en/actions/security-for-github-actions/security-hardening-your-deployments/about-security-hardening-with-openid-connect'],
      ['AWS Fargate for ECS', 'https://docs.aws.amazon.com/AmazonECS/latest/developerguide/AWS_Fargate.html'],
      ['Kubernetes Jobs (Indexed Jobs)', 'https://kubernetes.io/docs/concepts/workloads/controllers/job/'],
      ['Terraform tutorials', 'https://developer.hashicorp.com/terraform/tutorials'],
    ],
  },
];

const aiWeeks: Week[] = [
  {
    num: 6,
    title: 'LLM fundamentals and your first AI-powered QE tool (Failure Triage Bot)',
    objective:
      'Call an LLM API yourself, understand what drives its behaviour and cost, and ship a tool that reads real Playwright results and classifies failures.',
    learn: [
      'Tokens, context window, pricing per input/output token, latency.',
      'Sampling: temperature, top_p, max tokens. Why the same prompt gives different answers (non-determinism).',
      'System vs user messages, structured output (JSON schema / Pydantic), function calling preview.',
      'Hosted APIs vs local models (Ollama). When data privacy forces a local or private-endpoint model.',
      'Reliability basics: timeouts, retries with backoff, rate limits, response caching.',
    ],
    days: [
      ['Day 1', 'Setup + hello LLM', 'Create ai-lab/ (Python venv), install the SDK of one provider (OpenAI, Anthropic, Azure OpenAI or Bedrock) and Ollama. Put the API key in .env (already git-ignored). Make one call and print the token usage and the cost of that call.'],
      ['Day 2', 'Non-determinism lab', 'Run the same prompt 10 times at temperature 0 and at 1. Log outputs and compare. Write 5 lines in your notes on what this means for testing AI apps (you will reuse this in Week 9).'],
      ['Day 3', 'Structured output', 'Define a Pydantic model FailureVerdict {category: product_bug | test_bug | environment | flaky, confidence, reason, suggested_fix}. Classify one failure (error message + stack + test name) into it. Handle invalid JSON.'],
      ['Day 4', 'Real data', 'Parse test-results/junit-results.xml (already produced by this repo) or add the Playwright json reporter. Break 6 tests on purpose: wrong locator, wrong assertion, page.route() abort to fake a network error, a short timeout. Triage all failures in one run.'],
      ['Day 5', 'Production habits', 'Add timeout, retry with exponential backoff, a disk cache keyed by prompt hash, and a cost summary per run. Swap the provider to an Ollama model and compare quality and latency in a small table.'],
      ['Day 6', 'First evaluation', 'Label 15 failures by hand (ground truth). Measure triage accuracy and a confusion matrix. Improve the prompt once and measure again. This "measure, change, re-measure" loop is the core skill interviewers look for.'],
      ['Day 7', 'Review + demo', 'Write the README section, record a 3-minute demo, and do the Week 6 interview drill.'],
    ],
    done: [
      '`python -m triage <report>` prints a Markdown summary grouped by category.',
      'You can state accuracy before and after a prompt change, and the cost per run.',
      'You can explain tokens, temperature and context window without notes.',
    ],
    drill: `${QA_DOC}: Section 1 (LLM fundamentals).`,
    resources: [
      ['OpenAI API docs (text generation, structured outputs)', 'https://platform.openai.com/docs'],
      ['Anthropic Claude docs (prompting, tool use)', 'https://docs.claude.com'],
      ['Ollama (run models locally)', 'https://ollama.com'],
      ['DeepLearning.AI short courses (free)', 'https://www.deeplearning.ai/short-courses/'],
    ],
  },
  {
    num: 7,
    title: 'Prompt engineering and AI test generation (including Playwright Test Agents)',
    objective:
      'Turn a user story into reviewed, compiling, passing Playwright tests that reuse your own page objects, and compare your generator with Playwright Test Agents and KIRO.',
    learn: [
      'Prompt patterns: role, clear instructions, delimiters, few-shot examples, output format, "say I don\'t know".',
      'Grounding: give the model your real code (page objects, fixtures) so it does not invent locators or methods.',
      'Generate, validate, repair loops: compile and run the output, feed errors back, stop after N attempts.',
      'Playwright Test Agents (planner, generator, healer, since Playwright 1.56) and Playwright MCP.',
      'Prompts as versioned files that are reviewed like code.',
    ],
    days: [
      ['Day 1', 'Prompt patterns', 'Read one vendor prompting guide. Move your prompts into prompts/*.md files with a version number. Rewrite the Week 6 triage prompt with few-shot examples and re-run the Week 6 accuracy check.'],
      ['Day 2', 'Story to scenarios', 'Build story_to_scenarios: input a user story + acceptance criteria, output Gherkin scenarios that apply EP, BVA and decision tables (revise from Manual testing concepts.docx). Review the output as a test lead would and note the gaps.'],
      ['Day 3', 'Scenarios to Playwright', 'Generate a .spec.ts for SauceDemo checkout. Put LoginPage.ts, ProductsPage.ts, CartPage.ts, CheckoutPage.ts and src/fixtures in the context. Rule in the prompt: only use existing page-object methods; propose new methods separately.'],
      ['Day 4', 'Validate and repair', 'Run `npx tsc --noEmit` and `npx playwright test <file>` on the generated spec. On failure, send the error back to the model (max 3 attempts). Record compile rate, pass rate and attempts for 5 stories.'],
      ['Day 5', 'Playwright Test Agents', 'Run `npx playwright init-agents` for your agent host (VS Code, Claude Code, etc.). Use planner, then generator, then healer on the SauceDemo checkout. Keep the generated plan and tests in a separate folder.'],
      ['Day 6', 'Tool evaluation', 'Compare your generator, Playwright Test Agents and KIRO on the same 3 stories: locator quality, assertion strength, use of POM, review effort, cost. Write a one-page evaluation matrix. This becomes your "how I evaluate AI tools" interview story.'],
      ['Day 7', 'Review + demo', 'README update, demo video, interview drill.'],
    ],
    done: [
      'A user story produces a compiling spec that uses your POM, with measured pass rate.',
      'An evaluation matrix of 3 approaches with a recommendation and its trade-offs.',
    ],
    drill: `${QA_DOC}: Sections 2 and 5. Revise Playwright-Interview-Questions.docx Section 10.`,
    resources: [
      ['Playwright Test Agents', 'https://playwright.dev/docs/test-agents'],
      ['Playwright MCP server', 'https://github.com/microsoft/playwright-mcp'],
      ['Anthropic prompt engineering overview', 'https://docs.claude.com/en/docs/build-with-claude/prompt-engineering/overview'],
      ['OpenAI prompt engineering guide', 'https://platform.openai.com/docs/guides/prompt-engineering'],
    ],
  },
  {
    num: 8,
    title: 'Embeddings and RAG: build your own Interview Coach over knowledge-repo',
    objective:
      'Build a retrieval-augmented assistant over the Word documents in knowledge-repo that answers with citations, then use it every day for revision.',
    learn: [
      'Embeddings and cosine similarity. Uses in QE: duplicate test detection, defect deduplication, test search.',
      'RAG pipeline: load, chunk, embed, store, retrieve, re-rank, generate with citations.',
      'Chunking strategy (by heading / Q&A pair vs fixed size), top-k, metadata filters, hybrid search (BM25 + vectors).',
      'Vector stores: Chroma (local), pgvector, managed options (Azure AI Search, OpenSearch, Bedrock Knowledge Bases).',
      'Failure modes: wrong chunk retrieved, answer not grounded, stale index.',
    ],
    days: [
      ['Day 1', 'Embeddings', 'Embed 40 test-case titles (write them or export from the repo tests). Find near-duplicates above a similarity threshold. Tune the threshold by checking pairs by hand.'],
      ['Day 2', 'Ingest', 'Load every .docx in knowledge-repo with python-docx (skip ~$ lock files). Chunk by question heading so each Q&A pair is one chunk. Store in Chroma with metadata {doc, section, question}.'],
      ['Day 3', 'Answer with citations', 'Retrieve top-k chunks and answer only from them, citing doc and question. If nothing relevant is retrieved, the assistant must say it does not know.'],
      ['Day 4', 'Retrieval tuning', 'Write 20 questions with the chunk that should be retrieved. Measure hit rate@k. Try chunk size, k, a metadata filter and hybrid search. Keep a results table.'],
      ['Day 5', 'Interview Coach UI', 'Streamlit (or FastAPI + simple page): the app asks you a question from your docs, you type an answer, and an LLM judge scores it against the reference with feedback. Use it in your daily drill slot from now on.'],
      ['Day 6', 'RAG for test design', 'Index an OpenAPI spec (any public one, e.g. Swagger Petstore) and generate API test cases grounded in it. Compare with ungrounded generation and count invented endpoints or fields.'],
      ['Day 7', 'Review + demo', 'README update, demo, drill. Book the ISTQB CT-GenAI exam for the end of Week 9 or Week 10.'],
    ],
    done: [
      'The Coach answers with citations and refuses when the context is missing.',
      'Retrieval hit rate is measured and you can explain which change improved it and why.',
    ],
    drill: `${QA_DOC}: Section 3. Start CT-GenAI syllabus reading in the drill slot (about 20 min a day).`,
    resources: [
      ['Chroma docs', 'https://docs.trychroma.com'],
      ['LangChain docs (retrievers, loaders)', 'https://docs.langchain.com'],
      ['ISTQB CT-GenAI certification page', 'https://istqb.org/certifications/gen-ai/'],
    ],
  },
  {
    num: 9,
    title: 'Testing AI applications: evaluation, LLM-as-judge and CI quality gates',
    objective:
      'Treat your RAG Coach as the system under test. Build an evaluation suite, an E2E UI test that handles non-deterministic output, and a CI gate that blocks regressions.',
    learn: [
      'Why LLM apps need evals: no single correct output, regressions from prompt or model changes.',
      'Evaluation layers: deterministic checks (format, schema, banned content), semantic similarity, LLM-as-judge, human review.',
      'RAG metrics: faithfulness, answer relevancy, context precision and recall. Hallucination rate.',
      'Golden datasets, synthetic test data, judge calibration (agreement with human labels).',
      'Tools: DeepEval (pytest style), Ragas (RAG metrics, synthetic sets), Promptfoo (YAML prompt regression and red teaming; open source, now part of OpenAI).',
    ],
    days: [
      ['Day 1', 'Golden dataset', 'Create 30 test cases for the Coach: question, expected answer, expected source chunk. Include 5 questions that are not in the docs (must refuse) and 5 tricky ones.'],
      ['Day 2', 'DeepEval', 'Write pytest tests with DeepEval metrics: answer relevancy, faithfulness, contextual precision/recall. Set thresholds. Run and read the failures.'],
      ['Day 3', 'Ragas + judge calibration', 'Run Ragas on the same dataset and compare numbers. Label 15 answers yourself and measure how often the LLM judge agrees with you. Write down judge bias you observe.'],
      ['Day 4', 'Promptfoo', 'Use Promptfoo to compare 2 prompt versions x 2 models on the golden set with assertions (is-json, contains, similar, llm-rubric). Pick a winner using quality, latency and cost.'],
      ['Day 5', 'E2E with Playwright (TypeScript)', 'Test the Coach UI with Playwright. Add a custom matcher toBeSemanticallySimilar(expected, threshold) that uses embeddings. Handle streaming responses and response-time checks. For flaky outputs, run N times and assert on pass rate.'],
      ['Day 6', 'CI gate', 'GitHub Actions: on pull request, run the eval suite and fail the build if faithfulness or refusal accuracy drops below threshold. Publish the report as an artifact.'],
      ['Day 7', 'Review + CT-GenAI', 'Demo, drill, and CT-GenAI mock exams. Sit the exam this weekend or next.'],
    ],
    done: [
      'Changing the prompt or model shows a metric diff, and CI blocks a bad change.',
      'You can explain when to use deterministic checks vs semantic similarity vs LLM-as-judge, and how you trust the judge.',
    ],
    drill: `${QA_DOC}: Section 6. CT-GenAI practice questions.`,
    resources: [
      ['DeepEval docs', 'https://deepeval.com/docs/getting-started'],
      ['Ragas docs', 'https://docs.ragas.io'],
      ['Promptfoo docs', 'https://www.promptfoo.dev/docs/intro/'],
      ['Playwright custom matchers (expect.extend)', 'https://playwright.dev/docs/test-assertions#add-custom-matchers-using-expectextend'],
    ],
  },
  {
    num: 10,
    title: 'Agents and MCP: build a QE MCP server and a triage agent',
    objective:
      'Write your own MCP server that exposes your framework to any AI host (KIRO, Claude Code, VS Code), then build an agent that runs, triages and files defects with a human approval step.',
    learn: [
      'Tool (function) calling and the agent loop: reason, call tool, observe, repeat, stop.',
      'MCP: host, client, server; tools, resources, prompts; stdio vs Streamable HTTP transport.',
      'Agent frameworks: LangGraph (state graphs, checkpoints, human-in-the-loop interrupts). When a plain loop is enough.',
      'Agent reliability: step limits, cost budgets, idempotent tools, tool-error handling, least privilege.',
      'Evaluating agents: task success rate, correct tool choice, steps and cost per task.',
    ],
    days: [
      ['Day 1', 'Agent loop from scratch', 'No framework: give the model 2 tools, run_tests(tag) and get_failures(). Implement the loop with a max of 8 steps. Log every step. This shows you understand what frameworks hide.'],
      ['Day 2', 'MCP server (TypeScript)', 'With @modelcontextprotocol/sdk, build qe-mcp-server exposing run_tests(tag), list_failures(), summarize_trace(testId). Validate inputs with zod. Allow-list commands; never pass raw input to a shell.'],
      ['Day 3', 'Defects via WireMock', 'Add create_defect(summary, steps, evidence) that calls a Jira-like API mocked with WireMock (your strength). Add a resource exposing your test plan. Connect the server to KIRO or Claude Code and drive it in chat.'],
      ['Day 4', 'LangGraph triage agent', 'Graph: run suite, triage (reuse Week 6), re-run suspected flaky tests, draft defects, pause for human approval, then file. Use a checkpoint so a run can resume.'],
      ['Day 5', 'Guardrails', 'Add cost budget per run, duplicate-defect check using embeddings from Week 8, structured error handling for every tool, and a dry-run mode.'],
      ['Day 6', 'Evaluate the agent', 'Seed 10 failure scenarios. Measure task success, wrong tool calls, steps and cost. Write when you would and would not use multi-agent designs (compare with planner/generator/healer).'],
      ['Day 7', 'Review + demo', 'Demo the MCP server inside KIRO. Drill.'],
    ],
    done: [
      'Any MCP host can run your suite and file a (mocked) defect through your server.',
      'The agent never files without approval, never exceeds its budget, and has measured success rate.',
    ],
    drill: `${QA_DOC}: Section 4.`,
    resources: [
      ['Model Context Protocol docs', 'https://modelcontextprotocol.io'],
      ['MCP TypeScript SDK', 'https://github.com/modelcontextprotocol/typescript-sdk'],
      ['LangGraph docs', 'https://docs.langchain.com/oss/python/langgraph/overview'],
      ['WireMock docs', 'https://wiremock.org/docs/'],
    ],
  },
  {
    num: 11,
    title: 'Self-healing, test impact analysis, flaky analytics and AI in CI/CD',
    objective:
      'Add the "intelligent maintenance" layer to the Playwright framework and wire everything into a pipeline, with ROI measured.',
    learn: [
      'Self-healing done safely: heal locators, never assertions; verify uniqueness; report every heal; heal as a PR suggestion, not a silent fix.',
      'ARIA snapshots and role-based locators as stable inputs for healing.',
      'Test impact analysis: static mapping, coverage mapping, and LLM-assisted selection from a git diff.',
      'Flakiness scoring across runs; clustering failure messages.',
      'Pipeline design: sharding, triage only on failure (cost), secrets, PR comments.',
    ],
    days: [
      ['Day 1', 'Healing fixture', 'In src/ai/, write a Playwright fixture that wraps a locator action. On failure: capture the ARIA snapshot, ask the model for up to 3 role-based candidates, accept only if exactly 1 element matches, continue, and attach a "healed" annotation to the report.'],
      ['Day 2', 'Heal to PR', 'Write heals to healing-report.json and generate a patch for the page object. Break 5 locators in the POM and measure correct heals vs wrong heals.'],
      ['Day 3', 'Test impact analysis', 'Map tests to page objects and source files. Given a git diff, select tests using the map plus an LLM explanation. Compare the selected set against a full run.'],
      ['Day 4', 'Flaky analytics', 'Run the suite 10 times (repeat-each), compute a flakiness score per test from allure-results, cluster error messages with embeddings, and have the model summarise likely causes.'],
      ['Day 5', 'AI stages in the pipeline', 'Extend the Week 3 sharded, containerised pipeline: run AI triage only when tests fail, post a summary comment on the PR, attach healing suggestions. Run the triage step in its own Docker image (Week 4) and keep keys in GitHub Secrets.'],
      ['Day 6', 'ROI case study', 'One page: time-to-triage before/after, heals accepted vs rejected, tests skipped by impact analysis, cost per pipeline run. Use the same format to collect real numbers from your current job.'],
      ['Day 7', 'Review + demo', 'Demo the full pipeline. Drill.'],
    ],
    done: [
      'Healing reports every change and cannot mask a failed assertion.',
      'Pipeline produces a triage comment and a cost figure per run.',
    ],
    drill: `${QA_DOC}: Section 5. Revise Git and CICD Integrations.docx.`,
    resources: [
      ['Playwright ARIA snapshots', 'https://playwright.dev/docs/aria-snapshots'],
      ['Playwright sharding', 'https://playwright.dev/docs/test-sharding'],
      ['GitHub Actions docs', 'https://docs.github.com/actions'],
    ],
  },
  {
    num: 12,
    title: 'AI security, privacy, observability and platform architecture',
    objective:
      'Red-team what you built, add privacy and observability layers, and write the architecture document you will present in system design rounds.',
    learn: [
      'OWASP Top 10 for LLM Applications: prompt injection, sensitive information disclosure, excessive agency, and the rest.',
      'Direct vs indirect prompt injection; guardrails (input/output filters, tool allow-lists, human approval).',
      'PII redaction before data leaves your network; private endpoints; local models for sensitive data. Awareness of India\'s DPDP Act and BFSI data rules.',
      'LLM observability: traces, prompts, tokens, latency, cost, eval scores (Langfuse or similar).',
      'Platform design: model gateway, caching, fallbacks, prompt registry, multi-team tenancy, build vs buy.',
    ],
    days: [
      ['Day 1', 'Red teaming', 'Run Promptfoo red teaming against the Coach and the agent. Fix the top findings and re-run.'],
      ['Day 2', 'Indirect injection', 'Plant a malicious instruction inside a knowledge doc and inside a page the agent reads. Write tests that prove the agent does not follow it and cannot call create_defect without approval.'],
      ['Day 3', 'Privacy layer', 'Add Microsoft Presidio redaction for logs, error messages and screenshots text before any LLM call. Add a config switch to route sensitive runs to the local Ollama model.'],
      ['Day 4', 'Observability', 'Trace every LLM call with Langfuse (prompt version, tokens, latency, cost, eval score). Build one dashboard view of cost per feature.'],
      ['Day 5', 'Architecture document', 'Write "Enterprise AI-QE Platform": context diagram, components, data flow, security, cost controls, rollout plan. Add 3 ADRs (e.g. model gateway choice, healing policy, eval gate thresholds).'],
      ['Day 6', 'System design practice', 'Two timed 45-minute designs from "System design prompts" in the Interview preparation chapter, drawn in Excalidraw. Compare against your architecture doc.'],
      ['Day 7', 'Review', 'Drill and fix gaps.'],
    ],
    done: [
      'Red-team report with findings fixed and re-tested.',
      'Architecture doc + ADRs you can present in 10 minutes.',
    ],
    drill: `${QA_DOC}: Sections 7 and 8.`,
    resources: [
      ['OWASP GenAI Security Project (LLM Top 10)', 'https://genai.owasp.org/llm-top-10/'],
      ['Promptfoo red teaming', 'https://www.promptfoo.dev/docs/red-team/'],
      ['Microsoft Presidio', 'https://microsoft.github.io/presidio/'],
      ['Langfuse docs', 'https://langfuse.com/docs'],
    ],
  },
  {
    num: 13,
    title: 'Interview readiness: portfolio, coding, system design, strategy and mocks',
    objective: 'Package the work, rehearse every round type, and start applying.',
    learn: [
      'How to tell the story of a system: problem, design, trade-offs, numbers, what you would change.',
      'Coding round expectations at product companies: clean Python/TypeScript, tests, edge cases.',
      'Strategy round: maturity model, ROI, adoption and change management.',
    ],
    days: [
      ['Day 1', 'Portfolio polish', 'README with architecture diagram, setup steps, demo GIFs and measured results. Clean commit history. Publish on GitHub and write a short LinkedIn post.'],
      ['Day 2', 'Coding + LLD', 'Coding Programs (Java and JavaScript).docx in TypeScript and Python. LLD: retry utility with backoff, rate limiter, LLM client wrapper with caching, a test-data builder. Write them from memory with unit tests.'],
      ['Day 3', 'System design mocks', 'Two recorded mocks from "System design prompts" in the Interview preparation chapter. Watch them back and note unclear explanations.'],
      ['Day 4', 'Strategy round', 'One-page AI-QE transformation roadmap and ROI model, based on your real Axis Max Life work.'],
      ['Day 5', 'Behavioural', 'Write 6 STAR stories (see the Interview preparation chapter) and a 60-second pitch. Say them aloud until they fit the time.'],
      ['Day 6', 'Full mock', 'Coding + design + AI deep-dive with a peer, or with your Interview Coach acting as interviewer.'],
      ['Day 7', 'Close gaps + apply', 'Fix the weakest area. Shortlist companies. Decide whether to start AI-103 in the weeks after this plan.'],
    ],
    done: [
      'Public repo, architecture doc, ROI one-pager, 6 STAR stories, 60-second pitch.',
      'At least 2 recorded system design mocks and 1 full mock.',
    ],
    drill: `${QA_DOC}: Section 9, then random questions from all sections via the Coach.`,
    resources: [
      ['Excalidraw (diagrams)', 'https://excalidraw.com'],
    ],
  },
];

const weeks: Week[] = [...foundationWeeks, ...aiWeeks];

function phaseOf(num: number): string {
  if (num <= 5) return 'Phase 1: Engineering foundation';
  if (num <= 10) return 'Phase 2: Build AI into testing, and test AI';
  return 'Phase 3: Intelligent maintenance, architecture, interviews';
}

function weekBlocks(w: Week): Block[] {
  const out: Block[] = [];
  out.push(h1(`Week ${w.num}: ${w.title}`));
  out.push(callout(`**Objective:** ${w.objective}`));
  out.push(h3('Learn (the concepts you must be able to explain)'));
  w.learn.forEach((l) => out.push(bullet(l)));
  out.push(h3('Build: day by day (2 hours a day)'));
  out.push(table([['Day', 'Focus', 'Tasks'], ...w.days], [10, 18, 72]));
  out.push(h3('Done when'));
  w.done.forEach((d) => out.push(bullet(`\u2610 ${d}`)));
  out.push(h3('Interview drill for this week'));
  out.push(p(w.drill));
  out.push(h3('Resources'));
  w.resources.forEach(([l, u]) => out.push(link(l, u)));
  return out;
}

function buildDocument(): Document {
  const c: Block[] = [];

  c.push(
    ...title(
      'AI Automation Architect: 3-Month (13-Week) Hands-On Learning Plan',
      'Prepared for Abhishek Pulast  |  Quality Engineering Lead  |  December 2026  |  2 hours a day, build while you learn'
    )
  );

  // 1. Goal
  c.push(h1('Goal and target role'));
  c.push(
    p(
      'Target: a hands-on AI Automation Architect role, mainly at product companies, with enough strategy depth for service companies, GCCs and BFSI. The plan covers both directions interviewers now ask about:'
    )
  );
  c.push(bullet('**AI for testing:** using LLMs and agents to generate, run, heal, triage and select tests.'));
  c.push(bullet('**Testing AI:** evaluating and securing LLM applications such as chatbots, RAG assistants and agents.'));
  c.push(
    p(
      'Every week ends with working code. By Week 13 you will have one portfolio project, the "AI-QE Platform", built on top of this Playwright repository, plus architecture documents, an ROI case study and interview stories. The plan has three phases:'
    )
  );
  c.push(
    table(
      [
        ['Phase', 'Weeks', 'Why it matters in interviews'],
        ['1. Engineering foundation', '1 to 5', 'Git workflow, Playwright framework design, parallel execution and sharding, Docker, cloud execution. Product companies test this first, and the AI layers run on top of it.'],
        ['2. Build AI into testing, and test AI', '6 to 10', 'LLM APIs, AI test generation, RAG, LLM evaluation, agents and MCP. This is what separates an AI automation architect from an automation architect.'],
        ['3. Intelligent maintenance, architecture, interviews', '11 to 13', 'Self-healing, impact analysis, AI security, platform architecture, then interview rehearsal.'],
      ],
      [28, 10, 62]
    )
  );

  // 2. Starting point
  c.push(h1('Starting point: strengths and gaps'));
  c.push(
    table(
      [
        ['Area', 'You already have (from your resume)', 'Gap to close in this plan'],
        ['Automation architecture', 'Enterprise Playwright/TypeScript framework, 1000+ scenarios, 96h to 7.5h regression, POM/fixtures standards', 'Be able to defend every design choice and parallelism setting with your own measurements (Weeks 2, 3); add AI layers (Week 11)'],
        ['Git and engineering workflow', 'GitHub, GitLab, Azure DevOps in use', 'Set up and govern the workflow yourself: rulesets, hooks, secret scanning, bisect (Week 1)'],
        ['Containers', 'Not shown on resume', 'Dockerised framework, compose environments, Selenium Grid in Docker, image scanning (Week 4)'],
        ['Cloud execution', 'AWS, Azure DevOps; AZ-900', 'Cloud shards with OIDC, Kubernetes Jobs, managed grids, IaC, cost model (Week 5)'],
        ['AI tooling', 'KIRO, Playwright MCP, Copilot, Claude Code; AI E2E framework; tool evaluation across programs', 'Build the internals yourself: LLM API calls, RAG, agents, your own MCP server (Weeks 6, 8, 10)'],
        ['Testing AI apps', 'Not yet', 'Evals, LLM-as-judge, RAG metrics, CI gates (Week 9)'],
        ['AI security and privacy', 'Not yet', 'OWASP LLM Top 10, prompt injection, PII redaction (Week 12)'],
        ['Programming', 'TypeScript, JavaScript, Java, Python', 'Python for AI libraries; LLD and coding rounds (throughout, Week 13)'],
        ['Leadership and strategy', '15+ engineers, AI-assisted QE roadmap, in-sprint 30% to 60%', 'Quantified ROI stories and a maturity model (Weeks 11, 13)'],
      ],
      [20, 42, 38]
    )
  );
  c.push(
    callout(
      'Your strongest differentiator is that you have already run AI tools in a regulated insurance company. Your biggest risk in product-company interviews is being seen as a tool user rather than a builder. This plan is designed to remove that risk.',
      'FFF4E5'
    )
  );

  // 3. How the plan works
  c.push(h1('How the plan works'));
  c.push(h2('Daily 2-hour split'));
  c.push(
    table(
      [
        ['Block', 'Time', 'What you do'],
        ['Learn', '25 min', 'Read docs or watch one short lesson for that day\'s concept. Take 5 lines of notes in your own words.'],
        ['Build', '75 min', 'The day\'s build task. Commit at the end of every session, even if unfinished.'],
        ['Drill', '20 min', 'Interview drill: explain the day\'s concept aloud in 2 minutes, then answer 3 questions from the Q&A doc. From Week 8, use your own Interview Coach.'],
      ],
      [15, 12, 73]
    )
  );
  c.push(
    p(
      'Day 7 of each week is review: finish leftovers, update the README, record a 3-minute demo, and write a short "what I learned and what broke" note. These notes become interview stories.'
    )
  );
  c.push(h2('Portfolio project layout (in this repository)'));
  c.push(
    p(
      'This repo targets the public SauceDemo site, so it is safe to publish. Never use employer code, data or credentials in it.'
    )
  );
  c.push(
    ...code(
      [
        'myPlaywrightProject/',
        '  src/                  Playwright framework: config, fixtures, pages, API clients, utils (Weeks 2, 3)',
        '  src/ai/               TypeScript AI layer: healing fixture, semantic matcher (Weeks 9, 11)',
        '  tests/  tests/api/    UI and API tests; auth.setup.ts for storageState (Week 2)',
        '  Dockerfile  docker-compose.yml  .dockerignore      (Week 4)',
        '  infra/                Terraform or Bicep for registry, storage, jobs (Week 5)',
        '  k8s/                  Indexed Job manifest for sharded runs (Week 5)',
        '  ai-lab/               Python: llm client, triage, rag, evals, agents (Weeks 6 to 12)',
        '    triage/  rag/  evals/  agents/  prompts/',
        '  mcp/qe-mcp-server/    TypeScript MCP server (Week 10)',
        '  .github/workflows/    smoke, sharded regression, image build, eval and triage pipelines',
        '  .husky/  CODEOWNERS   commit hooks and review ownership (Week 1)',
        '  docs/                 standards, execution strategy, architecture docs and ADRs',
        '  knowledge-repo/       your interview docs, indexed by the Coach (Week 8)',
      ].join('\n')
    )
  );
  c.push(h2('Tooling and budget'));
  c.push(bullet('Already installed: Python 3.13, Node 24, Playwright 1.63, python-docx.'));
  c.push(bullet('**Not installed yet:** Git (Week 1 Day 1) and Docker Desktop (Week 4 Day 1).'));
  c.push(bullet('Cloud: one Azure or AWS free/trial account, with a budget alert set on day one (Week 5).'));
  c.push(bullet('One hosted LLM provider (OpenAI, Anthropic, Azure OpenAI or AWS Bedrock) plus Ollama for free local runs (from Week 6).'));
  c.push(
    bullet(
      'Cost control: use small, cheap models for building and a stronger model only for judging. Set a hard monthly spend limit in the provider dashboard. Cache responses during development.'
    )
  );
  c.push(bullet('Keep API keys in .env (already in .gitignore) and in GitHub Secrets for CI. Never commit them.'));

  // 4. Overview
  c.push(h1('Thirteen weeks at a glance'));
  c.push(
    table(
      [
        ['Week', 'Theme', 'What you ship'],
        ['1', 'Git and GitHub enablement', 'Protected repo, hooks, secret scanning, first CI run, Git standards one-pager'],
        ['2', 'Playwright framework architecture', 'Typed fixtures, setup-project auth, API layer, data builders, lint rules, ADR'],
        ['3', 'Parallel execution and sharding', 'Workers curve, 4-shard CI with merged report, flaky policy, execution strategy'],
        ['4', 'Docker for test execution', 'Framework image, compose with WireMock, Selenium Grid, scanned image in GHCR'],
        ['5', 'Cloud test execution', 'Cloud shards with OIDC, Kubernetes Indexed Job, managed grid comparison, IaC, cost table'],
        ['6', 'LLM fundamentals', 'Failure Triage Bot with measured accuracy and cost'],
        ['7', 'Prompting + AI test generation', 'Story to POM-based Playwright spec generator; evaluation of Test Agents vs KIRO vs your tool'],
        ['8', 'Embeddings + RAG', 'Interview Coach over knowledge-repo with citations'],
        ['9', 'Testing AI apps', 'DeepEval/Ragas/Promptfoo eval suite, Playwright semantic E2E tests, CI gate. ISTQB CT-GenAI exam'],
        ['10', 'Agents + MCP', 'qe-mcp-server and LangGraph triage agent with human approval'],
        ['11', 'Intelligent maintenance', 'Self-healing fixture, impact analysis, flaky analytics, AI pipeline stages, ROI one-pager'],
        ['12', 'Security, privacy, observability, architecture', 'Red-team report, PII layer, Langfuse tracing, AI-QE platform architecture + ADRs'],
        ['13', 'Interview readiness', 'Public repo, mocks, STAR stories, strategy one-pager'],
      ],
      [8, 30, 62]
    )
  );

  // Weeks, grouped by phase
  weeks.forEach((w) => {
    if (w.num === 1 || w.num === 6 || w.num === 11) {
      c.push(callout(`**${phaseOf(w.num)}**`, 'DCE6F1'));
    }
    c.push(...weekBlocks(w));
  });

  // 6. Certifications
  c.push(h1('Certification strategy (best ROI for your profile)'));
  c.push(
    p(
      'Product companies weigh your GitHub project and design discussion far more than certificates. Certificates help with recruiter filters at service companies, GCCs and BFSI. Recommendation, in order:'
    )
  );
  c.push(
    table(
      [
        ['Certificate', 'Facts (checked December 2026)', 'Fit for you', 'When'],
        ['ISTQB CT-GenAI (Testing with Generative AI), v1.1', 'Specialist level. 40 questions, 60 minutes. Covers GenAI for test analysis, design, automation and monitoring, plus risks (hallucination, bias, privacy).', 'Highest ROI. Directly about QE, builds on your ISTQB Foundation, recognised by service companies and BFSI. About 15 to 20 hours of study.', 'Weeks 8 to 10, in the drill slot'],
        ['Microsoft AI-103: Azure AI Apps and Agents Developer Associate', 'Replaced AI-102, which retired on 30 June 2026. Python + Microsoft Foundry; generative AI, agents, RAG. Pass mark 700.', 'Good second certificate. Many Indian GCCs and BFSI firms run on Azure, and it builds on your AZ-900.', 'Month 4, after this plan (Weeks 5 and 6 cover much of the Azure groundwork)'],
        ['AWS Certified Generative AI Developer - Professional (AIP-C01)', 'Professional level. 75 questions, 180 minutes, USD 300. AWS recommends 1+ year of hands-on GenAI work.', 'Strong signal, but too deep for these 3 months.', 'Later, after real Bedrock project work'],
        ['AWS Certified AI Practitioner', 'Foundational level.', 'Low value for an architect profile.', 'Skip'],
      ],
      [24, 32, 30, 14]
    )
  );
  c.push(p('Sources:', { italics: true }));
  c.push(link('ISTQB CT-GenAI', 'https://istqb.org/certifications/gen-ai/'));
  c.push(link('CT-GenAI v1.1 exam format (40 questions, 60 minutes)', 'https://www.processexam.com/blog/istqb-ct-genai-syllabus-what-exam-rewards'));
  c.push(link('Microsoft AI-103 study guide', 'https://learn.microsoft.com/en-us/credentials/certifications/resources/study-guides/AI-103'));
  c.push(link('Microsoft Q&A: AI-102 retired 30 June 2026, replaced by AI-103', 'https://learn.microsoft.com/en-us/answers/questions/5962650/is-my-ai-102-renewable-i-was-told-by-google-that-i'));
  c.push(link('AWS AIP-C01 exam guide', 'https://docs.aws.amazon.com/aws-certification/latest/ai-professional-01.html'));
  c.push(p('Exam prices vary by country; check the official page before booking.', { italics: true, color: '777777' }));

  // 7. Interview preparation
  c.push(h1('Interview preparation'));
  c.push(h2('Typical rounds for this role at product companies'));
  c.push(
    table(
      [
        ['Round', 'What they test', 'Where this plan prepares you'],
        ['Coding', 'Clean Python or TypeScript, edge cases, unit tests. Usually easy to medium problems or practical utilities.', 'Week 13 Day 2; daily commits; Coding Programs doc'],
        ['Framework and infrastructure deep dive', 'Parallelism and sharding, fixtures, CI design, Docker, cloud execution, flaky-test strategy. Expect "your suite takes 3 hours; make it 20 minutes".', 'Weeks 1 to 5; Test Architecture Q&A doc'],
        ['Framework / LLD', 'Design a framework, fixture model, retry or reporting utility; extensibility.', 'Weeks 2, 7, 11, 13'],
        ['System design (AI-QE)', 'Design a platform end to end with trade-offs, scale, cost, security.', 'Weeks 5 and 12 architecture docs; System design prompts below'],
        ['AI deep dive', 'Evals, RAG, agents, MCP, hallucination control, non-determinism.', 'Weeks 6 to 10; AI Q&A doc Sections 1 to 6'],
        ['Hiring manager / strategy', 'Roadmap, ROI, adoption, team upskilling, tool selection.', 'Week 7 evaluation matrix; Week 11 ROI; Week 13 Day 4'],
        ['Behavioural', 'Ownership, conflict, influence, failure.', 'STAR stories below'],
      ],
      [22, 44, 34]
    )
  );

  c.push(h2('System design prompts to practise (45 minutes each)'));
  [
    'Design a test execution platform that runs 10,000 Playwright tests across 3 browsers in under 20 minutes on every release. Workers, shards, containers, cloud capacity, reporting, cost.',
    'Migrate a 1,000-test suite from static VMs and a fixed Selenium Grid to containers in the cloud. Plan, risks, rollback, cost.',
    'Design an AI test-generation platform used by 20 product teams. How do you ground it in each team\'s code, review output, and measure quality?',
    'Design self-healing for 5,000 UI tests. How do you stop healing from hiding real bugs?',
    'Design the evaluation and release gate for a customer-facing insurance chatbot. What blocks a release?',
    'Design failure triage for 10,000 test results a day across teams. Cost, latency, accuracy, feedback loop.',
    'Design the test strategy for an agent that files insurance claims on behalf of customers. Include safety and audit.',
    'Your CIO asks: build our own AI testing platform or buy one (KIRO, Kane, others)? Present the decision.',
  ].forEach((q) => c.push(bullet(q)));
  c.push(p('For each one, cover: requirements, components, data flow, scale and parallelism, model choice and evals (for AI designs), security and privacy, cost, rollout, metrics.'));

  c.push(h2('STAR stories to prepare from your own experience'));
  c.push(
    table(
      [
        ['Story', 'Source in your work', 'Numbers to have ready'],
        ['Framework that cut regression time', 'Axis Max Life Playwright/TS framework', '96h to 7.5h; 1000+ scenarios; 90% coverage'],
        ['Shifting automation into the sprint', 'In-sprint automation programme', '30% to 60% in-sprint; defects found earlier'],
        ['Building an AI E2E framework', 'KIRO + Playwright MCP for test generation and defect logging', 'Collect now: % of generated tests accepted, review time, hours saved, failure modes seen'],
        ['Evaluating AI tools for the enterprise', 'KIRO vs Kane CLI vs Watermelon', 'Your criteria, scores, decision and why'],
        ['Removing environment dependencies', 'WireMock service virtualisation', 'Blocked days avoided, earlier test start'],
        ['Leading people through AI adoption', '15+ engineers, AI-assisted QE roadmap', 'Adoption rate, upskilling approach, resistance you handled'],
      ],
      [28, 36, 36]
    )
  );
  c.push(
    callout(
      'Action this week: start a private notes file at work and record real metrics for the AI framework and tool evaluation while you still have access to them. Interviewers will probe these numbers.',
      'FFF4E5'
    )
  );

  c.push(h2('60-second pitch (draft to adapt)'));
  c.push(
    p(
      '"I am a Quality Engineering Lead with 12 years in automation. At Axis Max Life I built the enterprise Playwright and TypeScript framework that took regression from 96 hours to 7.5, and I led 15 engineers. Over the last year I moved into AI-driven quality: I built an AI E2E framework with KIRO and Playwright MCP, led the evaluation of AI testing tools across programmes, and built my own AI-QE platform with containerised, sharded cloud execution, an MCP server, a triage agent, self-healing and an evaluation gate for LLM apps. I want to build that kind of platform at product scale."',
      { italics: true }
    )
  );
  c.push(p('Update the last sentence with the real numbers from your Week 11 ROI one-pager.'));

  // 8. Revision map
  c.push(h1('Using your knowledge-repo for revision'));
  c.push(
    p(
      'From Week 8 your Interview Coach indexes all of these documents, including the two new Q&A documents. Rotate through them in the daily drill slot:'
    )
  );
  c.push(
    table(
      [
        ['Day', 'Document', 'Focus'],
        ['Mon', `${ARCH_DOC} (Weeks 1 to 5), then ${QA_DOC} (Weeks 6 to 13)`, 'Section matching the current week'],
        ['Tue', 'Playwright-Interview-Questions.docx', 'Sections 1, 4, 6, 8, 10 (architecture, fixtures, framework, CI, modern features)'],
        ['Wed', 'Coding Programs (Java and JavaScript).docx', 'Solve 2 programs in TypeScript or Python'],
        ['Thu', 'Api testing.docx', 'API design and contract testing questions'],
        ['Fri', 'Git and CICD Integrations.docx', 'Pipelines, parallelism, agents'],
        ['Sat', 'Selenium ques.docx, Core Java questions.docx, BDD quesions.docx', 'Only for service-company and BFSI interviews'],
        ['Sun', 'All', 'Random questions from the Coach'],
      ],
      [10, 45, 45]
    )
  );

  // 9. Tracker
  c.push(h1('Progress tracker'));
  c.push(
    table(
      [
        ['Week', 'Deliverable', 'Status', 'Demo recorded', 'Notes'],
        ...weeks.map((w) => [String(w.num), w.done[0].replace(/`/g, ''), '\u2610', '\u2610', '']),
      ],
      [8, 52, 12, 13, 15]
    )
  );

  c.push(spacer());
  c.push(
    p(
      'Tool and certification facts were checked in December 2026. AI tooling changes quickly, so re-check versions and exam details before you rely on them.',
      { italics: true, color: '777777' }
    )
  );

  return new Document({
    creator: 'Kiro',
    title: 'AI Automation Architect - 3 Month Learning Plan',
    sections: [
      {
        properties: { page: { margin: { top: 1000, bottom: 1000, left: 1100, right: 1100 } } },
        footers: { default: pageNumberFooter('AI Automation Architect Learning Plan') },
        children: c,
      },
    ],
  });
}

async function main(): Promise<void> {
  const buffer = await Packer.toBuffer(buildDocument());
  const outPath = path.resolve(process.cwd(), 'knowledge-repo', PLAN_FILE);
  fs.writeFileSync(outPath, buffer);
  console.log('Wrote:', outPath, 'Bytes:', buffer.length);
}

main().catch((err) => {
  console.error('ERROR:', err);
  process.exit(1);
});
