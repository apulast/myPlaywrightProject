/**
 * Generates "AI in Testing & Testing AI - Interview Questions.docx" in knowledge-repo/.
 * Companion to the AI Automation Architect 3-month learning plan (scripts/generateAIArchitectPlan.ts).
 *
 * Run: npx ts-node scripts/generateAIInterviewQuestions.ts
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
    title: '1. LLM and GenAI Fundamentals',
    intro: 'Plan Week 6. Interviewers check that you understand what drives model behaviour and cost.',
    items: [
      {
        q: 'What is a large language model, in terms a test architect needs?',
        a: [
          t('An LLM is a neural network trained to predict the next token given previous tokens. Everything it produces is a probable continuation of its input, not a looked-up fact. That is why it can be fluent and wrong at the same time.'),
          b('Consequence for testing: outputs are probabilistic, so you test with distributions and thresholds, not single exact-match assertions.'),
          b('Consequence for using AI in testing: always ground it in your real code and data and validate what it produces.'),
        ],
      },
      {
        q: 'What are tokens and why do they matter?',
        a: [
          t('Tokens are the sub-word units a model reads and writes. Roughly 1 token is about 3 to 4 characters of English, but code and non-English text tokenise differently.'),
          b('Cost: providers charge per input and output token, usually with output costing more.'),
          b('Limits: the context window (input + output) is measured in tokens.'),
          b('Latency: output tokens are generated one by one, so long answers are slow.'),
          t('In practice I log token usage per call and per feature so the team knows the cost of, for example, triaging one failed test.'),
        ],
      },
      {
        q: 'Explain temperature and top_p. What would you use for test generation?',
        a: [
          t('Both control sampling randomness. Temperature scales the probability distribution (0 is near-deterministic, higher is more varied). top_p keeps only the most likely tokens whose probabilities add up to p.'),
          b('Code and test generation, classification, triage: low temperature (0 to 0.2) for repeatable output.'),
          b('Brainstorming edge cases or exploratory test ideas: higher temperature, then de-duplicate.'),
          t('Even at temperature 0 outputs can vary across runs and model versions, so I never rely on exact output equality.'),
        ],
      },
      {
        q: 'What is a context window and what happens when you exceed it?',
        a: [
          t('It is the maximum number of tokens the model can consider at once. If you exceed it, the request fails or earlier content gets truncated. Even within the limit, quality can drop when the relevant detail is buried in a very long prompt.'),
          t('That is why I send only what is relevant (retrieval, summarised traces, the specific page objects) instead of the whole repository.'),
        ],
      },
      {
        q: 'What is hallucination? How do you reduce it in a QE tool?',
        a: [
          t('Hallucination is confident output that is not supported by facts or the given context, for example an invented locator, API field or page-object method.'),
          b('Ground the prompt with real code, DOM/ARIA snapshots or specs (RAG).'),
          b('Constrain output with a schema and allow-lists (only existing POM methods).'),
          b('Validate automatically: compile, run, check that a locator resolves to exactly one element.'),
          b('Allow "I don\'t know" and measure the hallucination rate with evals.'),
        ],
      },
      {
        q: 'Hosted API, private endpoint or local model: how do you choose?',
        a: [
          b('Hosted public API: best quality and speed to start; check data-use terms.'),
          b('Private endpoint in your cloud tenant (Azure OpenAI, Bedrock): enterprise default in BFSI; data stays in your tenancy and region; network controls apply.'),
          b('Local / self-hosted open model (e.g. via Ollama or vLLM): full data control and no per-token cost, but lower quality and you run the infrastructure.'),
          t('In insurance I would route sensitive data (customer PII in logs or screenshots) to a private or local model after redaction, and use stronger hosted models for non-sensitive work like generating tests from public specs.'),
        ],
      },
      {
        q: 'What is structured output and why is it important for automation?',
        a: [
          t('Structured output forces the model to return JSON that matches a schema. Automation needs machine-readable results, for example a triage verdict with category, confidence and reason.'),
          c('class FailureVerdict(BaseModel):\n    category: Literal["product_bug", "test_bug", "environment", "flaky"]\n    confidence: float\n    reason: str\n    suggested_fix: str'),
          t('I still validate the parsed object and handle failures, because a valid schema does not guarantee a correct answer.'),
        ],
      },
    ],
  },
  {
    title: '2. Prompt Engineering for Quality Engineering',
    intro: 'Plan Week 7. Expect practical questions: show a prompt, explain why it works, explain how you know.',
    items: [
      {
        q: 'What makes a good prompt for generating test cases?',
        a: [
          b('Role and goal: "You are a senior QA engineer writing Playwright tests."'),
          b('Context: the user story, acceptance criteria and the real page objects, separated with clear delimiters.'),
          b('Rules: test design techniques to apply, only use existing POM methods, no hard waits, use web-first assertions.'),
          b('Examples: one or two good tests from the codebase (few-shot).'),
          b('Output format: one file, TypeScript only, or a JSON list of scenarios.'),
          t('Then I measure: compile rate, pass rate, and review effort across a set of stories. A prompt is only "good" if those numbers say so.'),
        ],
      },
      {
        q: 'Zero-shot vs few-shot prompting?',
        a: [
          t('Zero-shot gives only instructions. Few-shot adds examples of input and expected output. Few-shot is the cheapest way to make output follow your team\'s conventions, such as naming, tagging and fixture usage. The cost is more input tokens, and examples that are too similar make output copy them too closely.'),
        ],
      },
      {
        q: 'How do you manage prompts in a team?',
        a: [
          b('Prompts live in version control as files, reviewed in pull requests like code.'),
          b('Each prompt has a version, and logs record which version produced which output.'),
          b('Every prompt change runs against an evaluation set before merge (Promptfoo or a pytest eval suite).'),
          b('Shared prompts go into a small internal library or prompt registry so teams do not copy and drift.'),
        ],
      },
      {
        q: 'Explain a generate-validate-repair loop.',
        a: [
          t('The model generates an artefact, a deterministic tool validates it, and errors go back to the model for another attempt, up to a fixed limit.'),
          c('for attempt in range(3):\n    spec = llm.generate(prompt, context)\n    ok, errors = run("npx tsc --noEmit") and run_playwright(spec)\n    if ok: break\n    prompt = repair_prompt(spec, errors)'),
          t('It turns an unreliable generator into a reliable pipeline because the compiler and test runner act as the oracle. The limit stops cost from running away, and anything still failing goes to a human.'),
        ],
      },
      {
        q: 'Does chain-of-thought prompting help in testing tasks?',
        a: [
          t('Asking the model to reason step by step can improve analysis tasks like root-cause triage or deriving boundary values. Many current models reason internally anyway. In tooling I usually ask for a short "reason" field in the structured output rather than long free text, because it is easier to log, review and evaluate.'),
        ],
      },
    ],
  },
  {
    title: '3. Embeddings and RAG',
    intro: 'Plan Week 8. RAG is the most common pattern in enterprise LLM apps, so you will be asked both to build and to test it.',
    items: [
      {
        q: 'What are embeddings? Give QE use cases.',
        a: [
          t('An embedding is a vector that represents the meaning of text. Similar meaning gives vectors that are close together (high cosine similarity).'),
          b('Detect duplicate or overlapping test cases in a large suite.'),
          b('Deduplicate defects before an agent files a new one.'),
          b('Cluster failure messages to find a common root cause.'),
          b('Semantic assertions: is the chatbot answer close in meaning to the expected answer?'),
        ],
      },
      {
        q: 'Explain the RAG pipeline end to end.',
        a: [
          b('Ingest: load documents (requirements, specs, test plans, knowledge docs).'),
          b('Chunk: split into pieces, ideally along natural boundaries such as headings or Q&A pairs.'),
          b('Embed and store: create vectors and store them with metadata in a vector store.'),
          b('Retrieve: embed the question, fetch top-k similar chunks, optionally filter by metadata and re-rank.'),
          b('Generate: answer using only the retrieved chunks, with citations, and refuse if nothing relevant is found.'),
        ],
      },
      {
        q: 'How do you choose a chunking strategy?',
        a: [
          t('Chunks must be big enough to hold a complete idea and small enough to stay specific. I start with structure-aware chunking (one Q&A pair, one API endpoint, one user story per chunk) and only fall back to fixed-size chunks with overlap for unstructured text. Then I measure retrieval hit rate on a labelled question set and adjust.'),
        ],
      },
      {
        q: 'What is hybrid search and re-ranking?',
        a: [
          t('Hybrid search combines keyword search (BM25) with vector search. Keyword search catches exact terms like error codes, IDs or method names that embeddings may blur. Re-ranking uses a second, more accurate model to reorder the top candidates before they go to the LLM.'),
        ],
      },
      {
        q: 'Your RAG chatbot gives wrong answers. How do you debug it?',
        a: [
          t('Separate retrieval from generation first.'),
          b('Was the right chunk retrieved? Check context recall and precision on a golden set. If not: chunking, embeddings, k, filters, hybrid search.'),
          b('Was the right chunk retrieved but the answer still wrong? That is a generation problem: prompt, model, faithfulness checks.'),
          b('Is the source itself outdated? That is an ingestion and freshness problem.'),
          t('Traces (Langfuse or similar) showing the retrieved chunks for each answer make this fast.'),
        ],
      },
      {
        q: 'RAG vs fine-tuning?',
        a: [
          t('RAG adds knowledge at query time and is easy to update, cite and secure per document. Fine-tuning changes model behaviour or style and is costly to keep current. For testing knowledge that changes every sprint (requirements, specs) RAG is the right default. Fine-tuning is for narrow, stable tasks where prompting is not enough.'),
        ],
      },
    ],
  },
  {
    title: '4. Agents and MCP',
    intro: 'Plan Week 10. You have used Playwright MCP; be ready to explain how MCP works and how you would build and secure a server.',
    items: [
      {
        q: 'What is an AI agent? How is it different from a single LLM call?',
        a: [
          t('An agent is an LLM in a loop with tools: it decides an action, calls a tool, observes the result and repeats until the goal is met or a limit is hit. A single call produces one answer and cannot act or check its work.'),
          c('while steps < MAX_STEPS:\n    action = llm.decide(goal, history, tools)\n    if action.type == "finish": break\n    result = tools[action.name](**action.args)\n    history.append((action, result))'),
        ],
      },
      {
        q: 'What is MCP (Model Context Protocol)?',
        a: [
          t('MCP is an open protocol that standardises how AI applications connect to tools and data. A host (KIRO, Claude Code, VS Code) runs an MCP client that talks to one or more MCP servers.'),
          b('Tools: actions the model can call, e.g. run_tests, create_defect.'),
          b('Resources: data the host can read, e.g. a test plan.'),
          b('Prompts: reusable prompt templates exposed by the server.'),
          b('Transports: stdio for local servers, Streamable HTTP for remote ones.'),
          t('Benefit: you write the integration once and every MCP-capable host can use it. Playwright MCP is an example; it exposes browser control through accessibility snapshots.'),
        ],
      },
      {
        q: 'How would you design a QE MCP server and keep it safe?',
        a: [
          b('Tools: run_tests(tag), list_failures(), summarize_trace(id), create_defect(...).'),
          b('Validate every input with a schema (zod). Allow-list commands and tags; never build shell commands from raw model input.'),
          b('Least privilege: read-only tokens where possible; separate write tools that need approval.'),
          b('Idempotency: create_defect checks for duplicates first.'),
          b('Audit log of every tool call with arguments and caller.'),
        ],
      },
      {
        q: 'How do you make agents reliable enough for CI?',
        a: [
          b('Hard limits on steps, time and cost per run.'),
          b('Human-in-the-loop approval before irreversible actions (filing defects, changing code).'),
          b('Dry-run mode and deterministic fallbacks when the model fails.'),
          b('Structured tool errors so the agent can recover instead of looping.'),
          b('Evals: task success rate, wrong tool calls, steps and cost on seeded scenarios, tracked over time.'),
        ],
      },
      {
        q: 'When would you use a multi-agent design?',
        a: [
          t('When the work has clearly different roles with different context and tools, for example Playwright\'s planner, generator and healer agents. Each agent has a focused prompt and the hand-off artefact (a Markdown test plan) is reviewable. I avoid multi-agent designs when one agent with good tools can do the job, because each extra agent adds cost, latency and failure points.'),
        ],
      },
      {
        q: 'What are Playwright Test Agents?',
        a: [
          t('Since Playwright 1.56, Playwright ships three agent definitions, added to a project with `npx playwright init-agents`: a planner that explores the app and writes a Markdown test plan, a generator that turns the plan into test files, and a healer that runs failing tests and proposes fixes. They run inside an agent host such as VS Code or Claude Code and should be regenerated after Playwright upgrades.'),
          t('My view: useful for bootstrapping coverage and for maintenance, but healer changes must be reviewed like any pull request, and generated tests still need to follow the team\'s POM and fixture conventions.'),
        ],
      },
    ],
  },
  {
    title: '5. AI for Test Automation',
    intro: 'Plan Weeks 7 and 11. Use your Axis Max Life KIRO and Playwright MCP work as examples.',
    items: [
      {
        q: 'Where does AI add real value across the test lifecycle?',
        a: [
          b('Analysis: review requirements for ambiguity and missing acceptance criteria.'),
          b('Design: draft scenarios using EP, BVA and decision tables from stories.'),
          b('Implementation: generate tests and page objects grounded in the real codebase.'),
          b('Execution: test impact analysis to run fewer, more relevant tests.'),
          b('Analysis of results: failure triage, flaky detection, defect drafting and deduplication.'),
          b('Maintenance: locator healing as reviewed suggestions.'),
          t('I prioritise by measured time saved and by risk. Triage and maintenance usually give the fastest ROI because they remove repetitive work without changing what is tested.'),
        ],
      },
      {
        q: 'How do you implement self-healing without hiding real bugs?',
        a: [
          b('Heal only locators, never assertions or expected values.'),
          b('Use stable inputs: ARIA snapshot and role-based locators.'),
          b('Accept a candidate only if it resolves to exactly one element and the step then succeeds.'),
          b('Mark every heal in the report and produce a patch or PR for review; do not change code silently.'),
          b('Track heal accuracy; if a page heals repeatedly, that is a signal to fix the page object or the app\'s accessibility.'),
        ],
      },
      {
        q: 'How would you build AI failure triage?',
        a: [
          t('Input: test name, error, stack, relevant log lines, and a short trace summary, with PII redacted. Output: a structured verdict (product bug, test bug, environment, flaky) with confidence and reason.'),
          b('Only run it on failures to control cost.'),
          b('Cluster similar failures with embeddings so one root cause gives one analysis.'),
          b('Measure accuracy against labelled history; feed engineer corrections back into the examples.'),
          b('Post a summary to the PR or Teams, link the trace, and draft (not auto-file) defects.'),
        ],
      },
      {
        q: 'How do you measure the quality of AI-generated tests?',
        a: [
          b('Compile rate and first-run pass rate.'),
          b('Review effort: minutes to accept, and % accepted without change.'),
          b('Assertion strength: does the test fail when the feature is broken (mutation or fault injection)?'),
          b('Convention compliance: uses POM and fixtures, no hard waits.'),
          b('Duplication against existing tests.'),
          t('A passing test that asserts nothing useful is worse than no test, so assertion strength matters most.'),
        ],
      },
      {
        q: 'How do you evaluate AI testing tools for an enterprise?',
        a: [
          t('Run the same set of real stories and failures through each tool and score them on a matrix:'),
          b('Output quality (the metrics above) on your own applications.'),
          b('Fit with the existing framework and CI.'),
          b('Data security: where data goes, retention, private deployment options, compliance.'),
          b('Cost per user and per run, and vendor lock-in.'),
          b('Team adoption: learning curve and review workflow.'),
          t('Then pilot with one or two teams, measure, and decide. This is how I would describe the KIRO, Kane CLI and Watermelon evaluation.'),
        ],
      },
      {
        q: 'What is test impact analysis and how can AI help?',
        a: [
          t('Test impact analysis selects the tests affected by a change instead of running the full suite. The reliable base is a mapping from tests to code (coverage data or static mapping of tests to page objects and services). AI helps with the cases mapping misses: reading the diff and the test descriptions to suggest extra tests and explain the selection. I always keep a periodic full run as a safety net.'),
        ],
      },
    ],
  },
  {
    title: '6. Testing LLM Applications and Evaluation',
    intro: 'Plan Week 9. This is where many automation leads are weakest, so strong answers stand out.',
    items: [
      {
        q: 'How is testing an LLM application different from testing traditional software?',
        a: [
          b('Non-deterministic output: the same input can give different valid answers.'),
          b('No single oracle: correctness is graded (relevant, faithful, safe), not equal or not equal.'),
          b('Behaviour changes when the prompt, model version or data changes, even if code does not.'),
          b('New risk classes: hallucination, prompt injection, bias, data leakage.'),
          t('So I add an evaluation layer: golden datasets, metrics with thresholds, LLM-as-judge with calibration, and continuous evaluation in CI and production.'),
        ],
      },
      {
        q: 'What evaluation techniques do you use, and when?',
        a: [
          b('Deterministic checks: format, schema, length, required or banned words, PII patterns. Cheap; use everywhere.'),
          b('Semantic similarity with embeddings: is the answer close in meaning to a reference?'),
          b('LLM-as-judge: a model grades against a rubric (faithfulness, relevance, tone). Flexible but must be calibrated.'),
          b('Human review: for building the golden set, calibrating judges and high-risk flows.'),
        ],
      },
      {
        q: 'Explain RAG evaluation metrics.',
        a: [
          b('Context precision: how much of the retrieved context is relevant.'),
          b('Context recall: whether the retrieved context contains what is needed to answer.'),
          b('Faithfulness: whether every claim in the answer is supported by the retrieved context.'),
          b('Answer relevancy: whether the answer addresses the question.'),
          t('Low recall points to retrieval problems; low faithfulness with good recall points to generation problems.'),
        ],
      },
      {
        q: 'How do you trust an LLM-as-judge?',
        a: [
          t('I calibrate it. I label a sample by hand, run the judge on the same sample and measure agreement. I use a clear rubric with examples, a stronger model than the one under test where possible, structured scores with a reason, and I re-check agreement whenever the judge prompt or model changes. Known biases include favouring longer answers and answers from the same model family.'),
        ],
      },
      {
        q: 'Compare DeepEval, Ragas and Promptfoo.',
        a: [
          b('DeepEval: pytest-style test cases with built-in metrics for RAG, agents and chat; fits teams that already write tests in code.'),
          b('Ragas: focused on RAG metrics and generating synthetic test sets.'),
          b('Promptfoo: YAML-configured prompt and model comparisons, assertions and red teaming, easy to run in CI. Open source (MIT) and part of OpenAI since 2026.'),
          t('I often combine them: DeepEval for the regression suite, Ragas for retrieval diagnostics, Promptfoo for prompt/model comparison and red teaming.'),
        ],
      },
      {
        q: 'How do you write a Playwright E2E test for a chatbot?',
        a: [
          t('Wait for the response to finish streaming, then assert on meaning and properties instead of exact text.'),
          c("expect.extend({\n  async toBeSemanticallySimilar(actual: string, expected: string, min = 0.8) {\n    const score = await cosine(await embed(actual), await embed(expected));\n    return { pass: score >= min, message: () => `similarity ${score.toFixed(2)} < ${min}` };\n  },\n});\n\nawait page.getByRole('textbox', { name: 'Ask' }).fill('What is a fixture?');\nawait page.getByRole('button', { name: 'Send' }).click();\nconst answer = page.getByTestId('bot-answer').last();\nawait expect(answer).toHaveAttribute('data-state', 'done', { timeout: 30_000 });\nawait expect(await answer.innerText()).toBeSemanticallySimilar(goldenAnswer);"),
          b('Also check: refusal for out-of-scope questions, no PII in responses, response time.'),
          b('For variable flows, run N times and assert the pass rate meets a threshold.'),
        ],
      },
      {
        q: 'How do you gate releases of an LLM feature?',
        a: [
          t('Every pull request that changes a prompt, model, retrieval config or data runs the evaluation suite. The build fails if a metric falls below its threshold or drops more than an agreed margin from the baseline. Safety checks (injection, PII, refusal) are hard gates. After release, sample production traffic for continuous evaluation and feed bad cases back into the golden set.'),
        ],
      },
    ],
  },
  {
    title: '7. AI Security, Privacy and Governance',
    intro: 'Plan Week 12. Essential for BFSI, and product companies increasingly ask it too.',
    items: [
      {
        q: 'What is prompt injection? Direct vs indirect?',
        a: [
          t('Prompt injection is input that makes the model ignore its instructions. Direct injection comes from the user ("ignore previous instructions..."). Indirect injection is hidden in content the model reads, such as a web page, document or email, which is especially dangerous for agents with tools.'),
          b('Test it: red-team suites (Promptfoo) plus planted instructions in documents and pages the system reads.'),
          b('Mitigate: least-privilege tools, human approval for actions, separating instructions from data, output filtering, monitoring.'),
        ],
      },
      {
        q: 'Name the main OWASP Top 10 risks for LLM applications that you test for.',
        a: [
          b('Prompt injection.'),
          b('Sensitive information disclosure.'),
          b('Supply chain risks (models, datasets, plugins).'),
          b('Data and model poisoning.'),
          b('Improper output handling (e.g. model output executed or rendered unsafely).'),
          b('Excessive agency (agents with too many permissions).'),
          b('System prompt leakage, vector and embedding weaknesses, misinformation, unbounded consumption (cost and denial of service).'),
          t('Source: OWASP Top 10 for LLM Applications 2025 (genai.owasp.org).'),
        ],
      },
      {
        q: 'How do you protect customer data when using LLMs in testing?',
        a: [
          b('Use synthetic or masked test data by default.'),
          b('Redact PII from logs, errors and screenshots before any model call (e.g. Microsoft Presidio).'),
          b('Use private endpoints in your own cloud tenancy and region, or local models for sensitive flows.'),
          b('Check provider data retention and training terms; get security and legal sign-off.'),
          b('Log prompts and responses securely for audit, with access control.'),
          t('In India this ties to the DPDP Act and sector rules from regulators such as IRDAI and RBI, so I involve the compliance team early.'),
        ],
      },
      {
        q: 'What governance would you put around AI-generated test code?',
        a: [
          b('Generated code goes through the same pull request review and CI as human code.'),
          b('Label AI-generated or AI-healed changes so their quality can be tracked.'),
          b('Approved tools and models list; no customer data in unapproved tools.'),
          b('Metrics reviewed monthly: acceptance rate, defects escaped, cost.'),
        ],
      },
      {
        q: 'What is "unbounded consumption" and how do you test for it?',
        a: [
          t('It is when a user or a looping agent drives up token usage, cost or load. I test with very long inputs, repeated requests and agent loops, and verify rate limits, max tokens, step limits and budget alerts all work.'),
        ],
      },
    ],
  },
  {
    title: '8. Architecture and System Design Scenarios',
    intro: 'Plan Weeks 12 and 13. Practise each as a 45-minute whiteboard discussion.',
    items: [
      {
        q: 'Design an enterprise AI-QE platform for 20 teams.',
        a: [
          b('Clients: IDE (KIRO, Copilot), CI pipelines, chat (Teams).'),
          b('Integration layer: MCP servers for test execution, test management (Jira/Xray), defects, repos.'),
          b('Services: test generation, triage, healing, impact analysis, each with versioned prompts.'),
          b('Model gateway: one entry point for all model calls with routing, fallbacks, caching, quotas, PII redaction and logging.'),
          b('Knowledge layer: RAG index per team over requirements, specs, test assets.'),
          b('Evaluation and observability: golden sets per service, eval gates, traces, cost per team.'),
          b('Governance: approved models, data classification, audit, human approval for writes.'),
          t('Roll out with one pilot team, measure, then scale with a shared core and team-specific configuration.'),
        ],
      },
      {
        q: 'How do you control LLM cost at scale?',
        a: [
          b('Run AI only where needed (e.g. triage only on failures).'),
          b('Route simple tasks to small models and hard tasks to large ones.'),
          b('Cache responses and reuse embeddings; batch where possible.'),
          b('Trim context: retrieval and summaries instead of whole files.'),
          b('Per-team quotas and dashboards; alerts on spikes.'),
        ],
      },
      {
        q: 'Build vs buy for AI testing tools?',
        a: [
          t('Buy when a tool covers the need, meets security requirements and the cost is lower than building and maintaining. Build thin layers where you need deep integration with your framework, data control or a capability no vendor offers. In practice: buy IDE assistants and agent hosts, build MCP servers, evals and the model gateway that connect them to your systems. Avoid lock-in by keeping prompts, eval sets and integrations in your own repos.'),
        ],
      },
      {
        q: 'How would you design failure triage for 10,000 results a day?',
        a: [
          b('Ingest results from CI into a queue; only failures go to triage.'),
          b('Normalise and redact; cluster by error signature and embeddings.'),
          b('Analyse one representative per cluster with a small model; escalate low-confidence cases to a larger model or a human.'),
          b('Store verdicts and engineer corrections; use corrections as examples and to measure accuracy.'),
          b('Publish per-team summaries and draft defects; dashboards for flaky trends.'),
        ],
      },
      {
        q: 'How would you test an agent that files insurance claims for customers?',
        a: [
          b('Functional: scenario suites per claim type with expected tool calls and final state.'),
          b('Agent evals: task success, wrong or extra tool calls, steps, cost.'),
          b('Safety: injection via uploaded documents, excessive agency, PII leakage, refusals.'),
          b('Controls: human approval above thresholds, audit trail of every decision.'),
          b('Production: sampled continuous evaluation, monitoring, rollback plan.'),
        ],
      },
    ],
  },
  {
    title: '9. Strategy and Leadership',
    intro: 'Plan Week 13. Product companies want architects who can also set direction.',
    items: [
      {
        q: 'Describe an AI-in-QE maturity model.',
        a: [
          b('Level 1, assisted: individuals use AI assistants for code and test ideas.'),
          b('Level 2, integrated: shared prompts and tools in the framework; generation and triage in CI with review.'),
          b('Level 3, measured: eval sets, cost and accuracy dashboards, governance.'),
          b('Level 4, autonomous with oversight: agents plan, generate, run, triage and propose fixes; humans approve.'),
          t('Each level needs measurable exit criteria before moving on.'),
        ],
      },
      {
        q: 'How do you prove ROI for AI in testing?',
        a: [
          t('Baseline first, then measure the same metrics after adoption, and include costs.'),
          b('Time: authoring time per test, time to triage a failure, maintenance hours per sprint.'),
          b('Quality: in-sprint automation %, escaped defects, flaky rate.'),
          b('Cost: tool licences, model usage, review time added.'),
          t('Example framing: "Triage went from X minutes to Y per failure across Z failures a month, saving N hours for a model cost of M."'),
        ],
      },
      {
        q: 'How do you drive AI adoption in a team that resists it?',
        a: [
          b('Start with a pain the team already feels (triage, flaky tests), not with the tool.'),
          b('Pilot with volunteers and share real before/after numbers.'),
          b('Keep humans in control: review of all generated output.'),
          b('Train with hands-on sessions and shared prompt libraries.'),
          b('Address job fears openly: the goal is moving people to higher-value work like test design and evaluation.'),
        ],
      },
      {
        q: 'What skills should an automation team build for the next two years?',
        a: [
          b('Prompting and grounding AI in the codebase.'),
          b('Reviewing AI output critically.'),
          b('Evaluation of LLM features (datasets, metrics, judges).'),
          b('AI security testing.'),
          b('Building integrations: MCP servers, CI gates.'),
          t('Core test design and framework skills remain the foundation, because AI output is only as good as the reviewer.'),
        ],
      },
      {
        q: 'What are the risks of AI in testing, and how do you manage them?',
        a: [
          b('False confidence from weak generated assertions: measure assertion strength.'),
          b('Healing that hides bugs: heal locators only, review every heal.'),
          b('Data leakage: redaction, approved models, private endpoints.'),
          b('Cost overruns: quotas, monitoring.'),
          b('Skill erosion: keep engineers designing tests and reviewing, not only prompting.'),
        ],
      },
    ],
  },
];

function buildDocument(): Document {
  const children: (Paragraph | Table)[] = [];
  children.push(
    ...title(
      'AI in Testing & Testing AI - Interview Questions',
      'For AI Automation Architect / AI-QE Lead roles. Grouped by topic and mapped to the 3-month learning plan.'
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
    'Answer with something you built: "In my triage bot I measured..." beats a definition.',
    'Always mention how you measure: accuracy, pass rate, cost, agreement with humans.',
    'Name the trade-off in every design answer: quality vs cost vs latency vs risk.',
    'For BFSI interviews, raise data privacy before they ask.',
    'Keep your numbers from Axis Max Life ready and consistent across rounds.',
  ].forEach((tip) => children.push(bullet(tip)));
  children.push(
    p(`Total questions: ${n}. Tool facts reflect December 2026; re-check versions before interviews.`, {
      italics: true,
      color: '777777',
    })
  );
  return new Document({
    creator: 'Kiro',
    title: 'AI in Testing & Testing AI - Interview Questions',
    sections: [
      {
        properties: {},
        footers: { default: pageNumberFooter('AI in Testing & Testing AI - Interview Questions') },
        children,
      },
    ],
  });
}

async function main(): Promise<void> {
  const buffer = await Packer.toBuffer(buildDocument());
  const outPath = path.resolve(process.cwd(), 'knowledge-repo', 'AI in Testing & Testing AI - Interview Questions.docx');
  fs.writeFileSync(outPath, buffer);
  const total = sections.reduce((a, s) => a + s.items.length, 0);
  console.log('Wrote:', outPath, 'Sections:', sections.length, 'Questions:', total, 'Bytes:', buffer.length);
}

main().catch((err) => {
  console.error('ERROR:', err);
  process.exit(1);
});
