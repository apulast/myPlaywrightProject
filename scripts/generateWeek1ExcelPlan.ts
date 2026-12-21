/**
 * Generates the Week 1 (Git and GitHub enablement) day-by-day, step-by-step Excel plan
 * from the AI Automation Architect 3-month learning plan. Does not touch the Word plan.
 *
 * Output: knowledge-repo/AI_ArchitectLearningPlan/Week 1 - Git and GitHub Enablement - Daily Plan.xlsx
 * Run:    npx ts-node scripts/generateWeek1ExcelPlan.ts
 */
import ExcelJS from 'exceljs';
import * as fs from 'fs';
import * as path from 'path';

type BlockName = 'Learn' | 'Build' | 'Drill';
interface Step {
  block: BlockName;
  min: number;
  topic: string;
  task: string;
  cmd?: string;
  link?: string;
  check: string;
}
interface Day {
  day: number;
  theme: string;
  goal: string;
  steps: Step[];
}

const START_DATE = new Date(Date.UTC(2026, 11, 21)); // Monday 21 Dec 2026; editable in the workbook
const BLOCK_MINUTES: Record<BlockName, number> = { Learn: 25, Build: 75, Drill: 20 };
const GIT_DOC = 'Git and CICD Integrations.docx';
const ARCH_DOC = 'Test Architecture - Framework, Git, Docker & Cloud - Interview Questions.docx';

const L = (min: number, topic: string, task: string, check: string, link?: string): Step => ({ block: 'Learn', min, topic, task, check, link });
const B = (min: number, topic: string, task: string, cmd: string | undefined, check: string, link?: string): Step => ({ block: 'Build', min, topic, task, cmd, check, link });
const D = (min: number, topic: string, task: string, check: string): Step => ({ block: 'Drill', min, topic, task, check });
const explain = (topic: string) =>
  D(2, 'Explain aloud', `Explain "${topic}" in 2 minutes without notes. Record it on your phone and listen once.`, 'Recording done; one gap noted');
const q = (doc: string, question: string) =>
  D(6, 'Interview question', `Answer aloud: ${question} (${doc}). Then read the doc answer and note what you missed.`, 'Answered; gaps written in Drill Questions sheet');

const days: Day[] = [
  {
    day: 1,
    theme: 'Install Git, first commit and first push',
    goal: 'The framework is on GitHub with no secrets or personal files in it.',
    steps: [
      L(15, 'Git mental model', 'Read Pro Git 1.3 "What is Git?" and 2.2 "Recording Changes". Focus on: working tree, staging area, commit, branch, HEAD, remote.', 'You can draw the 3 areas and the arrows for add, commit, push', 'https://git-scm.com/book/en/v2/Getting-Started-What-is-Git%3F'),
      L(10, 'Notes', 'Create docs/learning/week1-notes.md and write 5 lines in your own words: what each area holds and what add, commit and push move.', '5 lines written'),
      B(10, 'Install tools', 'Install Git, GitHub CLI and gitleaks. Close and reopen the terminal, then check versions.', 'winget install --id Git.Git -e\nwinget install --id GitHub.cli -e\nwinget install --id Gitleaks.Gitleaks -e\ngit --version; gh --version; gitleaks version', 'All three versions print'),
      B(10, 'Configure identity', 'Set your name and email, default branch name, Windows line endings, and log in to GitHub.', 'git config --global user.name "Abhishek Pulast"\ngit config --global user.email "<your GitHub email>"\ngit config --global init.defaultBranch main\ngit config --global core.autocrlf true\ngh auth login\ngh auth status', 'gh auth status shows you are logged in'),
      B(15, 'Init and ignore rules', 'Initialise the repo. Plan a PUBLIC repo: on GitHub Free, rulesets (Day 5) only work on public repos. Keep personal notes local by adding knowledge-repo/ to .gitignore (the Week 8 Interview Coach reads it from disk). Also add Word lock files and Playwright auth state. See "Files to Create" sheet.', 'git init\n# edit .gitignore (see Files to Create)\ngit check-ignore -v .env knowledge-repo node_modules', 'Each path prints the .gitignore rule that ignores it'),
      B(15, 'Stage, scan, first commit', 'Stage everything, review the list, scan exactly what will be committed for secrets, then commit.', 'git add .\ngit status\ngitleaks git --pre-commit --staged --verbose\ngit commit -m "chore: initial commit of Playwright framework"\ngit log --oneline', 'No .env, node_modules, reports or logs staged; gitleaks reports no leaks; 1 commit'),
      B(15, 'Create repo and push', 'Create the GitHub repo from the local folder and push in one step. Open it in the browser and check the file list.', 'gh repo create myPlaywrightProject --public --source . --remote origin --push\ngit remote -v\ngh repo view --web', 'Code visible on GitHub; no .env or knowledge-repo folder'),
      B(10, 'Commit notes', 'Commit and push your notes. From now on, every session ends with a commit and push.', 'git add docs/learning/week1-notes.md\ngit commit -m "docs: add week 1 day 1 notes"\ngit push', '2 commits on GitHub'),
      explain('what happens between git add, git commit and git push'),
      q(GIT_DOC, 'Q1. What is Git, and why is it used in automation projects?'),
      q(GIT_DOC, 'Q3. Explain the Git workflow from local development to remote repository.'),
      q(GIT_DOC, 'Q37. What is .gitignore and why is it critical in automation projects?'),
    ],
  },
  {
    day: 2,
    theme: 'Branches, pull requests, merge vs rebase vs squash, conflicts',
    goal: 'You can choose between merge, rebase and squash and resolve a conflict calmly.',
    steps: [
      L(15, 'Branching and integrating', 'Read Pro Git 3.2 "Basic Branching and Merging" and 3.6 "Rebasing" (including "The Perils of Rebasing").', 'You can explain fast-forward vs three-way merge', 'https://git-scm.com/book/en/v2/Git-Branching-Basic-Branching-and-Merging'),
      L(10, 'Notes', 'Add 5 lines: when to merge, when to rebase, when to squash, and the one rule (never rebase shared branches).', '5 lines written'),
      B(15, 'Feature branch', 'Create a branch, add a JSDoc comment to the login method in src/pages/LoginPage.ts, stage it hunk by hunk, commit and push.', 'git switch -c feature/login-jsdoc\ngit add -p\ngit commit -m "docs: describe LoginPage login flow"\ngit push -u origin feature/login-jsdoc', 'Branch visible on GitHub'),
      B(15, 'PR and squash merge', 'Open a pull request, read the diff as a reviewer would, squash-merge it and update local main.', 'gh pr create --fill --base main\ngh pr diff\ngh pr merge --squash --delete-branch\ngit switch main\ngit pull', 'main has one new commit; feature branch deleted'),
      B(20, 'Merge vs rebase vs squash lab', 'In a SCRATCH repo (never in the real one), build the same history three times and compare graphs. Commands for the setup are in the Commands sheet (Day 2).', 'git log --oneline --graph --all\ngit merge feature\ngit reset --hard ORIG_HEAD      # scratch repo only\ngit rebase main\ngit merge --squash feature', 'Three graphs captured in your notes'),
      B(20, 'Conflict lab', 'In the scratch repo, create the same file with different text on two branches, merge, and resolve in the VS Code merge editor. Repeat once and abort instead.', 'git merge c2\ncode c.txt\ngit add c.txt\ngit commit\ngit merge --abort', 'One conflict resolved, one merge aborted cleanly'),
      B(5, 'Commit notes', 'Commit and push today\'s notes (direct push is still allowed until Day 5).', 'git add docs/learning/week1-notes.md\ngit commit -m "docs: day 2 notes"\ngit push', 'Notes on GitHub'),
      explain('merge vs rebase vs squash, and which one you would mandate for a test team'),
      q(GIT_DOC, 'Q6. What is the difference between merge and rebase?'),
      q(GIT_DOC, 'Q7. What is a merge conflict, and how do you resolve it?'),
      q(ARCH_DOC, 'Q1. Merge, rebase or squash: which do you use and why?'),
    ],
  },
  {
    day: 3,
    theme: 'Recovery: revert, reset, reflog, stash, cherry-pick, bisect',
    goal: 'You can undo anything safely and find the commit that broke a test.',
    steps: [
      L(15, 'Undoing changes', 'Read Pro Git 7.7 "Reset Demystified" and the bisect part of 7.10 "Debugging with Git".', 'You can explain reset --soft, --mixed and --hard', 'https://git-scm.com/book/en/v2/Git-Tools-Reset-Demystified'),
      L(10, 'Notes', 'Add 5 lines: revert vs reset, why reflog is your safety net, when to cherry-pick.', '5 lines written'),
      B(15, 'Revert vs reset', 'In the scratch repo, try each and run git status after each one. Write what happened in a small table in your notes.', 'git revert HEAD\ngit reset --soft HEAD~1\ngit reset --mixed HEAD~1\ngit status', 'Table: command, history change, where the changes went'),
      B(15, 'Recover a lost commit', 'Scratch repo only: throw away 2 commits, then get them back with reflog.', 'git reset --hard HEAD~2      # scratch repo only\ngit reflog\ngit branch recovered <sha>\ngit log --oneline recovered', 'Both commits are back on the recovered branch'),
      B(10, 'Stash and cherry-pick', 'Park unfinished work, bring it back, and copy one commit from another branch.', 'git stash push -m "wip"\ngit stash list\ngit stash pop\ngit cherry-pick <sha>', 'Stash restored; picked commit appears on current branch'),
      B(30, 'Bisect a broken test', 'Real repo, throwaway branch: make 10 small commits (comments in src/utils/Helpers.ts). In commit 6, change the login button locator in LoginPage.ts from #login-button to #login-btn. Let bisect find it automatically, then delete the branch.', 'git switch -c lab/bisect\n# ...10 commits...\ngit bisect start\ngit bisect bad HEAD\ngit bisect good main\ngit bisect run npx playwright test tests/login.spec.ts --project=chromium\ngit bisect reset\ngit switch main\ngit branch -D lab/bisect', 'Bisect names commit 6 after about 4 test runs'),
      B(5, 'Commit notes', 'Write down how many runs bisect needed. This is a strong interview story.', 'git add docs/learning/week1-notes.md\ngit commit -m "docs: day 3 notes"\ngit push', 'Notes on GitHub'),
      explain('how you find the commit that broke a test among the last 50 commits'),
      q(GIT_DOC, 'Q10. How do you revert or recover a bad commit in Git?'),
      q(GIT_DOC, 'Q38. What is cherry-pick and when would you use it in automation?'),
      q(ARCH_DOC, 'Q4. A test started failing sometime in the last 50 commits. How do you find the cause quickly?'),
    ],
  },
  {
    day: 4,
    theme: 'Commit guardrails: husky, lint-staged, commitlint, gitleaks',
    goal: 'Bad code, bad commit messages and secrets are blocked before they leave your machine.',
    steps: [
      L(15, 'Hooks and commit conventions', 'Read the husky "Get started" page and the Conventional Commits summary (types: feat, fix, docs, chore, test, ci, refactor).', 'You can list 6 commit types', 'https://www.conventionalcommits.org/en/v1.0.0/'),
      L(10, 'Notes', 'Add 5 lines: why local hooks are not enough (anyone can use --no-verify), so CI and GitHub checks must repeat them.', '5 lines written'),
      B(10, 'Install husky', 'Create a branch and install husky and lint-staged. husky init adds a "prepare" script and .husky/pre-commit.', 'git switch -c chore/commit-hooks\nnpm install --save-dev husky lint-staged\nnpx husky init', '.husky/pre-commit exists; package.json has "prepare": "husky"'),
      B(20, 'Pre-commit: lint and type-check', 'Replace the contents of .husky/pre-commit: husky init puts "npm test" there, which would run the whole suite on every commit. Add the lint-staged block to package.json (Files to Create). Test with a deliberate type error.', '# .husky/pre-commit -> see Files to Create\n# test: add  const n: number = "x";  to a .ts file\ngit add .\ngit commit -m "test: hook check"', 'Commit is blocked by tsc; after fixing, commit passes'),
      B(15, 'commitlint', 'Install commitlint, add the config and a commit-msg hook. Try a bad and a good message.', 'npm install --save-dev @commitlint/cli @commitlint/config-conventional\n# create commitlint.config.js and .husky/commit-msg (Files to Create)\ngit commit -m "fixed stuff"\ngit commit -m "chore: add commitlint"', '"fixed stuff" rejected; "chore: ..." accepted'),
      B(20, 'Secret scan on commit', 'Add the gitleaks line to .husky/pre-commit. Prove it works with a fake token, then clean up. Note: teammates need gitleaks installed, which is why Day 5 also turns on GitHub push protection.', '"GITHUB_TOKEN=ghp_" + -join ((48..57)+(65..90)+(97..122) | Get-Random -Count 36 | % {[char]$_}) | Set-Content leak-test.txt\ngit add leak-test.txt\ngit commit -m "test: leak"\ngit restore --staged leak-test.txt\nRemove-Item leak-test.txt', 'Commit blocked by gitleaks; fake file removed'),
      B(10, 'PR and merge', 'Push the branch, open a PR, squash-merge, pull main. Commit notes.', 'git push -u origin chore/commit-hooks\ngh pr create --fill\ngh pr merge --squash --delete-branch\ngit switch main; git pull', 'Hooks are on main'),
      explain('why you need both local hooks and server-side checks'),
      q(GIT_DOC, 'Q39. How do you enforce code quality in Git? Pre-commit hooks / linting?'),
      q(GIT_DOC, 'Q45. How do you prevent secrets from leaking in Git history?'),
      q(ARCH_DOC, 'Q6. Someone committed a password to the test repo. What do you do?'),
    ],
  },
  {
    day: 5,
    theme: 'Repository governance: rulesets, CODEOWNERS, PR template, Dependabot',
    goal: 'main cannot be changed without a PR, and every PR follows the team template.',
    steps: [
      L(15, 'GitHub guardrails', 'Read "About rulesets" and "About code owners" on GitHub Docs.', 'You can explain rulesets vs classic branch protection', 'https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-rulesets/about-rulesets'),
      L(10, 'Notes', 'Add 5 lines: what each guardrail prevents (direct push, force push, unreviewed change, outdated dependency, leaked secret).', '5 lines written'),
      B(20, 'Ruleset for main', 'GitHub > Settings > Rules > Rulesets > New branch ruleset "protect-main", Active, target the default branch. Enable: restrict deletions, block force pushes, require linear history, require a pull request (0 approvals because you work alone; a team would use 1 or 2). Status checks are added on Day 6. In Settings > General, allow squash merging only and auto-delete head branches.', undefined, 'Ruleset shows as Active', 'https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-rulesets/creating-rulesets-for-a-repository'),
      B(10, 'Secret scanning on GitHub', 'Settings > Code security (Advanced Security): turn on secret scanning and push protection. They are free for public repositories.', undefined, 'Both show Enabled'),
      B(15, 'CODEOWNERS and PR template', 'On a new branch, add .github/CODEOWNERS and .github/pull_request_template.md (Files to Create). Replace <github-username> with yours.', 'git switch -c chore/repo-governance', 'Both files created'),
      B(15, 'Dependabot', 'Add .github/dependabot.yml for npm (Playwright packages grouped) and GitHub Actions updates (Files to Create).', undefined, 'File created'),
      B(10, 'Prove main is protected', 'Try a direct push to main, see it rejected, undo the local commit. Then push your branch, open the PR and merge it.', 'git switch main\ngit commit --allow-empty -m "test: direct push"\ngit push        # expect rejection\ngit reset --soft HEAD~1\ngit switch chore/repo-governance\ngit push -u origin chore/repo-governance\ngh pr create --fill\ngh pr merge --squash --delete-branch', 'Direct push rejected; PR merged; PR body shows your template'),
      B(5, 'Notes', 'Commit notes through a PR now that main is protected.', 'git switch -c docs/day5-notes\ngit add docs/learning/week1-notes.md\ngit commit -m "docs: day 5 notes"\ngit push -u origin docs/day5-notes\ngh pr create --fill\ngh pr merge --squash --delete-branch', 'Notes merged via PR'),
      explain('how you would protect main for a team of 15 automation engineers'),
      q(GIT_DOC, 'Q15. What is a pull request, and what happens during code review?'),
      q(GIT_DOC, 'Q16. How do you protect the main or master branch?'),
      q(ARCH_DOC, 'Q5. What guardrails do you put on an automation repository?'),
    ],
  },
  {
    day: 6,
    theme: 'First CI run: GitHub Actions smoke pipeline (+ Azure DevOps equivalent)',
    goal: 'Every PR runs the smoke suite, publishes a report, and cannot merge if it fails.',
    steps: [
      L(15, 'CI building blocks', 'Read Playwright "CI getting started". Learn the GitHub Actions terms: workflow, trigger, job, step, runner, artifact, cache, secret.', 'You can map each term to the Azure Pipelines term (trigger, stage, job, task)', 'https://playwright.dev/docs/ci-intro'),
      L(10, 'Notes', 'Add 5 lines comparing GitHub Actions and Azure Pipelines.', '5 lines written'),
      B(10, 'Repository secrets', 'ConfigManager reads credentials from environment variables, so CI needs them. The SauceDemo values are public, but practise the real pattern.', 'gh secret set STANDARD_USER --body standard_user\ngh secret set STANDARD_PASSWORD --body secret_sauce\ngh secret set LOCKED_OUT_USER --body locked_out_user\ngh secret set LOCKED_OUT_PASSWORD --body secret_sauce\ngh secret list', '4 secrets listed'),
      B(25, 'Smoke workflow', 'On a branch, create .github/workflows/smoke.yml (Files to Create): checkout, Node 24 with npm cache, npm ci, install Chromium, run @smoke, upload the HTML report even on failure.', 'git switch -c ci/smoke-workflow', 'Workflow file committed'),
      B(15, 'Run and fix', 'Push, open a PR, watch the run, read logs if it fails, download the report.', 'git push -u origin ci/smoke-workflow\ngh pr create --fill\ngh run watch\ngh run view --log-failed\ngh run download', 'Green run; report artifact downloaded and opened'),
      B(15, 'Make the check required', 'Edit the protect-main ruleset: require status checks to pass, add the "smoke" check. Merge the PR once green.', 'gh pr merge --squash --delete-branch', 'PR shows "smoke" as a required check'),
      B(10, 'Azure DevOps version', 'Write azure-pipelines.yml (Files to Create) without running it. Note 3 differences, e.g. secrets must be mapped to env explicitly, the PublishTestResults task, and PR triggers on Azure Repos come from branch policies.', undefined, 'File written; 3 differences in notes'),
      explain('what happens from git push to a test report on the PR'),
      q(GIT_DOC, 'Q20. Why should automation tests run in CI pipelines?'),
      q(GIT_DOC, 'Q23. How do you connect a Git repository to a CI/CD pipeline?'),
      q(GIT_DOC, 'Q28. How do you manage secrets like passwords, tokens, and API keys?'),
    ],
  },
  {
    day: 7,
    theme: 'Review: Git standards one-pager, release tag, demo',
    goal: 'A Git standards document you could hand to a team, and a recorded demo.',
    steps: [
      L(15, 'Revise', 'Re-read your week notes and Section 1 of the Test Architecture Q&A doc. Mark anything you still cannot explain.', 'List of weak spots'),
      L(10, 'Week summary', 'Rewrite your notes into a 5-line summary of the week.', 'Summary written'),
      B(35, 'Git standards one-pager', 'Write docs/standards/git-standards.md using the outline in Files to Create: branching, naming, commit format, PR rules, review checklist, hooks, secrets, CI checks, tags.', 'git switch -c docs/git-standards', 'Document covers every outline heading'),
      B(10, 'README', 'Add a "Contributing" section to README.md that links to the standards and lists the hooks a new joiner must install (gitleaks).', undefined, 'README updated'),
      B(10, 'PR and release tag', 'Merge through a PR, then tag the week. Tags are not blocked by the branch ruleset.', 'git push -u origin docs/git-standards\ngh pr create --fill\ngh pr merge --squash --delete-branch\ngit switch main; git pull\ngit tag -a v0.1.0 -m "Week 1: Git enablement"\ngit push origin v0.1.0', 'v0.1.0 visible under Releases/Tags'),
      B(15, 'Record a 3-minute demo', 'Show: direct push to main rejected, pre-commit blocking a type error and a fake secret, a PR with the green required smoke check.', undefined, 'Video saved'),
      B(5, 'Close the week', 'Fill in the Daily Log sheet and tick the Week 1 "Done when" items on the Overview sheet.', undefined, 'Tracker complete'),
      explain('how you would set up Git for a team of 15 automation engineers'),
      q(ARCH_DOC, 'Q2. Which branching strategy do you recommend for test automation code?'),
      q(ARCH_DOC, 'Q3. Should automated tests live in the application repository or a separate one?'),
      q(GIT_DOC, 'Q12. How do multiple automation engineers work on the same Git repository?'),
    ],
  },
];

// Files the plan asks you to create, with ready-to-use content.
const files: [number, string, string, string][] = [
  [1, '.gitignore (append)', 'Keep personal docs, Word lock files and auth state out of Git.', '# Personal knowledge docs stay local (read by the Interview Coach from disk)\nknowledge-repo/\n# Office lock files\n~$*\n# Playwright auth state (Week 2)\n.auth/'],
  [1, 'docs/learning/week1-notes.md', 'Your daily notes (5 lines per day).', '# Week 1 notes: Git and GitHub enablement\n\n## Day 1\n1.\n2.\n3.\n4.\n5.\n\n## Day 2\n...'],
  [4, '.husky/pre-commit', 'Replace the "npm test" line that husky init creates.', 'npx lint-staged\nnpx tsc --noEmit\ngitleaks git --pre-commit --staged --redact --verbose'],
  [4, 'package.json (add block)', 'lint-staged runs only on staged files.', '"lint-staged": {\n  "*.ts": ["eslint --fix", "prettier --write"],\n  "*.{json,md}": ["prettier --write"]\n}'],
  [4, 'commitlint.config.js', 'Conventional commit rules.', "module.exports = { extends: ['@commitlint/config-conventional'] };"],
  [4, '.husky/commit-msg', 'Checks every commit message.', 'npx --no -- commitlint --edit $1'],
  [5, '.github/CODEOWNERS', 'Who must review framework-core changes. Replace <github-username>.', '# Framework core changes need the framework owner\n/playwright.config.ts   @<github-username>\n/src/config/            @<github-username>\n/src/fixtures/          @<github-username>\n/src/pages/             @<github-username>\n/.github/               @<github-username>'],
  [5, '.github/pull_request_template.md', 'Pre-filled PR description.', '## What changed\n\n## Why\n\n## Test evidence\n- [ ] Ran locally: npx playwright test <files> (paste the summary)\n- [ ] Report or trace link attached for UI changes\n\n## Checklist\n- [ ] Locators live in page objects, not in tests\n- [ ] No waitForTimeout or hard waits\n- [ ] Tags added (@smoke / @regression)\n- [ ] No secrets or real customer data'],
  [5, '.github/dependabot.yml', 'Weekly dependency PRs; Playwright packages grouped together.', "version: 2\nupdates:\n  - package-ecosystem: npm\n    directory: /\n    schedule:\n      interval: weekly\n    groups:\n      playwright:\n        patterns: ['@playwright/*', 'playwright*', 'allure-playwright']\n  - package-ecosystem: github-actions\n    directory: /\n    schedule:\n      interval: weekly"],
  [6, '.github/workflows/smoke.yml', 'Smoke run on every PR and push to main. Dependabot will propose newer action versions.', "name: smoke\non:\n  pull_request:\n  push:\n    branches: [main]\n  workflow_dispatch:\n\njobs:\n  smoke:\n    runs-on: ubuntu-latest\n    timeout-minutes: 20\n    env:\n      CI: 'true'\n      STANDARD_USER: ${{ secrets.STANDARD_USER }}\n      STANDARD_PASSWORD: ${{ secrets.STANDARD_PASSWORD }}\n      LOCKED_OUT_USER: ${{ secrets.LOCKED_OUT_USER }}\n      LOCKED_OUT_PASSWORD: ${{ secrets.LOCKED_OUT_PASSWORD }}\n    steps:\n      - uses: actions/checkout@v4\n      - uses: actions/setup-node@v4\n        with:\n          node-version: 24\n          cache: npm\n      - run: npm ci\n      - run: npx playwright install --with-deps chromium\n      - run: npm run test:smoke -- --project=chromium\n      - uses: actions/upload-artifact@v4\n        if: always()\n        with:\n          name: playwright-report\n          path: playwright-report/\n          retention-days: 7"],
  [6, 'azure-pipelines.yml', 'Azure DevOps equivalent (write only; not run this week).', "trigger:\n  branches:\n    include: [main]\npr:\n  branches:\n    include: [main]   # GitHub repos only; Azure Repos use branch policies\n\npool:\n  vmImage: ubuntu-latest\n\nvariables:\n  CI: 'true'\n\nsteps:\n  - task: NodeTool@0\n    inputs:\n      versionSpec: '24.x'\n  - script: npm ci\n  - script: npx playwright install --with-deps chromium\n  - script: npm run test:smoke -- --project=chromium\n    env:   # secret variables must be mapped explicitly\n      STANDARD_USER: $(STANDARD_USER)\n      STANDARD_PASSWORD: $(STANDARD_PASSWORD)\n      LOCKED_OUT_USER: $(LOCKED_OUT_USER)\n      LOCKED_OUT_PASSWORD: $(LOCKED_OUT_PASSWORD)\n  - task: PublishTestResults@2\n    condition: always()\n    inputs:\n      testResultsFormat: JUnit\n      testResultsFiles: test-results/junit-results.xml\n  - task: PublishPipelineArtifact@1\n    condition: always()\n    inputs:\n      targetPath: playwright-report\n      artifact: playwright-report"],
  [7, 'docs/standards/git-standards.md', 'Outline for your one-pager.', '# Git standards for automation teams\n1. Branching: trunk-based, short-lived branches, protected main\n2. Branch names: feature/, fix/, chore/, docs/, ci/\n3. Commit format: Conventional Commits (enforced by commitlint)\n4. Pull requests: template, size limit, squash merge, required checks\n5. Review checklist: POM used, no hard waits, tags, evidence attached\n6. Local hooks: lint-staged, tsc, gitleaks (how to install)\n7. Secrets: env vars + CI secrets only; what to do after a leak\n8. CI: smoke required on every PR; nightly regression\n9. Releases: tags (vX.Y.Z) for framework versions\n10. Recovery: revert on main, never force-push shared branches'],
];

// Extra commands referenced from steps (scratch-repo setup etc.).
const commands: [number, string, string, string][] = [
  [1, 'Setup', 'git config --global --list', 'Show your global Git settings'],
  [1, 'Basics', 'git status', 'What is changed, staged, untracked'],
  [1, 'Basics', 'git add <path>  /  git add .', 'Stage changes'],
  [1, 'Basics', 'git commit -m "type: message"', 'Record staged changes'],
  [1, 'Basics', 'git log --oneline --graph --all', 'Compact history with branches'],
  [1, 'Remote', 'git remote -v  /  git push  /  git pull', 'Inspect, send and receive changes'],
  [1, 'Safety', 'git check-ignore -v <path>', 'Show which .gitignore rule ignores a path'],
  [1, 'Safety', 'gitleaks git --pre-commit --staged --verbose', 'Scan staged changes for secrets'],
  [2, 'Scratch repo setup', 'mkdir $env:TEMP\\git-lab; Set-Location $env:TEMP\\git-lab; git init', 'Create a throwaway repo for labs'],
  [2, 'Scratch repo setup', '1..2 | % { "main $_" >> a.txt; git add .; git commit -m "main $_" }', 'Two commits on main'],
  [2, 'Scratch repo setup', 'git switch -c feature; 1..2 | % { "feat $_" >> b.txt; git add .; git commit -m "feat $_" }', 'Two commits on feature'],
  [2, 'Scratch repo setup', 'git switch main; "main 3" >> a.txt; git commit -am "main 3"', 'Main moves on, so histories diverge'],
  [2, 'Conflict setup', 'git switch -c c1; "from c1" > c.txt; git add .; git commit -m c1; git switch main; git switch -c c2; "from c2" > c.txt; git add .; git commit -m c2; git switch c1', 'Same file, different content on two branches'],
  [2, 'Branching', 'git switch -c <branch>  /  git branch -d <branch>', 'Create and switch / delete merged branch'],
  [2, 'Branching', 'git add -p', 'Stage hunk by hunk (review your own diff)'],
  [2, 'GitHub CLI', 'gh pr create --fill  /  gh pr diff  /  gh pr merge --squash --delete-branch', 'Pull request flow from the terminal'],
  [3, 'Undo', 'git revert <sha>', 'New commit that undoes a commit (safe on shared branches)'],
  [3, 'Undo', 'git reset --soft | --mixed | --hard <ref>', 'Move branch pointer; keep staged / keep unstaged / discard (hard = local scratch only)'],
  [3, 'Undo', 'git reflog', 'Every position HEAD has been at: the safety net'],
  [3, 'Undo', 'git restore <file>  /  git restore --staged <file>', 'Discard working change / unstage'],
  [3, 'Tools', 'git stash push -m "msg"  /  git stash list  /  git stash pop', 'Park and restore unfinished work'],
  [3, 'Tools', 'git cherry-pick <sha>', 'Copy one commit onto the current branch'],
  [3, 'Tools', 'git bisect start / bad / good <ref> / run <cmd> / reset', 'Binary search for the commit that broke something'],
  [4, 'Hooks', 'npx husky init', 'Create .husky/ and the prepare script'],
  [4, 'Hooks', 'git commit --no-verify', 'Skips local hooks (why CI must repeat the checks)'],
  [5, 'GitHub CLI', 'gh repo view --web', 'Open the repo settings in the browser'],
  [6, 'GitHub CLI', 'gh secret set <NAME> --body <value>  /  gh secret list', 'Manage Actions secrets'],
  [6, 'GitHub CLI', 'gh run list  /  gh run watch  /  gh run view --log-failed  /  gh run download', 'Follow and debug workflow runs'],
  [7, 'Releases', 'git tag -a v0.1.0 -m "msg"  /  git push origin v0.1.0', 'Annotated tag for a framework version'],
];

const COLORS: Record<BlockName, string> = { Learn: 'FFDDEBF7', Build: 'FFE2EFDA', Drill: 'FFFCE4D6' };
const HEADER = 'FF1F4E79';
const thin = { style: 'thin' as const, color: { argb: 'FFBFBFBF' } };
const border = { top: thin, left: thin, bottom: thin, right: thin };

function validate(): void {
  for (const d of days) {
    for (const blk of Object.keys(BLOCK_MINUTES) as BlockName[]) {
      const sum = d.steps.filter((s) => s.block === blk).reduce((a, s) => a + s.min, 0);
      if (sum !== BLOCK_MINUTES[blk]) throw new Error(`Day ${d.day} ${blk} totals ${sum} min, expected ${BLOCK_MINUTES[blk]}`);
    }
  }
}

function mmss(total: number): string {
  return `${String(Math.floor(total / 60)).padStart(1, '0')}:${String(total % 60).padStart(2, '0')}`;
}

function styleHeader(row: ExcelJS.Row): void {
  row.eachCell((c) => {
    if (c.value === '' || c.value === null) return; // leave spacer column unstyled
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEADER } };
    c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    c.border = border;
  });
  row.height = 30;
}

function build(): ExcelJS.Workbook {
  validate();
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Kiro';
  wb.created = new Date();

  // ---------- Overview ----------
  const ov = wb.addWorksheet('Overview', { views: [{ showGridLines: false }] });
  ov.columns = [{ width: 4 }, { width: 16 }, { width: 46 }, { width: 60 }, { width: 14 }, { width: 14 }, { width: 12 }];
  ov.mergeCells('B1:G1');
  ov.getCell('B1').value = 'Week 1: Git and GitHub enablement for an automation team';
  ov.getCell('B1').font = { bold: true, size: 18, color: { argb: HEADER } };
  ov.getRow(1).height = 30;
  ov.mergeCells('B2:G2');
  ov.getCell('B2').value = 'From "AI Automation Architect - 3 Month Learning Plan" (Phase 1, Week 1). 2 hours a day: Learn 25 min, Build 75 min, Drill 20 min.';
  ov.getCell('B2').font = { italic: true, color: { argb: 'FF555555' } };

  ov.getCell('B4').value = 'Start date';
  ov.getCell('B4').font = { bold: true };
  ov.getCell('C4').value = START_DATE;
  ov.getCell('C4').numFmt = 'ddd dd-mmm-yyyy';
  ov.getCell('C4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
  ov.getCell('C4').border = border;
  ov.getCell('D4').value = 'Change this date; all day dates update.';
  ov.getCell('D4').font = { italic: true, color: { argb: 'FF777777' } };

  ov.mergeCells('B6:D6');
  ov.getCell('B6').value = 'Objective';
  ov.getCell('B6').font = { bold: true, size: 13, color: { argb: HEADER } };
  ov.mergeCells('B7:G7');
  ov.getCell('B7').value =
    'Put this framework under Git with the workflow you would mandate for a team of 15: branching, pull-request review, protected main, commit hooks, secret hygiene and a first CI run.';
  ov.getCell('B7').alignment = { wrapText: true, vertical: 'top' };
  ov.getRow(7).height = 34;

  ov.getCell('B9').value = 'Daily 2-hour split';
  ov.getCell('B9').font = { bold: true, size: 13, color: { argb: HEADER } };
  const splitHead = ov.getRow(10);
  splitHead.values = ['', 'Block', 'Time', 'What you do'];
  styleHeader(splitHead);
  const split: [BlockName, string, string][] = [
    ['Learn', '25 min', "Read docs or watch one short lesson for that day's concept. Take 5 lines of notes in your own words."],
    ['Build', '75 min', "The day's build task. Commit at the end of every session, even if unfinished."],
    ['Drill', '20 min', "Interview drill: explain the day's concept aloud in 2 minutes, then answer 3 questions from the Q&A doc. From Week 8, use your own Interview Coach."],
  ];
  split.forEach(([blk, time, what], i) => {
    const r = ov.getRow(11 + i);
    r.values = ['', blk, time, what];
    [2, 3, 4].forEach((col) => {
      const c = r.getCell(col);
      c.border = border;
      c.alignment = { wrapText: true, vertical: 'middle' };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS[blk] } };
    });
    r.height = 48;
  });

  ov.getCell('B15').value = 'Week at a glance';
  ov.getCell('B15').font = { bold: true, size: 13, color: { argb: HEADER } };
  const glanceHead = ov.getRow(16);
  glanceHead.values = ['', 'Day / Date', 'Theme', 'Goal for the day', 'Steps done', 'Steps total', '% done'];
  styleHeader(glanceHead);
  days.forEach((d, i) => {
    const r = ov.getRow(17 + i);
    const rn = 17 + i;
    r.getCell(2).value = { formula: `"Day ${d.day} - "&TEXT($C$4+${d.day - 1},"ddd dd-mmm")` };
    r.getCell(3).value = d.theme;
    r.getCell(4).value = d.goal;
    r.getCell(5).value = { formula: `COUNTIFS('Daily Plan'!$A:$A,${d.day},'Daily Plan'!$L:$L,"Done")` };
    r.getCell(6).value = { formula: `COUNTIF('Daily Plan'!$A:$A,${d.day})` };
    r.getCell(7).value = { formula: `IF(F${rn}=0,0,E${rn}/F${rn})` };
    r.getCell(7).numFmt = '0%';
    for (let col = 2; col <= 7; col++) {
      const c = r.getCell(col);
      c.border = border;
      c.alignment = { wrapText: true, vertical: 'middle', horizontal: col >= 5 ? 'center' : 'left' };
    }
    r.height = 34;
  });
  const totalRow = ov.getRow(24);
  totalRow.getCell(4).value = 'Week total';
  totalRow.getCell(5).value = { formula: 'SUM(E17:E23)' };
  totalRow.getCell(6).value = { formula: 'SUM(F17:F23)' };
  totalRow.getCell(7).value = { formula: 'IF(F24=0,0,E24/F24)' };
  totalRow.getCell(7).numFmt = '0%';
  [4, 5, 6, 7].forEach((col) => {
    const c = totalRow.getCell(col);
    c.font = { bold: true };
    c.border = border;
    c.alignment = { horizontal: col === 4 ? 'right' : 'center' };
  });
  ov.addConditionalFormatting({
    ref: 'G17:G24',
    rules: [{ type: 'dataBar', priority: 1, cfvo: [{ type: 'num', value: 0 }, { type: 'num', value: 1 }], color: { argb: 'FF63BE7B' } } as ExcelJS.DataBarRuleType],
  });

  ov.getCell('B26').value = 'Week 1 is done when';
  ov.getCell('B26').font = { bold: true, size: 13, color: { argb: HEADER } };
  const doneHead = ov.getRow(27);
  doneHead.values = ['', 'Done?', 'Criterion'];
  styleHeader(doneHead);
  [
    'Repository on GitHub with protected main, commit hooks and a green smoke run in CI.',
    'You can explain merge vs rebase, recover lost commits and use bisect.',
    'A Git standards one-pager you could hand to a team.',
  ].forEach((text, i) => {
    const r = ov.getRow(28 + i);
    r.getCell(2).value = 'No';
    r.getCell(2).dataValidation = { type: 'list', allowBlank: false, formulae: ['"Yes,No"'] };
    r.getCell(2).alignment = { horizontal: 'center' };
    ov.mergeCells(`C${28 + i}:G${28 + i}`);
    r.getCell(3).value = text;
    r.getCell(2).border = border;
    r.getCell(3).border = border;
  });
  ov.addConditionalFormatting({
    ref: 'B28:B30',
    rules: [{ type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"Yes"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } } }],
  });

  ov.getCell('B32').value = 'How to use this workbook';
  ov.getCell('B32').font = { bold: true, size: 13, color: { argb: HEADER } };
  [
    'Daily Plan: work top to bottom. Each row is one step with its minutes, commands and a "done when" check. Set Status as you go.',
    'Files to Create: ready-to-paste content for every file the steps ask you to create.',
    'Commands: the Git and GitHub CLI commands of the week, including scratch-repo setup for the labs.',
    'Drill Questions: log your confidence for each interview question and what you missed.',
    'Daily Log: actual time spent, PR links and 5-line learnings. These become interview stories.',
    'Safety: reset --hard and similar commands are only for the scratch repo in $env:TEMP\\git-lab.',
  ].forEach((t, i) => {
    ov.mergeCells(`B${33 + i}:G${33 + i}`);
    ov.getCell(`B${33 + i}`).value = `\u2022 ${t}`;
    ov.getCell(`B${33 + i}`).alignment = { wrapText: true };
    ov.getRow(33 + i).height = 30;
  });

  // ---------- Daily Plan ----------
  const dp = wb.addWorksheet('Daily Plan', { views: [{ state: 'frozen', ySplit: 1, xSplit: 3 }] });
  dp.columns = [
    { header: 'Day', key: 'day', width: 6 },
    { header: 'Date', key: 'date', width: 13 },
    { header: 'Block', key: 'block', width: 9 },
    { header: 'Step', key: 'step', width: 7 },
    { header: 'Time slot', key: 'slot', width: 11 },
    { header: 'Min', key: 'min', width: 6 },
    { header: 'Topic', key: 'topic', width: 24 },
    { header: 'What to do (step by step)', key: 'task', width: 60 },
    { header: 'Commands (PowerShell)', key: 'cmd', width: 58 },
    { header: 'Resource', key: 'link', width: 22 },
    { header: 'Done when', key: 'check', width: 34 },
    { header: 'Status', key: 'status', width: 13 },
    { header: 'Notes', key: 'notes', width: 30 },
  ];
  styleHeader(dp.getRow(1));
  let rowNo = 2;
  for (const d of days) {
    let elapsed = 0;
    d.steps.forEach((s, i) => {
      const r = dp.getRow(rowNo);
      r.getCell(1).value = d.day;
      r.getCell(2).value = { formula: `Overview!$C$4+${d.day - 1}` };
      r.getCell(2).numFmt = 'ddd dd-mmm';
      r.getCell(3).value = s.block;
      r.getCell(4).value = `${d.day}.${i + 1}`;
      r.getCell(5).value = `${mmss(elapsed)}-${mmss(elapsed + s.min)}`;
      r.getCell(6).value = s.min;
      r.getCell(7).value = s.topic;
      r.getCell(8).value = s.task;
      r.getCell(9).value = s.cmd ?? '';
      if (s.link) r.getCell(10).value = { text: 'Open', hyperlink: s.link, tooltip: s.link };
      r.getCell(11).value = s.check;
      r.getCell(12).value = 'Not started';
      r.getCell(12).dataValidation = { type: 'list', allowBlank: false, formulae: ['"Not started,In progress,Done,Skipped"'] };
      elapsed += s.min;
      for (let col = 1; col <= 13; col++) {
        const c = r.getCell(col);
        c.border = i === 0 ? { ...border, top: { style: 'medium', color: { argb: HEADER } } } : border;
        c.alignment = { wrapText: true, vertical: 'top', horizontal: col <= 6 || col === 12 ? 'center' : 'left' };
        if (col <= 7) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS[s.block] } };
      }
      r.getCell(9).font = { name: 'Consolas', size: 9, color: { argb: 'FFA31515' } };
      if (s.link) r.getCell(10).font = { color: { argb: 'FF0563C1' }, underline: true };
      const lines = Math.max(
        Math.ceil(s.task.length / 62),
        (s.cmd ?? '').split('\n').reduce((a, l) => a + Math.max(1, Math.ceil(l.length / 64)), 0),
        Math.ceil(s.check.length / 34)
      );
      r.height = Math.max(30, lines * 13 + 6);
      rowNo++;
    });
    // day subtotal
    const r = dp.getRow(rowNo);
    r.getCell(5).value = 'Day total';
    r.getCell(6).value = { formula: `SUMIF(A:A,${d.day},F:F)` };
    r.getCell(7).value = `Day ${d.day}: ${d.theme}`;
    [5, 6, 7].forEach((col) => (r.getCell(col).font = { bold: true, italic: true, color: { argb: '555555' } }));
    rowNo++;
  }
  dp.autoFilter = { from: 'A1', to: 'M1' };
  dp.addConditionalFormatting({
    ref: `L2:L${rowNo}`,
    rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"Done"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } }, font: { color: { argb: 'FF006100' } } } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"In progress"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFEB9C' } } } },
      { type: 'cellIs', operator: 'equal', priority: 3, formulae: ['"Skipped"'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } },
    ],
  });

  // ---------- Files to Create ----------
  const fc = wb.addWorksheet('Files to Create', { views: [{ state: 'frozen', ySplit: 1 }] });
  fc.columns = [
    { header: 'Day', width: 6 },
    { header: 'File', width: 34 },
    { header: 'Purpose', width: 40 },
    { header: 'Content (copy and paste)', width: 90 },
  ];
  styleHeader(fc.getRow(1));
  files.forEach(([day, file, purpose, content], i) => {
    const r = fc.getRow(i + 2);
    r.values = [day, file, purpose, content];
    r.getCell(4).font = { name: 'Consolas', size: 9 };
    r.eachCell((c, col) => {
      c.border = border;
      c.alignment = { wrapText: true, vertical: 'top', horizontal: col === 1 ? 'center' : 'left' };
    });
    r.getCell(2).font = { bold: true };
    r.height = Math.max(30, content.split('\n').length * 12.5 + 6);
  });

  // ---------- Commands ----------
  const cm = wb.addWorksheet('Commands', { views: [{ state: 'frozen', ySplit: 1 }] });
  cm.columns = [
    { header: 'Day', width: 6 },
    { header: 'Category', width: 18 },
    { header: 'Command', width: 80 },
    { header: 'What it does', width: 55 },
  ];
  styleHeader(cm.getRow(1));
  commands.forEach(([day, cat, cmd, what], i) => {
    const r = cm.getRow(i + 2);
    r.values = [day, cat, cmd, what];
    r.getCell(3).font = { name: 'Consolas', size: 9, color: { argb: 'FFA31515' } };
    r.eachCell((c, col) => {
      c.border = border;
      c.alignment = { wrapText: true, vertical: 'top', horizontal: col === 1 ? 'center' : 'left' };
    });
  });
  cm.autoFilter = { from: 'A1', to: 'D1' };

  // ---------- Drill Questions ----------
  const dq = wb.addWorksheet('Drill Questions', { views: [{ state: 'frozen', ySplit: 1 }] });
  dq.columns = [
    { header: 'Day', width: 6 },
    { header: 'Source document (knowledge-repo)', width: 42 },
    { header: 'Question', width: 70 },
    { header: 'Answered aloud?', width: 12 },
    { header: 'Confidence (1-5)', width: 12 },
    { header: 'What I missed / revise', width: 45 },
  ];
  styleHeader(dq.getRow(1));
  let qRow = 2;
  for (const d of days) {
    for (const s of d.steps.filter((x) => x.block === 'Drill' && x.topic === 'Interview question')) {
      const m = s.task.match(/^Answer aloud: (.+) \((.+)\)\. Then/);
      const r = dq.getRow(qRow++);
      r.values = [d.day, m ? m[2] : '', m ? m[1] : s.task, 'No', ''];
      r.getCell(4).dataValidation = { type: 'list', allowBlank: false, formulae: ['"Yes,No"'] };
      r.getCell(5).dataValidation = { type: 'list', allowBlank: true, formulae: ['"1,2,3,4,5"'] };
      for (let col = 1; col <= 6; col++) {
        const c = r.getCell(col);
        c.border = border;
        c.alignment = { wrapText: true, vertical: 'top', horizontal: col === 1 || col === 4 || col === 5 ? 'center' : 'left' };
      }
    }
  }
  dq.addConditionalFormatting({
    ref: `E2:E${qRow}`,
    rules: [
      { type: 'cellIs', operator: 'lessThan', priority: 1, formulae: ['3'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } },
      { type: 'cellIs', operator: 'greaterThan', priority: 2, formulae: ['3'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } } },
    ],
  });

  // ---------- Daily Log ----------
  const dl = wb.addWorksheet('Daily Log', { views: [{ state: 'frozen', ySplit: 1 }] });
  dl.columns = [
    { header: 'Day', width: 6 },
    { header: 'Date', width: 13 },
    { header: 'Planned min', width: 10 },
    { header: 'Actual min', width: 10 },
    { header: 'Steps done', width: 10 },
    { header: 'Steps total', width: 10 },
    { header: '% done', width: 9 },
    { header: 'Commit / PR link', width: 34 },
    { header: 'What I learned (5 lines)', width: 50 },
    { header: 'What broke / blockers', width: 36 },
  ];
  styleHeader(dl.getRow(1));
  days.forEach((d, i) => {
    const rn = i + 2;
    const r = dl.getRow(rn);
    r.getCell(1).value = d.day;
    r.getCell(2).value = { formula: `Overview!$C$4+${d.day - 1}` };
    r.getCell(2).numFmt = 'ddd dd-mmm';
    r.getCell(3).value = 120;
    r.getCell(5).value = { formula: `COUNTIFS('Daily Plan'!$A:$A,${d.day},'Daily Plan'!$L:$L,"Done")` };
    r.getCell(6).value = { formula: `COUNTIF('Daily Plan'!$A:$A,${d.day})` };
    r.getCell(7).value = { formula: `IF(F${rn}=0,0,E${rn}/F${rn})` };
    r.getCell(7).numFmt = '0%';
    for (let col = 1; col <= 10; col++) {
      const c = r.getCell(col);
      c.border = border;
      c.alignment = { wrapText: true, vertical: 'top', horizontal: col <= 7 ? 'center' : 'left' };
    }
    r.height = 60;
  });
  const tr = dl.getRow(days.length + 2);
  tr.getCell(2).value = 'Total';
  tr.getCell(3).value = { formula: `SUM(C2:C${days.length + 1})` };
  tr.getCell(4).value = { formula: `SUM(D2:D${days.length + 1})` };
  tr.getCell(5).value = { formula: `SUM(E2:E${days.length + 1})` };
  tr.getCell(6).value = { formula: `SUM(F2:F${days.length + 1})` };
  tr.eachCell((c) => {
    c.font = { bold: true };
    c.border = border;
    c.alignment = { horizontal: 'center' };
  });

  return wb;
}

async function main(): Promise<void> {
  const wb = build();
  const outDir = path.resolve(process.cwd(), 'knowledge-repo', 'AI_ArchitectLearningPlan');
  fs.mkdirSync(outDir, { recursive: true });
  const outPath = path.join(outDir, 'Week 1 - Git and GitHub Enablement - Daily Plan.xlsx');
  await wb.xlsx.writeFile(outPath);
  const steps = days.reduce((a, d) => a + d.steps.length, 0);
  console.log('Wrote:', outPath, '| days:', days.length, '| steps:', steps, '| files:', files.length, '| commands:', commands.length);
}

main().catch((err) => {
  console.error('ERROR:', err);
  process.exit(1);
});
