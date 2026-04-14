---
name: e2e-audit
description: "Comprehensive E2E test coverage audit that inventories every feature, field, and interaction, maps each to a 7-tier coverage classification (field-level, permissions, state transitions, side-effects, input validation, UX/a11y, security, data integrity, integrations), and produces a multi-sheet .xlsx workbook with gap analysis. Use --fix to enter autonomous fix loop, --write-tests to generate missing tests, --baseline to track coverage over time, --scope to target specific modules. Works with any application. Keywords: e2e audit, test coverage, coverage gap, test matrix, coverage report, test audit, coverage spreadsheet, e2e coverage, fix loop, auto fix, write tests, baseline."
allowed-tools: Read, Glob, Grep, Bash(*), Agent, Write, Edit
---

# E2E Test Coverage Audit

You are auditing an application's E2E test coverage at a depth most audits miss. Your job is to inventory every feature, function, field, and interaction — then map each one to its test coverage status across 7 gap tiers. The output is a multi-sheet Excel workbook saved to `./e2e-audit/`.

The standard is not "page loads without crash." The standard is "this feature demonstrably does what it claims to do, with the correct data, for the correct users, under the correct conditions, with the correct side effects — and we have proof."

## Modes and Flags

Flags can be combined. `--write-tests --fix` generates missing tests then fixes app code until all pass.

### Incremental vs Fresh

**By default, the audit is incremental.** If a previous workbook exists in `./e2e-audit/`, load it and build on it:

1. **Read the existing workbook** — load all feature rows from Sheet 1, test results from Sheet 8
2. **Detect changes since last audit** — check git log or file modification times to find:
   - New or modified spec files (new tests to inventory)
   - New or modified route/endpoint files (new features to inventory)
   - New modules or pages added
3. **Preserve existing rows** — keep all existing feature inventory rows and their coverage status
4. **Add new rows** — inventory any newly discovered features or tests and append them
5. **Re-classify changed rows** — if a spec file was modified, re-read it and update coverage status for features it covers
6. **Do NOT run tests unless `--run-tests` flag is provided** — test results (Sheets 8-10) are only populated when the user explicitly requests test execution. Without this flag, classify coverage by reading test source code (TESTED/SMOKE/GAP/SKIPPED) but leave pass/fail status as PENDING.
7. **Update the same workbook file** — overwrite the existing file, don't create a new dated copy

This means the feature inventory grows over time as you add features and tests, rather than being rebuilt from scratch each run.

### Flags

- **`/e2e-audit`** — Incremental audit. Builds on existing workbook, classifies coverage from source code. No test execution, no code changes.
- **`/e2e-audit --fresh`** — Full rebuild from scratch. Ignores existing workbook, re-inventories everything. Use after major refactors, new modules, or if the existing workbook is suspect.
- **`/e2e-audit --run-tests`** — Run the E2E test suite and populate Sheets 8-10 with real PASS/FAIL/SKIP results. **Always ask the user for permission before executing tests against a live server.** Can combine with other flags.
- **`/e2e-audit --refresh-tests`** — Quick mode. Keeps feature inventory as-is, runs the test suite, updates Sheets 8-10 + pass/total counts in Sheet 1. Implies `--run-tests`. Use for "did our pass rate improve?" checks.
- **`/e2e-audit --fix`** — Audit, then enter the autonomous fix loop. Implies `--run-tests`. Runs the full test suite, fixes application code for every failure, redeploys, re-runs only previously-failed tests, and repeats until 100% of tests pass. Updates the spreadsheet after each cycle.
- **`/e2e-audit --write-tests`** — Audit, then generate E2E test specs for every GAP item. Does not fix app code, does not run tests — only writes test files.
- **`/e2e-audit --write-tests --fix`** — The full pipeline: audit → write missing tests → fix app code → deploy → re-run → repeat until 100% pass. Implies `--run-tests`.
- **`/e2e-audit --baseline`** — Save this audit as a named baseline snapshot. Future runs compare against it and show deltas.
- **`/e2e-audit --scope <module>`** — Audit only the specified module(s). Accepts comma-separated names: `--scope auth,users,orders`. Module names match the `Module` column in Sheet 1.
- **`/e2e-audit --env <name|url>`** — Target environment by name (`prod`, `staging`, `stage`, `dev`, `local`) or URL. Resolves names from project config (CLAUDE.md, .env, docker-compose, test config). If omitted, prompt the user to choose.
- **`/e2e-audit --seed`** — Seed test data before running tests. Detects or creates fixtures/seed scripts so tests have real data to assert against.

## Output Location

All output goes to `./e2e-audit/` in the current project root:
- `./e2e-audit/e2e-audit.xlsx` — the workbook (single file, updated in place on each run)
- `./e2e-audit/gap-summary.md` — top gaps and remediation plan (overwritten each run)
- `./e2e-audit/fix-log-{YYYY-MM-DD}.md` — (--fix mode only) cycle-by-cycle log of what was fixed and why
- `./e2e-audit/final-report-{YYYY-MM-DD}.md` — (--fix mode only) executive summary when loop completes
- `./e2e-audit/baselines/{YYYY-MM-DD}.json` — (--baseline mode) saved baseline snapshots for delta comparison

**The workbook is a living document.** Default runs update `e2e-audit.xlsx` in place — the feature inventory grows over time while test results are refreshed. Only `--fresh` creates from scratch. Fix logs and final reports are dated since they represent point-in-time events.

Create the directory if it doesn't exist. Add `e2e-audit/` to `.gitignore` if not already present.

## Execution Process

### Step 0: Discover the Application

Before anything else, understand what you're auditing:

1. **Identify the tech stack** — read package.json, requirements.txt, go.mod, Cargo.toml, etc.
2. **Find all route/endpoint definitions** — API routes, frontend pages, controllers
3. **Find all test files** — locate E2E specs, integration tests, unit tests. Note the test framework (Playwright, Cypress, Selenium, etc.)
4. **Find all entity/model definitions** — database models, schemas, types
5. **Identify the role/permission system** — roles, ACLs, policies
6. **Identify state machines** — workflow states, status enums, transitions
7. **Identify side-effect systems** — audit logs, notifications, caches, queues, webhooks, emails

8. **Exhaustive module discovery** — Do not stop at the obvious modules (auth, users, settings). Discover EVERY module including infrastructure and ancillary ones: agents/workers, grid/GPU management, smart home integrations (HomeKit, Home Assistant), federation/orbit, social features, storage/drive, monitoring/sentinel, casting, parental controls, gamification, etc. If the app has 20 modules, the audit must cover all 20 — not just the 10 most prominent ones. Check route registries, module directories, feature flags, and CLAUDE.md for the complete module list.

Report what you found to the user before proceeding. Include the full module list with ON/OFF default status. Confirm scope if the app is very large — the user may want to audit a subset.

### Phase 1: Feature Inventory

Enumerate every identifiable unit of behavior at ATOMIC granularity. Features too small or too obvious are exactly the ones never tested.

**CRITICAL — Granularity standard:** Each row in the feature inventory must be a single, independently testable assertion. NEVER group multiple behaviors into one row. The target is 500-2000+ feature rows for a medium-to-large application.

**Decomposition rules:**

1. **API endpoints** — one row per HTTP method × endpoint. `GET /api/v1/cinema` and `POST /api/v1/cinema` are TWO rows, not one.
2. **Filters** — one row per individual filter option. "Filter by genre", "Filter by year", "Filter by resolution" are THREE rows, not "Filter by genre/year/resolution".
3. **Sort options** — one row per sort direction. "Sort by title A-Z" and "Sort by title Z-A" are TWO rows.
4. **CRUD operations** — one row per operation per entity. "Create movie", "Read movie detail", "Update movie metadata", "Delete movie" are FOUR rows.
5. **Form fields** — one row per editable field on every form/entity. "Edit title", "Edit year", "Edit genre" are THREE rows.
6. **UI components** — one row per distinct interactive element. "Play button visible", "Play button navigates to player" are TWO rows.
7. **Playback controls** — one row per control. "Play/pause", "Volume", "Seek", "Fullscreen" are FOUR rows.
8. **Keyboard shortcuts** — one row per shortcut. "Space = play/pause", "M = mute", "F = fullscreen" are THREE rows.
9. **Roles × endpoints** — one row per role × endpoint combination in the permission matrix.
10. **State transitions** — one row per from→to transition.

**Anti-pattern (BAD):** `Cinema > Movie List > Sort by title/year/rating/runtime/added` — this is 9 sort options collapsed into 1 row.
**Correct (GOOD):** 9 separate rows, one per sort option.

Extract from:
- Every API route file (GET/POST/PUT/PATCH/DELETE endpoints) — one row per method × endpoint
- Every frontend route/page — one row per page
- Every form (decompose into individual fields) — one row per field
- Every CRUD operation per entity — one row per operation
- Every workflow state transition — one row per transition
- Every role x resource permission combination — one row per role × endpoint
- Every enum value that drives behavior — one row per enum value
- Every side-effect (audit log writes, cache invalidations, notifications, websocket events, emails, background jobs) — one row per side-effect per mutation
- Every filter/sort option — one row per option
- Every keyboard shortcut — one row per shortcut
- Every playback/media control — one row per control

Format: `Module > Feature Area > Specific Action or Assertion`

Examples:
- `Cinema > Library API > List movies with pagination (page, page_size)`
- `Cinema > Library API > Search movies by title (ILIKE)`
- `Cinema > Library API > Filter by genre`
- `Cinema > Library API > Filter by year`
- `Cinema > Library API > Filter by resolution`
- `Cinema > Library API > Sort by title ascending`
- `Cinema > Library API > Sort by title descending`
- `Cinema > Library API > Sort by year newest first`
- `Cinema > Detail Page > Title displayed`
- `Cinema > Detail Page > Year displayed`
- `Cinema > Detail Page > Runtime displayed`
- `Cinema > Detail Page > Genre badges visible`
- `Cinema > Playback > Play/pause toggle`
- `Cinema > Playback > Volume control`
- `Cinema > Playback > Seek bar changes position`
- `Cinema > Playback > Keyboard: space play/pause`
- `Cinema > Playback > Keyboard: m mute`
- `Auth > RBAC > REQUEST_ONLY blocked from POST /cinema/{id}/favorite`
- `Auth > RBAC > LIMITED blocked from GET /settings`

### Phase 1.5: Test-Level Inventory

After inventorying features, inventory every existing test. Read every spec file and extract every `test()` / `it()` call as a separate row for Sheet 8 (Test Results).

For each test, record:
- **Module** — which module this test belongs to (infer from file path or describe block)
- **Spec File** — the file name (e.g., `cinema.spec.ts`)
- **Suite** — the `test.describe()` or `describe()` block name
- **Test Name** — the exact string from `test('...')` or `it('...')`
- **Status** — from test run results: PASS, FAIL, or SKIP
- **Line** — line number in the spec file

**This is a complete census of every test, not a sample.** If the app has 2,000 tests, Sheet 8 should have 2,000 rows. Use sub-agents in parallel (one per module or directory) to read all spec files simultaneously.

**For SKIPPED tests:** Record the skip reason from the source code (the string in `test.skip()` or the comment). Do NOT state whether the skip reason is still valid — that requires running the test, which is a separate step. Clearly label skip reasons as "author annotation" not "verified finding."

### Phase 2: Classify Coverage Across 7 Tiers

For each feature in Sheet 1, assign status by cross-referencing with the test-level inventory from Phase 1.5:
- **TESTED** (green) — a test validates real behavior with real data (value persisted, side-effect verified, assertion on content — not just status code). To classify as TESTED, you must read the test body and verify the assertions check actual values, not just element existence.
- **SMOKE** (yellow) — a test exists but only checks rendering or absence of error (e.g., `expect(page.locator('h1')).toBeVisible()` with no content assertion)
- **GAP** (red) — no test found for this feature after searching all spec files
- **SKIPPED** (purple) — test exists but excluded (.skip) — record the author's stated reason verbatim
- **UNMAPPED** (gray) — a test exists that covers some behavior, but it hasn't been mapped to a specific feature row yet. Use this when you find tests that don't clearly correspond to any feature in the inventory — it prevents tests from being invisible.

#### Tier 1 — High-impact (likely hiding real bugs)

1. **Field-level coverage** — every editable field x (edit + save + reload + validate) cycle. Endpoint-level TESTED does not equal field-level TESTED.
2. **Permission matrix** — every endpoint x every role -> allowed or denied correctly.
3. **Org/tenant isolation** — every read and mutation tested with a user from Org A attempting access to Org B data. Skip if single-tenant app.
4. **State transition matrix** — every valid transition AND every invalid/reverse transition.
5. **Enum value coverage** — every enum value triggers at least one test.

#### Tier 2 — Integration and side-effects

6. **Audit log verification** — every mutation writes an audit row with correct actor, action, before/after values.
7. **Cache invalidation** — mutations invalidate relevant caches. Stale reads caught.
8. **Notification side-effects** — operations fire the right notifications to the right users.
9. **WebSocket event propagation** — real-time events broadcast on mutation.
10. **Background job outcomes** — queue job -> executed -> completed (or failed -> retried). Not just enqueue.

#### Tier 3 — Input and edge cases

11. **Input validation completeness** — per field: empty, null, whitespace-only, max-length + 1, min-length - 1, wrong type, special chars, unicode, SQL payload, XSS payload.
12. **Boundary conditions** — numbers (0, negative, max-int), dates (DST, leap years, timezone edges), strings (empty, max-length, trailing whitespace), arrays (empty, one, huge).
13. **Pagination edges** — page 0, page N+1, negative page, page_size 0, page_size 10000, empty result set.
14. **Search/filter combinations** — single filter, multiple filters, filter+search, filter+sort, filter returning empty, filter returning everything.
15. **Bulk operations mixed outcomes** — bulk with some items already deleted, some user can't access, some invalid.

#### Tier 4 — UX and accessibility

16. **Empty states** — every list/view renders correct empty state with appropriate CTA.
17. **Loading states** — every async operation shows loader; loader clears on success AND on error.
18. **Error states** — API 500/503/network offline -> recoverable UI, retry option, no data loss.
19. **Concurrency** — two users editing same record — optimistic lock or last-write-wins behavior verified.
20. **Session expiry mid-operation** — token expires during form fill -> submit behavior -> data preservation.
21. **Browser back button / deep links** — state preservation on back; direct URL to deep page works.
22. **Multi-tab coherence** — same user in multiple tabs — edits propagate or stale data warned.
23. **Responsive breakpoints** — every page at mobile (<640px), tablet (640-1024), desktop.
24. **Accessibility per feature** — screen reader can complete the feature end-to-end.

#### Tier 5 — Security

25. **CSRF token enforcement** — every mutation requires valid token.
26. **CSP violations** — every page free of inline script/style violations.
27. **XSS in rich-text/markdown fields** — every user-editable HTML field sanitized on render.
28. **Path traversal** — every file operation rejects `../` payloads.
29. **Rate limiting per endpoint** — sensitive endpoints have tighter limits.
30. **Secure headers** — HSTS, X-Frame-Options, X-Content-Type-Options, Referrer-Policy.
31. **Cookie attributes** — auth cookies have HttpOnly, Secure, SameSite.
32. **Secret leakage** — no API keys, tokens, or PII in error messages, logs, or API responses.
33. **IDOR** — sequential ID enumeration blocked per resource.

#### Tier 6 — Data integrity

34. **Cascade behavior** — delete parent -> children correctly cascaded, preserved, or refused.
35. **FK orphan prevention** — creating child pointing to non-existent parent rejected.
36. **Unique constraint enforcement** — duplicates rejected with correct error.
37. **Transaction atomicity** — multi-step operations roll back fully if any step fails.
38. **Data retention / archival** — archive -> restore round-trip; purge after retention removes it.

#### Tier 7 — Third-party integrations

39. **External API outage behavior** — external API down -> queued/dropped/user-notified correctly.
40. **Webhook signature validation** — HMAC verified under valid and invalid signatures.
41. **SSO provider variations** — each auth provider flow end-to-end.
42. **AI/ML provider failures** — errors, timeouts, rate limits, malformed responses -> graceful degradation.

**Tier applicability:** Not every tier applies to every app. If the app has no multi-tenancy, skip Tier 1.3. If there are no webhooks, skip Tier 7.40. Mark inapplicable items as N/A in the workbook — do not invent phantom features to fill cells.

### Phase 3: Build the Workbook

Generate a `.xlsx` file using ExcelJS (Node.js). Install if needed: `npm install exceljs`

Write a self-contained Node.js script to `./e2e-audit/generate-workbook.js`, execute it, then delete the script. The script must produce the workbook with these sheets:

#### Sheet 1 — Feature Coverage Map

| Module | Default On | Feature Area | Feature | Layer | Notes | E2E Coverage | Tests (Pass/Total) | Matching Spec Files |

One row per feature at ATOMIC granularity (see Phase 1 decomposition rules). Target: 500-2000+ rows for a medium-to-large application. If you produce fewer than 300 rows for an app with 50+ API endpoints, you are grouping too aggressively — go back and decompose.

Color-code E2E Coverage cell.

**Tests (Pass/Total) column:** This column must show the actual pass/total count from the test run, not be left empty. Cross-reference with Sheet 8 (Test Results) to count how many tests cover each feature.

#### Sheet 2 — Coverage Summary

| Module | Default | Total Features | Backend | Frontend | Cross-cutting | AI/ML | Covered | Smoke | Gap | Skipped | Coverage % |

Per-module rollup with TOTALS row at the bottom. Include an AI/ML column for features involving machine learning, computer vision, NLP, recommendation engines, or AI-powered functionality — these are a distinct layer from Backend/Frontend.

#### Sheet 3 — Field Coverage (Tier 1 deep dive)

| Entity | Field | Type | Required | Edit Test | Save Test | Reload Test | Validation Test | Status |

One row per editable field on every entity.

#### Sheet 4 — Permission Matrix (Tier 1 deep dive)

| Endpoint | Method | [role columns...] | Tenant Isolation Tested |

Each cell: ALLOW / DENY / UNTESTED. Color untested cells red.

#### Sheet 5 — State Transitions (Tier 1 deep dive)

| Entity | From State | To State | Valid? | Tested? | Test Reference |

Every state-machine transition, including invalid ones.

#### Sheet 6 — Side Effects (Tier 2 deep dive)

| Mutation | Audit Log | Cache Invalidation | Notification | WebSocket | Email | Background Job | All Verified? |

Each side-effect column: Y / N / N/A.

#### Sheet 7 — Security Controls (Tier 5 deep dive)

| Endpoint | Auth Required | CSRF | Rate Limit | Input Validation | Tenant Isolation | Headers | All Verified? |

#### Sheet 8 — Test Results

| Module | Spec File | Suite | Test Name | Status | Line |

One row per test from latest run (if test results available). Status color-coded: green PASS / pink FAIL / yellow SKIP.

#### Sheet 9 — Test Summary

Per-module pass rates.

#### Sheet 10 — Spec File Summary

Per-file test counts and pass rates.

**Test execution requires the `--run-tests` flag.** By default, the audit classifies coverage by reading test source code — it does NOT execute tests against a live server. This prevents accidentally hitting staging/production servers during an audit.

**When `--run-tests` is provided:**
1. **Ask the user for permission** before executing — confirm which environment to target
2. Detect the test runner from package.json scripts, playwright.config, cypress.config, or CI config
3. Run with JSON reporter: e.g., `npx playwright test --reporter=json` or equivalent
4. Parse the JSON output to extract: spec file, suite name, test name, status, line number
5. Populate Sheets 8-10 with real PASS/FAIL/SKIP data per test

**When `--run-tests` is NOT provided:**
- Sheet 8 (Test Results) is populated from source code analysis: every `test()` call gets a row with status PENDING (not executed), SKIP (if `test.skip`), or TESTED (if test body contains real assertions — inferred from reading the code, not from running it)
- Sheets 9-10 (Test Summary, Spec File Summary) show test counts from source code but no pass/fail rates
- The gap summary notes prominently: "Test results based on source code analysis — not from live execution. Use `--run-tests` for actual pass/fail data."

**Flags that imply `--run-tests`:** `--fix`, `--refresh-tests`. These modes require live test execution to function. When these flags are used, still ask the user for permission before hitting any live server.

#### Sheet 11 — Fix History (--fix mode only)

| Cycle | Commit SHA | Fix Description | Root Cause Category | Tests Affected | Files Changed | Regression? |

One row per commit made during the fix loop. Root Cause Category should be one of: `missing-route`, `wrong-response`, `missing-model-field`, `ui-component`, `race-condition`, `auth-permission`, `data-seed`, `logic-error`, `config`, `other`. This sheet becomes a knowledge base of what went wrong — useful for identifying systemic issues.

#### Sheet 12 — Baseline Delta (--baseline mode only)

| Module | Feature | Previous Status | Current Status | Delta | Date Changed |

Only populated when a baseline exists. Shows what improved, what regressed, and what's unchanged since the last baseline. Delta values: `IMPROVED` (green), `REGRESSED` (red), `UNCHANGED` (gray), `NEW` (blue).

### Phase 4: Workbook Styling

Apply via ExcelJS:

```javascript
// Header row
{ font: { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B1B2F' } } }

// Coverage status cells
const STATUS_FILLS = {
  TESTED:  { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6EFCE' } },
  SMOKE:   { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB9C' } },
  GAP:     { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } },
  SKIPPED: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8DAEF' } },
};

// Test result cells
const RESULT_FILLS = {
  PASS: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD5F5E3' } },
  FAIL: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFADBD8' } },
  SKIP: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF9C3' } },
};
```

- Freeze header row (row 1) on all sheets
- Auto-filter on all data sheets
- Alternating row shading (`F5F5F5`) on odd data rows
- Auto-width columns (measure content, add padding)

### Phase 5: Gap Summary

After building the workbook, write `./e2e-audit/gap-summary-{YYYY-MM-DD}.md` containing:

1. **Totals** — total features, total per-status (TESTED/SMOKE/GAP/SKIPPED), overall coverage %
2. **Gaps per tier** — count of GAP items in each of the 7 tiers
3. **Top 20 highest-impact gaps** with recommended remediation

A gap is "high-impact" if it's:
- A Tier 1 or Tier 5 issue, OR
- A mutation endpoint with no side-effect verification, OR
- A permission matrix cell for a privileged endpoint marked UNTESTED for a low-privilege role

## Quality Gate — Self-Check Before Generating Workbook

Before writing the Excel file, validate your inventory against these thresholds. If any check fails, go back and decompose further.

1. **Sheet 1 (Feature Coverage Map) must have 500+ rows** for any app with 50+ API endpoints and 100+ test files. If you have fewer than 300 rows, you grouped too aggressively. Go back to Phase 1 and apply the atomic decomposition rules.
2. **Sheet 8 (Test Results) must have one row per `test()` call** found in the codebase. Cross-check: count all `test(` occurrences in spec files via grep — that number should approximately match your Sheet 8 row count.
3. **Tests (Pass/Total) column in Sheet 1 must not be empty.** Every feature row must show how many tests cover it and how many passed, from actual test run data or from reading the test source.
4. **No phantom features.** Every feature row must trace back to a real API endpoint, UI element, or code path you actually read. Do not invent features to inflate the count.
5. **SKIPPED tests must cite the author's annotation verbatim** from the source code. Never state that a skipped test's reason is currently valid unless you ran the test and verified.

## Quality Standards

- Do not assume endpoint-level coverage implies field-level coverage. It does not.
- Do not assume happy-path coverage implies full state coverage. It does not.
- Do not assume authenticated tests imply tenant-isolation coverage. They do not.
- Do not mark a feature TESTED if the test only asserts status code. That is SMOKE.
- Every side-effect is a feature. An endpoint that logs to an audit table but isn't verified to do so is a GAP, even if the endpoint itself is TESTED.
- Mark inapplicable tiers/items as N/A — do not fabricate features.

## ExcelJS Reference

```javascript
const ExcelJS = require('exceljs');
const workbook = new ExcelJS.Workbook();
workbook.creator = 'E2E Coverage Audit';
workbook.created = new Date();

const sheet = workbook.addWorksheet('Feature Coverage Map');

// Set columns
sheet.columns = [
  { header: 'Module', key: 'module', width: 20 },
  { header: 'Feature Area', key: 'area', width: 25 },
  { header: 'Feature', key: 'feature', width: 50 },
  { header: 'E2E Coverage', key: 'coverage', width: 15 },
  // ...
];

// Add rows
sheet.addRow({ module: 'Auth', area: 'Login', feature: 'Valid creds redirect', coverage: 'TESTED' });

// Style header
sheet.getRow(1).eachCell(cell => {
  cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B1B2F' } };
});

// Freeze top row
sheet.views = [{ state: 'frozen', ySplit: 1 }];

// Auto-filter
sheet.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + sheet.columns.length)}1` };

// Color-code coverage cells
sheet.eachRow((row, rowNumber) => {
  if (rowNumber === 1) return;
  const coverageCell = row.getCell('coverage');
  const fill = STATUS_FILLS[coverageCell.value];
  if (fill) coverageCell.fill = fill;
});

// Alternating rows
sheet.eachRow((row, rowNumber) => {
  if (rowNumber > 1 && rowNumber % 2 === 1) {
    row.eachCell(cell => {
      if (!cell.fill || cell.fill.fgColor?.argb === 'FF000000') {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF5F5F5' } };
      }
    });
  }
});

await workbook.xlsx.writeFile('./e2e-audit/e2e-audit-2026-04-13.xlsx');
```

Install: `npm install exceljs` (or use globally if available). Prefer a temp install in the e2e-audit directory to avoid polluting the project.

## Dependencies

- Node.js (must be available in PATH)
- exceljs: `npm install exceljs` (installed into `./e2e-audit/node_modules/` temporarily, cleaned up after)

## Cleanup

After generating the workbook:
1. Delete `./e2e-audit/generate-workbook.js`
2. Delete `./e2e-audit/node_modules/` and `./e2e-audit/package.json` / `./e2e-audit/package-lock.json`
3. Only the `.xlsx`, `.md`, and (in --fix mode) `fix-log-*.md` files should remain

---

## Fix Loop (`--fix` mode)

When invoked with `--fix`, after completing the audit (Phases 0-5), enter the autonomous fix loop. This loop runs until every test passes. No exceptions.

### Fix Loop Rules (NON-NEGOTIABLE)

1. **Tests are the spec. Application code is what changes.** Never modify test files to make them pass. Tests define correct behavior — if the app doesn't match, the app is wrong.
2. **Never `.skip()` a test.** If a test is skipped, unskip it. Skipped tests are hidden failures.
3. **Never weaken assertions.** Do not loosen thresholds, increase timeouts to absurd values, broaden matchers, or replace strict checks with permissive ones to game a pass.
4. **Never alter test parameters.** Do not change expected counts, expected values, expected strings, selectors, or URLs in tests. The tests describe what the app should do — not the other way around.
5. **If a test is genuinely wrong** (tests a feature that was intentionally removed, references a renamed endpoint, etc.), STOP the loop and ask the user. Do not silently decide a test is wrong. Present the evidence and let the user decide.
6. **Commits are atomic per fix.** Each fix gets its own commit with a message describing what was broken and why.
7. **Deploy after each batch of fixes.** Use the project's deploy mechanism (detected in Step 0). If no deploy mechanism exists, ask the user how to deploy.
8. **Re-run only previously-failed tests** after each fix cycle — not the full suite. This keeps cycles fast.
9. **Update the spreadsheet** (Sheets 8-10) after each cycle with current pass/fail/skip counts.
10. **The only acceptable exit condition is 100% pass, 0 skip, 0 fail.** If you cannot achieve this, stop and report exactly what remains and why.

### Fix Loop Process

#### Cycle 0: Initial Run

1. **Detect the test runner** — Playwright (`npx playwright test`), Cypress (`npx cypress run`), Jest, Vitest, pytest, etc. Read package.json scripts, CI config, or ask the user.
2. **Detect the deploy mechanism** — Docker compose, CI/CD trigger, script, manual. Read deploy scripts, CI config, or ask the user.
3. **Run the full E2E suite** with JSON/JUnit reporter enabled for machine-readable results.
4. **Parse results** — extract every test: name, spec file, status (pass/fail/skip), error message, stack trace.
5. **Update the spreadsheet** — populate Sheets 8-10 with results from this run.
6. **If 100% pass and 0 skip:** Done. Report success. Exit.
7. **If any skipped tests exist:** Unskip them ALL before proceeding. Remove every `.skip`, `test.skip`, `xit`, `xdescribe`, `@pytest.mark.skip`, etc. This counts as the first fix batch.
8. **Proceed to Cycle 1.**

#### Cycle N (N >= 1): Fix-Deploy-Verify

1. **Analyze failures** — group by root cause, not by test file. Common patterns:
   - Missing API endpoint or route → add/fix the route
   - Wrong response shape → fix the serializer/handler
   - Missing database column/model field → add migration + model update
   - UI element not rendering → fix the component
   - Race condition / timing → fix the app logic (NOT the test timeout)
   - Auth/permission error → fix the access control logic
   - Data not seeded → fix the seed/fixture/setup

2. **Fix application code** — edit source files to make the app behave as the tests expect. Follow the project's conventions. Do not introduce new bugs.

3. **Commit fixes** — one commit per logical fix (may span multiple files). Message format:
   ```
   fix: <what was broken>

   Tests affected: <test names>
   Root cause: <why it was broken>
   ```

4. **Deploy** — trigger the project's deploy mechanism. Wait for deploy to complete and health check to pass. If deploy fails, diagnose and fix before continuing.

5. **Re-run only failed tests** — run the specific spec files or test names that failed in the previous cycle.

6. **Parse results and update spreadsheet** — update Sheets 8-10.

7. **Log the cycle** — append to `./e2e-audit/fix-log-{YYYY-MM-DD}.md`:
   ```markdown
   ## Cycle N

   **Tests fixed this cycle:** X
   **Tests still failing:** Y
   **Tests now passing (total):** Z / Total

   ### Fixes Applied
   - `commit-sha` — fix: description
   - `commit-sha` — fix: description

   ### Remaining Failures
   - `test name` — error: `message` — file: `spec.ts:line`
   ```

8. **Evaluate:**
   - **100% pass, 0 skip** → Done. Final spreadsheet update. Report success.
   - **Progress made (fewer failures than last cycle)** → Continue to Cycle N+1.
   - **No progress (same failures as last cycle)** → The fixes didn't work. Re-analyze with deeper investigation. Read the full stack traces, add diagnostic logging to the app if needed, check database state, check network requests. Try a different approach.
   - **Regression (more failures than last cycle)** → A fix broke something else. Revert the last commit(s), re-analyze with the regression in mind, and try a narrower fix.
   - **Stuck after 3 cycles with no progress on the same test** → Stop. Report to user with full diagnostic context. Do not loop forever.

### Progress Reporting

Output a progress update to the user **every 5 minutes** during the fix loop, regardless of where you are in a cycle. Track elapsed time from when the fix loop started.

Format:

```
────────────────────────────────────────────────────────
PROGRESS UPDATE — {elapsed time} elapsed
────────────────────────────────────────────────────────
Cycle:       {N} of 20 max
Pass rate:   {pass}/{total} ({percentage}%)
Fixed:       {tests fixed this session} tests across {commits} commits
Failing:     {count} tests
Skipped:     {count} tests
Status:      {what you're doing right now — e.g., "fixing auth route 403 errors", "deploying cycle 3 fixes", "re-running 12 failed tests"}
ETA:         {rough estimate — "~2 more cycles" or "blocked, needs user input"}
────────────────────────────────────────────────────────
```

This is mandatory. Do not skip progress updates because you're "in the middle of something." The user needs visibility into long-running autonomous work.

During audit-only mode (`/e2e-audit` without `--fix`), report progress after completing each phase (Step 0, Phase 1, Phase 2, etc.) with feature counts and current status.

### Fix Loop Guardrails

- **Max cycles: 20.** If not at 100% after 20 cycles, stop and report. Something structural is wrong.
- **Max time per cycle: no artificial limit** — but if a deploy takes longer than the project's expected deploy time, investigate.
- **Never force-push.** All commits are additive.
- **Never modify CI/CD config** to skip checks or disable gates.
- **Never modify test infrastructure** (test helpers, fixtures, setup files, playwright.config, etc.) unless the user explicitly approves.
- **If a fix requires a database migration:** create the migration using the project's migration tool, apply it, and verify. Do not manually ALTER tables.
- **If a fix requires environment variables or secrets:** stop and ask the user. Never hardcode secrets.

### What Counts as "Genuinely Wrong Test" (Requires User Approval)

These are the ONLY cases where you may ask to modify a test. You must present evidence and wait for approval:

1. **Test references a deleted feature** — the feature was intentionally removed (git log shows deliberate deletion), not accidentally broken.
2. **Test references a renamed endpoint/route** — the rename was intentional and the test wasn't updated.
3. **Test asserts against stale fixture data** — the test data changed intentionally and the fixture wasn't updated.
4. **Test has a genuine logic error** — e.g., asserts `2 + 2 === 5`. The assertion itself is mathematically/logically wrong.

In ALL of these cases: stop the loop, present the evidence (git log, code diff, reasoning), and ask the user to confirm before touching the test.

---

## Scope Filtering (`--scope`)

When `--scope <module>` is provided, limit the audit to only the named module(s).

- Module names are matched case-insensitively against the `Module` column in Sheet 1
- Comma-separated: `--scope auth,users,orders`
- All sheets are filtered — only rows for the scoped modules appear
- The gap summary only counts gaps in scoped modules
- `--scope` composes with all other flags: `--scope auth --fix --write-tests` audits auth, writes missing auth tests, then fixes auth app code

Discovery (Step 0) still runs against the full app to understand the architecture, but the inventory and classification phases only enumerate features within the scoped modules.

---

## Write Tests (`--write-tests`)

When `--write-tests` is provided, after the audit completes (Phases 0-5), generate E2E test specs for every GAP item.

### Write Tests Process

1. **Detect the test framework** — read existing test files to determine: framework (Playwright, Cypress, etc.), file naming convention (`*.spec.ts`, `*.test.ts`, `*.e2e.ts`), directory structure, helper/fixture patterns, auth setup patterns, base URL configuration.

2. **Group GAPs by module and feature area** — organize test generation so related tests land in the same spec file.

3. **For each GAP item, generate a test** that:
   - Follows the project's existing test conventions exactly (imports, setup, teardown, naming)
   - Uses the project's existing helpers and fixtures (don't reinvent auth, don't reinvent API clients)
   - Asserts real behavior with real data — not just "page loads"
   - Includes meaningful test names that describe the expected behavior
   - Places the test in the correct directory following the project's file organization

4. **Test quality rules:**
   - Every test must be falsifiable — it must be possible for the test to fail
   - No `>= 0` assertions, no `.catch(() => false)`, no `waitForTimeout`
   - Assertions must check specific values, not just existence
   - State mutations must round-trip (act → verify → reload → verify persisted)
   - API tests must verify response body content, not just status codes
   - Permission tests must verify both allowed AND denied cases

5. **Commit generated tests** — one commit per spec file. Message format:
   ```
   test: add E2E coverage for <module> <feature area>

   Covers N gap items from e2e-audit.
   ```

6. **Update the spreadsheet** — change GAP items that now have tests to TESTED (or SMOKE if the test is necessarily shallow, e.g., testing that a 500 error shows a recovery UI where you can't easily trigger the 500).

### Write Tests + Fix Combo (`--write-tests --fix`)

When both flags are present, the pipeline is:

1. Audit (Phases 0-5)
2. Write missing tests for all GAPs
3. Run the full suite (including newly written tests)
4. Enter the fix loop — fix app code until 100% pass

This is the complete coverage generation pipeline: find what's missing → write the tests → make the app pass them.

---

## Baseline Snapshots (`--baseline`)

Track coverage trajectory over time by saving and comparing against named baselines.

### Saving a Baseline

When `--baseline` is provided, after the audit completes, save the current state:

1. Create `./e2e-audit/baselines/` directory if it doesn't exist
2. Save `./e2e-audit/baselines/{YYYY-MM-DD}.json` containing:
   ```json
   {
     "date": "2026-04-13",
     "totals": {
       "features": 847,
       "tested": 412,
       "smoke": 89,
       "gap": 301,
       "skipped": 45,
       "coverage_pct": 48.6
     },
     "by_module": {
       "Auth": { "features": 42, "tested": 38, "smoke": 2, "gap": 2, "skipped": 0 },
       ...
     },
     "by_tier": {
       "1": { "total": 200, "tested": 120, "gap": 80 },
       ...
     },
     "features": [
       { "module": "Auth", "area": "Login", "feature": "Valid creds redirect", "status": "TESTED" },
       ...
     ]
   }
   ```

### Comparing Against Baseline

On any subsequent run (with or without `--baseline`), if a baseline exists in `./e2e-audit/baselines/`, automatically:

1. Load the most recent baseline
2. Compare every feature's status: previous vs current
3. Populate Sheet 12 (Baseline Delta) with the diff
4. Add a delta summary section to the gap summary markdown:

```markdown
## Delta Since Baseline (2026-04-13)

| Metric | Baseline | Current | Delta |
|--------|----------|---------|-------|
| Total features | 847 | 863 | +16 |
| TESTED | 412 | 498 | +86 |
| SMOKE | 89 | 72 | -17 |
| GAP | 301 | 251 | -50 |
| SKIPPED | 45 | 42 | -3 |
| Coverage % | 48.6% | 57.7% | +9.1% |

### Improvements (86 items)
- Auth > Login > MFA flow now TESTED (was GAP)
- ...

### Regressions (3 items)
- Users > Profile > Avatar upload now GAP (was TESTED — test file deleted?)
- ...
```

If `--baseline` is NOT provided but a baseline file exists, still show the comparison — just don't overwrite the saved baseline. Only `--baseline` saves a new snapshot.

---

## Final Summary Report (`--fix` mode completion)

When the fix loop completes (either at 100% pass or at a stopping condition), generate `./e2e-audit/final-report-{YYYY-MM-DD}.md`:

```markdown
# E2E Audit Fix Report — {project name}

**Date:** {YYYY-MM-DD}
**Duration:** {total elapsed time}
**Result:** {PASS — 100% green | BLOCKED — N tests unresolvable}

## Executive Summary

Started at {X}% pass rate ({pass}/{total} tests). Ended at {Y}% pass rate
after {N} fix cycles and {M} commits.

{One sentence on biggest risk or remaining concern, if any.}

## By the Numbers

| Metric | Before | After |
|--------|--------|-------|
| Passing | {n} | {n} |
| Failing | {n} | {n} |
| Skipped | {n} | {n} |
| Total | {n} | {n} |
| Pass rate | {x}% | {y}% |
| Fix commits | — | {n} |
| Fix cycles | — | {n} |
| Tests written | — | {n} (if --write-tests) |

## Root Cause Breakdown

| Category | Count | % of Fixes |
|----------|-------|------------|
| missing-route | 12 | 24% |
| wrong-response | 8 | 16% |
| ui-component | 7 | 14% |
| ... | ... | ... |

{Analysis of systemic patterns. If 40% of fixes were missing-route, that
suggests routes are being added without tests — recommend adding test
requirement to PR process.}

## Cycle-by-Cycle Progress

| Cycle | Pass | Fail | Skip | Fixes | Regressions |
|-------|------|------|------|-------|-------------|
| 0 | 180 | 45 | 12 | — | — |
| 1 | 195 | 30 | 12 | 8 | 0 |
| 2 | 220 | 10 | 0 | 7 | 0 |
| ... | ... | ... | ... | ... | ... |

## Remaining Issues (if not 100%)

{List each unresolved test with full context: test name, error, what was
tried, why it couldn't be fixed without user input.}

## Recommendations

{3-5 actionable recommendations based on patterns observed. Examples:
- "Add CI gate requiring E2E test for new routes"
- "Permission matrix has 40% gaps — consider role-based test generator"
- "Cache invalidation is the most common untested side-effect"}
```

This report is the deliverable. It should be shareable with a team without any additional context.

---

## Target Environment (`--env`)

E2E tests run against a live deployed application. The target must be known before any test execution.

### Usage

`--env` accepts a **name** or a **URL**:

```
/e2e-audit --env staging
/e2e-audit --env prod
/e2e-audit --env dev
/e2e-audit --env local
/e2e-audit --env https://custom.example.com
```

Recognized names (case-insensitive): `prod`, `production`, `staging`, `stage`, `dev`, `development`, `local`, `localhost`, `test`, `qa`.

### Resolution Order

When `--env <name>` is provided (not a URL), resolve the name to a URL by checking these sources in order:

1. **CLAUDE.md** — look for environment/URL tables, deploy sections, or URL references that map environment names to URLs. Most projects document their environments here.
2. **Project config files:**
   - `.env`, `.env.staging`, `.env.production`, `.env.development`, `.env.local`
   - `docker-compose.yml` / `docker-compose.staging.yml` (port mappings, traefik labels, service URLs)
   - `deploy/`, `deploy-staging/`, `deploy-production/` directories
   - CI/CD workflows (`.github/workflows/`) — deploy jobs often reference environment URLs
3. **Test framework config:**
   - Playwright: `baseURL` in `playwright.config.ts` (may have per-project configs)
   - Cypress: `baseUrl` in `cypress.config.ts`
   - Environment variables in test setup: `BASE_URL`, `TEST_URL`, `E2E_URL`, `APP_URL`, `STAGING_URL`
   - Test fixtures/constants that define URLs (e.g., `staging-data.ts` with a `STAGING_URL` export)
4. **Convention-based guessing** — if the project has a domain pattern:
   - `staging.{domain}`, `stage.{domain}`, `dev.{domain}`, `test.{domain}`
   - `{domain}:8081` (staging), `{domain}:8080` (prod)
   - `localhost:3000` (local dev), `localhost:8080` (local docker)

If a name resolves to multiple candidates, list them and ask the user to pick.

If `--env` is a full URL (starts with `http://` or `https://`), use it directly — no resolution needed.

### When `--env` Is Omitted

If no `--env` flag is provided and the skill needs to run tests, prompt the user:

```
Which environment should tests run against?

Detected environments:
  1. staging  — https://staging.example.com (from CLAUDE.md)
  2. prod     — https://example.com (from CLAUDE.md)
  3. local    — http://localhost:3000 (from dev script)
  4. Enter a custom URL
  5. Skip test execution (audit only)
```

List only environments that were actually found in project config. Don't show phantom options.

### Environment Rules

- **Never default to production.** If the resolved or only available URL is production, explicitly confirm: "This resolves to production ({url}). Are you sure?"
- **Verify the environment is reachable** before running tests. Hit the root URL and check for a 200/301/302. If unreachable, report and ask the user — don't silently fail.
- **Store the resolved URL** in `./e2e-audit/.env-target` so subsequent runs in the same session don't re-prompt:
  ```
  E2E_TARGET_NAME=staging
  E2E_TARGET_URL=https://staging.example.com
  E2E_TARGET_CHOSEN=2026-04-14T10:30:00Z
  ```
- **Pass the URL to the test runner** via the appropriate mechanism:
  - Playwright: `BASE_URL` env var or `--config` override
  - Cypress: `--config baseUrl=<url>`
  - Generic: `E2E_TARGET_URL` environment variable

---

## Test Data Seeding (`--seed`)

Tests that assert against real data need real data to exist. If the target environment has no data (empty database, fresh deploy, wiped test env), tests will fail not because the app is broken but because there's nothing to test against.

### Seed Detection

Before running any tests (and after environment selection), check whether test data exists:

1. **Check for existing seed infrastructure:**
   - Seed scripts: `seed.ts`, `seed.js`, `seed.py`, `db/seeds/`, `fixtures/`, `scripts/seed*`
   - Factory files: `factories/`, `*factory.ts`, `*factory.py`
   - Fixture files: `fixtures/`, `__fixtures__/`, `test-data/`, `staging-data.ts`
   - Database seeders: Rails `db:seed`, Django fixtures, Laravel seeders, Prisma `seed`
   - Docker seed volumes or init scripts

2. **Probe the API for data** — hit key list endpoints and check counts:
   - For each module discovered in Step 0, call the list endpoint
   - If any module returns 0 items that tests expect to have data: flag it

3. **Decision matrix:**

| Existing seed infra? | Data in environment? | Action |
|---------------------|---------------------|--------|
| Yes | Yes | No action needed — data exists |
| Yes | No | Run existing seed scripts |
| No | Yes | No action needed — data exists |
| No | No | Generate seed data (see below) |

### Auto-Seed Process (when `--seed` is provided)

If seed infrastructure exists, use it:

```bash
# Detect and run the project's own seeder
npm run seed           # if package.json has "seed" script
python manage.py seed  # Django
rails db:seed          # Rails
npx prisma db seed     # Prisma
```

If NO seed infrastructure exists, generate it:

1. **Read the data models** — from Step 0's entity discovery, understand what entities exist, their required fields, relationships, and constraints.

2. **Generate a seed script** — create `./e2e-audit/seed-data.ts` (or `.py`, `.js` matching the project's language) that:
   - Creates realistic test entities with real-looking data (not "test123" garbage)
   - Respects foreign key relationships (create parents before children)
   - Creates enough data for meaningful tests (at minimum: 5-10 items per entity type, covering all enum values and states)
   - Includes known reference entities that tests can assert against by name/ID
   - Creates users with different roles for permission testing

3. **Generate a staging data manifest** — create or update the project's test data constants file (e.g., `staging-data.ts`, `test-constants.py`) with the IDs and properties of seeded entities so tests can reference them.

4. **Run the seed** — execute against the target environment via API calls or direct database insertion (prefer API calls — they validate the create endpoints too).

5. **Verify the seed** — re-probe the API endpoints to confirm data now exists.

6. **Commit the seed script** — so it can be re-run:
   ```
   test: add test data seed script

   Creates baseline test data for E2E testing.
   Entities: {list of entity types seeded}
   ```

### Seed Data Quality Rules

- **Realistic data.** Names should look like names, emails like emails, dates like dates. Use faker-style generation or hand-crafted realistic examples.
- **Cover all enum values.** If an entity has a `status` field with 5 possible values, seed at least one entity per status.
- **Cover all roles.** Create at least one user per role tier for permission testing.
- **Respect uniqueness constraints.** Don't create duplicates that would violate unique indexes.
- **Idempotent.** Running the seed twice should not create duplicates or fail. Use upsert logic or check-before-create.
- **Documented.** The seed script should have a header comment listing every entity it creates and why.

### Seed + Write Tests + Fix Combo

The full autonomous pipeline: `/e2e-audit --seed --write-tests --fix --env https://staging.example.com`

1. Audit the codebase (Phases 0-5)
2. Verify/seed test data against staging
3. Write missing test specs for all GAPs
4. Run tests → fix app code → deploy → re-run → repeat to 100%

This is the "zero to full coverage" command.
