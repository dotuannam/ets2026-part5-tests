# Technical Plan: ETS 2026 Part 5 Hub (Test 1–5)

## Files & Modules
- `config.js`: App metadata, `ADMIN_PASSCODE: "<server-verified>"`, `SHEET_NAME: "ETS2026_Part 5_Tests 1-5"`, `CONFIG_KEY: "ets2026_part5_unlocked"`, `DEFAULT_UNLOCKED: ["test1"]`, and shared `APPS_SCRIPT_URL`.
- `data.js`: `TEST_META` (Reading Part 5 directions) and `ALL_TESTS` ordered `test1`, `test2`, `test3`, `test4`, `test5` (30 questions each, 101–130, clean printed text with handwritten annotations stripped and yellow-highlighted answers mapped to `A`–`D`).
- `index.html` & `styles.css`: Clean responsive header, test selector bar (`Test 1`..`Test 5` with lock indicators & completion checkmarks), progress pills, hidden-answer score banner, and Admin dashboard (Test Lock/Unlock manager + filterable scoreboard).
- `app.js`: Fetches live `unlockedTests` config on load, enforces lock state, grades submissions (`X / 30`), syncs results with `testTitle` column, and lets Admin unlock/lock Test 2–5 globally via POST `action: "setConfig"`.
- `google-apps-script/Code.gs`: Backwards-compatible v3 multi-tab script supporting:
  - Existing 6-column tabs (`ID, Timestamp, Name, Score, Total, Percentage`) and 7-column multi-test tabs (+ `Test` column when `data.testTitle` is provided).
  - `action=getConfig` (GET) and `action: "setConfig"` (POST) persisted in a `_AppConfig` sheet tab so Admin test-unlock controls work across all student devices without requiring extra OAuth scopes.
