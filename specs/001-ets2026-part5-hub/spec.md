# Specification: ETS 2026 TOEIC Part 5 — Test 1 to Test 7

## 1. Overview
Independent GitHub Pages web application hosting **7 TOEIC Part 5 tests** (`Test 1` → `Test 7`, 30 questions each, Questions 101–130, 210 questions total), where `Test 6` corresponds to ETS 2026 Test 9 and `Test 7` corresponds to ETS 2026 Test 10.

## 2. Functional Requirements
1. **Student Name Gate & Auto-Saved Session**:
   - Require full name (`Họ và tên`) before entering the test view.
   - Automatically save submitted test attempts (`selectedAnswers`, `score`, `wrongCount`, right/wrong per-question states) in `localStorage` upon clicking **Nộp bài** so refreshing (`F5`) or switching tests preserves the student's completed work.
2. **Sequential Test Selector (`Test 1` – `Test 7`)**:
   - Student UI displays `Test 1` through `Test 7` sequentially; only `Test 1` is unlocked by default (`Test 2`–`Test 7` locked `🔒` until opened in Admin).
   - Admin UI displays `Test 6 (Test 9 ETS)` and `Test 7 (Test 10 ETS)` explicitly in the Unlock Manager, filter dropdown, scoreboard table, and CSV/Sheet sync.
3. **Right/Wrong Grading Without Revealing Answer Keys**:
   - Upon clicking **Nộp bài**, show total correct (`✓ Số câu đúng: X / 30`) and total wrong (`✗ Số câu sai: Y / 30`), plus green/red markings on each question card and navigation pill (`✓ Đúng` / `✗ Sai`), strictly hiding the correct answer key for wrong/unanswered questions.
4. **Google Sheets Sync & Server-Verified Admin**:
   - Appends submissions (`ID`, `Timestamp`, `Name`, `Score`, `Total`, `Percentage`, `Test`) to `ETS2026_Part 5_Tests 1-5` and syncs `_AppConfig` via Google Apps Script with server-side passcode authentication.
