# Specification: ETS 2026 TOEIC Part 5 — Test 1 to Test 5

## 1. Overview
Create an independent GitHub Pages web application combining **Test 1** and **Test 2** (extracted from uploaded annotated PDFs with yellow-highlighted answer keys) with **Test 3, Test 4, and Test 5** (from `part5e26t3`), ordered `Test 1` → `Test 5` (30 questions each, Questions 101–130, 150 questions total).

## 2. Functional Requirements
1. **Student Name Gate**: Prompt for full name (`Họ và tên`) before entering the test view.
2. **Sequential Test Selector (`Test 1` – `Test 5`)**:
   - Ordered strictly `Test 1`, `Test 2`, `Test 3`, `Test 4`, `Test 5`.
   - Default availability: **Only `Test 1` is unlocked**. `Test 2`–`Test 5` display a lock badge (`🔒`) and cannot be opened by students until unlocked in Admin.
3. **Test Taking & Hidden-Key Submission**:
   - Displays official Reading Test & Part 5 Directions and all 30 questions (`101`–`130`) with choices `(A)`–`(D)`.
   - Only computes and displays total score `X / 30` (`%`) when clicking **Nộp bài**; hides detailed right/wrong markings and answer keys.
4. **Google Sheets Sync (`ETS2026_Part 5_Tests 1-5`)**:
   - Appends submissions (`ID`, `Timestamp`, `Name`, `Score`, `Total`, `Percentage`, `Test`) to `ETS2026_Part 5_Tests 1-5` in spreadsheet `1XXzjtG_wcGkewVJnswNJz_WLQqipMdx0dIQKAyr1S1c`.
   - Syncs `unlockedTests` configuration (`["test1", ...]`) to/from Google Sheets so unlocking a test in Admin immediately unlocks it for all student devices.
5. **Admin Tab (bảo mật xác thực qua máy chủ)**:
   - **Quản lý Mở khóa Đề thi (Test 1 – Test 5)**: Toggle switches / unlock buttons for Test 1 through Test 5 (Test 1 always open or toggleable, sequential/individual unlock saved directly to Google Sheets + local fallback).
   - **Bảng điểm học viên**: Filter by Test (`Tất cả`, `Test 1`..`Test 5`) and search by student name, view summary metrics, and export CSV.
