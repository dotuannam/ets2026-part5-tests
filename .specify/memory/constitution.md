# Constitution — ETS 2026 TOEIC Part 5 Practice Hub (Test 1 – Test 5)

## 1. Tech Stack & Deployment
- Static HTML5, CSS3, and Vanilla JavaScript (ES6+), hosted independently on GitHub Pages (`dotuannam/ets2026-part5-tests`).
- Unified UI framework matching `toeic-part5-hk3-test1`, enhanced with a 5-test selector (`Test 1` → `Test 5`) and cross-device lock/unlock state synchronization via Google Sheets Apps Script.

## 2. Exam Integrity & Administration
- Mandatory student full-name entry before starting tests.
- Sequential test availability: **only `Test 1` is unlocked by default**; `Test 2` through `Test 5` remain locked (`🔒`) until explicitly unlocked by the teacher inside the passcode-protected Admin tab (bảo mật xác thực qua máy chủ).
- Submit-only scoring (`X / 30` and `%`): locks selected inputs upon submission and keeps per-question answer keys completely hidden.
- Unified Google Sheets tab (`ETS2026_Part 5_Tests 1-5`) storing `ID`, `Timestamp`, `Test`, `Name`, `Score`, `Total`, `Percentage`, plus a `_AppConfig` state key for cross-device test unlock status.
