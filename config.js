// Application configuration for ETS 2026 TOEIC Part 5 (Test 1 - Test 7)
// Security note: Admin passcode is verified server-side via Google Apps Script; never stored in frontend.
window.APP_CONFIG = {
  APP_TITLE: "ETS 2026 TOEIC Part 5 (Test 1 – Test 7)",
  TOTAL_QUESTIONS_PER_TEST: 30,
  QUESTION_START: 101,
  QUESTION_END: 130,
  SHEET_NAME: "ETS2026_Part 5_Tests 1-5",
  CONFIG_KEY: "ets2026_part5_unlocked_tests",
  GRADING_CONFIG_KEY: "ets2026_part5_grading_modes",
  DEFAULT_GRADING_MODE: "right_wrong_only",
  DEFAULT_UNLOCKED: ["test1"],
  APPS_SCRIPT_URL: "https://script.google.com/macros/s/AKfycbzTyp0NFa1SbLwz_fSdT4-XnjBzO9A5npU2dApcTuYHIIpxskJ97TYLcTgFTyr2-yiC/exec"
};
