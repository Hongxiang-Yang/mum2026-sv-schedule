/**
 * MUM 2026 Student Volunteers Schedule Configuration
 *
 * 1. Set APPS_SCRIPT_URL and GOOGLE_SHEET_URL after deploying google-apps-script/Code.gs.
 * 2. Change ADMIN_PASSCODE before pushing to GitHub Pages (used by Hongxiang & Lucas
 *    to unlock the Organizer Admin page and edit required slot counts).
 */
window.MUM_CONFIG = {
  // Example: "https://script.google.com/macros/s/AKfycbxSG0BoY3XIaEZqkLLnM6bLF_DIHgiH-3paB7EGSYxWkPYBLgafTkR-AcNu6S8uPaSlrg/exec"
  APPS_SCRIPT_URL: "https://script.google.com/macros/s/AKfycbxSG0BoY3XIaEZqkLLnM6bLF_DIHgiH-3paB7EGSYxWkPYBLgafTkR-AcNu6S8uPaSlrg/exec",

  // Optional: direct link to the Google Sheet
  GOOGLE_SHEET_URL: "https://docs.google.com/spreadsheets/d/1fNqGl6koZTcxa9YBS8DkSUiM9LRdoQzxc7Tz95ia22M/edit?gid=605917926#gid=605917926",

  // Organizer Admin passcode (for Hongxiang & Lucas)
  ADMIN_PASSCODE: "mum2026",

  // Auto-refresh interval when connected to Google Sheets (in seconds)
  REFRESH_INTERVAL_SECONDS: 45,

  // Local fallback snapshot inside the GitHub Pages repo
  FALLBACK_JSON_URL: "./data/schedule.json",

  // Conference timezone (Glasgow, UK)
  CONFERENCE_TIMEZONE: "Europe/London"
};
