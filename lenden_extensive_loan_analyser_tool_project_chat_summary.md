# Lenden Extensive Loan Analyser Tool — Project Documentation & Summary

## 1. Project Overview
The **Lenden Extensive Loan Analyser Tool** is a Chrome Extension built on **Manifest V3** designed to automate the ingestion, persistence, and matrix-based financial analysis of LenDenClub P2P lending portfolios. It bridges historical Excel report imports with automated daily Gmail syncing to provide real-time cash flow projections (principal, interest, platform fees, and net payouts).

---

## 2. Core Technical Stack & Architecture
* **Platform:** Google Chrome Extension (Manifest V3)
* **Storage:** IndexedDB (`LendenTrackerDB`) with `.put()` deduplication across three object stores:
  * `loans` (keyPath: `loanId`)
  * `orders` (keyPath: `orderId`)
  * `dailyPayouts` (keyPath: `id`)
* **Authentication:** OAuth 2.0 via `chrome.identity.getAuthToken` (verified via Google Cloud Console test user access).
* **Spreadsheet Parsing:** SheetJS (`lib/xlsx.full.min.js`) loaded inside both the frontend dashboard and via `importScripts()` in the background service worker.
* **Security / CSP Compliance:** All custom JavaScript is strictly separated into external files (`background.js`, `dashboard.js`, `db.js`) to comply with Manifest V3 Content Security Policy (`script-src 'self'`).

---

## 3. Key Features & Requirements

### A. Historical Seeding & Local Persistence
* Supports manual upload of historical LenDenClub `.xlsx`, `.xls`, and `.csv` reports (**Investment Report** and **Repayment Report**).
* Automatically scans for the dynamic header row containing `"Loan ID"`.
* Seeds records into IndexedDB so data persists across browser sessions without requiring re-uploads.
* On dashboard load (`DOMContentLoaded`), automatically queries `LendenTrackerDB` and renders the analytics matrices immediately.

### B. Automated & Manual Gmail Sync Engine
* **Sync Modes:**
  * **First/Full Sync:** Scans the past 365 days (`after:YYYY/MM/DD`) on initial install.
  * **Daily Sync:** Triggered automatically every 24 hours (`periodInMinutes: 1440`) via `chrome.alarms` for a 2-day lookback window.
  * **Manual Sync:** UI controls in `dashboard.html` allow triggering syncs for Past 2 Days, Past 1 Year, or Custom Days (1–365).
* **Chronological Processing:** Reverses Gmail API search results (`messages.reverse()`) so emails are processed linearly from **oldest to newest**, ensuring sequential state updates.
* **Recursive MIME Extraction:** Traverses nested email payload structures (`multipart/mixed` $\rightarrow$ `multipart/alternative`) to locate all binary attachments.
* **Binary Attachment Decoding:** Converts Gmail base64url attachment payloads into `Uint8Array` buffers for direct SheetJS parsing inside `background.js`.

### C. Matrix Analytics & UI Controls
* **Table 1 (Principal Matrix):** Displays loan-by-loan and monthly total principal receivables, highlighting paid installments (`✓`) vs. pending installments.
* **Table 2 (Payout Breakdown Matrix):** Displays monthly breakdowns across 4 sub-columns per month:
  1. *In bank* (`Total Received - Platform Fee`)
  2. *Platform fee*
  3. *Principal*
  4. *Net profit* (`In bank - Principal`)
* **Independent Table Sorting:** Dedicated sorting dropdowns (`#sortW1` and `#sortW2`) above each table allow sorting independently by Disbursement Date (Oldest first, Newest first, or As in report).

---

## 4. Troubleshooting & Engineering Resolutions

| Issue Encountered | Root Cause | Resolution Implemented |
| :--- | :--- | :--- |
| **Syntax Error & CSP Violation in `dashboard.html`** | Unclosed event listener brace and inline `<script>` block blocked by Manifest V3 CSP. | Removed all inline `<script>` tags from `dashboard.html` and moved sync UI handlers into external `dashboard.js`. |
| **Blank Dashboard on Reload / Post-Sync** | Matrix rendering was only triggered by file `<input>` `change` events. | Added an async `DOMContentLoaded` routine in `dashboard.js` to fetch existing records from IndexedDB and render tables on startup. |
| **Attachments Found But Not Parsed** | `XLSX` was undefined in the isolated background service worker scope; nested MIME parts were skipped. | Added `importScripts('lib/xlsx.full.min.js')` to `background.js` and implemented recursive `extractAndProcessParts()`. |
| **Synced Loans Missing Monthly Columns** | Background worker initially saved minimal loan objects without calculating the `inst` schedule. | Upgraded `processEmailAttachment()` in `background.js` to compute full monthly amortization schedules (`inst`) matching dashboard requirements. |
| **Tenure Defaulting to 12 Months & Date Fallback** | Excel headers contained trailing whitespace/casing differences (e.g., `"Tenure (months) "`), and `parseFull` mishandled JS `Date` objects. | Normalized row keys (`.trim().toLowerCase()`) inside `pickKey()` and updated `parseFull()` to handle `Date` instances, Excel serial numbers, and string formats. |

---

## 5. File Structure Summary
* `manifest.json` — Extension permissions (`identity`, `alarms`, `storage`), OAuth client config, and background service worker registration.
* `background.js` — Service worker handling OAuth tokens, Gmail API queries, chronological message loops, recursive attachment decoding, SheetJS parsing, and IndexedDB upserts.
* `dashboard.html` — Clean, CSP-compliant UI layout with report uploaders, status filters, manual Gmail sync bar, and dual matrix containers.
* `dashboard.js` — Frontend controller handling file uploads, IndexedDB startup hydration, independent table sorting, and HTML matrix generation.
* `db.js` — Shared IndexedDB connection and helper utilities.
* `lib/xlsx.full.min.js` — Local SheetJS library bundle.

---

## 6. Verification & Maintenance Checklist
1. **Database Reset (When testing schema/parser updates):**
   * Open DevTools (`F12`) $\rightarrow$ **Application** $\rightarrow$ **IndexedDB** $\rightarrow$ Delete `LendenTrackerDB` (or run `indexedDB.deleteDatabase("LendenTrackerDB")` in Console).
2. **Extension Reload:**
   * Navigate to `chrome://extensions/` and click **Reload** after modifying `background.js` or `dashboard.js`.
3. **End-to-End Sync Verification:**
   * Click **Sync Now** with a custom day range (e.g., 10–30 days).
   * Confirm in Service Worker DevTools that messages process oldest-to-newest, attachments parse with exact tenures (e.g., 2 or 4 months) and order dates, and both dashboard tables render automatically upon completion.