# GEMINI.md — Persistent Agent Rules & Project Architecture

This file is the authoritative engineering rulebook for the **WhatsApp COD Order Confirmation & 1-Second Profit/RTO Demo System** (`cod-whatsapp-demo`), derived from `PRD.md`. All code changes, reviews, and automation tasks MUST follow these rules without exception.

---

## 1. Project Overview & Runtime Stack

* **System Purpose:** Lightweight, resilient two-minute live-demo and productized template for Pakistani Cash-on-Delivery (COD) e-commerce merchants to curb Return-to-Origin (RTO) losses (~18–22% baseline) and compute instant unit P&L.
* **Runtime Stack:** Google Sheets + Google Apps Script (V8 runtime, timezone `Asia/Karachi` / PKT) + Meta WhatsApp Cloud API (`v21.0`) + Google AI Studio (`Gemini Flash-Lite` Free Tier).
* **Infrastructure Cost:** `$0` / `PKR 0` hosting (100% Google Cloud serverless execution).

---

## 2. Dual-Mode Architecture (`Config!B8` = `WhatsApp_Mode`)

Every order confirmation dispatch reads `Config!B8` (`WhatsApp_Mode`) at runtime and routes through one of two branches:

### Branch A — `STARTER_WAME` (Default, `$0` / `PKR 0` Messaging Cost)
* **Zero Meta API calls:** Never invokes Meta Graph API `UrlFetchApp` endpoints.
* **Static 1-Tap Link:** Generates `https://wa.me/{Phone_Normalized}?text={encodeURIComponent(msg)}` and writes it to `Orders!P` (`WhatsApp_Link`) when `Confirmation_Status === "Pending"`.
* **Idempotency Marker:** Sets `Orders!K` (`WA_Msg_ID`) to `"Manual wa.me"`.
* **Lifecycle Cleanup (`onEdit(e)`):** When an operator manually updates `Orders!L` (`Confirmation_Status`) to `"Confirmed"` or `"Cancelled"`, `onEdit(e)` MUST automatically clear `Orders!P` (`WhatsApp_Link`) to prevent duplicate sends.

### Branch B — `PRO_CLOUD_API` (Full Hands-Free Automation)
* **Idempotency Guard:** Dispatches only when `Orders!K` (`WA_Msg_ID`) is empty and `Orders!L` (`Confirmation_Status`) is `"Pending"`.
* **Outbound Dispatch:** POSTs to `https://graph.facebook.com/v21.0/{PHONE_NUMBER_ID}/messages` with Interactive Quick Reply buttons (`CONFIRM_ORDER` / `CANCEL_ORDER`), falling back to approved utility template `order_confirmation_ur` when required (e.g., Meta 24-hour window error `131047`).
* **Tracking:** Writes the returned `wamid.xxx` identifier into `Orders!K` (`WA_Msg_ID`) and keeps `Orders!P` clear.
* **Inbound Automation:** Receives replies via `doGet`/`doPost` webhooks, runs 3-tier Roman Urdu/English intent classification, and updates row status + verbatim reply automatically.

---

## 3. Google Sheet Schema & Formulas

The workbook contains exactly three tabs in order: `Orders`, `Dashboard`, and `Config`.

### Tab 1: `Orders` (Columns A–P)
| Col | Header | Type | Notes & Constraints |
| :--- | :--- | :--- | :--- |
| A | `Order_ID` | String | Unique ID and idempotency key (e.g., `ORD-1001`) |
| B | `Timestamp` | DateTime | `YYYY-MM-DD HH:mm PKT` (plain text `@`) |
| C | `Customer_Name` | String | Recipient full name |
| D | `Phone_Normalized` | String | Sanitized E.164 without `+` (`923001234567`), formatted plain text `@` |
| E | `City` | String | Destination delivery hub (Karachi, Lahore, Islamabad, etc.) |
| F | `Product_SKU` | String | Item identifier or bundle descriptor |
| G | `Sale_Price_PKR` | Number | Gross COD amount collectible from buyer |
| H | `Product_Cost_PKR` | Number | Unit Cost of Goods Sold (COGS) |
| I | `Forward_Courier_PKR` | Number | Outbound delivery charge (defaults to `Config!B3`) |
| J | `RTO_Penalty_PKR` | Number | Return reverse-logistics fee (defaults to `Config!B4`) |
| K | `WA_Msg_ID` | String | `wamid.xxx` (PRO) or `"Manual wa.me"` (STARTER); idempotency guard |
| L | `Confirmation_Status` | Enum | `Pending`, `Confirmed`, `Cancelled`, `Needs Review` |
| M | `Customer_Reply_Raw` | String | Verbatim button payload, webhook reply text, or error/operator note |
| N | `Delivery_Status` | Enum | `Awaiting Dispatch`, `In Transit`, `Delivered`, `Returned (RTO)` |
| O | `Net_Profit_PKR` | Formula | `=IF(L2="Cancelled", 0, IF(N2="Returned (RTO)", -J2, G2-H2-I2))` |
| P | `WhatsApp_Link` | String | Static `https://wa.me/{Phone}?text={Msg}` in STARTER mode when `Pending`; cleared on `Confirmed`/`Cancelled` |

**Conditional Formatting on `Orders!L2:L1000`:**
* `Confirmed`: Background `#D9EAD3`, Text `#274E13`
* `Cancelled`: Background `#F4CCCC`, Text `#783F04`
* `Needs Review`: Background `#FFF2CC`, Text `#7F6000`
* `Pending`: Background `#CFE2F3`, Text `#0B5394`

### Tab 2: `Dashboard` (1-Second Hisab-Kitab Executive View)
Must include all 10 PRD KPI formulas:
1. Total Orders Received: `=COUNTA(Orders!A2:A)`
2. Confirmed Orders & Rate: `=COUNTIF(Orders!L2:L, "Confirmed")` and `=IFERROR(COUNTIF(Orders!L2:L, "Confirmed") / COUNTA(Orders!A2:A), 0)`
3. Pre-Dispatch Cancellations: `=COUNTIF(Orders!L2:L, "Cancelled")`
4. Courier Loss Avoided: `=COUNTIF(Orders!L2:L, "Cancelled") * Config!B4`
5. Pending / Needs Review: `=COUNTIF(Orders!L2:L, "Pending") + COUNTIF(Orders!L2:L, "Needs Review")`
6. Delivered Orders Revenue: `=SUMIFS(Orders!G2:G, Orders!N2:N, "Delivered")`
7. Confirmed Pipeline Value: `=SUMIFS(Orders!G2:G, Orders!L2:L, "Confirmed", Orders!N2:N, "<>Returned (RTO)")`
8. Realized RTO Losses: `=SUMIFS(Orders!O2:O, Orders!N2:N, "Returned (RTO)")`
9. Net Realized Profit: `=SUM(Orders!O2:O)`
10. Meta API Running Cost: `=COUNTIF(Orders!K2:K, "wamid.*") * Config!B5` *(strictly filters `wamid.*` so `STARTER_WAME` orders evaluate to `PKR 0`)*

### Tab 3: `Config` (`B2:B8`)
* `B2`: Brand Name (default `'Zayra Apparel PK'`)
* `B3`: Default Forward Courier Fee (default `220`)
* `B4`: Default RTO Penalty (default `380`)
* `B5`: Meta Utility Message Cost (default `4.15`)
* `B6`: Demo Test Recipient Phone (default `'923xxxxxxxxx'`, plain text `@`)
* `B7`: Gemini Fallback Enabled (default `TRUE`)
* `B8`: `WhatsApp_Mode` (`STARTER_WAME` | `PRO_CLOUD_API`, default `'STARTER_WAME'`)

---

## 4. Security & Zero-Secrets Mandate

1. **No Secrets in Code, Sheets, or Logs:** `META_TOKEN`, `PHONE_NUMBER_ID`, `VERIFY_TOKEN`, and `GEMINI_API_KEY` MUST NEVER be committed to Git, stored in Google Sheet cells, or printed in `Logger.log` / `console.log` / UI alerts.
2. **Script Properties Only:** Store and read all secrets exclusively via `PropertiesService.getScriptProperties()`.
3. **Header-Based API Keys:** Pass `GEMINI_API_KEY` via the `x-goog-api-key` HTTP header, never in the URL query string.

---

## 5. Section 4 Edge Cases & Reliability Mandates

1. **FR-1 Phone Normalization & Sanitization:**
   * Strip all whitespace, hyphens, parentheses, brackets, dots, leading `+`, and leading `00` (without corrupting single leading `0` of `03xx`).
   * Convert leading `03xx` (11 digits) and `3xx` (10 digits) to `923xx`.
   * Validate exact 12-digit pattern `^923[0-9]{9}$`.
   * **Invalid Number Edge Case:** Never throw an unhandled exception. Bypass outbound dispatch, set `Confirmation_Status = "Needs Review"`, set `Customer_Reply_Raw = "Invalid Phone Number Format"`, and keep `WhatsApp_Link` empty.
2. **FR-2 Idempotency & Lifecycle Cleanup:**
   * Never append duplicate `Order_ID` rows.
   * Never dispatch if `WA_Msg_ID` is already populated or `Confirmation_Status !== "Pending"`.
   * `onEdit(e)` must handle single-cell and multi-row edits on `Orders!L2:L`, clearing `Orders!P` whenever status changes to `"Confirmed"` or `"Cancelled"`.
   * Never pre-fill formulas in empty `Orders` rows (which breaks `getLastRow()` and `appendRow()`).
3. **FR-3 Inbound Webhook & 3-Tier Intent Classification:**
   * `doGet(e)` validates `hub.mode === "subscribe"` and strict match of `hub.verify_token` against non-empty `VERIFY_TOKEN` property; returns `hub.challenge` (text) on success or `"Forbidden"` otherwise.
   * `doPost(e)` wraps execution in `try/catch` and ALWAYS returns HTTP 200 JSON. Ignores non-message status webhooks (`sent`, `delivered`, `read`).
   * Deduplicates `message.id` via `CacheService` with a `600`-second TTL.
   * Acquires `LockService.getScriptLock()` around sheet mutations and looks up the **latest** `"Pending"` order **bottom-up** by normalized phone.
   * **Tier A (Deterministic):** Matches `CONFIRM_ORDER` / `CANCEL_ORDER` button payloads and unambiguous normalized keywords/phrases (`yes`, `y`, `ok`, `okay`, `ji`, `han`, `haan`, `confirm`, `bhej dein`, `done` -> `Confirmed`; `no`, `cancel`, `nahi`, `nhi`, `mat bhejen` -> `Cancelled`). Multi-clause/ambiguous statements (e.g., `"kal bhejna abhi ghar par koi nahi"`, `"address change karna hai"`) MUST NOT falsely match Tier A and must fall through to Tier B.
   * **Tier B (Gemini Flash-Lite Fallback):** When `Config!B7` is `TRUE` and `GEMINI_API_KEY` exists, calls Gemini Flash-Lite requesting strict JSON `{"intent": "CONFIRMED" | "CANCELLED" | "NEEDS_REVIEW"}`.
   * **Tier C (Failsafe):** On API timeout (`> 3500ms`), HTTP `429`, API error, invalid JSON, or missing key, sets `"Needs Review"` while preserving the verbatim customer reply in `Customer_Reply_Raw`.
4. **FR-4 Custom Menu (`"COD Automation"`):**
   * Exposes: `Simulate New Order (Demo)`, `Switch WhatsApp Mode (Starter / Pro)`, `Send Pending Confirmations`, `Setup / Verify Script Properties`, and `Initialize / Repair Sheet Structure`.

---

## 6. Apps Script Global Scope Rules

* All `.gs` files share a single V8 global namespace:
  * **NO** ES module `import` / `export` or CommonJS `module.exports`.
  * **NO** duplicate top-level `const`, `let`, or function names across `.gs` files. Shared constants live in `utils.gs`; file-local constants in other `.gs` files must be function-scoped or uniquely named with a trailing underscore (`_`).
  * `onEdit(e)` is defined **only** in `whatsappSender.gs`; `onOpen(e)` is defined **only** in `main.gs`.

---

## 7. Build Sequence & Milestone Governance

1. **Step 0:** Bootstrap Git repo, `.gitignore`, `GEMINI.md`, and `PRD.md` Section 6 baseline.
2. **Step 1:** `appsscript.json` & `setupSheetStructure.gs` — Tabs (`Orders`, `Dashboard`, `Config`), schemas, validations, conditional formatting, formulas.
3. **Step 2:** `utils.gs` — Shared constants, phone normalizer, `Config` reader, bottom-up order lookup, `appendOrderRow`, `CacheService` 600s dedup, `LockService`, script property helpers.
4. **Step 3:** `whatsappSender.gs` — Dual-mode `Config!B8` router, `wa.me` generator, `onEdit(e)` link cleaner, Meta Graph API `v21.0` interactive/template sender.
5. **Step 4:** `webhookHandler.gs` — `doGet`/`doPost` routes, external order webhook ingestion, 3-tier Roman Urdu/English intent classifier.
6. **Step 5:** `main.gs` — `"COD Automation"` menu, demo order simulator, live mode toggle, property wizard, full E2E verification.

**Per-Milestone Protocol:** Execute ONE step at a time -> verify all edge cases for that step -> update `PRD.md` Section 6 (`Implementation Progress & Changelog`) -> create ONE detailed atomic Git commit -> verify clean `git status` before starting the next step.
