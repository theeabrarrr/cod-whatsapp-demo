# **PRD.md — WhatsApp COD Order Confirmation & 1-Second Profit/RTO Demo System**

Product Requirements Document & Technical Implementation Blueprint

# **System Metadata**

* **Version:** 1.1.0 (Dual-Mode Demo & Productized Client Template)  
* **Owner / Architect:** Muhammad Abrar  
* **Build Environment:** Google Antigravity IDE (Gemini 4 Carbon / Opus 5.5)  
* **Runtime Stack:** Google Sheets \+ Google Apps Script Web App \+ Meta WhatsApp Cloud API \+ Google AI Studio (Gemini Flash-Lite Free Tier)  
* **Infrastructure Cost:** \$0 / PKR 0 hosting (operates 24/7 on Google Cloud serverless infrastructure)

# **1\. Problem Statement & Core Goal**

## **1.1 Context & Problem Analysis**

Pakistani e-commerce merchants operating on Cash-on-Delivery (COD) experience substantial margin erosion, routinely losing \~18% to 22% of shipped inventory to Return-to-Origin (RTO). Primary drivers include unverified impulse orders, bogus addresses, and buyer hesitation, while daily profit, courier fees, and return losses are tracked manually across fragmented spreadsheets.

## **1.2 Core Demo Objective**

Build a lightweight, resilient two-minute live-demo system deployed inside a single Google Sheet and bound Google Apps Script Web App supporting two switchable operating modes controlled via `Config!B8` (`WhatsApp_Mode`):

* **STARTER\_WAME (Default):** Tailored for small/medium COD sellers with \$0 / PKR 0 per-message cost, utilizing the seller's existing phone or WhatsApp Business app via 1-tap pre-filled `wa.me` confirmation links and manual `Confirmation_Status` dropdown updates.  
* **PRO\_CLOUD\_API:** Designed for high-volume COD brands seeking hands-free Meta WhatsApp Cloud API v21.0 automation with interactive Confirm/Cancel buttons, `doGet`/`doPost` webhooks, and Gemini Flash-Lite Roman Urdu intent classification.Accepts incoming orders via a single-click "Simulate New Order (Demo)" menu button or an external JSON webhook (Shopify, WooCommerce, custom forms), automatically routing based on active mode.  
* Executes instantaneous formula recalculations across the executive profit dashboard upon status changes in both modes, tracking true net margin, RTO courier losses saved, and exact Meta Cloud API running costs.

# **2\. System Architecture & Data Flow**

## **2.1 Dual-Mode Routing Architecture**

* Trigger Source (Demo UI Button or External JSON Webhook) \-\> Google Apps Script Engine (Phone Normalization \+ Idempotency Check) \-\> Mode Router (`Config!B8`):  
  * **Branch A — STARTER\_WAME Mode (\$0 / PKR 0 Messaging Cost):** Skips Meta Graph API calls, writes a static pre-filled `https://wa.me/{Phone_Normalized}?text={URL_Encoded_Msg}` URL via `encodeURIComponent()` into Column P (`WhatsApp_Link`), marks Column K (`WA_Msg_ID`) as `"Manual wa.me"`, and lets the operator send the message in one tap and update `Confirmation_Status` manually via dropdown (with an `onEdit(e)` trigger clearing Column P once Confirmed or Cancelled).  
  * **Branch B — PRO\_CLOUD\_API Mode (Full Hands-Free Automation):** Validates phone number, verifies Column K (`WA_Msg_ID`) is empty, dispatches interactive Confirm/Cancel buttons via Meta Graph API v21.0 `/messages`, logs returned `wamid.xxx` in Column K, ingests customer replies via `doPost(e)`, classifies Roman Urdu/English intent via 3-tier pipeline, and updates row status \+ styling automatically.  
* Both branches feed directly into Tab 2 (Dashboard) for real-time unit net P\&L, saved RTO courier losses, and `wamid.*` filtered Meta API cost tracking.

# **3\. Google Sheet Schema & Data Modeling**

The workbook contains three dedicated tabs: `Orders`, `Dashboard`, and `Config`.

## **3.1 Tab 1: Orders (Operational Ledger)**

| Col | Field Name | Data Type | Description & Formula Constraints |
| :---- | :---- | :---- | :---- |
| A | Order\_ID | String | Unique identifier and idempotency key (e.g., `ORD-1001`) |
| B | Timestamp | DateTime | Order receipt time (`YYYY-MM-DD HH:mm PKT`) |
| C | Customer\_Name | String | Recipient full name |
| D | Phone\_Normalized | String | Sanitized E.164 number without `+` prefix (e.g., `923001234567`) |
| E | City | String | Destination delivery hub (Karachi, Lahore, Islamabad, etc.) |
| F | Product\_SKU | String | Item identifier or bundle descriptor |
| G | Sale\_Price\_PKR | Number | Gross COD amount collectible from buyer |
| H | Product\_Cost\_PKR | Number | Unit Cost of Goods Sold (COGS) |
| I | Forward\_Courier\_PKR | Number | Outbound delivery charge (defaults to `Config!B3`, editable) |
| J | RTO\_Penalty\_PKR | Number | Return reverse-logistics fee (defaults to `Config!B4`) |
| K | WA\_Msg\_ID | String | Meta message ID (`wamid.xxx`) in PRO mode, or `"Manual wa.me"` in STARTER mode; idempotency guard |
| L | Confirmation\_Status | Enum | `Pending`, `Confirmed`, `Cancelled`, `Needs Review` |
| M | Customer\_Reply\_Raw | String | Verbatim button payload, webhook reply text, or manual operator notes |
| N | Delivery\_Status | Enum | `Awaiting Dispatch`, `In Transit`, `Delivered`, `Returned (RTO)` |
| O | Net\_Profit\_PKR | Formula | `=IF(L2="Cancelled", 0, IF(N2="Returned (RTO)", -J2, G2-H2-I2))` |
| P | WhatsApp\_Link | Static URLString | Script-generated `https://wa.me/{Phone}?text={Msg}` URL (via `encodeURIComponent`) populated when `Confirmation_Status = "Pending"` and automatically cleared by `onEdit(e)` once status becomes Confirmed or Cancelledstatic URL generated via Apps Script (encodeURIComponent()) on order creation when Confirmation\_Status \= "Pending"; automatically cleared via onEdit(e) trigger upon status change to prevent duplicate operator sends |

### **Conditional Formatting Rules on Orders**

* `Confirmation_Status = "Confirmed"`: Soft Green background (`#D9EAD3`), Dark Green text (`#274E13`)  
* `Confirmation_Status = "Cancelled"`: Soft Red background (`#F4CCCC`), Dark Red text (`#783F04`)  
* `Confirmation_Status = "Needs Review"`: Soft Yellow background (`#FFF2CC`), Dark Yellow text (`#7F6000`)  
* `Confirmation_Status = "Pending"`: Light Blue background (`#CFE2F3`), Dark Blue text (`#0B5394`)

## **3.2 Tab 2: Dashboard (1-Second Hisab-Kitab Executive View)**

| Metric Card | Target Calculation Formula | Purpose |
| :---- | :---- | :---- |
| Total Orders Received | `=COUNTA(Orders!A2:A)` | Aggregate order pipeline volume |
| Confirmed Orders & Rate | `=COUNTIF(Orders!L2:L, "Confirmed") / COUNTA(Orders!A2:A)` | Percentage of validated, shippable orders |
| Pre-Dispatch Cancellations | `=COUNTIF(Orders!L2:L, "Cancelled")` | Unshipped cancellations (direct RTO saves) |
| Courier Loss Avoided | `=COUNTIF(Orders!L2:L, "Cancelled") * Config!B4` | Capital protected by preventing RTO shipping fees |
| Pending / Needs Review | `=COUNTIF(Orders!L2:L, "Pending") + COUNTIF(Orders!L2:L, "Needs Review")` | Queue requiring automated or manual intervention |
| Delivered Orders Revenue | `=SUMIFS(Orders!G2:G, Orders!N2:N, "Delivered")` | Gross realized cash inflow |
| Confirmed Pipeline Value | `=SUMIFS(Orders!G2:G, Orders!L2:L, "Confirmed", Orders!N2:N, "<>Returned (RTO)")` | Expected dispatch cash pipeline |
| Realized RTO Losses | `=SUMIFS(Orders!O2:O, Orders!N2:N, "Returned (RTO)")` | Net negative capital impact from return fees |
| Net Realized Profit | `=SUM(Orders!O2:O)` | True programmatic bottom line (COGS \+ Courier adjusted) |
| Meta API Running Cost | `=COUNTIF(Orders!K2:K, "wamid.*") * Config!B5` | Utility messaging expense strictly for PRO\_CLOUD\_API dispatches (dispatches (STARTER\_WAME orders evaluate to PKR 0\) |

## **3.3 Tab 3: Config (Settings & Parameter Defaults)**

| Cell | Config Parameter | Sample / Default Value | Purpose |
| :---- | :---- | :---- | :---- |
| B2 | Brand Name | `Zayra Apparel PK` | Injectable brand name for WhatsApp confirmation messages |
| B3 | Default Forward Courier Fee | `220` | Standard outbound shipping charge in PKR |
| B4 | Default RTO Penalty | `380` | Reverse logistics and return handling loss in PKR |
| B5 | Meta Utility Message Cost | `4.15` | WhatsApp Cloud API utility rate per message in PKR |
| B6 | Demo Test Recipient Phone | `923xxxxxxxxx` | Verified target phone number for live demo simulations |
| B7 | Gemini Fallback Enabled | `TRUE` | Toggle switch for AI Roman Urdu intent classification |
| B8 | WhatsApp\_Mode | `STARTER_WAME` | Operating mode toggle: STARTER\_WAME (\$0 manual 1-tap wa.me links) vs. PRO\_CLOUD\_API (hands-free Meta Cloud API \+ Gemini webhook) |

*Note: Private secrets (`META_TOKEN`, `PHONE_NUMBER_ID`, `VERIFY_TOKEN`, `GEMINI_API_KEY`) are stored exclusively in `PropertiesService.getScriptProperties()` and never inside sheet cells.*

# **4\. Core Functional Requirements & Edge Cases**

## **4.1 FR-1: Phone Number Normalization & Sanitization**

* **Cleaning Pipeline:** The parsing routine strips all whitespace, hyphens, brackets, and leading `+` or `00` characters.  
* **Prefix Conversion:** Translates leading local formats (`03xx` or `3xx`) into `923xx` and validates exact 12-digit pattern `^923[0-9]{9}$`.  
* **Edge Case Behavior:** Invalid numbers bypass outbound dispatch, set `Confirmation_Status` \= `"Needs Review"`, log `Customer_Reply_Raw` \= `"Invalid Phone Number Format"`, and prevent unhandled script errors.

## **4.2 FR-2: Dual-Mode Outbound Confirmation & Lifecycle Cleanup**

* Reads `Config!B8` (`WhatsApp_Mode`) before acting:  
  * **STARTER\_WAME Branch:** Generates static pre-filled `https://wa.me/{Phone_Normalized}?text={encodeURIComponent(msg)}` link in Column P (`WhatsApp_Link`) and sets Column K (`WA_Msg_ID`) \= `"Manual wa.me"` (\$0 API cost). An installable/simple `onEdit(e)` trigger clears Column P automatically whenever `Confirmation_Status` is manually changed to Confirmed or Cancelled so operators never re-send completed ordersvia Apps Script encodeURIComponent() as https\://wa.me/{Phone\_Normalized}?text={URL\_Encoded\_Message} in Column P (WhatsApp\_Link). Sets Column K (WA\_Msg\_ID) to "Manual wa.me", incurs \$0 / PKR 0 API fees, and enables the operator to click the link to dispatch directly from WhatsApp. Once the status transitions out of Pending, an onEdit(e) trigger clears Column P to prevent duplicate sends.  
  * **PRO\_CLOUD\_API Branch:** Checks Column K (`WA_Msg_ID`) idempotency guard; if empty, sends HTTP POST to `https://graph.facebook.com/v21.0/{PHONE_NUMBER_ID}/messages` with Interactive Quick Reply Buttons (`CONFIRM_ORDER` / `CANCEL_ORDER`) or approved Utility Template (`order_confirmation_ur`) and writes returned `wamid.xxx` to Column K.

## **4.3 FR-3: Inbound Webhook & Multi-Tier Roman Urdu Classification (PRO\_CLOUD\_API)**

* **doGet(e):** Validates `hub.mode == "subscribe"` and `hub.verify_token` against script properties, returning `hub.challenge` with HTTP 200\.  
* **doPost(e):** Returns HTTP 200 immediately, ignores non-message status events (sent/delivered/read), deduplicates incoming message.id via `CacheService` (600-second TTL), matches sender phone bottom-up to the latest Pending order, and runs 3-tier classification:  
  * **Tier A (Deterministic):** Interactive button IDs (`CONFIRM_ORDER` / `CANCEL_ORDER`) or normalized keywords (yes, y, ok, okay, ji, han, haan, confirm, bhej dein, done \-\> Confirmed; no, cancel, nahi, nhi, mat bhejen \-\> Cancelled).  
  * **Tier B (Gemini Flash-Lite Fallback):** Ambiguous Roman Urdu statements (e.g., "kal bhejna abhi ghar par koi nahi" or "address change karna hai") are classified via Google AI Studio Gemini Flash-Lite returning strict JSON `{"intent": "CONFIRMED" | "CANCELLED" | "NEEDS_REVIEW"}`.  
  * **Tier C (Failsafe):** On API timeout (\>3500ms) or quota limit (HTTP 429), defaults to Needs Review (Yellow) while preserving verbatim text in `Customer_Reply_Raw`.

## **4.4 FR-4: Custom Spreadsheet Menu ("COD Automation")**

* **Simulate New Order (Demo):** Appends a realistic dummy order using `Config!B6`, checks `Config!B8` (`WhatsApp_Mode`), shows a toast indicating the active mode, and executes either the 1-tap `wa.me` link generation (STARTER\_WAME) or live Meta interactive button dispatch (PRO\_CLOUD\_API).  
* **Switch WhatsApp Mode (Starter / Pro):** One-click helper toggling `Config!B8` between `STARTER_WAME` and `PRO_CLOUD_API` during liveConvenience UI toggle function that alternates Config\!B8 between STARTER\_WAME and PRO\_CLOUD\_API with an active confirmation toast during live client demonstrations.  
* **Send Pending Confirmations:** Batch-processes rows where `Confirmation_Status == "Pending"` and `WA_Msg_ID` is empty.  
* **Setup / Verify Script Properties:** Native prompt flow to securely store API credentials in script properties.

# **5\. Engineering Governance & Implementation Plan**

## **5.1 Development Protocol**

Execute one milestone at a time. After verifying each milestone in isolation, update Section 6 (Implementation Progress & Changelog) in PRD.md and commit with a detailed atomic Git commit message.

## **5.2 Milestone Breakdown**

* **Step 1: Sheet Scaffolding (`setupSheetStructure.gs`):** Build Orders (Cols A–P), Dashboard (with `wamid.*` cost filter), Config (Cols B2–B8), dropdown validations, and conditional formatting.  
* **Step 2: Utilities & Config Engine (`utils.gs`):** Implement phone normalizer, bottom-up order lookup, CacheService idempotency helpers, and script property getters.  
* **Step 3: Dual-Mode Outbound Sender & Link Cleanup (`whatsappSender.gs`):** Implement `Config!B8` router, static `encodeURIComponent()` `wa.me` link generator, `onEdit(e)` link cleaner, and Meta Graph API v21.0 sender.  
* **Step 4: Inbound Webhook & Intent Classifier (`webhookHandler.gs`):** Implement doGet/doPost routes, deterministic matcher, and Gemini Flash-Lite JSON fallback.  
* **Step 5: Demo Menu & Integration Testing (`main.gs`):** Bind custom menu items, live mode switcher, and end-to-end sandbox verification.

# **6\. Implementation Progress & Changelog**

| Step | Status | Milestone Summary | Git Commit Ref |
| :---- | :---- | :---- | :---- |
| Step 0 | Done | Base System Architecture & PRD finalized | `chore(step-0): bootstrap GEMINI.md` |
| Step 0.1 | Done | Added Dual-Mode WhatsApp Confirmation Architecture (STARTER\_WAME vs. PRO\_CLOUD\_API), static WhatsApp\_Link lifecycle, wamid.\* cost filter, and cleaned duplicate sections | `chore(step-0): bootstrap GEMINI.md` |
| Step 0.2 | Done | Created GEMINI.md persistent agent rules, .gitignore, and initialized Git repo | `chore(step-0): bootstrap GEMINI.md` |
| Step 1 | Done | Sheet Scaffolding (`setupSheetStructure.gs`) | `feat(step-1): setupSheetStructure.gs & appsscript.json` |
| Step 2 | Done | Utilities & Core Functions (`utils.gs`) | `feat(step-2): utils.gs core utilities` |
| Step 3 | Done | Dual-Mode Outbound Sender & Link Cleanup (`whatsappSender.gs`) | `feat(step-3): whatsappSender.gs dual-mode sender` |
| Step 4 | Done | Webhook Endpoint & Intent Classifier (`webhookHandler.gs`) | `feat(step-4): webhookHandler.gs & classifier` |
| Step 5 | Done | Custom UI Menu & Live Integration Verification (`main.gs`) | `feat(step-5): main.gs menu & E2E verification` |

