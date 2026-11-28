# Dago Téa POS

A 10-module point of sale, kitchen checklist, cost-of-goods (HPP) calculator, and period reporting web app built for a daily culinary pre-order and dine-in business. It runs on Google Apps Script and Google Sheets with a Progressive Web App (PWA) shell, eliminating monthly server and database costs while keeping the entire dataset directly editable in Google Sheets.

![Dago Téa POS Owner Dashboard](docs/screenshots/desktop-dashboard-owner.png)

## Live Interactive Demo

Try the full 10-module interface directly in your browser using the built-in client-side mock backend (no Google account required):

- **Live Demo:** [https://diazetra.github.io/dago-tea-pos-portfolio/](https://diazetra.github.io/dago-tea-pos-portfolio/)
- **Owner PIN (demo):** `123456`
- **What you can test:** create orders with fractional portions (`0.5`) and per-menu notes, assign dine-in tables (`Meja 1/2/3`), toggle kitchen readiness with two-way packing sync, build a 40-ingredient HPP recipe in Bank Menu, switch between `Hari Ini`, `Bulanan`, and `Tanggal Tertentu` reports, toggle Dark Mode, and lock Owner Mode to inspect staff data masking.

## Problem and Engineering Goals

Small daily culinary businesses often track WhatsApp pre-orders, walk-in tables, kitchen packing, and unpaid tabs across disconnected chat threads and paper notes. Off-the-shelf POS subscriptions add fixed monthly fees and lock financial records behind proprietary exports.

I built Dago Téa POS around five practical constraints:

1. **Zero monthly infrastructure cost:** Google Sheets acts as the 10-sheet database, Google Apps Script serves the web app and JSON RPC endpoints, and GitHub Pages hosts the installable PWA shell.
2. **Strict role separation:** cashiers and kitchen staff work without friction, while menu unit costs (HPP), margins, net profit, sales archives, owner discounts, backdated entries, and order deletion require a server-verified Owner PIN.
3. **Fast cross-device sync:** kitchen tablets and cashier phones detect incoming orders within ~2 seconds using Apps Script `CacheService` without repeatedly opening the spreadsheet, backed by a 60-second safe auto-refresh and audio chime/TTS alerts.
4. **Daily kitchen reset with full history:** kitchen progress and portion counts reset automatically at 00:00 each day while keeping every historical transaction and dish row intact in Google Sheets for monthly and date-specific reports.
5. **Accessible, phone-first UI:** responsive from 390px phones to desktop monitors, with Light and Dark themes verified across 21 WCAG 2.1 AA contrast pairs.

## Core Modules (10 Views)

| Module | Access | Key Capabilities |
| :--- | :--- | :--- |
| **Dashboard** | Cashier / Owner | Daily operational overview, kitchen progress bar, top 5 dishes, category breakdown, recent orders, and owner-only revenue/profit cards |
| **Menu Hari Ini** | Cashier / Owner | Toggle up to 100 menu slots active/inactive, set daily portion quotas, auto-generate sorted WhatsApp broadcast text, open/close PO status |
| **Input Pesanan** | Cashier / Owner | Fast menu search and A-Z category sorting, fractional quantities (`0.5`), per-menu request notes (`+ Catatan`), dine-in table selector (`Meja 1/2/3`, optional customer name), owner-only backdate and custom discount |
| **Bank Menu** | Owner (PIN) | 100 master menu slots with optional per-item HPP ingredient calculator (up to 40 ingredients per dish, exact Rp1 step, autocomplete from existing ingredients, live profit and margin preview) |
| **Rekap Dapur** | Cashier / Owner | Live daily kitchen checklist with per-item notes and two-way sync (marking all items of an order ready automatically marks the order packed) |
| **Pesanan Harian** | Cashier / Owner | Order management with `Hari Ini` (default), `Bulanan`, and `Tanggal Tertentu` filters, payment status updates, partial payment (DP/installment) tracking, edit menu items, WhatsApp payment reminders, and owner-only delete |
| **Rekapitulasi Masakan** | Cashier / Owner | Per-dish portion summary across `Hari Ini`, `Bulanan`, or `Tanggal Tertentu` with status filters (`Semua`, `Sisa`, `Selesai`, `Sisa & Selesai`) |
| **Omzet & Laba Bersih** | Owner (PIN) | Daily, monthly, or custom-date revenue, owner discounts, Cash vs Transfer/QRIS split, automatic HPP calculation (with historical `Detail Pesanan` fallback), operational cost input, net profit, and unpaid tab tracker |
| **Arsip Penjualan** | Owner (PIN) | Non-cumulative daily sales archives grouped by 5 categories, updated automatically when closing PO or entering backdated orders |
| **Panduan** | Cashier / Owner | Daily workflow guide, PWA installation instructions, and owner PIN change form |

## Visual Preview

### Order Entry (Per-Menu Notes, Table Selector, Owner Backdate & Discount)
![Input Pesanan](docs/screenshots/desktop-input-pesanan.png)

### Bank Menu & 40-Ingredient HPP Calculator
![Bank Menu HPP Calculator](docs/screenshots/desktop-bank-hpp.png)

### Monthly Omzet & Net Profit Report (`Hari Ini` / `Bulanan` / `Tanggal Tertentu`)
![Monthly Omzet Report](docs/screenshots/desktop-omzet-monthly.png)

### Dark Theme & Mobile 390px Responsive Layout
![Dark Mode Dashboard](docs/screenshots/desktop-dark-mode.png)
![Mobile 390px Light and Dark](docs/screenshots/mobile-390-preview.png)

## System Architecture

```mermaid
flowchart LR
    U[Cashier / Kitchen / Owner Device] --> PWA[PWA Shell<br/>index.html + sw.js + manifest.json]
    PWA -->|iframe + postMessage audio relay| GAS[Google Apps Script Web App<br/>doGet + JSON RPC endpoints]
    GAS -->|2s fast ping & revision check| CACHE[CacheService<br/>Order Ping + Session Tokens + Rate Limit]
    GAS -->|LockService + batched range I/O| GS[(Google Sheets<br/>10-Sheet Database)]
    GAS -->|Owner PIN storage| PROPS[PropertiesService]
```

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the full 10-sheet schema, role masking boundary, two-way kitchen sync algorithm, and bracket-aware order parser.

## Tech Stack

- **Backend:** Google Apps Script (JavaScript ES5/V8 runtime), `LockService`, `CacheService`, `PropertiesService`, `SpreadsheetApp`
- **Database:** Google Sheets (10 linked operational sheets with dynamic array formulas)
- **Frontend:** Vanilla HTML, CSS (two-layer semantic design tokens for Light and Dark modes), and zero-framework JavaScript
- **PWA Wrapper:** Web App Manifest, Network-First Service Worker, top-level Web Audio fallback relay for cross-origin iframe notifications
- **Tooling & Verification:** Zero-dependency Node.js bundler (`scripts/build-apps-script.mjs`, `scripts/build-demo.mjs`) and Node VM test suites (`node:vm`, `node:assert`)

## Project Structure

```text
.
├── index.html                        # GitHub Pages live interactive demo (auto-built)
├── package.json                      # Zero-dependency build & test scripts
├── docs/
│   ├── ARCHITECTURE.md               # Schema, sync protocol, and security notes
│   └── screenshots/                  # Clean desktop, dark, mobile, and social preview images
├── scripts/
│   ├── build-apps-script.mjs         # Bundles src/apps-script/* -> dist/WarungDagoTea_AppsScript.gs
│   ├── build-demo.mjs                # Bundles pos_webapp.html + demo-backend.js -> index.html
│   └── demo-backend.js               # Stateful in-browser mock implementation of google.script.run
├── src/
│   ├── apps-script/
│   │   ├── sheet_automation.gs       # Sheet menus, triggers, 2-way sync, daily archive, sidebar
│   │   ├── webapp_server.gs          # POS Web App API, PIN auth, HPP engine, period reports
│   │   └── pos_webapp.html           # 10-module responsive POS UI
│   └── pwa/                          # Sanitized PWA shell (manifest, sw.js, icons, index.html)
├── dist/
│   └── WarungDagoTea_AppsScript.gs   # Single-file Apps Script artifact ready to paste
└── tests/
    ├── verify_pos_webapp.mjs         # WCAG 2.1 AA (21 pairs) + security + functional VM tests
    ├── verify_10sheet_vm.mjs         # Sheet automation & Monitor Suara VM tests
    ├── verify_sidebar.mjs            # Sidebar DOM binding and interaction simulation tests
    └── verify_sanitization.mjs       # Automated check preventing leaked IDs or personal paths
```

## Running Build & Tests Locally

Requires Node.js 18+ (no `npm install` needed; zero external dependencies).

```bash
# Rebuild dist/WarungDagoTea_AppsScript.gs and the interactive demo index.html
node scripts/build-apps-script.mjs
node scripts/build-demo.mjs

# Run all 4 automated verification suites
node tests/verify_pos_webapp.mjs
node tests/verify_10sheet_vm.mjs
node tests/verify_sidebar.mjs
node tests/verify_sanitization.mjs
```

Verified automated checks include:
- **21/21 WCAG 2.1 AA contrast ratios** across Light and Dark semantic token pairs
- **Server-side staff masking** (`bankMenu`, `omzet`, `arsip`, `dashboard.keuangan`, and `pesananHarian.totalRp` return `null` without a valid Owner token)
- **PIN brute-force protection** (5 wrong attempts trigger a 5-minute lockout) and instant token revocation on lock
- **Transactional logic** (fractional portions, partial DP payments to auto-Lunas, edit order reconciliation, owner-only deletion without shifting row IDs, backdated archives, 40-ingredient HPP boundary checks, comma-safe per-menu notes, 100 menu slots, 00:00 daily kitchen reset, and `Hari Ini` / `Bulanan` / `Tanggal Tertentu` filtering)
- **Repository sanitization audit** verifying zero production Spreadsheet IDs, deployment URLs, personal addresses, or machine paths

## Deploying Your Own Instance

1. Prepare a Google Spreadsheet with the 10 sheets documented in [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).
2. Open **Extensions > Apps Script**, paste the contents of [dist/WarungDagoTea_AppsScript.gs](dist/WarungDagoTea_AppsScript.gs), and replace `YOUR_SPREADSHEET_ID` with your Spreadsheet ID.
3. Click **Deploy > New deployment > Web app** (`Execute as: Me`, choose your preferred access level) and copy the deployment `/exec` URL.
4. *(Optional PWA)* Replace `YOUR_DEPLOYMENT_ID` in [src/pwa/index.html](src/pwa/index.html) with your deployment ID and host `src/pwa/` on static HTTPS hosting (such as GitHub Pages or Netlify).
5. Change the default Owner PIN (`123456`) inside the **Panduan** tab (Owner Mode) or via **Warung Dago Tea > 7. Atur PIN Pemilik Web App** in Google Sheets.

## License

Released under the [MIT License](LICENSE).
