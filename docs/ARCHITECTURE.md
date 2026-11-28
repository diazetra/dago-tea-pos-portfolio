# Architecture & Technical Notes

This document describes how Dago Téa POS structures its 10-sheet Google Sheets database, handles role-based security, synchronizes devices with low latency, and computes historical reports without mutating raw records.

## 1. Ten-Sheet Database Schema

Google Sheets serves as both the persistence layer and an optional back-office spreadsheet view. Every write operation uses `LockService.getScriptLock()` to prevent race conditions during concurrent cashier or kitchen edits.

| Sheet | Primary Columns | Purpose |
| :--- | :--- | :--- |
| `Dashboard` | Summary KPIs & formulas | Spreadsheet executive overview |
| `Menu Hari Ini` | `D10:L109` (100 slots), `H3` (PO status), `D113` (WA broadcast) | Daily active menu switches, quotas, today's ordered counts |
| `Input Pesanan` | `D12:H111` (100 slots) | Legacy spreadsheet manual order form |
| `Bank Menu` | `D5:M104` (100 slots) | Master menu catalog, sell price, HPP (`Col H`), readable recipe summary (`Col L`), structured JSON ingredients (`Col M`, max 40 items/dish) |
| `Rekap Dapur` | `D6:M` (`D` = Order Row ID, `L` = Ready checkbox, `M` = `Hari Ini?` formula) | Per-item kitchen queue; preserves historical rows while filtering daily progress to today (`M = TRUE`) |
| `Pesanan Harian` | `D2:U` (`D` = timestamp, `F` = buyer, `H` = detail, `L` = net total, `M` = packed, `N` = payment status, `S` = amount paid, `U` = owner discount) | Master transaction ledger; deletions clear row contents without calling `deleteRow()` so Order IDs (`rowNum`) remain stable |
| `Rekapitulasi Masakan Harian` | `D5:P104` | Per-dish cooked/remaining summary |
| `Omzet` | `G7` (operational cost) | Financial summary & operational cost storage |
| `Arsip Penjualan` | `D4:M` | Daily non-cumulative archive grouped by 5 categories |
| `Panduan` | `D3:E10` | Operational guide steps rendered inside the web app |

## 2. Role-Based Security Model

Access control is enforced on the server inside `webapp_server.gs`, not merely hidden in the UI:

- **PIN Verification (`verifikasiPinPemilik`):** reads the configured PIN from `PropertiesService` (default `123456`). Failed attempts increment a counter in `CacheService` with a 5-minute TTL; after 5 consecutive failures, further attempts are rejected until the cooldown expires.
- **Session Tokens:** successful verification issues a UUID token stored in `CacheService` (`OWNER_TOK_<uuid>`) for 8 hours. Locking Owner Mode calls `kunciModePemilik(token)` to immediately evict the token from cache.
- **Server-Side Data Masking:** when `ambilDataPosWebApp(ownerToken, periodOpts)` receives an empty or invalid token, `bankMenu`, `omzet`, `arsip`, `dashboard.keuangan`, and `pesananHarian.totalRp` are all explicitly returned as `null`.
- **Protected Write Endpoints:** saving Bank Menu items, updating operational costs, deleting orders, closing PO, saving archives, entering backdated orders, and applying owner discounts all call `requireOwnerToken_(token)`.

## 3. Low-Latency Cross-Device Sync

Opening a Google Spreadsheet on every poll is slow (~1.5 to 3 seconds) and consumes quota. Instead, Dago Téa POS combines three triggers:

1. **2-second `CacheService` fast ping (`cekPingPesananCepat`):** every mutation writes a millisecond timestamp to `DATA_REV_CACHE_KEY_`, and new live orders append a compact payload to `ORDER_PING_CACHE_KEY_`. Clients poll `CacheService` every 2 seconds (~5ms server time, zero `SpreadsheetApp` calls).
   - New order ping -> displays banner, plays chime + Indonesian speech synthesis (with top-level PWA `postMessage` audio fallback), and refreshes UI immediately.
   - Non-order write ping (kitchen check, payment change, menu edit) -> silently refreshes UI without triggering a false new-order alarm.
2. **15-second spreadsheet fallback (`cekPesananTerbaru`):** catches manual rows typed directly inside Google Sheets.
3. **60-second safety refresh:** runs automatically only when no modal is open, no input field is focused, and no unsaved edits exist.

## 4. Per-Menu Notes & Comma-Safe Parsing

Per-menu customer requests are stored inline inside `Pesanan Harian!H` (`Detail Pesanan`) using bracket notation:

```text
2x Ayam Bakar [Paha + Dada, sambal pisah], 1x Lontong Sayur [Tidak pedas]
```

Because notes themselves frequently contain commas, both backend (`splitDetailParts_`) and frontend (`splitDetailParts`) use a bracket-depth parser rather than `String.split(',')`. This guarantees accurate order editing, historical HPP fallback, monthly dish aggregation, and daily archive counts.

## 5. Daily 00:00 Kitchen Reset & Period Reporting

- **Operational views (`Dashboard`, `Rekap Dapur`):** strictly filter to `todayIso` (and detect local midnight rollover on long-running tablets via `state.lastLocalDateKey`). Yesterday's rows stay preserved in `Rekap Dapur` and `Pesanan Harian`.
- **Reporting views (`Pesanan Harian`, `Rekapitulasi Masakan Harian`, `Omzet`):** accept independent period selectors via `ambilDataPosWebApp(token, { pesanan, rekap, omzet })`:
  - `''` or today's `YYYY-MM-DD` -> `Hari Ini` (default)
  - `YYYY-MM` -> `Bulanan` (aggregates every matching day in that month)
  - Past `YYYY-MM-DD` -> `Tanggal Tertentu`
- **Historical Fallback:** backdated orders intentionally bypass today's `Rekap Dapur` queue. When computing `Bulanan` or `Tanggal Tertentu` reports in `Rekapitulasi Masakan` and `Omzet`, the backend falls back to parsing `Detail Pesanan` for any order ID not present in `Rekap Dapur`, keeping portion totals and HPP accurate across arbitrary past dates.
