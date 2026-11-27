# Shopee Price Tracker 24/7 (Tribit StormBox 2)

**Status:** Active / In Production  
**Target Product:** Tribit StormBox 2 Bluetooth Speaker 34W  
**Shopee Short Link:** `https://ph.shp.ee/FUjUmUmf`  
**Shopee Product URL:** `https://shopee.ph/product/6126403/9000336239` (Shop ID: `6126403`, Item ID: `9000336239`, Model ID: `226195374445`)  
**GitHub Repository:** [gregorshane/shoppe-price-tracker](https://github.com/gregorshane/shoppe-price-tracker)  
**Telegram Bot:** `@tribit_tracker_bot` (Chat ID: `7840815066`)  
**Baseline Catalog Price:** ₱3,599.00  

---

## 1. Overview & Architecture

Autonomous 24/7 cloud price tracker running on GitHub Actions that monitors Shopee Philippines product pricing and dispatches real-time Telegram alerts without requiring a locally running PC:

```mermaid
flowchart LR
    A["GitHub Actions Cron<br/>(15,45 * * * *)"] --> B["Ubuntu 22.04 Runner"]
    B --> C["Playwright Headless + Stealth"]
    C --> D["Shopee PH Product Page"]
    D --> E{"Price Evaluation"}
    E -- "Price Dropped" --> F["Telegram: 🔥 PRICE DROP ALERT!"]
    E -- "Price Unchanged" --> G["Telegram: ⏱️ Price Check Status Update"]
    E --> H["Commit last_price.json to git"]
```

---

## 2. Technical Stack
- **Language**: Python 3.11
- **Engine**: Playwright Headless Chromium with `playwright-stealth`
- **Cloud Runner**: GitHub Actions (`runs-on: ubuntu-22.04`)
- **Schedule**: `cron: '15,45 * * * *'` (Runs every 30 minutes at off-peak minutes)
- **Notifications**: Telegram Bot API (`sendMessage` with Markdown formatting)
- **State Storage**: `last_price.json` (auto-committed to repo `main` branch)

---

## 3. Deployment History & Runs
- **Run #7 - #10**: Playwright + Stealth integration verified, initial hourly updates delivered.
- **Run #11 (2026-11-19 2:43 PM PHT)**: 100% success; verified delivery of 30-minute status check to Telegram.
- **Commit `9dac781`**: Set schedule to `15,45 * * * *` and updated messaging to 30-minute status check.
