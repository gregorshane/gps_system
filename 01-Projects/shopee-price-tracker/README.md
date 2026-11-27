# Shopee 24/7 Price Tracker 🚀

Automated cloud monitor for Shopee Philippines product prices running on GitHub Actions. Checks prices every hour, records price history, and delivers instant push notifications to your Telegram when a price drop is detected.

## Monitored Product
- **Item**: Tribit StormBox 2 Bluetooth Speaker 34W (360° Surround Sound)
- **Model**: Stormbox 2 (New Ver)
- **Shopee Link**: https://ph.shp.ee/FUjUmUmf

## How It Works
1. Runs via **GitHub Actions** schedule (every 1 hour) completely free in the cloud.
2. Uses **Playwright Headless Chromium** to render the dynamic Shopee single-page app and extract real-time live prices.
3. Automatically updates `last_price.json` with the latest timestamp and price.
4. Sends alerts to your personal Telegram via Telegram Bot API when:
   - Initialized (first run)
   - Price drops (with savings calculation)
   - Price increases
