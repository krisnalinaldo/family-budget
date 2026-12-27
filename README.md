# Family Budget

A free household budget app built on Google Sheets and Apps Script. Your data stays in your own spreadsheet.

## Features
- Monthly budget: copy last month, skip items already paid
- Income and expense entries with search, edit and undo
- Spending trend and a breakdown chart (tap the top card)
- Transfer helper for two or more people
- Investment balances and history
- Automatic icons (changeable), hide amounts, automatic sync
- Phone and desktop layouts
- Settings for app name, people, currency, number format and accent colour

## Install (about 10 minutes, on a computer)
1. Create a new Google Sheet, then open **Extensions > Apps Script**.
2. Replace everything in `Code.gs` with this repository's `Code.gs`.
3. Click **+ > HTML**, name it `Index`, and paste in `Index.html`. Save.
4. Select the `setup` function in the toolbar, click **Run**, and allow access. (The app also runs it on first visit if you skip this.)
5. **Deploy > New deployment > Web app**. Execute as: *User accessing the web app*. Access: *Anyone with Google account*.
6. Open the web app link. Tap **Settings** to add your names and currency.
7. To share, give your household edit access to the Sheet and send them the link.

## Updating
Replace both files, then **Deploy > Manage deployments > Edit > Version: New version > Deploy**.

## Limits
Amounts are whole numbers (no cents). The interface is in English. Saving can take a few seconds.
