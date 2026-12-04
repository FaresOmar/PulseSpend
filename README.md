# PulseSpend

PulseSpend is a single-file personal finance and card expense tracker built with HTML, Tailwind CSS, Chart.js, and Lucide icons.

**Live App:** https://pulsespend-7429.web.app

## Features

- **Overview & Analytics:** Spend summaries, category breakdowns, recurring expense tracking, and interactive date period filtering.
- **Transactions & Budgets:** Searchable transaction list, manual transaction entry, SMS transaction parsing (**Paste SMS**), and category budget tracking.
- **Live Google Sheet Sync:** Sync transactions directly from a Google Apps Script Web App URL and optional secret token (stored locally in your browser).
- **Import & Export:** Auto-detecting bank CSV import, plus CSV and JSON backup exports.
- **Multi-Currency:** Supports EGP, USD, EUR, GBP, SAR, and AED.

## Local Development

Open `index.html` directly in your browser, or serve the directory with any static file server:

```bash
npx serve .
```

## Deploying to Firebase Hosting

Make sure you are signed in to Firebase (`npx firebase-tools login`), then run the cross-platform deploy script:

```bash
node deploy.js
```

## License

This project is licensed under the [MIT License](LICENSE).
