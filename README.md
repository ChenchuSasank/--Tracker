# $-Tracker — Expense Tracker

Original source export from AppDeploy app `tracker-5izzcd`, snapshot `1794937637176`.

## Source update

This repository now includes the profile validation repair, editable contact email, income and expense records, date-range filtering, spreadsheet import, calendar quarter labels, and mobile sidebar dismissal.

The existing root `index.html` redirect is unchanged. These GitHub source updates do not publish changes to the live AppDeploy app; deployment access must be restored before updating that deployment.

## Project files

The source files keep their AppDeploy paths. Older records without a record type continue to be treated as expenses.

## Local setup

Requirements: Node.js and npm.

```bash
npm install
npm run dev
```

Production build:

```bash
npm run build
npm run preview
```

## Spreadsheet import

The app accepts `.xlsx` and `.csv` files with a header row: Type, Date, Time, Category, Source/Sub-category, Amount, Currency, Remarks. Imports are limited to 100 valid rows at a time and are reviewed in the form before saving.

## Important platform dependency note

The application source imports AppDeploy platform modules such as `@appdeploy/client` and `@appdeploy/sdk`; the backend relies on AppDeploy-hosted API/database services. A local run may require AppDeploy-specific dependencies and a compatible backend/authentication setup.
