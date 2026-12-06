# $-Tracker — Expense Tracker

Original source export from AppDeploy app `tracker-5izzcd`, saved snapshot `1794937637176`.

## Project files

This repository contains the 16 source/configuration files from that saved snapshot, preserving their paths and contents.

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

## Important platform dependency note

The saved `package.json` lists React, React DOM, Vite, TypeScript, Tailwind CSS and related tooling. The application source imports AppDeploy platform modules such as `@appdeploy/client` and `@appdeploy/sdk`, but those packages are not listed in the saved `package.json`. The backend also relies on AppDeploy-hosted API/database services. Therefore, this is a source backup; a local run may require AppDeploy-specific dependencies and a compatible backend/authentication setup.

No application features have been changed in this export.
