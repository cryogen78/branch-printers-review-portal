# Branch Printers Review Portal

![Node.js](https://img.shields.io/badge/Node.js-18%2B-339933?logo=node.js&logoColor=white)
![Express](https://img.shields.io/badge/Express-4.x-000000?logo=express)
![Storage](https://img.shields.io/badge/storage-JSON%20file-1f4e79)
![Export](https://img.shields.io/badge/export-Excel%20(.xlsx)-217346?logo=microsoftexcel&logoColor=white)
![License](https://img.shields.io/badge/license-MIT-blue)

A lightweight, self-hosted web portal that lets bank branches report the condition of their printers (Dot Matrix statement printers, Passbook printers and LaserJets) and lets a Head Office administrator download a consolidated Excel report. It replaces emailing spreadsheets back and forth with one validated form per branch.

> **Note:** all data shown in the screenshots is fictional sample data.

## Screenshots

| Branch selection | Printer form (previous submission loaded) |
|---|---|
| ![Landing](docs/screenshots/02-select-branch.png) | ![Form](docs/screenshots/03-form-loaded.png) |

| Validation feedback | Admin login | Admin dashboard |
|---|---|---|
| ![Validation](docs/screenshots/05-validation.png) | ![Admin login](docs/screenshots/06-admin-login.png) | ![Admin dashboard](docs/screenshots/07-admin-dashboard.png) |

## Features

- **Branch form** - pick a branch email, then report every printer type with 15 fields each; add extra printers of any type (max 20 per branch).
- **Re-editable** - a branch can reopen its saved submission and update it at any time.
- **Dual validation** - rules run in the browser for quick feedback and again on the server, which is authoritative (dates, amounts, required fields, duplicate serial numbers, repair-cost consistency).
- **Single source of truth** - the form is generated from the field definitions served by `/api/config`.
- **Admin area** - password-protected page showing "X of 14 branches submitted" and a one-click Excel download.
- **Excel report on demand** - two sheets: *Printers Review* and *Submission Status*.
- **Safe persistence** - atomic JSON writes through a serialised queue; data folder is never web-accessible.
- **Hardening basics** - HMAC-signed HttpOnly cookie (8 h), login rate limiting (5 attempts / 15 min), security headers, 200 KB body limit.

## Tech stack

| Layer | Technology |
|---|---|
| Server | Node.js, Express 4 |
| Frontend | Plain HTML, CSS and vanilla JavaScript (no build step) |
| Storage | One JSON file (`data/responses.json`) |
| Reporting | ExcelJS |
| Auth | Signed cookie using Node `crypto` (HMAC-SHA256) |

## Project structure

```
branch-printers-review-portal/
├── server.js                  # Express server, API, validation, storage, Excel export
├── package.json
├── public/
│   ├── index.html             # Branch form (landing page)
│   └── admin.html             # Admin login + download page
├── data/                      # Runtime data (git-ignored except .gitkeep and sample)
│   └── responses.sample.json  # Fictional example of the storage format
├── docs/
│   ├── screenshots/
│   ├── Branch-Printers-Review-template.xlsx
│   └── Portal-Documentation.pdf
├── .gitignore
├── LICENSE
└── README.md
```

## Getting started

Requires **Node.js 18 or newer**.

```bash
git clone https://github.com/cryogen78/branch-printers-review-portal.git
cd branch-printers-review-portal
npm install
npm start
```

Open <http://localhost:3003> for the branch form and <http://localhost:3003/admin> for the admin page.

### Admin password

| Method | How |
|---|---|
| Set your own | Windows cmd: `set ADMIN_PASSWORD=YourStrongPassword` - PowerShell: `$env:ADMIN_PASSWORD="YourStrongPassword"` - macOS/Linux: `export ADMIN_PASSWORD=...` (before `npm start`) |
| Auto-generated | If not set, a random password is generated on first start, printed in the console and saved in `data/admin-password.txt` |

### Try it with sample data

```bash
cp data/responses.sample.json data/responses.json     # Windows: copy data\responses.sample.json data\responses.json
npm start
```

### Run permanently (PM2)

```bash
npm install -g pm2
pm2 start server.js --name printer-review
pm2 save
```

## API overview

| Method | Endpoint | Auth | Purpose |
|---|---|---|---|
| GET | `/api/config` | none | Branch emails, printer types and field definitions |
| GET | `/api/branch?email=` | none | Branch name and its saved submission |
| POST | `/api/submit` | none | Validate and save a branch submission |
| POST | `/api/admin/login` | password | Issue the admin cookie |
| POST | `/api/admin/logout` | cookie | Clear the cookie |
| GET | `/api/admin/session` | cookie | Is the current browser logged in? |
| GET | `/api/admin/status` | admin | Submitted / total branches |
| GET | `/api/admin/download` | admin | Generate and stream the Excel report |

## Data storage

Everything is stored in `data/responses.json`, keyed by branch email. A new submission **replaces** the previous one for that email. See `data/responses.sample.json` for the format and `docs/Portal-Documentation.pdf` for a full explanation of modules and data flow.

## Security notes and limitations

- Branch access is **trust-based**: anyone who can reach the server can select any branch email. Run it on an internal network or behind a VPN/reverse proxy.
- Serve it over HTTPS if exposed beyond a trusted LAN (the cookie does not set the `Secure` flag).
- Only one submission per branch is kept (no history).
- Never commit `data/` contents; the `.gitignore` already excludes them.

## Back up

Copy the `data/` folder (it holds responses, the session key and the admin password file).

## Roadmap ideas

- Per-branch login (OTP or SSO) instead of a dropdown
- Submission history / audit trail
- Move storage to SQLite or PostgreSQL
- Dashboard charts (condition, repair cost by branch)
- Docker image

## License

MIT - see [LICENSE](LICENSE).
