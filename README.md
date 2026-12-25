# LedgerLens — Personal Finance Dashboard

A general-purpose personal finance web app that replaces Excel tracking using **SheetJS** (file reading & `.xlsx` export) and **HyperFormula** (live cross-sheet & cross-file calculation). Nothing about any specific workbook's sheet names, columns, categories, cell positions, or values is hardcoded.

## Tech Stack
- **Frontend:** React 18, Vite, Tailwind CSS v4, Recharts, Lucide Icons
- **Backend:** Node.js, Express, MongoDB (Mongoose), JWT httpOnly cookies, `crypto.scrypt` password hashing, `multer` (in-memory only), Zod validation
- **Spreadsheet Engine:** SheetJS (`xlsx`) + HyperFormula (`gpl-v3`)

## Quick Start

1. **Install dependencies** (requires Node.js 20+):
   ```bash
   npm run install:all
   ```
2. **Environment variables** (optional for local dev):
   Copy `.env.example` to `.env`.
   - Leave `MONGODB_URI` empty in development to auto-start an embedded local MongoDB (`mongodb-memory-server`) persisted under `.mongo-data/`.
   - Set `MONGODB_URI` to connect to your own local MongoDB or MongoDB Atlas cluster.
   - Set a strong random `JWT_SECRET` (32+ characters) when running with `NODE_ENV=production`.
3. **Run in development:**
   ```bash
   npm run dev:server   # http://localhost:4000
   npm run dev:client   # http://localhost:5173 (proxies /api -> :4000)
   ```
4. **Or build & serve production bundle:**
   ```bash
   npm run build
   npm start            # http://localhost:4000
   ```

## Verification Tests
Run the full automated verification suite (tests `Finance_Sample_Workbook.xlsx`, generates a second workbook `Household_Budget_2026.xlsx` with a completely different layout + linked companion workbook `FX_Rates_2026.xlsx` + semicolon CSV, verifies saved mapping deduplication, security redaction, live HyperFormula edits/row inserts/deletes, totals mismatch detection, and Excel export round-trip):

```bash
npm test
```

## Security Guarantees
- Passwords are salted and hashed with `crypto.scrypt` (verified with `crypto.timingSafeEqual`).
- Uploads are processed strictly in memory; unredacted files never touch disk.
- Columns matching CVV/CVC/CSC/PIN/MPIN/OTP/password/secret are blocked and stripped before storage, preview, or logging.
- Full card number columns and Luhn-valid 13–19 digit sequences anywhere in cell text (including notes) or numeric cells are masked to last 4 digits (`•••• XXXX`).
