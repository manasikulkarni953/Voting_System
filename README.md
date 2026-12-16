# Taraj Global — People's Choice Manager Voting

A small Node.js voting application matching the supplied dark/purple voting-page reference.

## Included

- Two nominees: Prathamesh Kamble and Maroof Shaikh.
- Anonymous duplicate-vote prevention using an automatic server-signed `HttpOnly` voter token cookie (with `localStorage` backup), hashed separately in `data/eligibility.json` without linking to ballots.
- Records anonymous page-open and vote events without storing employee identities, IP addresses, or browser user-agents alongside ballots.
- Admin-only audit page at `/admin`.
- Excel workbook automatically refreshed at `data/voting-audit.xlsx` after each logged open or vote (or streamed on demand in Redis mode). It contains `Summary`, `Access Log` and `Votes` sheets.
- Server-side input validation and atomic concurrency-safe writes.

## Run locally

Requires Node.js 20 or newer.

```bash
npm install
cp .env.example .env
```

Edit `.env` and set a strong `ADMIN_PASSWORD`, then:

```bash
npm start
```

Open `http://localhost:3000`. Admin: `http://localhost:3000/admin` (browser prompts for the username and password).

## Hosting / production

1. Upload the project to a Node.js hosting environment.
2. Run `npm install` and configure the environment variables from `.env.example` in the hosting control panel.
3. Set a long, unique `ADMIN_PASSWORD`.
4. Set `TRUST_PROXY=1` only if the hosting provider confirms the app is behind one trusted reverse proxy (e.g., Vercel). If the provider uses a different proxy chain, configure the trust setting for that exact topology before relying on client IP values.
5. **Storage:**
   - **Serverless (Vercel / AWS Lambda):** Connect an Upstash Redis / Vercel KV store and set `KV_REST_API_URL` & `KV_REST_API_TOKEN` (or `UPSTASH_REDIS_REST_URL` & `UPSTASH_REDIS_REST_TOKEN`) in your deployment environment variables. If omitted on a read-only filesystem, the app falls back to ephemeral `/tmp` storage so requests do not crash with `EROFS`, though data will reset between cold starts.
   - **Single-instance Node host (VPS / Render / Railway):** Use HTTPS and keep the `data/` directory (or `DATA_DIR`) persistent and writable by the Node process. Back it up.
6. Restrict `/admin` to authorised administrators. Do not publish the `data/` folder as static web content.

In local file-storage mode, the app writes the Excel workbook to `data/voting-audit.xlsx` on the server; in Redis/serverless mode, `/admin/export` generates and streams the workbook directly in memory. Download the workbook from the authenticated admin page.

## Anonymity & browser-token notes

- When a visitor opens the voting page, the server automatically assigns a signed `HttpOnly` voter token cookie (`tg_voter`, plus a `localStorage` backup) so the user does not need to log in or enter any code.
- Refreshing the page preserves the same signed token and prevents duplicate votes from that browser (`409` on repeat submissions).
- Eligibility records (`data/eligibility.json` or `${REDIS_KEY_PREFIX}:tokens:used` in Redis) store only HMAC-SHA256 hashes of voted tokens, completely separate from anonymous ballots (`{ id, nomineeId, nominee, timestamp }`).
- Set `VOTER_TOKEN_SECRET` in `.env` (and keep it fixed for the duration of a voting event) so tokens remain valid across restarts/instances.
- Limitation: Because no login or per-employee code is required, opening Incognito/Private mode, clearing browser cookies and site data, or using a different browser/device creates a fresh browser session.

## Data files

- `data/eligibility.json` — hashed voted browser tokens (no nominee data).
- `data/records.json` — anonymous operational vote and access records (no token/employee/IP data).
- `data/voting-audit.xlsx` — anonymous Excel audit export.
- `data/` is intentionally excluded from the public static directory.
