# Taraj Global — People's Choice Manager Voting

A small Node.js voting application matching the supplied dark/purple voting-page reference.

## Included

- Two nominees: Prathamesh Kamble and Maroof Shaikh.
- One vote per observed IP address.
- Records page-open events and successful votes with server-observed IP address, UTC timestamp and browser user-agent.
- Admin-only audit page at `/admin`.
- Excel workbook automatically refreshed at `data/voting-audit.xlsx` after each logged open or vote. It contains `Summary`, `Access Log` and `Votes` sheets.
- Basic rate limiting and server-side validation.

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

## Important IP-address limitations

- The recorded address is the address the server observes. VPNs, corporate gateways, mobile carrier NAT and shared Wi-Fi can cause multiple people to appear under one IP.
- The application enforces one vote per observed IP address (`409` on duplicate votes from the same IP). Review shared-network limitations carefully before deploying in an office behind a single NAT/gateway.
- Correct proxy configuration is essential. Incorrect `trust proxy` settings can cause spoofed or misleading IP values.
- The app records IP addresses and browser user-agent data, which may be personal data. The voter page displays a notice. Provide an appropriate internal privacy notice, restrict access, define a retention period, and delete records when no longer needed in accordance with your organisation's applicable policies and law.
- This starter uses JSON as its operational data store and regenerates Excel after each event. For high traffic, multiple application instances, or strict audit requirements, use a transactional database and a controlled export job.

## Data files

- `data/records.json` — operational records.
- `data/voting-audit.xlsx` — Excel audit export.
- `data/` is intentionally excluded from the public static directory.
