require("dotenv").config();
const express = require("express");
const helmet = require("helmet");
const ExcelJS = require("exceljs");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");

const { createStore } = require("./store");

const VOTER_COOKIE_NAME = "tg_voter";
const ONE_YEAR_MS = 365 * 24 * 60 * 60 * 1000;

const app = express();
const PORT = Number(process.env.PORT || 3000);
const ROOT = __dirname;
const store = createStore(ROOT);

if (process.env.TRUST_PROXY === "1") app.set("trust proxy", 1);

app.use(helmet({ contentSecurityPolicy: false }));
app.use(express.json({ limit: "20kb" }));

const NOMINEES = [
  { id: "prathamesh-kamble", name: "Prathamesh Kamble", label: "Nominee 1", initials: "PK" },
  { id: "maroof-shaikh", name: "Maroof Shaikh", label: "Nominee 2", initials: "MS" }
];

const asyncHandler = fn => (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);

function sanitizeVoteRow(row) {
  const matched = NOMINEES.find(n => n.id === row?.nomineeId || n.name === row?.nominee);
  return {
    id: String(row?.id || ""),
    nomineeId: matched ? matched.id : String(row?.nomineeId || ""),
    nominee: matched ? matched.name : String(row?.nominee || ""),
    timestamp: String(row?.timestamp || "")
  };
}

function sanitizeAccessRow(row) {
  return {
    id: String(row?.id || ""),
    event: String(row?.event || ""),
    timestamp: String(row?.timestamp || "")
  };
}

function getTokenSecret() {
  return process.env.VOTER_TOKEN_SECRET || process.env.VOTE_CODE_SECRET || "taraj-global-voter-token-v1";
}

function parseCookies(cookieHeader) {
  const out = {};
  for (const part of String(cookieHeader || "").split(";")) {
    const idx = part.indexOf("=");
    if (idx <= 0) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (key) {
      try { out[key] = decodeURIComponent(val); } catch { out[key] = val; }
    }
  }
  return out;
}

function signVoterToken(tokenId) {
  const sig = crypto.createHmac("sha256", getTokenSecret()).update(tokenId).digest("base64url");
  return `${tokenId}.${sig}`;
}

function verifyVoterToken(raw) {
  if (typeof raw !== "string") return null;
  const parts = raw.trim().split(".");
  if (parts.length !== 2) return null;
  const [tokenId, sig] = parts;
  if (!/^[0-9a-f-]{16,64}$/i.test(tokenId) || !sig) return null;
  const expected = crypto.createHmac("sha256", getTokenSecret()).update(tokenId).digest("base64url");
  const a = Buffer.from(sig);
  const b = Buffer.from(expected);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
  return tokenId;
}

function setVoterCookie(req, res, signedToken) {
  const forwardedProto = String(req.headers["x-forwarded-proto"] || "").split(",")[0].trim();
  const isHttps = req.secure || forwardedProto === "https";
  res.cookie(VOTER_COOKIE_NAME, signedToken, {
    httpOnly: true,
    sameSite: "lax",
    secure: isHttps,
    path: "/",
    maxAge: ONE_YEAR_MS
  });
}

function extractVoterTokens(req) {
  const cookies = parseCookies(req.headers.cookie);
  const cookieTokenId = verifyVoterToken(cookies[VOTER_COOKIE_NAME]);
  const bodyTokenId = verifyVoterToken(req.body?.voterToken);
  return { cookieTokenId, bodyTokenId };
}
function basicAuth(req, res, next) {
  const header = req.headers.authorization || "";
  const [scheme = "", encoded = ""] = header.trim().split(/\s+/);
  if (scheme.toLowerCase() === "basic" && encoded) {
    let decoded = "";
    try { decoded = Buffer.from(encoded, "base64").toString("utf8"); } catch {}
    const splitAt = decoded.indexOf(":");
    const username = splitAt >= 0 ? decoded.slice(0, splitAt) : "";
    const password = splitAt >= 0 ? decoded.slice(splitAt + 1) : "";
    const expectedUser = process.env.ADMIN_USERNAME || "";
    const expectedPass = process.env.ADMIN_PASSWORD || "";
    const safeEqual = (a, b) => {
      const aa = Buffer.from(a); const bb = Buffer.from(b);
      return aa.length === bb.length && crypto.timingSafeEqual(aa, bb);
    };
    if (expectedUser && expectedPass && safeEqual(username, expectedUser) && safeEqual(password, expectedPass)) return next();
  }
  res.set("WWW-Authenticate", 'Basic realm="Voting administration"');
  return res.status(401).send("Authentication required.");
}

async function buildWorkbook(data) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "Taraj Global Solutions Pvt Ltd";
  wb.created = new Date();

  const safeVotes = (data.votes || []).map(sanitizeVoteRow);
  const safeAccess = (data.access || []).map(sanitizeAccessRow);

  const summary = wb.addWorksheet("Summary");
  summary.addRows([
    ["People's Choice Manager Award", ""],
    ["Generated at (UTC)", new Date().toISOString()],
    ["Total page opens", safeAccess.filter(x => x.event === "OPEN").length],
    ["Total votes", safeVotes.length],
    ...NOMINEES.map(n => [n.name, safeVotes.filter(v => v.nominee === n.name).length])
  ]);
  summary.getRow(1).font = { bold: true, size: 14 };
  summary.columns = [{ width: 34 }, { width: 28 }];

  const access = wb.addWorksheet("Access Log");
  access.columns = [
    { header: "Event ID", key: "id", width: 38 },
    { header: "Event", key: "event", width: 16 },
    { header: "Date & Time (UTC)", key: "timestamp", width: 28 }
  ];
  safeAccess.forEach(row => access.addRow(row));
  access.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  access.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF5145D9" } };
  access.views = [{ state: "frozen", ySplit: 1 }];
  access.autoFilter = "A1:C1";

  const votes = wb.addWorksheet("Votes");
  votes.columns = [
    { header: "Vote ID", key: "id", width: 38 },
    { header: "Nominee ID", key: "nomineeId", width: 24 },
    { header: "Nominee", key: "nominee", width: 28 },
    { header: "Date & Time (UTC)", key: "timestamp", width: 28 }
  ];
  safeVotes.forEach(row => votes.addRow(row));
  votes.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  votes.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF5145D9" } };
  votes.views = [{ state: "frozen", ySplit: 1 }];
  votes.autoFilter = "A1:D1";

  return wb;
}

let exportQueue = Promise.resolve();
function withExportLock(task) {
  const next = exportQueue.then(task, task);
  exportQueue = next.catch(() => {});
  return next;
}

async function exportWorkbook(data) {
  if (!store.xlsxPath) return;
  await withExportLock(async () => {
    const snapshot = data || await store.read();
    const wb = await buildWorkbook(snapshot);
    const temp = `${store.xlsxPath}.${process.pid}.${crypto.randomUUID()}.tmp`;
    try {
      await wb.xlsx.writeFile(temp);
      fs.renameSync(temp, store.xlsxPath);
    } catch (err) {
      try { fs.unlinkSync(temp); } catch {}
      throw err;
    }
  });
}

app.get("/api/nominees", (_req, res) => res.json(NOMINEES));

app.post("/api/open", asyncHandler(async (req, res) => {
  const { cookieTokenId, bodyTokenId } = extractVoterTokens(req);
  const activeTokenId = cookieTokenId || bodyTokenId || crypto.randomUUID();
  const signedToken = signVoterToken(activeTokenId);

  if (!cookieTokenId) {
    setVoterCookie(req, res, signedToken);
  }

  const alreadyVoted = await store.hasTokenVoted([cookieTokenId, bodyTokenId, activeTokenId]);
  const entry = {
    id: crypto.randomUUID(),
    event: "OPEN",
    timestamp: new Date().toISOString()
  };
  const snapshot = await store.recordOpen(entry);
  if (store.mode === "file") {
    try {
      await exportWorkbook(snapshot);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/open:", err.message);
    }
  }
  res.json({ ok: true, voterToken: signedToken, alreadyVoted });
}));

app.post("/api/vote", asyncHandler(async (req, res) => {
  const nominee = NOMINEES.find(n => n.id === req.body?.nomineeId);
  if (!nominee) return res.status(400).json({ error: "Select one of the listed nominees." });

  const { cookieTokenId, bodyTokenId } = extractVoterTokens(req);
  const tokenIds = [cookieTokenId, bodyTokenId].filter(Boolean);
  if (!tokenIds.length) {
    return res.status(403).json({ error: "Voting session is missing or invalid. Please reload the page and try again." });
  }

  const timestamp = new Date().toISOString();
  const vote = {
    id: crypto.randomUUID(),
    nomineeId: nominee.id,
    nominee: nominee.name,
    timestamp
  };
  const accessEntry = {
    id: crypto.randomUUID(),
    event: "VOTE",
    timestamp
  };

  const { status, store: snapshot } = await store.recordVote({ tokenIds, vote, accessEntry });
  if (status === "already_voted") {
    return res.status(409).json({ error: "A vote has already been recorded from this browser." });
  }
  if (status === "missing_token") {
    return res.status(403).json({ error: "Voting session is missing or invalid. Please reload the page and try again." });
  }
  if (store.mode === "file") {
    try {
      await exportWorkbook(snapshot);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/vote:", err.message);
    }
  }
  res.json({ ok: true, message: "Your anonymous vote has been recorded." });
}));

app.get("/admin", basicAuth, (_req, res) => res.sendFile(path.join(ROOT, "public", "admin.html")));
app.get("/admin.html", basicAuth, (_req, res) => res.redirect("/admin"));
app.get("/api/admin/data", basicAuth, asyncHandler(async (_req, res) => {
  const data = await store.read();
  const safeVotes = (data.votes || []).map(sanitizeVoteRow);
  const safeAccess = (data.access || []).map(sanitizeAccessRow);
  res.json({
    totalAccess: safeAccess.length,
    access: safeAccess.slice().reverse().slice(0, 500),
    votes: safeVotes.slice().reverse(),
    counts: NOMINEES.map(n => ({ name: n.name, count: safeVotes.filter(v => v.nominee === n.name).length }))
  });
}));
app.post("/api/admin/reset", basicAuth, asyncHandler(async (_req, res) => {
  const emptyStore = await store.reset();
  if (store.mode === "file") {
    try {
      await exportWorkbook(emptyStore);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/admin/reset:", err.message);
    }
  }
  res.json({ ok: true, message: "All voting, access, and eligibility records have been cleared." });
}));
app.get("/admin/export", basicAuth, asyncHandler(async (_req, res) => {
  const data = await store.read();
  if (store.mode === "file" && store.xlsxPath) {
    try {
      await exportWorkbook(data);
      return res.download(store.xlsxPath, "taraj-global-voting-audit.xlsx");
    } catch (err) {
      // If the on-disk workbook is locked (e.g. open in Excel on Windows), stream a fresh copy directly.
      console.error("Failed to write workbook file during /admin/export, streaming directly:", err.message);
    }
  }
  const wb = await buildWorkbook(data);
  const buffer = await wb.xlsx.writeBuffer();
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", 'attachment; filename="taraj-global-voting-audit.xlsx"');
  return res.send(Buffer.from(buffer));
}));

function serveVoterPage(req, res) {
  const { cookieTokenId } = extractVoterTokens(req);
  if (!cookieTokenId) {
    setVoterCookie(req, res, signVoterToken(crypto.randomUUID()));
  }
  return res.sendFile(path.join(ROOT, "public", "index.html"));
}

app.use("/api", (_req, res) => res.status(404).json({ error: "Not found." }));
app.get(["/", "/index.html"], serveVoterPage);
app.use(express.static(path.join(ROOT, "public"), { index: false }));
app.get("*", serveVoterPage);

app.use((err, req, res, _next) => {
  if (err?.type === "entity.parse.failed") {
    return res.status(400).json({ error: "Invalid JSON request body." });
  }
  console.error("Unhandled request error:", err);
  if (req.path.startsWith("/api/")) {
    return res.status(500).json({ error: "Internal server error." });
  }
  return res.status(500).send("Internal server error.");
});

if (!process.env.ADMIN_USERNAME || !process.env.ADMIN_PASSWORD || process.env.ADMIN_PASSWORD === "replace-with-a-long-random-password") {
  console.warn("Warning: ADMIN_USERNAME or ADMIN_PASSWORD is not configured (create .env from .env.example to access /admin).");
}

if (require.main === module) {
  app.listen(PORT, () => console.log(`Voting app running on port ${PORT} (storage: ${store.mode})`));
}

module.exports = app;
