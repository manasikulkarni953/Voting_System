require("dotenv").config();
const express = require("express");
const helmet = require("helmet");
const rateLimit = require("express-rate-limit");
const ExcelJS = require("exceljs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");

const app = express();
const PORT = Number(process.env.PORT || 3000);
const ROOT = __dirname;
const DATA_DIR = path.join(ROOT, "data");
const DB_FILE = path.join(DATA_DIR, "records.json");
const XLSX_FILE = path.join(DATA_DIR, "voting-audit.xlsx");

fs.mkdirSync(DATA_DIR, { recursive: true });
if (!fs.existsSync(DB_FILE)) {
  fs.writeFileSync(DB_FILE, JSON.stringify({ access: [], votes: [] }, null, 2));
}
if (process.env.TRUST_PROXY === "1") app.set("trust proxy", 1);

app.use(helmet({ contentSecurityPolicy: false }));
app.use(express.json({ limit: "20kb" }));

const NOMINEES = [
  { id: "prathamesh-kamble", name: "Prathamesh Kamble", label: "Nominee 1", initials: "PK" },
  { id: "maroof-shaikh", name: "Maroof Shaikh", label: "Nominee 2", initials: "MS" }
];

function readStore() {
  try {
    const parsed = JSON.parse(fs.readFileSync(DB_FILE, "utf8"));
    return {
      access: Array.isArray(parsed?.access) ? parsed.access : [],
      votes: Array.isArray(parsed?.votes) ? parsed.votes : []
    };
  } catch {
    return { access: [], votes: [] };
  }
}
function writeStore(store) {
  const tmp = `${DB_FILE}.${process.pid}.${crypto.randomUUID()}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(store, null, 2));
  fs.renameSync(tmp, DB_FILE);
}

// Serialize store mutations and Excel exports to prevent lost writes and .tmp file collisions.
let storeQueue = Promise.resolve();
function withStoreLock(task) {
  const next = storeQueue.then(task, task);
  storeQueue = next.catch(() => {});
  return next;
}

const asyncHandler = fn => (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);

function normalizeIp(raw) {
  const ip = String(raw || "").trim().replace(/^::ffff:/, "");
  if (!ip) return "unknown";
  return ip === "::1" ? "127.0.0.1" : ip;
}

function isPrivateIpv4(ip) {
  if (!/^\d{1,3}(\.\d{1,3}){3}$/.test(ip)) return false;
  const parts = ip.split(".").map(Number);
  if (parts.some(n => Number.isNaN(n) || n < 0 || n > 255)) return false;
  const [a, b] = parts;
  return (
    a === 10 ||
    (a === 172 && b >= 16 && b <= 31) ||
    (a === 192 && b === 168) ||
    (a === 169 && b === 254)
  );
}

function getHostSystemIp() {
  const interfaces = os.networkInterfaces();
  for (const entries of Object.values(interfaces)) {
    for (const entry of entries || []) {
      if (entry.family === "IPv4" && !entry.internal && isPrivateIpv4(entry.address)) {
        return entry.address;
      }
    }
  }
  for (const entries of Object.values(interfaces)) {
    for (const entry of entries || []) {
      if (entry.family === "IPv4" && !entry.internal) {
        return entry.address;
      }
    }
  }
  return "127.0.0.1";
}

function resolveIps(req) {
  // Express req.ip respects TRUST_PROXY only when explicitly enabled above.
  const networkIp = normalizeIp(req.ip || req.socket.remoteAddress || "unknown");
  const reportedSystemIp = normalizeIp(req.body?.systemIp);

  if (networkIp === "127.0.0.1") {
    const systemIp = isPrivateIpv4(reportedSystemIp) ? reportedSystemIp : getHostSystemIp();
    return { systemIp, networkIp };
  }
  if (isPrivateIpv4(networkIp)) {
    return { systemIp: networkIp, networkIp };
  }
  if (isPrivateIpv4(reportedSystemIp)) {
    return { systemIp: reportedSystemIp, networkIp };
  }
  return { systemIp: networkIp, networkIp };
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

async function buildWorkbook(store) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "Taraj Global Solutions Pvt Ltd";
  wb.created = new Date();

  const summary = wb.addWorksheet("Summary");
  summary.addRows([
    ["People's Choice Manager Award", ""],
    ["Generated at (UTC)", new Date().toISOString()],
    ["Total page opens", store.access.filter(x => x.event === "OPEN").length],
    ["Total votes", store.votes.length],
    ...NOMINEES.map(n => [n.name, store.votes.filter(v => v.nominee === n.name).length])
  ]);
  summary.getRow(1).font = { bold: true, size: 14 };
  summary.columns = [{ width: 34 }, { width: 28 }];

  const access = wb.addWorksheet("Access Log");
  access.columns = [
    { header: "Event ID", key: "id", width: 24 },
    { header: "Event", key: "event", width: 16 },
    { header: "System IP", key: "systemIp", width: 24 },
    { header: "Network IP", key: "networkIp", width: 24 },
    { header: "Date & Time (UTC)", key: "timestamp", width: 26 },
    { header: "User Agent", key: "userAgent", width: 70 },
    { header: "Nominee", key: "nominee", width: 28 }
  ];
  store.access.forEach(row => access.addRow({
    ...row,
    systemIp: row.systemIp || row.ip || "",
    networkIp: row.networkIp || row.ip || ""
  }));
  access.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  access.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF5145D9" } };
  access.views = [{ state: "frozen", ySplit: 1 }];
  access.autoFilter = "A1:G1";

  const votes = wb.addWorksheet("Votes");
  votes.columns = [
    { header: "Vote ID", key: "id", width: 24 },
    { header: "Nominee", key: "nominee", width: 28 },
    { header: "System IP", key: "systemIp", width: 24 },
    { header: "Network IP", key: "networkIp", width: 24 },
    { header: "Date & Time (UTC)", key: "timestamp", width: 26 },
    { header: "User Agent", key: "userAgent", width: 70 }
  ];
  store.votes.forEach(row => votes.addRow({
    ...row,
    systemIp: row.systemIp || row.ip || "",
    networkIp: row.networkIp || row.ip || ""
  }));
  votes.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  votes.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF5145D9" } };
  votes.views = [{ state: "frozen", ySplit: 1 }];
  votes.autoFilter = "A1:F1";

  return wb;
}

async function exportWorkbook(store = readStore()) {
  const wb = await buildWorkbook(store);
  const temp = `${XLSX_FILE}.${process.pid}.${crypto.randomUUID()}.tmp`;
  try {
    await wb.xlsx.writeFile(temp);
    fs.renameSync(temp, XLSX_FILE);
  } catch (err) {
    try { fs.unlinkSync(temp); } catch {}
    throw err;
  }
}

const openLimiter = rateLimit({
  windowMs: 60 * 1000,
  limit: 60,
  keyGenerator: req => resolveIps(req).systemIp,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many requests. Please try again shortly." }
});
const voteLimiter = rateLimit({
  windowMs: 60 * 60 * 1000,
  limit: 10,
  keyGenerator: req => resolveIps(req).systemIp,
  standardHeaders: true,
  legacyHeaders: false,
  message: { error: "Too many vote attempts from this system. Please try again later." }
});

app.get("/api/nominees", (_req, res) => res.json(NOMINEES));

app.post("/api/open", openLimiter, asyncHandler(async (req, res) => {
  const { systemIp, networkIp } = resolveIps(req);
  await withStoreLock(async () => {
    const store = readStore();
    const entry = {
      id: crypto.randomUUID(), event: "OPEN", ip: systemIp, systemIp, networkIp,
      timestamp: new Date().toISOString(),
      userAgent: String(req.get("user-agent") || "").slice(0, 500),
      nominee: ""
    };
    store.access.push(entry);
    writeStore(store);
    try {
      await exportWorkbook(store);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/open:", err.message);
    }
  });
  res.json({ ok: true });
}));

app.post("/api/vote", voteLimiter, asyncHandler(async (req, res) => {
  const nominee = NOMINEES.find(n => n.id === req.body?.nomineeId);
  if (!nominee) return res.status(400).json({ error: "Select one of the listed nominees." });

  const { systemIp, networkIp } = resolveIps(req);
  const duplicate = await withStoreLock(async () => {
    const store = readStore();
    if (store.votes.some(v => (v.systemIp || v.ip) === systemIp)) {
      return true;
    }
    const timestamp = new Date().toISOString();
    const userAgent = String(req.get("user-agent") || "").slice(0, 500);
    const vote = { id: crypto.randomUUID(), nominee: nominee.name, ip: systemIp, systemIp, networkIp, timestamp, userAgent };
    store.votes.push(vote);
    store.access.push({
      id: crypto.randomUUID(), event: "VOTE", ip: systemIp, systemIp, networkIp, timestamp, userAgent,
      nominee: nominee.name
    });
    writeStore(store);
    try {
      await exportWorkbook(store);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/vote:", err.message);
    }
    return false;
  });

  if (duplicate) {
    return res.status(409).json({ error: "A vote has already been recorded from this system IP address." });
  }
  res.json({ ok: true, message: "Your vote has been recorded." });
}));

app.get("/admin", basicAuth, (_req, res) => res.sendFile(path.join(ROOT, "public", "admin.html")));
app.get("/admin.html", basicAuth, (_req, res) => res.redirect("/admin"));
app.get("/api/admin/data", basicAuth, (_req, res) => {
  const store = readStore();
  res.json({
    totalAccess: store.access.length,
    access: store.access.slice().reverse().slice(0, 500),
    votes: store.votes.slice().reverse(),
    counts: NOMINEES.map(n => ({ name: n.name, count: store.votes.filter(v => v.nominee === n.name).length }))
  });
});
app.post("/api/admin/reset", basicAuth, asyncHandler(async (_req, res) => {
  await withStoreLock(async () => {
    const emptyStore = { access: [], votes: [] };
    writeStore(emptyStore);
    try {
      await exportWorkbook(emptyStore);
    } catch (err) {
      console.error("Failed to refresh Excel workbook on /api/admin/reset:", err.message);
    }
  });
  res.json({ ok: true, message: "All voting and access records have been cleared." });
}));
app.get("/admin/export", basicAuth, asyncHandler(async (_req, res) => {
  try {
    await withStoreLock(() => exportWorkbook());
    return res.download(XLSX_FILE, "taraj-global-voting-audit.xlsx");
  } catch (err) {
    // If the on-disk workbook is locked (e.g. open in Excel on Windows), stream a fresh copy directly.
    console.error("Failed to write workbook file during /admin/export, streaming directly:", err.message);
    const wb = await buildWorkbook(readStore());
    const buffer = await wb.xlsx.writeBuffer();
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition", 'attachment; filename="taraj-global-voting-audit.xlsx"');
    return res.send(Buffer.from(buffer));
  }
}));

app.use("/api", (_req, res) => res.status(404).json({ error: "Not found." }));
app.use(express.static(path.join(ROOT, "public")));
app.get("*", (_req, res) => res.sendFile(path.join(ROOT, "public", "index.html")));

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

app.listen(PORT, () => console.log(`Voting app running on port ${PORT}`));
