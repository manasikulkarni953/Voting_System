const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");

function getRedisConfig() {
  const url = (process.env.KV_REST_API_URL || process.env.UPSTASH_REDIS_REST_URL || "").trim().replace(/\/+$/, "");
  const token = (process.env.KV_REST_API_TOKEN || process.env.UPSTASH_REDIS_REST_TOKEN || "").trim();
  const prefix = (process.env.REDIS_KEY_PREFIX || "taraj:voting").trim();
  if (!url || !token) return null;
  return { url, token, prefix };
}

function createRedisStore(config) {
  const accessKey = `${config.prefix}:access`;
  const votesKey = `${config.prefix}:votes`;
  const votedIpsKey = `${config.prefix}:voted_ips`;

  async function command(args) {
    const res = await fetch(config.url, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify(args)
    });
    if (!res.ok) {
      const body = await res.text().catch(() => "");
      throw new Error(`Redis REST request failed (${res.status}): ${body || res.statusText}`);
    }
    const payload = await res.json();
    if (payload.error) throw new Error(`Redis error: ${payload.error}`);
    return payload.result;
  }

  async function pipeline(commands) {
    const res = await fetch(`${config.url}/pipeline`, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify(commands)
    });
    if (!res.ok) {
      const body = await res.text().catch(() => "");
      throw new Error(`Redis REST pipeline failed (${res.status}): ${body || res.statusText}`);
    }
    const results = await res.json();
    if (!Array.isArray(results)) {
      throw new Error("Unexpected Redis pipeline response.");
    }
    for (const item of results) {
      if (item?.error) throw new Error(`Redis error: ${item.error}`);
    }
    return results.map(item => item.result);
  }

  function parseJsonList(items) {
    if (!Array.isArray(items)) return [];
    const parsed = [];
    for (const raw of items) {
      try {
        parsed.push(typeof raw === "string" ? JSON.parse(raw) : raw);
      } catch {
        // Ignore malformed entries rather than failing the whole read.
      }
    }
    return parsed;
  }

  return {
    mode: "redis",
    xlsxPath: null,
    async read() {
      const [accessRaw, votesRaw] = await pipeline([
        ["LRANGE", accessKey, "0", "-1"],
        ["LRANGE", votesKey, "0", "-1"]
      ]);
      return {
        access: parseJsonList(accessRaw),
        votes: parseJsonList(votesRaw)
      };
    },
    async recordOpen(entry) {
      await command(["RPUSH", accessKey, JSON.stringify(entry)]);
      return null;
    },
    async recordVote({ systemIp, vote, accessEntry }) {
      const added = await command(["SADD", votedIpsKey, systemIp]);
      if (Number(added) === 0) {
        return { duplicate: true, store: null };
      }
      try {
        await pipeline([
          ["RPUSH", votesKey, JSON.stringify(vote)],
          ["RPUSH", accessKey, JSON.stringify(accessEntry)]
        ]);
      } catch (err) {
        await command(["SREM", votedIpsKey, systemIp]).catch(() => {});
        throw err;
      }
      return { duplicate: false, store: null };
    },
    async reset() {
      await command(["DEL", accessKey, votesKey, votedIpsKey]);
      return { access: [], votes: [] };
    }
  };
}

function isDirWritable(dir) {
  const probe = path.join(dir, `.write-probe.${process.pid}.${crypto.randomUUID()}`);
  try {
    fs.mkdirSync(dir, { recursive: true });
    fs.writeFileSync(probe, "");
    fs.unlinkSync(probe);
    return true;
  } catch {
    try { fs.unlinkSync(probe); } catch {}
    return false;
  }
}

function createFileStore(rootDir) {
  const preferredDir = process.env.DATA_DIR
    ? path.resolve(process.env.DATA_DIR)
    : path.join(rootDir, "data");
  const fallbackDir = path.join(os.tmpdir(), "taraj-global-voting-data");

  let dataDir = preferredDir;
  let usingTmpFallback = false;
  if (!isDirWritable(preferredDir)) {
    fs.mkdirSync(fallbackDir, { recursive: true });
    dataDir = fallbackDir;
    usingTmpFallback = true;
    console.warn(
      `Warning: Data directory "${preferredDir}" is not writable; using ephemeral fallback "${fallbackDir}". ` +
      "Set KV_REST_API_URL/KV_REST_API_TOKEN (or UPSTASH_REDIS_REST_URL/UPSTASH_REDIS_REST_TOKEN) for persistent serverless storage."
    );
  }

  const dbFile = path.join(dataDir, "records.json");
  const xlsxFile = path.join(dataDir, "voting-audit.xlsx");

  if (!fs.existsSync(dbFile)) {
    const bundledSeed = path.join(rootDir, "data", "records.json");
    let initial = JSON.stringify({ access: [], votes: [] }, null, 2);
    if (usingTmpFallback && fs.existsSync(bundledSeed)) {
      try {
        initial = fs.readFileSync(bundledSeed, "utf8");
      } catch {}
    }
    fs.writeFileSync(dbFile, initial);
  }

  function readSync() {
    try {
      const parsed = JSON.parse(fs.readFileSync(dbFile, "utf8"));
      return {
        access: Array.isArray(parsed?.access) ? parsed.access : [],
        votes: Array.isArray(parsed?.votes) ? parsed.votes : []
      };
    } catch {
      return { access: [], votes: [] };
    }
  }

  function writeSync(store) {
    const tmp = `${dbFile}.${process.pid}.${crypto.randomUUID()}.tmp`;
    fs.writeFileSync(tmp, JSON.stringify(store, null, 2));
    fs.renameSync(tmp, dbFile);
  }

  // Serialize mutations to prevent lost writes and .tmp file collisions.
  let queue = Promise.resolve();
  function withLock(task) {
    const next = queue.then(task, task);
    queue = next.catch(() => {});
    return next;
  }

  return {
    mode: usingTmpFallback ? "tmp" : "file",
    xlsxPath: xlsxFile,
    withLock,
    async read() {
      return readSync();
    },
    async recordOpen(entry) {
      return withLock(async () => {
        const store = readSync();
        store.access.push(entry);
        writeSync(store);
        return store;
      });
    },
    async recordVote({ systemIp, vote, accessEntry }) {
      return withLock(async () => {
        const store = readSync();
        if (store.votes.some(v => (v.systemIp || v.ip) === systemIp)) {
          return { duplicate: true, store };
        }
        store.votes.push(vote);
        store.access.push(accessEntry);
        writeSync(store);
        return { duplicate: false, store };
      });
    },
    async reset() {
      return withLock(async () => {
        const emptyStore = { access: [], votes: [] };
        writeSync(emptyStore);
        return emptyStore;
      });
    }
  };
}

function createStore(rootDir) {
  const redisConfig = getRedisConfig();
  if (redisConfig) {
    return createRedisStore(redisConfig);
  }
  return createFileStore(rootDir);
}

module.exports = { createStore };
