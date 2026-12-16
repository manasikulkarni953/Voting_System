const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");

function hashVoterToken(tokenId) {
  const normalized = String(tokenId || "").trim().toLowerCase();
  const secret = process.env.VOTER_TOKEN_SECRET || process.env.VOTE_CODE_SECRET || "taraj-global-voter-token-v1";
  return crypto.createHmac("sha256", secret).update(normalized).digest("hex");
}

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
  const usedTokensKey = `${config.prefix}:tokens:used`;
  const legacyKeys = [
    `${config.prefix}:voted_ips`,
    `${config.prefix}:codes:unused`,
    `${config.prefix}:codes:used`
  ];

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
    async hasTokenVoted(tokenIds) {
      const hashes = [...new Set(tokenIds.filter(Boolean).map(hashVoterToken))];
      if (!hashes.length) return false;
      const results = await pipeline(hashes.map(h => ["SISMEMBER", usedTokensKey, h]));
      return results.some(r => Number(r) === 1);
    },
    async recordOpen(entry) {
      await command(["RPUSH", accessKey, JSON.stringify(entry)]);
      return null;
    },
    async recordVote({ tokenIds, vote, accessEntry }) {
      const hashes = [...new Set(tokenIds.filter(Boolean).map(hashVoterToken))];
      if (!hashes.length) {
        return { status: "missing_token", store: null };
      }

      const newlyAdded = [];
      for (const h of hashes) {
        const added = await command(["SADD", usedTokensKey, h]);
        if (Number(added) === 0) {
          if (newlyAdded.length) {
            await command(["SREM", usedTokensKey, ...newlyAdded]).catch(() => {});
          }
          return { status: "already_voted", store: null };
        }
        newlyAdded.push(h);
      }

      try {
        await pipeline([
          ["RPUSH", votesKey, JSON.stringify(vote)],
          ["RPUSH", accessKey, JSON.stringify(accessEntry)]
        ]);
      } catch (err) {
        await command(["SREM", usedTokensKey, ...newlyAdded]).catch(() => {});
        throw err;
      }
      return { status: "ok", store: null };
    },
    async reset() {
      await command(["DEL", accessKey, votesKey, usedTokensKey, ...legacyKeys]);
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

function ensureJsonFile(targetFile, fallbackSeedFile, defaultContent) {
  if (fs.existsSync(targetFile)) return;
  let initial = JSON.stringify(defaultContent, null, 2);
  if (fallbackSeedFile && fs.existsSync(fallbackSeedFile)) {
    try {
      initial = fs.readFileSync(fallbackSeedFile, "utf8");
    } catch {}
  }
  fs.writeFileSync(targetFile, initial);
}

function readJsonSafe(filePath, fallback) {
  try {
    return JSON.parse(fs.readFileSync(filePath, "utf8"));
  } catch {
    return fallback;
  }
}

function atomicWriteJson(filePath, value) {
  const tmp = `${filePath}.${process.pid}.${crypto.randomUUID()}.tmp`;
  try {
    fs.writeFileSync(tmp, JSON.stringify(value, null, 2));
    fs.renameSync(tmp, filePath);
  } catch (err) {
    try { fs.unlinkSync(tmp); } catch {}
    throw err;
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
  const eligibilityFile = path.join(dataDir, "eligibility.json");
  const xlsxFile = path.join(dataDir, "voting-audit.xlsx");

  ensureJsonFile(
    dbFile,
    usingTmpFallback ? path.join(rootDir, "data", "records.json") : null,
    { access: [], votes: [] }
  );
  ensureJsonFile(
    eligibilityFile,
    usingTmpFallback ? path.join(rootDir, "data", "eligibility.json") : null,
    { usedTokens: [] }
  );

  function readRecordsSync() {
    const parsed = readJsonSafe(dbFile, {});
    return {
      access: Array.isArray(parsed?.access) ? parsed.access : [],
      votes: Array.isArray(parsed?.votes) ? parsed.votes : []
    };
  }

  function readEligibilitySync() {
    const parsed = readJsonSafe(eligibilityFile, {});
    return {
      usedTokens: Array.isArray(parsed?.usedTokens) ? parsed.usedTokens : []
    };
  }

  // Serialize mutations to prevent race conditions and .tmp file collisions.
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
      return readRecordsSync();
    },
    async hasTokenVoted(tokenIds) {
      const hashes = new Set(tokenIds.filter(Boolean).map(hashVoterToken));
      if (!hashes.size) return false;
      const eligibility = readEligibilitySync();
      return eligibility.usedTokens.some(h => hashes.has(h));
    },
    async recordOpen(entry) {
      return withLock(async () => {
        const store = readRecordsSync();
        store.access.push(entry);
        atomicWriteJson(dbFile, store);
        return store;
      });
    },
    async recordVote({ tokenIds, vote, accessEntry }) {
      return withLock(async () => {
        const hashes = [...new Set(tokenIds.filter(Boolean).map(hashVoterToken))];
        if (!hashes.length) {
          return { status: "missing_token", store: null };
        }

        const eligibility = readEligibilitySync();
        const usedSet = new Set(eligibility.usedTokens);
        if (hashes.some(h => usedSet.has(h))) {
          return { status: "already_voted", store: null };
        }

        const prevUsed = eligibility.usedTokens.slice();
        eligibility.usedTokens.push(...hashes);
        atomicWriteJson(eligibilityFile, eligibility);

        try {
          const store = readRecordsSync();
          store.votes.push(vote);
          store.access.push(accessEntry);
          atomicWriteJson(dbFile, store);
          return { status: "ok", store };
        } catch (err) {
          atomicWriteJson(eligibilityFile, { usedTokens: prevUsed });
          throw err;
        }
      });
    },
    async reset() {
      return withLock(async () => {
        const emptyStore = { access: [], votes: [] };
        atomicWriteJson(dbFile, emptyStore);
        atomicWriteJson(eligibilityFile, { usedTokens: [] });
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
