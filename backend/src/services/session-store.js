const fs = require("fs/promises");
const os = require("os");
const path = require("path");
const crypto = require("crypto");

function createSessionStore({ secret, ttlHours }) {
  const storageDir = path.join(os.homedir(), "AppData", "Roaming", "BulkSmsExcel");
  const storageFile = path.join(storageDir, "sessions.json");
  const key = crypto.createHash("sha256").update(secret).digest();

  async function ensureStore() {
    await fs.mkdir(storageDir, { recursive: true });
    try {
      await fs.access(storageFile);
    } catch {
      await fs.writeFile(storageFile, JSON.stringify({ sessions: [] }, null, 2), "utf8");
    }
  }

  function encrypt(payload) {
    const iv = crypto.randomBytes(12);
    const cipher = crypto.createCipheriv("aes-256-gcm", key, iv);
    const encrypted = Buffer.concat([cipher.update(JSON.stringify(payload), "utf8"), cipher.final()]);
    return {
      iv: iv.toString("hex"),
      tag: cipher.getAuthTag().toString("hex"),
      value: encrypted.toString("hex")
    };
  }

  function decrypt(payload) {
    const decipher = crypto.createDecipheriv("aes-256-gcm", key, Buffer.from(payload.iv, "hex"));
    decipher.setAuthTag(Buffer.from(payload.tag, "hex"));
    const decrypted = Buffer.concat([
      decipher.update(Buffer.from(payload.value, "hex")),
      decipher.final()
    ]);
    return JSON.parse(decrypted.toString("utf8"));
  }

  async function loadAll() {
    await ensureStore();
    const raw = await fs.readFile(storageFile, "utf8");
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed.sessions) ? parsed.sessions : [];
  }

  async function saveAll(sessions) {
    await fs.writeFile(storageFile, JSON.stringify({ sessions }, null, 2), "utf8");
  }

  function expiryDate() {
    return new Date(Date.now() + ttlHours * 60 * 60 * 1000).toISOString();
  }

  return {
    async create({ username, apiKey, credits }) {
      const sessions = await loadAll();
      const sessionId = crypto.randomUUID();
      const expiresAt = expiryDate();
      sessions.push({
        sessionId,
        encrypted: encrypt({ username, apiKey, credits }),
        expiresAt
      });
      await saveAll(sessions);
      return { sessionId, expiresAt };
    },

    async get(sessionId) {
      if (!sessionId) {
        return null;
      }

      const sessions = await loadAll();
      const now = Date.now();
      const activeSessions = sessions.filter((item) => new Date(item.expiresAt).getTime() > now);
      if (activeSessions.length !== sessions.length) {
        await saveAll(activeSessions);
      }

      const match = activeSessions.find((item) => item.sessionId === sessionId);
      if (!match) {
        return null;
      }

      return {
        sessionId: match.sessionId,
        expiresAt: match.expiresAt,
        ...decrypt(match.encrypted)
      };
    },

    async update(sessionId, nextFields) {
      const sessions = await loadAll();
      const index = sessions.findIndex((item) => item.sessionId === sessionId);
      if (index === -1) {
        return null;
      }

      const current = decrypt(sessions[index].encrypted);
      sessions[index].encrypted = encrypt({ ...current, ...nextFields });
      await saveAll(sessions);
      return this.get(sessionId);
    },

    async delete(sessionId) {
      if (!sessionId) {
        return;
      }

      const sessions = await loadAll();
      await saveAll(sessions.filter((item) => item.sessionId !== sessionId));
    }
  };
}

module.exports = { createSessionStore };
