const path = require("path");
const dotenv = require("dotenv");
const express = require("express");
const cors = require("cors");
const helmet = require("helmet");
const { createSessionStore } = require("./services/session-store");
const { createSmsLoginClient } = require("./services/smslogin-client");
const { parseTemplateVariables, normalizeRowWindow } = require("./utils/message-utils");
const { createSendProcessor } = require("./services/send-processor");

dotenv.config();

const port = Number(process.env.PORT || 3200);
const appBaseUrl = process.env.APP_BASE_URL || `http://localhost:${port}`;
const corsOrigin = process.env.CORS_ORIGIN || "*";
const sessionStore = createSessionStore({
  secret: process.env.SESSION_SECRET || "development-only-secret-change-me",
  ttlHours: Number(process.env.SESSION_TTL_HOURS || 12)
});
const smsClient = createSmsLoginClient({
  baseUrl: process.env.EXTERNAL_API_BASE_URL || "https://smslogin.co/v3/api.php",
  timeoutMs: Number(process.env.REQUEST_TIMEOUT_MS || 30000)
});
const sendProcessor = createSendProcessor({ smsClient, sessionStore });

const app = express();
app.use(
  helmet({
    contentSecurityPolicy: false
  })
);
app.use(cors({ origin: corsOrigin === "*" ? true : corsOrigin.split(",") }));
app.use(express.json({ limit: "10mb" }));
app.use("/taskpane", express.static(path.resolve(__dirname, "../../addin/taskpane")));
app.use("/docs", express.static(path.resolve(__dirname, "../../docs")));

app.get("/health", async (_req, res) => {
  res.json({ status: "ok", appBaseUrl });
});

app.get("/help", async (_req, res) => {
  res.sendFile(path.resolve(__dirname, "../../docs/help.html"));
});

app.get("/api/config", async (_req, res) => {
  res.json({ appBaseUrl });
});

app.get("/api/session", async (req, res) => {
  const session = await sessionStore.get(req.header("x-session-id"));
  if (!session) {
    return res.status(401).json({ error: "Session not found" });
  }

  res.json({
    username: session.username,
    credits: session.credits,
    expiresAt: session.expiresAt
  });
});

app.post("/api/auth/login", async (req, res) => {
  const { username, apiKey } = req.body || {};
  if (!username || !apiKey) {
    return res.status(400).json({ error: "Username and API key are required" });
  }

  try {
    const loginResult = await smsClient.validateUser(username, apiKey);
    const session = await sessionStore.create({
      username,
      apiKey,
      credits: loginResult.credits
    });

    res.json({
      sessionId: session.sessionId,
      username,
      credits: loginResult.credits,
      expiresAt: session.expiresAt
    });
  } catch (error) {
    res.status(401).json({ error: error.message || "Invalid credentials" });
  }
});

app.post("/api/auth/logout", async (req, res) => {
  await sessionStore.delete(req.header("x-session-id"));
  res.json({ success: true });
});

app.get("/api/templates", async (req, res) => {
  const session = await sessionStore.get(req.header("x-session-id"));
  if (!session) {
    return res.status(401).json({ error: "Session not found" });
  }

  try {
    const templates = await smsClient.getTemplates(session.username, session.apiKey);
    res.json(
      templates.map((template) => ({
        id: template.Template_id,
        name: template.Name,
        message: template.Message,
        senderId: template.Senderid,
        variables: parseTemplateVariables(template.Message)
      }))
    );
  } catch (error) {
    res.status(502).json({ error: error.message || "Unable to load templates" });
  }
});

app.get("/api/templates/:templateId", async (req, res) => {
  const session = await sessionStore.get(req.header("x-session-id"));
  if (!session) {
    return res.status(401).json({ error: "Session not found" });
  }

  try {
    const templates = await smsClient.getTemplates(session.username, session.apiKey);
    const template = templates.find((item) => item.Template_id === req.params.templateId);
    if (!template) {
      return res.status(404).json({ error: "Template not found" });
    }

    res.json({
      template_id: template.Template_id,
      message: template.Message,
      senderId: template.Senderid,
      variables: parseTemplateVariables(template.Message)
    });
  } catch (error) {
    res.status(502).json({ error: error.message || "Unable to load template details" });
  }
});

app.get("/api/sender-ids", async (req, res) => {
  const session = await sessionStore.get(req.header("x-session-id"));
  if (!session) {
    return res.status(401).json({ error: "Session not found" });
  }

  try {
    const senderIds = await smsClient.getSenderIds(session.username, session.apiKey);
    res.json(senderIds);
  } catch (error) {
    res.status(502).json({ error: error.message || "Unable to load sender IDs" });
  }
});

app.post("/api/send", async (req, res) => {
  const sessionId = req.header("x-session-id");
  const session = await sessionStore.get(sessionId);
  if (!session) {
    return res.status(401).json({ error: "Session not found" });
  }

  const { senderId, templateId, jobs, fromRow, toRow } = req.body || {};
  if (!senderId || !templateId || !Array.isArray(jobs) || jobs.length === 0) {
    return res.status(400).json({ error: "senderId, templateId, and jobs are required" });
  }

  const rowWindow = normalizeRowWindow(fromRow, toRow, jobs);
  const filteredJobs = jobs.filter(
    (job) => Number(job.rowNumber) >= rowWindow.fromRow && Number(job.rowNumber) <= rowWindow.toRow
  );

  try {
    const result = await sendProcessor.sendJobs({
      sessionId,
      senderId,
      templateId,
      jobs: filteredJobs
    });

    res.json({
      fromRow: rowWindow.fromRow,
      toRow: rowWindow.toRow,
      processed: result.processed,
      successCount: result.successCount,
      failureCount: result.failureCount,
      results: result.results
    });
  } catch (error) {
    res.status(502).json({ error: error.message || "Send failed" });
  }
});

app.listen(port, () => {
  console.log(`Bulk SMS backend listening on ${appBaseUrl}`);
});
