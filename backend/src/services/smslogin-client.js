const { parseSmsResponse, ensureArray, ensureSuccessCampId } = require("../utils/sms-response-parser");

function createSmsLoginClient({ baseUrl, timeoutMs }) {
  async function callSmsLogin(params) {
    const url = new URL(baseUrl);
    Object.entries(params).forEach(([key, value]) => {
      if (value !== undefined && value !== null && value !== "") {
        url.searchParams.set(key, String(value));
      }
    });

    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), timeoutMs);

    try {
      const response = await fetch(url, {
        method: "GET",
        signal: controller.signal,
        headers: {
          Accept: "application/json, text/plain, */*"
        }
      });
      const raw = await response.text();
      return parseSmsResponse(raw);
    } finally {
      clearTimeout(timeout);
    }
  }

  return {
    async validateUser(username, apiKey) {
      const payload = await callSmsLogin({ username, apikey: apiKey });
      if (payload.Error) {
        throw new Error(payload.Error);
      }
      if (!payload.Credits) {
        throw new Error("Unexpected login response");
      }
      return { credits: Number(payload.Credits) };
    },

    async getTemplates(username, apiKey) {
      const payload = await callSmsLogin({ username, apikey: apiKey, "template-list": 1 });
      return ensureArray(payload, "Template list response was invalid");
    },

    async getSenderIds(username, apiKey) {
      const payload = await callSmsLogin({ username, apikey: apiKey, "senderid-list": 1 });
      const list = payload["senderid-list"] || payload.senderidList;
      if (!list) {
        throw new Error("Sender ID response was invalid");
      }
      return String(list)
        .split(",")
        .map((item) => item.trim())
        .filter(Boolean);
    },

    async sendSms({ username, apiKey, mobile, senderId, message, templateId }) {
      const payload = await callSmsLogin({
        username,
        apikey: apiKey,
        mobile,
        senderid: senderId,
        message,
        templateid: templateId
      });
      ensureSuccessCampId(payload);
      return payload;
    }
  };
}

module.exports = { createSmsLoginClient };
