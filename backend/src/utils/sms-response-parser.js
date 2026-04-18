function sanitizeJsonLike(raw) {
  const value = String(raw || "").trim();
  if (!value) {
    return "";
  }

  return value
    .replace(/^\uFEFF/, "")
    .replace(/([{,]\s*)'([^']+?)'\s*:/g, '$1"$2":')
    .replace(/:\s*'([^']*?)'(\s*[},])/g, ':"$1"$2');
}

function parseSmsResponse(raw) {
  const trimmed = sanitizeJsonLike(raw);
  try {
    return JSON.parse(trimmed);
  } catch {
    throw new Error(`Unable to parse SMS provider response: ${String(raw).slice(0, 160)}`);
  }
}

function ensureArray(value, errorMessage) {
  if (Array.isArray(value)) {
    return value;
  }
  throw new Error(errorMessage);
}

function ensureSuccessCampId(payload) {
  if (!payload || !payload.campid) {
    if (payload && payload.Error) {
      throw new Error(payload.Error);
    }
    throw new Error("SMS provider rejected the request");
  }
}

module.exports = { parseSmsResponse, ensureArray, ensureSuccessCampId };
