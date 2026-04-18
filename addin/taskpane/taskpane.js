const state = {
  sessionId: null,
  username: "",
  credits: 0,
  templates: [],
  senderIds: [],
  headers: [],
  selectedTemplate: null,
  highlightedMobileHeaderIndex: null
};

const elements = {};

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) {
    return;
  }

  bindElements();
  bindEvents();
  await hydrateSession();
});

function bindElements() {
  [
    "alertBox",
    "loginCard",
    "workspace",
    "sessionBadge",
    "username",
    "apiKey",
    "loginButton",
    "logoutButton",
    "loggedInUser",
    "creditsValue",
    "templateSelect",
    "senderSelect",
    "messageEditor",
    "mobileColumnSelect",
    "refreshHeadersButton",
    "variableMappings",
    "previewText",
    "sendButton",
    "progressText",
    "fromRow",
    "toRow"
  ].forEach((id) => {
    elements[id] = document.getElementById(id);
  });
}

function bindEvents() {
  elements.loginButton.addEventListener("click", onLogin);
  elements.logoutButton.addEventListener("click", onLogout);
  elements.templateSelect.addEventListener("change", onTemplateSelected);
  elements.messageEditor.addEventListener("input", renderPreview);
  elements.mobileColumnSelect.addEventListener("change", async () => {
    await highlightColumn(elements.mobileColumnSelect.value);
    renderPreview();
  });
  elements.refreshHeadersButton.addEventListener("click", loadHeaders);
  elements.sendButton.addEventListener("click", onSend);
  elements.fromRow.addEventListener("input", renderPreview);
  elements.toRow.addEventListener("input", renderPreview);
}

async function hydrateSession() {
  state.sessionId = await OfficeRuntime.storage.getItem("bulkSmsSessionId");
  if (!state.sessionId) {
    resetToLoggedOut();
    return;
  }

  try {
    const session = await api("/api/session");
    state.username = session.username;
    state.credits = session.credits;
    await showWorkspace();
    showAlert("Session restored successfully.", "success");
  } catch {
    await OfficeRuntime.storage.removeItem("bulkSmsSessionId");
    resetToLoggedOut();
  }
}

async function onLogin() {
  const username = elements.username.value.trim();
  const apiKey = elements.apiKey.value.trim();
  if (!username || !apiKey) {
    showAlert("Enter both username and API key.", "error");
    return;
  }

  toggleBusy(elements.loginButton, true, "Signing in...");
  try {
    const result = await api("/api/auth/login", {
      method: "POST",
      body: JSON.stringify({ username, apiKey })
    });
    state.sessionId = result.sessionId;
    state.username = result.username;
    state.credits = result.credits;
    await OfficeRuntime.storage.setItem("bulkSmsSessionId", result.sessionId);
    await showWorkspace();
    showAlert("Login successful.", "success");
  } catch (error) {
    showAlert(error.message || "Unable to validate credentials.", "error");
  } finally {
    toggleBusy(elements.loginButton, false, "Submit");
  }
}

async function onLogout() {
  try {
    await api("/api/auth/logout", { method: "POST" });
  } catch {
    // Ignore backend logout failures during client reset.
  }
  await OfficeRuntime.storage.removeItem("bulkSmsSessionId");
  state.sessionId = null;
  resetToLoggedOut();
}

async function showWorkspace() {
  elements.loginCard.classList.add("hidden");
  elements.workspace.classList.remove("hidden");
  elements.sessionBadge.classList.remove("hidden");
  elements.loggedInUser.textContent = state.username;
  elements.creditsValue.textContent = String(state.credits);
  elements.sessionBadge.textContent = `${state.username} • ${state.credits} credits`;

  await Promise.all([loadTemplates(), loadSenderIds(), loadHeaders()]);
}

function resetToLoggedOut() {
  elements.loginCard.classList.remove("hidden");
  elements.workspace.classList.add("hidden");
  elements.sessionBadge.classList.add("hidden");
  elements.username.value = "";
  elements.apiKey.value = "";
  elements.templateSelect.innerHTML = "";
  elements.senderSelect.innerHTML = "";
  elements.variableMappings.innerHTML = "";
  elements.previewText.textContent = "Select a template to preview the message.";
  clearAlert();
}

async function loadTemplates() {
  const templates = await api("/api/templates");
  state.templates = templates;
  fillSelect(elements.templateSelect, templates, "Select a template", (item) => ({
    value: item.id,
    label: `${item.name} (${item.id})`
  }));
}

async function loadSenderIds() {
  const senderIds = await api("/api/sender-ids");
  state.senderIds = senderIds;
  fillSelect(
    elements.senderSelect,
    senderIds.map((item) => ({ id: item, name: item })),
    "Select a sender ID",
    (item) => ({ value: item.id, label: item.name })
  );
}

async function loadHeaders() {
  const sheetData = await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRangeOrNullObject();
    usedRange.load(["values", "rowCount", "columnCount"]);
    sheet.load("name");
    await context.sync();

    if (usedRange.isNullObject || usedRange.rowCount < 1 || usedRange.columnCount < 1) {
      return { sheetName: sheet.name, headers: [], rowCount: 0 };
    }

    const headers = usedRange.values[0].map((value, index) => ({
      index,
      name: String(value || `Column ${index + 1}`).trim() || `Column ${index + 1}`
    }));

    return {
      sheetName: sheet.name,
      headers,
      rowCount: usedRange.rowCount
    };
  });

  state.headers = sheetData.headers;
  fillSelect(
    elements.mobileColumnSelect,
    state.headers,
    "Select mobile number column",
    (item) => ({
      value: String(item.index),
      label: `${toColumnLetter(item.index + 1)} - ${item.name}`
    })
  );

  elements.fromRow.value = "2";
  elements.toRow.value = String(Math.max(2, sheetData.rowCount));
  renderVariableMappings();
}

async function onTemplateSelected() {
  const templateId = elements.templateSelect.value;
  if (!templateId) {
    state.selectedTemplate = null;
    elements.messageEditor.value = "";
    renderVariableMappings();
    renderPreview();
    return;
  }

  const template = await api(`/api/templates/${encodeURIComponent(templateId)}`);
  state.selectedTemplate = template;
  elements.messageEditor.value = template.message;
  if (!elements.senderSelect.value && template.senderId) {
    elements.senderSelect.value = template.senderId;
  }
  renderVariableMappings();
  renderPreview();
}

function renderVariableMappings() {
  elements.variableMappings.innerHTML = "";
  const variables = extractVariables(elements.messageEditor.value);

  if (!variables.length) {
    elements.variableMappings.innerHTML = `<p class="muted">No dynamic variables found in the message.</p>`;
    return;
  }

  variables.forEach((variable) => {
    const wrapper = document.createElement("div");
    wrapper.className = "mapping-row";
    wrapper.innerHTML = `
      <div class="mapping-title">{#${variable}#}</div>
      <label class="field">
        <span>Source</span>
        <select data-variable="${variable}" class="variable-source"></select>
      </label>
      <label class="field hidden" data-custom-for="${variable}">
        <span>Custom Input</span>
        <input type="text" maxlength="30" data-custom-input="${variable}" />
      </label>
    `;

    elements.variableMappings.appendChild(wrapper);
    const select = wrapper.querySelector(".variable-source");
    const options = [
      { value: "", label: "Select a column" },
      ...state.headers.map((header) => ({
        value: `column:${header.index}`,
        label: `${toColumnLetter(header.index + 1)} - ${header.name}`
      })),
      { value: "custom", label: "Custom Input" }
    ];
    select.innerHTML = options.map((option) => `<option value="${option.value}">${option.label}</option>`).join("");
    select.addEventListener("change", () => {
      const customField = wrapper.querySelector(`[data-custom-for="${variable}"]`);
      customField.classList.toggle("hidden", select.value !== "custom");
      renderPreview();
    });
    wrapper.querySelector(`[data-custom-input="${variable}"]`).addEventListener("input", renderPreview);
  });
}

async function highlightColumn(columnIndexValue) {
  if (columnIndexValue === "") {
    return;
  }

  const columnIndex = Number(columnIndexValue);
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    if (Number.isInteger(state.highlightedMobileHeaderIndex)) {
      const previousHeaderCell = sheet.getCell(0, state.highlightedMobileHeaderIndex);
      previousHeaderCell.format.fill.clear();
    }
    const headerCell = sheet.getCell(0, columnIndex);
    headerCell.format.fill.color = "#FFF2CC";
    await context.sync();
  });
  state.highlightedMobileHeaderIndex = columnIndex;
}

async function onSend() {
  if (!state.selectedTemplate) {
    showAlert("Select a template before sending SMS.", "error");
    return;
  }

  if (!elements.senderSelect.value) {
    showAlert("Select a sender ID before sending SMS.", "error");
    return;
  }

  if (elements.mobileColumnSelect.value === "") {
    showAlert("Choose the mobile number column.", "error");
    return;
  }

  const mappings = collectMappings();
  if (mappings.some((mapping) => !mapping.source)) {
    showAlert("Complete every variable mapping before sending.", "error");
    return;
  }

  toggleBusy(elements.sendButton, true, "Sending...");
  elements.progressText.textContent = "Preparing rows from Excel...";

  try {
    const payload = await buildSendPayload();
    elements.progressText.textContent = `Sending ${payload.jobs.length} SMS records...`;
    const result = await api("/api/send", {
      method: "POST",
      body: JSON.stringify({
        senderId: elements.senderSelect.value,
        templateId: state.selectedTemplate.template_id,
        fromRow: Number(elements.fromRow.value),
        toRow: Number(elements.toRow.value),
        jobs: payload.jobs
      })
    });

    await writeResultsToSheet(result.results);
    state.credits = Math.max(0, state.credits - result.successCount);
    elements.creditsValue.textContent = String(state.credits);
    elements.sessionBadge.textContent = `${state.username} • ${state.credits} credits`;
    elements.progressText.textContent = `${result.successCount} sent, ${result.failureCount} failed.`;
    showAlert("SMS processing completed. Results are written back to the sheet.", "success");
  } catch (error) {
    elements.progressText.textContent = "";
    showAlert(error.message || "SMS sending failed.", "error");
  } finally {
    toggleBusy(elements.sendButton, false, "Send SMS");
  }
}

async function buildSendPayload() {
  const mobileColumnIndex = Number(elements.mobileColumnSelect.value);
  const mappings = collectMappings();
  const fromRow = Math.max(2, Number(elements.fromRow.value) || 2);
  const toRow = Math.max(fromRow, Number(elements.toRow.value) || fromRow);
  const messageTemplate = elements.messageEditor.value;

  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load(["values", "columnCount", "rowCount"]);
    await context.sync();

    if (usedRange.rowCount < 2) {
      throw new Error("No data rows were found on the active sheet.");
    }

    const jobs = [];
    for (let rowIndex = fromRow - 1; rowIndex <= Math.min(toRow - 1, usedRange.rowCount - 1); rowIndex += 1) {
      const rowValues = usedRange.values[rowIndex];
      const mobile = String(rowValues[mobileColumnIndex] || "").trim();
      if (!mobile) {
        jobs.push({
          rowNumber: rowIndex + 1,
          mobile: "",
          message: "",
          validationError: "Missing mobile number"
        });
        continue;
      }

      const resolvedVariables = {};
      mappings.forEach((mapping) => {
        if (mapping.source.type === "column") {
          resolvedVariables[mapping.variable] = String(rowValues[mapping.source.columnIndex] || "").trim();
        } else {
          resolvedVariables[mapping.variable] = mapping.source.value;
        }
      });

      const message = applyVariables(messageTemplate, resolvedVariables);
      jobs.push({
        rowNumber: rowIndex + 1,
        mobile,
        message
      });
    }

    return { jobs };
  });
}

async function writeResultsToSheet(results) {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load(["values", "columnCount", "rowCount"]);
    await context.sync();

    const headers = usedRange.values[0].map((item) => String(item || "").trim());
    const statusColumnIndex = ensureHeader(headers, "SMS Status");
    const responseColumnIndex = ensureHeader(headers, "SMS Response");
    const errorColumnIndex = ensureHeader(headers, "SMS Error");

    const headerRange = sheet.getRangeByIndexes(0, 0, 1, Math.max(usedRange.columnCount, headers.length));
    headerRange.values = [headers];

    results.forEach((result) => {
      const rowIndex = result.rowNumber - 1;
      sheet.getCell(rowIndex, statusColumnIndex).values = [[result.status]];
      sheet.getCell(rowIndex, responseColumnIndex).values = [[result.apiResponse || ""]];
      sheet.getCell(rowIndex, errorColumnIndex).values = [[result.errorMessage || ""]];
    });

    await context.sync();
  });
}

function ensureHeader(headers, name) {
  const existingIndex = headers.findIndex((header) => header === name);
  if (existingIndex !== -1) {
    return existingIndex;
  }
  headers.push(name);
  return headers.length - 1;
}

function collectMappings() {
  const variables = extractVariables(elements.messageEditor.value);
  return variables.map((variable) => {
    const sourceValue = document.querySelector(`[data-variable="${variable}"]`).value;
    if (sourceValue.startsWith("column:")) {
      return {
        variable,
        source: {
          type: "column",
          columnIndex: Number(sourceValue.split(":")[1])
        }
      };
    }
    if (sourceValue === "custom") {
      return {
        variable,
        source: {
          type: "custom",
          value: document.querySelector(`[data-custom-input="${variable}"]`).value.trim()
        }
      };
    }
    return { variable, source: null };
  });
}

function renderPreview() {
  const messageTemplate = elements.messageEditor.value;
  if (!messageTemplate) {
    elements.previewText.textContent = "Select a template to preview the message.";
    return;
  }

  const mappings = collectMappings();
  const previewValues = {};
  mappings.forEach((mapping) => {
    if (!mapping.source) {
      previewValues[mapping.variable] = `{${mapping.variable}}`;
      return;
    }
    if (mapping.source.type === "custom") {
      previewValues[mapping.variable] = mapping.source.value || `{${mapping.variable}}`;
      return;
    }
    const header = state.headers.find((item) => item.index === mapping.source.columnIndex);
    previewValues[mapping.variable] = header ? `[${header.name}]` : `{${mapping.variable}}`;
  });

  elements.previewText.textContent = applyVariables(messageTemplate, previewValues);
}

function extractVariables(message) {
  const matches = String(message || "").match(/\{#(.*?)#\}/g) || [];
  return [...new Set(matches.map((item) => item.replace("{#", "").replace("#}", "").trim()))];
}

function applyVariables(message, values) {
  return Object.entries(values).reduce(
    (text, [key, value]) => text.replaceAll(`{#${key}#}`, value),
    String(message || "")
  );
}

function fillSelect(select, options, placeholder, mapper) {
  const mappedOptions = options.map(mapper);
  select.innerHTML = [
    `<option value="">${placeholder}</option>`,
    ...mappedOptions.map((option) => `<option value="${option.value}">${option.label}</option>`)
  ].join("");
}

async function api(path, options = {}) {
  const response = await fetch(path, {
    ...options,
    headers: {
      "Content-Type": "application/json",
      "x-session-id": state.sessionId || "",
      ...(options.headers || {})
    }
  });

  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(payload.error || "Request failed");
  }
  return payload;
}

function showAlert(message, kind) {
  elements.alertBox.textContent = message;
  elements.alertBox.className = `alert ${kind}`;
}

function clearAlert() {
  elements.alertBox.textContent = "";
  elements.alertBox.className = "alert hidden";
}

function toggleBusy(button, busy, label) {
  button.disabled = busy;
  button.textContent = label;
}

function toColumnLetter(columnNumber) {
  let dividend = columnNumber;
  let columnName = "";
  while (dividend > 0) {
    const modulo = (dividend - 1) % 26;
    columnName = String.fromCharCode(65 + modulo) + columnName;
    dividend = Math.floor((dividend - modulo) / 26);
  }
  return columnName;
}
