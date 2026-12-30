// `browser` is declared as a global in eslint.config.mjs for the
// extension/ file group. Per-file /* global browser */ triggered
// no-redeclare.
"use strict";

const statusDot = document.getElementById("statusDot");
const statusText = document.getElementById("statusText");
const serverPort = document.getElementById("serverPort");
const connFile = document.getElementById("connFile");
const buildInfo = document.getElementById("buildInfo");
const accountList = document.getElementById("accountList");
const saveBtn = document.getElementById("saveBtn");
const saveStatus = document.getElementById("saveStatus");

const toolList = document.getElementById("toolList");
const saveToolsBtn = document.getElementById("saveToolsBtn");
const saveToolsStatus = document.getElementById("saveToolsStatus");

const currentAuthTokenInput = document.getElementById("currentAuthToken");
const copyAuthTokenBtn = document.getElementById("copyAuthTokenBtn");
const copyAuthTokenStatus = document.getElementById("copyAuthTokenStatus");
const useStableAuthTokenCheckbox = document.getElementById("useStableAuthToken");
const stableAuthTokenControls = document.getElementById("stableAuthTokenControls");
const stableAuthTokenInput = document.getElementById("stableAuthToken");
const generateStableAuthTokenBtn = document.getElementById("generateStableAuthTokenBtn");
const regenerateStableAuthTokenBtn = document.getElementById("regenerateStableAuthTokenBtn");
const stableAuthTokenStatus = document.getElementById("stableAuthTokenStatus");

// BEGIN OPTIONS ACCESS STATE
const toolAccess = globalThis.ToolAccess;
let toolChoices = new Map();
let currentAccounts = [];
let currentTools = [];
let getMessagesLimitInput = null;
let getMessagesLimitStatus = null;
let currentAccountError = "";
let accountAccessChanged = false;
let currentToolError = "";
let currentToolNote = "";
let currentToolRevision = "";
let currentGetMessagesLimit = "";
let toolAccessChanged = false;
let toolSettingsChanged = false;

// CRUD labels for sub-group headers
const CRUD_LABELS = { read: "Read", create: "Create", update: "Update", delete: "Delete" };

function validateGetMessagesLimitInput() {
  if (!getMessagesLimitInput) return undefined;
  const min = Number(getMessagesLimitInput.dataset.min || "1");
  const max = Number(getMessagesLimitInput.dataset.max || "20");
  const rawValue = getMessagesLimitInput.value.trim();
  const value = Number(rawValue);
  const valid = /^\d+$/.test(rawValue) && Number.isInteger(value) && value >= min && value <= max;
  if (!valid) {
    getMessagesLimitInput.setAttribute("aria-invalid", "true");
    if (getMessagesLimitStatus) {
      getMessagesLimitStatus.textContent = `Enter an integer from ${min} to ${max}.`;
    }
    return null;
  }
  getMessagesLimitInput.removeAttribute("aria-invalid");
  if (getMessagesLimitStatus) {
    getMessagesLimitStatus.textContent = "";
  }
  return value;
}
// END OPTIONS ACCESS STATE

// BEGIN OPTIONS SERVER STATUS
const retryServerBtn = document.getElementById("retryServerBtn");
const serverPortNotice = document.getElementById("serverPortNotice");
const DEFAULT_SERVER_PORT = 28765;

async function loadServerInfo() {
  serverPortNotice.hidden = true;
  serverPortNotice.textContent = "";
  try {
    const info = await browser.mcpServer.getServerInfo();
    retryServerBtn.hidden = info.running || !info.lastError;
    if (info.running) {
      statusDot.className = "status-dot running";
      statusText.textContent = "Running";
      serverPort.textContent = info.port || "--";
      connFile.textContent = info.connectionFile || "--";
      const preferredPort = info.configuredPort || DEFAULT_SERVER_PORT;
      if (Number.isInteger(info.port) && info.port > 0 && info.port !== preferredPort) {
        serverPortNotice.textContent = `The server is using port ${info.port} instead of ${preferredPort}. Direct HTTP clients must use the current port from connection.json. The stdio bridge discovers it automatically.`;
        serverPortNotice.hidden = false;
      }
    } else {
      statusDot.className = "status-dot stopped";
      statusText.textContent = info.lastError ? "Failed to start: " + info.lastError : "Not running";
      serverPort.textContent = "--";
      connFile.textContent = "--";
    }
    if (info.buildVersion) {
      // Parse git describe: "v0.2.0-7-g1461f1a+dirty" → tag, commits, hash, dirty
      const m = info.buildVersion.match(/^(v[\d.]+)(?:-(\d+)-g([0-9a-f]+))?(\+dirty)?$/);
      let display;
      if (m) {
        const [, tag, commits, hash, dirty] = m;
        display = tag;
        if (commits && commits !== "0") display += ` +${commits}`;
        display += ` (${hash || tag})`;
        if (dirty) {
          display += " +dirty";
          if (info.buildDate) {
            display += " " + info.buildDate.replace("T", " ").replace(/\.\d+Z$/, " UTC");
          }
        }
      } else {
        display = info.buildVersion;
      }
      buildInfo.textContent = display;
    } else {
      buildInfo.textContent = "--";
    }
  } catch (e) {
    statusDot.className = "status-dot stopped";
    statusText.textContent = "Error: " + e.message;
    serverPort.textContent = "--";
    connFile.textContent = "--";
  }
}

retryServerBtn.addEventListener("click", async () => {
  retryServerBtn.disabled = true;
  statusText.textContent = "Starting...";
  try {
    const result = await browser.mcpServer.start();
    await loadServerInfo();
    if (result.success) await loadAuthenticationConfig();
  } catch (e) {
    statusDot.className = "status-dot stopped";
    statusText.textContent = "Failed to start: " + e.message;
  } finally {
    retryServerBtn.disabled = false;
  }
});
// END OPTIONS SERVER STATUS

// BEGIN OPTIONS AUTHENTICATION
function updateStableAuthTokenControls() {
  stableAuthTokenControls.hidden = !useStableAuthTokenCheckbox.checked;
}

function setStableAuthTokenBusy(busy) {
  useStableAuthTokenCheckbox.disabled = busy;
  stableAuthTokenInput.disabled = busy;
  generateStableAuthTokenBtn.disabled = busy;
  regenerateStableAuthTokenBtn.disabled = busy;
}

function setStableAuthTokenStatus(message, error = false) {
  stableAuthTokenStatus.textContent = message;
  stableAuthTokenStatus.className = error ? "save-status error" : "save-status";
}

async function requestGeneratedAuthToken() {
  const result = await browser.mcpServer.generateAuthToken();
  if (result.error) {
    throw new Error(result.error);
  }
  if (!result.authToken) {
    throw new Error("Generated token was empty");
  }
  return result.authToken;
}

async function saveStableAuthTokenValue(value, successMessage = "Saved.") {
  const stableAuthToken = value.trim();
  setStableAuthTokenStatus("Saving...");
  const result = await browser.mcpServer.setStableAuthToken(stableAuthToken);
  // A listener failure can change the active token display. Validation
  // errors return before the listener is touched, so keep the edit intact.
  if (typeof result.success === "boolean") {
    await Promise.all([loadAuthenticationConfig({ preserveStableInput: !result.success }), loadServerInfo()]);
  }
  if (!result.success) {
    setStableAuthTokenStatus(result.error || "Failed to save the stable token.", true);
    return false;
  }
  setStableAuthTokenStatus(successMessage);
  return true;
}

async function updateStoredStableAuthToken(value, successMessage) {
  setStableAuthTokenBusy(true);
  try {
    await saveStableAuthTokenValue(value, successMessage);
  } catch (e) {
    setStableAuthTokenStatus("Error: " + e.message, true);
  }
  setStableAuthTokenBusy(false);
  updateStableAuthTokenControls();
}

async function generateAndStoreStableAuthToken(successMessage) {
  setStableAuthTokenBusy(true);
  try {
    const token = await requestGeneratedAuthToken();
    stableAuthTokenInput.value = token;
    await saveStableAuthTokenValue(token, successMessage);
  } catch (e) {
    setStableAuthTokenStatus("Error: " + e.message, true);
  }
  setStableAuthTokenBusy(false);
  updateStableAuthTokenControls();
}

async function loadAuthenticationConfig({ preserveStableInput = false } = {}) {
  try {
    const [current, stable] = await Promise.all([
      browser.mcpServer.getCurrentAuthToken(),
      browser.mcpServer.getStableAuthToken(),
    ]);
    currentAuthTokenInput.value = current.authToken || "";
    copyAuthTokenBtn.disabled = !currentAuthTokenInput.value;
    copyAuthTokenStatus.textContent = "";
    copyAuthTokenStatus.className = "save-status";

    if (!preserveStableInput) {
      stableAuthTokenInput.value = stable.stableAuthToken || "";
      useStableAuthTokenCheckbox.checked = !!stableAuthTokenInput.value;
      updateStableAuthTokenControls();
    }
    setStableAuthTokenStatus("");
  } catch (e) {
    currentAuthTokenInput.value = "";
    copyAuthTokenBtn.disabled = true;
    copyAuthTokenStatus.textContent = "Error loading token: " + e.message;
    copyAuthTokenStatus.className = "save-status error";
    setStableAuthTokenStatus("Error loading setting: " + e.message, true);
  }
}

copyAuthTokenBtn.addEventListener("click", async () => {
  copyAuthTokenStatus.textContent = "";
  copyAuthTokenStatus.className = "save-status";
  copyAuthTokenBtn.disabled = true;
  try {
    await navigator.clipboard.writeText(currentAuthTokenInput.value);
    copyAuthTokenStatus.textContent = "Copied.";
  } catch (e) {
    copyAuthTokenStatus.textContent = "Error: " + e.message;
    copyAuthTokenStatus.className = "save-status error";
  }
  copyAuthTokenBtn.disabled = !currentAuthTokenInput.value;
});

useStableAuthTokenCheckbox.addEventListener("change", async () => {
  updateStableAuthTokenControls();
  if (useStableAuthTokenCheckbox.checked) {
    if (!stableAuthTokenInput.value.trim()) {
      await generateAndStoreStableAuthToken("Generated and saved.");
    } else {
      await updateStoredStableAuthToken(stableAuthTokenInput.value, "Saved.");
    }
  } else {
    stableAuthTokenInput.value = "";
    await updateStoredStableAuthToken("", "Stable token cleared.");
  }
});

stableAuthTokenInput.addEventListener("change", async () => {
  if (!useStableAuthTokenCheckbox.checked) {
    return;
  }
  if (!stableAuthTokenInput.value.trim()) {
    await generateAndStoreStableAuthToken("Generated and saved.");
  } else {
    await updateStoredStableAuthToken(stableAuthTokenInput.value, "Saved.");
  }
});

generateStableAuthTokenBtn.addEventListener("click", async () => {
  await generateAndStoreStableAuthToken("Generated and saved.");
});

regenerateStableAuthTokenBtn.addEventListener("click", async () => {
  await generateAndStoreStableAuthToken("Regenerated and saved.");
});

// END OPTIONS AUTHENTICATION

// BEGIN OPTIONS ACCOUNT ACCESS
async function loadAccountAccess() {
  saveBtn.disabled = true;
  accountAccessChanged = false;
  try {
    const data = await browser.mcpServer.getAccountAccessConfig();
    currentAccounts = data.accounts || [];
    currentAccountError = data.mode === "error"
      ? (data.error || "Invalid account access configuration.") + " Access is blocked. Select allowed accounts and save to replace this setting."
      : "";
    saveStatus.textContent = currentAccountError;
    saveStatus.className = currentAccountError ? "save-status error" : "save-status";

    if (currentAccounts.length === 0) {
      accountList.innerHTML = "<li>No accounts found.</li>";
      return;
    }

    accountList.innerHTML = "";
    for (const acct of currentAccounts) {
      const li = document.createElement("li");
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.id = "acct-" + acct.id;
      checkbox.value = acct.id;
      checkbox.checked = acct.allowed;
      checkbox.addEventListener("change", onAccountChange);

      const label = document.createElement("label");
      label.htmlFor = checkbox.id;
      label.textContent = acct.name;

      const typeSpan = document.createElement("span");
      typeSpan.className = "account-type";
      typeSpan.textContent = acct.type;
      label.appendChild(typeSpan);

      li.appendChild(checkbox);
      li.appendChild(label);
      accountList.appendChild(li);
    }
  } catch (e) {
    accountList.innerHTML = "";
    const li = document.createElement("li");
    li.textContent = "Error loading accounts: " + e.message;
    accountList.appendChild(li);
  }
}

function onAccountChange() {
  const checkboxes = accountList.querySelectorAll('input[type="checkbox"]');
  accountAccessChanged = [...checkboxes].some(cb =>
    cb.checked !== !!currentAccounts.find(acct => acct.id === cb.value)?.allowed
  );
  saveBtn.disabled = !accountAccessChanged;
  saveStatus.textContent = currentAccountError;
  saveStatus.className = currentAccountError ? "save-status error" : "save-status";
}

saveBtn.addEventListener("click", async () => {
  if (!accountAccessChanged) return;
  saveBtn.disabled = true;
  saveStatus.textContent = "";
  saveStatus.className = "save-status";

  const checkboxes = accountList.querySelectorAll('input[type="checkbox"]');
  const checked = [];
  let allChecked = true;
  for (const cb of checkboxes) {
    if (cb.checked) {
      checked.push(cb.value);
    } else {
      allChecked = false;
    }
  }

  if (checked.length === 0) {
    saveStatus.textContent = "Select at least one account. The existing access setting has not changed.";
    saveStatus.className = "save-status error";
    saveBtn.disabled = false;
    return;
  }

  // If all are checked, send empty array (= allow all)
  const allowedIds = allChecked ? [] : checked;

  try {
    const result = await browser.mcpServer.setAccountAccess(allowedIds);
    if (result.error) {
      saveStatus.textContent = result.error;
      saveStatus.className = "save-status error";
    } else {
      saveStatus.textContent = "Saved.";
      // Reload to reflect updated state
      await loadAccountAccess();
    }
  } catch (e) {
    saveStatus.textContent = "Error: " + e.message;
    saveStatus.className = "save-status error";
  }
  saveBtn.disabled = !accountAccessChanged;
});
// END OPTIONS ACCOUNT ACCESS

// BEGIN OPTIONS TOOL ACCESS
async function loadToolAccess() {
  saveToolsBtn.disabled = true;
  toolAccessChanged = false;
  toolSettingsChanged = false;
  try {
    const data = await browser.mcpServer.getToolAccessConfig();
    currentToolRevision = data.revision;
    currentTools = data.tools || [];
    toolChoices = new Map(currentTools.map(tool => [tool.name, tool.configuredEnabled ?? tool.enabled]));
    const groupLabels = data.groups || {};
    currentToolError = data.mode === "error"
      ? (data.error || "Invalid tool access configuration.") + " Optional tools are blocked. Change tool access and save to replace this setting."
      : "";
    currentToolNote = data.note || "";
    saveToolsStatus.textContent = currentToolError || currentToolNote;
    saveToolsStatus.className = currentToolError ? "save-status error" : "save-status";

    if (currentTools.length === 0) {
      toolList.innerHTML = "<li>No tools found.</li>";
      return;
    }

    toolList.innerHTML = "";
    getMessagesLimitInput = null;
    getMessagesLimitStatus = null;

    // Tools arrive pre-sorted by group then CRUD order from the server.
    // Build grouped structure from tool metadata.
    let currentGroup = null;
    let currentCrud = null;

    for (const tool of currentTools) {
      const group = tool.group || "other";
      const crud = tool.crud || "other";

      // New group header
      if (group !== currentGroup) {
        currentGroup = group;
        currentCrud = null;
        const header = document.createElement("li");
        header.className = "tool-group-header";
        header.textContent = groupLabels[group] || group.charAt(0).toUpperCase() + group.slice(1);
        toolList.appendChild(header);
      }

      // New CRUD sub-header within group
      if (crud !== currentCrud) {
        currentCrud = crud;
        const subHeader = document.createElement("li");
        subHeader.className = "tool-crud-header";
        subHeader.textContent = CRUD_LABELS[crud] || crud.charAt(0).toUpperCase() + crud.slice(1);
        toolList.appendChild(subHeader);
      }

      const li = document.createElement("li");
      if (tool.name === "getMessages") {
        li.className = "tool-with-option";
      }
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.id = "tool-" + tool.name;
      checkbox.value = tool.name;
      checkbox.checked = tool.enabled;
      if (tool.undisableable) {
        checkbox.disabled = true;
      }
      checkbox.addEventListener("change", () => {
        if (checkbox.disabled) return;
        toolChoices.set(tool.name, checkbox.checked);
        updateToolDependencyStates();
        if (tool.name === "getMessages" && getMessagesLimitInput) {
          getMessagesLimitInput.disabled = !checkbox.checked;
          if (checkbox.checked) {
            validateGetMessagesLimitInput();
          } else {
            getMessagesLimitInput.removeAttribute("aria-invalid");
            if (getMessagesLimitStatus) getMessagesLimitStatus.textContent = "";
          }
        }
        onToolChange();
      });

      const label = document.createElement("label");
      label.htmlFor = checkbox.id;
      label.textContent = tool.name;
      if (tool.undisableable) {
        const lockSpan = document.createElement("span");
        lockSpan.className = "account-type";
        lockSpan.textContent = "required";
        label.appendChild(lockSpan);
      }

      const dependencies = toolAccess.dependencies[tool.name] || [];
      if (dependencies.length) {
        const note = document.createElement("span");
        note.className = "account-type";
        note.textContent = "requires " + dependencies.join(", ");
        label.appendChild(note);
      }
      li.appendChild(checkbox);
      li.appendChild(label);
      if (tool.name === "getMessages") {
        const option = document.createElement("div");
        option.className = "tool-option";

        const limitLabel = document.createElement("label");
        limitLabel.htmlFor = "getMessagesLimit";
        limitLabel.textContent = "Max messages per call";

        getMessagesLimitInput = document.createElement("input");
        getMessagesLimitInput.type = "text";
        getMessagesLimitInput.inputMode = "numeric";
        getMessagesLimitInput.id = "getMessagesLimit";
        getMessagesLimitInput.dataset.min = String(tool.getMessagesLimitMin || data.getMessagesLimitMin || 1);
        getMessagesLimitInput.dataset.max = String(tool.getMessagesLimitMax || data.getMessagesLimitMax || 20);
        getMessagesLimitInput.value = String(tool.getMessagesLimit || data.getMessagesLimit || 10);
        currentGetMessagesLimit = getMessagesLimitInput.value;
        getMessagesLimitInput.disabled = !checkbox.checked;
        getMessagesLimitInput.addEventListener("input", () => {
          validateGetMessagesLimitInput();
          onToolChange();
        });

        const rangeNote = document.createElement("span");
        rangeNote.className = "range-note";
        rangeNote.textContent = `1-${getMessagesLimitInput.dataset.max}`;

        getMessagesLimitStatus = document.createElement("div");
        getMessagesLimitStatus.className = "tool-limit-error";

        option.appendChild(limitLabel);
        option.appendChild(getMessagesLimitInput);
        option.appendChild(rangeNote);
        li.appendChild(option);
        li.appendChild(getMessagesLimitStatus);
      }
      toolList.appendChild(li);
    }
    updateToolDependencyStates();
  } catch (e) {
    toolList.innerHTML = "";
    const li = document.createElement("li");
    li.textContent = "Error loading tools: " + e.message;
    toolList.appendChild(li);
  }
}

// Keep own choices independent of effective availability. A parent toggle must
// never rewrite the child's deny-list entry, including an explicitly off child.
function getConfiguredDisabledTools() {
  return currentTools.filter(tool => !tool.undisableable && !toolChoices.get(tool.name)).map(tool => tool.name);
}

function updateToolDependencyStates() {
  const disabled = getConfiguredDisabledTools();
  const required = new Set(currentTools.filter(tool => tool.undisableable).map(tool => tool.name));
  for (const cb of toolList.querySelectorAll('input[type="checkbox"]')) {
    cb.checked = toolAccess.isEnabled(cb.value, disabled, required);
    cb.disabled = required.has(cb.value) || !toolAccess.isEnabled(cb.value, disabled.filter(name => name !== cb.value), required);
  }
}

function onToolChange() {
  toolAccessChanged = currentTools.some(tool => !tool.undisableable &&
    toolChoices.get(tool.name) !== (tool.configuredEnabled ?? tool.enabled));
  const limitChanged = getMessagesLimitInput && getMessagesLimitInput.value !== currentGetMessagesLimit;
  toolSettingsChanged = toolAccessChanged || (!currentToolError && !!limitChanged);
  saveToolsBtn.disabled = !toolSettingsChanged;
  saveToolsStatus.textContent = currentToolError || currentToolNote;
  saveToolsStatus.className = currentToolError ? "save-status error" : "save-status";
}

saveToolsBtn.addEventListener("click", async () => {
  if (!toolSettingsChanged || (currentToolError && !toolAccessChanged)) return;
  saveToolsBtn.disabled = true;
  saveToolsStatus.textContent = "";
  saveToolsStatus.className = "save-status";

  const disabled = getConfiguredDisabledTools();
  let getMessagesLimit;
  if (getMessagesLimitInput) {
    getMessagesLimit = validateGetMessagesLimitInput();
    if (getMessagesLimit === null) {
      saveToolsStatus.textContent = "Fix the highlighted getMessages limit before saving.";
      saveToolsStatus.className = "save-status error";
      saveToolsBtn.disabled = false;
      return;
    }
  }

  try {
    const result = await browser.mcpServer.setToolAccess(disabled, getMessagesLimit, currentToolRevision);
    if (result.error) {
      saveToolsStatus.textContent = result.error;
      saveToolsStatus.className = "save-status error";
    } else {
      saveToolsStatus.textContent = "Saved.";
      await loadToolAccess();
    }
  } catch (e) {
    saveToolsStatus.textContent = "Error: " + e.message;
    saveToolsStatus.className = "save-status error";
  }
  saveToolsBtn.disabled = !toolSettingsChanged;
});
// END OPTIONS TOOL ACCESS

const blockSkipReviewCheckbox = document.getElementById("blockSkipReview");
const saveSkipReviewBtn = document.getElementById("saveSkipReviewBtn");
const saveSkipReviewStatus = document.getElementById("saveSkipReviewStatus");

async function loadSkipReviewPref() {
  try {
    const { blockSkipReview } = await browser.mcpServer.getBlockSkipReview();
    blockSkipReviewCheckbox.checked = !!blockSkipReview;
    saveSkipReviewBtn.disabled = false;
    saveSkipReviewStatus.textContent = "";
  } catch (e) {
    saveSkipReviewStatus.textContent = "Error loading setting: " + e.message;
    saveSkipReviewStatus.className = "save-status error";
  }
}

saveSkipReviewBtn.addEventListener("click", async () => {
  saveSkipReviewBtn.disabled = true;
  saveSkipReviewStatus.textContent = "Saving...";
  saveSkipReviewStatus.className = "save-status";
  try {
    const result = await browser.mcpServer.setBlockSkipReview(blockSkipReviewCheckbox.checked);
    if (result.error) {
      saveSkipReviewStatus.textContent = result.error;
      saveSkipReviewStatus.className = "save-status error";
    } else {
      saveSkipReviewStatus.textContent = "Saved.";
    }
  } catch (e) {
    saveSkipReviewStatus.textContent = "Error: " + e.message;
    saveSkipReviewStatus.className = "save-status error";
  }
  saveSkipReviewBtn.disabled = false;
});

// BEGIN OPTIONS OPT-IN PREFERENCE
function bindOptInPreference({ key, buttonId, statusId, read, write }) {
  const checkbox = document.getElementById(key);
  const button = document.getElementById(buttonId);
  const status = document.getElementById(statusId);
  const statusClass = "save-status";
  const errorClass = "save-status error";
  button.addEventListener("click", async () => {
    button.disabled = true;
    status.textContent = "Saving...";
    status.className = statusClass;
    try {
      const { error } = await write(checkbox.checked);
      status.textContent = error || "Saved.";
      if (error) status.className = errorClass;
    } catch (e) {
      status.textContent = "Error: " + e.message;
      status.className = errorClass;
    }
    button.disabled = false;
  });
  return async () => {
    checkbox.checked = false;
    checkbox.disabled = true;
    button.disabled = true;
    try {
      const settings = await read();
      if (settings.error) throw new Error(settings.error);
      checkbox.checked = settings[key] === true;
      checkbox.disabled = false;
      button.disabled = false;
      status.textContent = "";
      status.className = statusClass;
    } catch (e) {
      status.textContent = "Error loading setting: " + e.message;
      status.className = errorClass;
    }
  };
}
// END OPTIONS OPT-IN PREFERENCE

// BEGIN OPTIONS ATTENDEE-FREE EVENTS
const loadAttendeeFreeEventsPref = bindOptInPreference({
  key: "allowSkipReviewAttendeeFreeEvents",
  buttonId: "saveAttendeeFreeEventsBtn",
  statusId: "saveAttendeeFreeEventsStatus",
  read: () => browser.mcpServer.getAllowSkipReviewAttendeeFreeEvents(),
  write: value => browser.mcpServer.setAllowSkipReviewAttendeeFreeEvents(value),
});
// END OPTIONS ATTENDEE-FREE EVENTS

const loadFilterSendActionsPref = bindOptInPreference({
  key: "allowFilterSendActions",
  buttonId: "saveFilterSendActionsBtn",
  statusId: "saveFilterSendActionsStatus",
  read: () => browser.mcpServer.getAllowFilterSendActions(),
  write: value => browser.mcpServer.setAllowFilterSendActions(value),
});

// BEGIN OPTIONS CONTACT WRITES
const loadContactWritesPref = bindOptInPreference({
  key: "allowContactWrites",
  buttonId: "saveContactWritesBtn",
  statusId: "saveContactWritesStatus",
  read: () => browser.mcpServer.getAllowContactWrites(),
  write: value => browser.mcpServer.setAllowContactWrites(value),
});
// END OPTIONS CONTACT WRITES
// BEGIN OPTIONS PRIVACY SETTINGS
const allowEncryptedMessagesCheckbox = document.getElementById("allowEncryptedMessages");
const allowAllCalendarsCheckbox = document.getElementById("allowAllCalendars");
const allowAllAddressBooksCheckbox = document.getElementById("allowAllAddressBooks");
const savePrivacyBtn = document.getElementById("savePrivacyBtn");
const savePrivacyStatus = document.getElementById("savePrivacyStatus");

async function loadPrivacySettings() {
  try {
    const settings = await browser.mcpServer.getPrivacySettings();
    if (settings.error) throw new Error(settings.error);
    allowEncryptedMessagesCheckbox.checked = settings.allowEncryptedMessages === true;
    allowAllCalendarsCheckbox.checked = settings.allowAllCalendars === true;
    allowAllAddressBooksCheckbox.checked = settings.allowAllAddressBooks === true;
    savePrivacyBtn.disabled = false;
    savePrivacyStatus.textContent = "";
    savePrivacyStatus.className = "save-status";
  } catch (e) {
    savePrivacyStatus.textContent = "Error loading settings: " + e.message;
    savePrivacyStatus.className = "save-status error";
  }
}

savePrivacyBtn.addEventListener("click", async () => {
  savePrivacyBtn.disabled = true;
  savePrivacyStatus.textContent = "Saving...";
  savePrivacyStatus.className = "save-status";
  try {
    const result = await browser.mcpServer.setPrivacySettings(
      allowEncryptedMessagesCheckbox.checked,
      allowAllCalendarsCheckbox.checked,
      allowAllAddressBooksCheckbox.checked
    );
    if (result.error) {
      savePrivacyStatus.textContent = result.error;
      savePrivacyStatus.className = "save-status error";
    } else {
      savePrivacyStatus.textContent = "Saved.";
    }
  } catch (e) {
    savePrivacyStatus.textContent = "Error: " + e.message;
    savePrivacyStatus.className = "save-status error";
  }
  savePrivacyBtn.disabled = false;
});
// END OPTIONS PRIVACY SETTINGS

loadServerInfo().catch(e => console.error("thunderbird-mcp options:", "loadServerInfo failed:", e));
loadAuthenticationConfig().catch(e => console.error("thunderbird-mcp options:", "loadAuthenticationConfig failed:", e));
loadAccountAccess().catch(e => console.error("thunderbird-mcp options:", "loadAccountAccess failed:", e));
loadToolAccess().catch(e => console.error("thunderbird-mcp options:", "loadToolAccess failed:", e));
loadSkipReviewPref().catch(e => console.error("thunderbird-mcp options:", "loadSkipReviewPref failed:", e));
loadAttendeeFreeEventsPref().catch(e => console.error("thunderbird-mcp options:", "loadAttendeeFreeEventsPref failed:", e));
loadFilterSendActionsPref().catch(e => console.error("thunderbird-mcp options:", "loadFilterSendActionsPref failed:", e));
loadContactWritesPref().catch(e => console.error("thunderbird-mcp options:", "loadContactWritesPref failed:", e));
loadPrivacySettings().catch(e => console.error("thunderbird-mcp options:", "loadPrivacySettings failed:", e));

const listenAllCheckbox = document.getElementById("listenAll");
const listenAllWarning = document.getElementById("listenAllWarning");
const saveListenAllBtn = document.getElementById("saveListenAllBtn");
const saveListenAllStatus = document.getElementById("saveListenAllStatus");

async function loadListenAllPref() {
  try {
    const { listenAll } = await browser.mcpServer.getListenAll();
    listenAllCheckbox.checked = !!listenAll;
    listenAllWarning.style.display = listenAllCheckbox.checked ? "block" : "none";
    saveListenAllBtn.disabled = false;
    saveListenAllStatus.textContent = "";
  } catch (e) {
    saveListenAllStatus.textContent = "Error loading setting: " + e.message;
    saveListenAllStatus.className = "save-status error";
  }
}

listenAllCheckbox.addEventListener("change", () => {
  listenAllWarning.style.display = listenAllCheckbox.checked ? "block" : "none";
});

// BEGIN OPTIONS LISTEN ALL SAVE
saveListenAllBtn.addEventListener("click", async () => {
  saveListenAllBtn.disabled = true;
  saveListenAllStatus.textContent = "Saving...";
  saveListenAllStatus.className = "save-status";
  try {
    const result = await browser.mcpServer.setListenAll(listenAllCheckbox.checked);
    if (result.error) {
      saveListenAllStatus.textContent = result.error;
      saveListenAllStatus.className = "save-status error";
    } else {
      saveListenAllStatus.textContent = "Saved.";
    }
  } catch (e) {
    saveListenAllStatus.textContent = "Error: " + e.message;
    saveListenAllStatus.className = "save-status error";
  }
  await loadServerInfo();
  saveListenAllBtn.disabled = false;
});
// END OPTIONS LISTEN ALL SAVE

// BEGIN OPTIONS SERVER PORT
const preferredPortInput = document.getElementById("preferredPort");
const savePortBtn = document.getElementById("savePortBtn");
const savePortStatus = document.getElementById("savePortStatus");

async function loadServerPortPref() {
  try {
    const { port, defaultPort, minPort, maxPort } = await browser.mcpServer.getServerPort();
    preferredPortInput.min = minPort;
    preferredPortInput.max = maxPort;
    preferredPortInput.placeholder = defaultPort;
    preferredPortInput.value = port;
    preferredPortInput.disabled = false;
    savePortBtn.disabled = false;
  } catch (e) {
    savePortStatus.textContent = "Error loading setting: " + e.message;
    savePortStatus.className = "save-status error";
  }
}

savePortBtn.addEventListener("click", async () => {
  // An empty field restores the default shown as the placeholder.
  const rawPort = String(preferredPortInput.value).trim() || String(preferredPortInput.placeholder);
  const port = Number(rawPort);
  if (!/^\d+$/.test(rawPort) || port < Number(preferredPortInput.min) || port > Number(preferredPortInput.max)) {
    savePortStatus.textContent = `Enter a port from ${preferredPortInput.min} to ${preferredPortInput.max}.`;
    savePortStatus.className = "save-status error";
    return;
  }
  savePortBtn.disabled = true;
  savePortStatus.textContent = "Saving...";
  savePortStatus.className = "save-status";
  try {
    const result = await browser.mcpServer.setServerPort(port);
    if (result.error) {
      savePortStatus.textContent = result.error;
      savePortStatus.className = "save-status error";
    } else {
      preferredPortInput.value = port;
      savePortStatus.textContent = "Saved.";
    }
  } catch (e) {
    savePortStatus.textContent = "Error: " + e.message;
    savePortStatus.className = "save-status error";
  }
  await loadServerInfo();
  // A restart rotates the session token shown under Authentication.
  await loadAuthenticationConfig({ preserveStableInput: true });
  savePortBtn.disabled = false;
});
// END OPTIONS SERVER PORT

loadServerPortPref();

loadListenAllPref();
