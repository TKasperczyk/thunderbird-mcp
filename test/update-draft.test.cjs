"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { makeDirectSendPrefs, prefTypes } = require("./helpers/direct-send-prefs.cjs");
const { loadToolSchema } = require("./helpers/tool-schema.cjs");

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");
const DRAFTS_URI = "mailbox://nobody@Local%20Folders/Drafts";
const Ci = {
  nsIPrefBranch: prefTypes,
  nsIMsgCompType: { New: 0, Draft: 9 },
  nsIMsgCompDeliverMode: { Now: 0, SaveAsDraft: 4 },
  nsMsgFolderFlags: { Drafts: 0x400 },
  nsITimer: { TYPE_ONE_SHOT: 0 },
};

function snippet(name) {
  const start = source.indexOf(`// BEGIN ${name}`);
  const end = source.indexOf(`// END ${name}`, start);
  assert.ok(start >= 0 && end > start, `Missing production marker: ${name}`);
  return source.slice(start, end);
}

// A stored draft as Thunderbird writes it: CRLF lines, a latin-1 byte string.
function draft({ headers = [], contentType = "text/plain; charset=UTF-8; format=flowed", body = "Hello", attachments = [] } = {}) {
  const top = [
    "From: Sender <sender@example.test>",
    "To: \"Doe, Jane\" <jane@example.test>, bob@example.test",
    "Cc: carol@example.test",
    "Bcc: dave@example.test",
    "Subject: =?UTF-8?Q?Caf=C3=A9_plans?=",
    "X-Identity-Key: identity-1",
    "MIME-Version: 1.0",
    ...headers,
  ];
  const text = Buffer.from(body, "utf8").toString("latin1");
  if (!attachments.length) {
    return [...top, `Content-Type: ${contentType}`, "Content-Transfer-Encoding: 8bit", "", text, ""].join("\r\n");
  }
  const parts = [[`Content-Type: ${contentType}`, "Content-Transfer-Encoding: 8bit", "", text].join("\r\n")];
  for (const att of attachments) {
    parts.push(att.raw || [
      `Content-Type: ${att.contentType}; name="${att.name}"`,
      `Content-Disposition: attachment; filename="${att.name}"`,
      "Content-Transfer-Encoding: base64", "", att.base64,
    ].join("\r\n"));
  }
  return [...top, "Content-Type: multipart/mixed; boundary=\"b1\"", "",
    ...parts.map(part => `--b1\r\n${part}`), "--b1--", ""].join("\r\n");
}

const HTML_BODY = "<html><head></head><body><p>Café</p>\n<pre>line 1\nline 2</pre>\n</body></html>";
const PDF = { name: "report.pdf", contentType: "application/pdf", base64: "JVBERi0xLjQK" };
const TXT = { name: "notes.txt", contentType: "text/plain", base64: "bm90ZXM=" };

// A minimal address parser: enough for the quoted and bare forms of the fixtures.
const headerParser = {
  parseEncodedHeaderW(value) {
    return (value.match(/("[^"]*"|[^,])+/g) || []).map(item => {
      const match = /^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/.exec(item);
      return match ? { name: match[1], email: match[2] } : { name: "", email: item.trim() };
    });
  },
  makeMimeHeader(addresses) {
    return addresses.map(a => a.name ? `"${a.name}" <${a.email}>` : a.email).join(", ");
  },
};

function loadUpdateDraft(options = {}) {
  const calls = { finds: [], froms: [], sends: [], bodies: [], deletes: [], events: [], dryRuns: [] };
  const raw = options.raw ?? draft();
  const folder = {
    URI: DRAFTS_URI,
    getFlag: () => options.draftsFlag !== false,
    getMsgInputStream: () => ({ data: raw, pos: 0, available() { return this.data.length - this.pos; }, close() {} }),
    deleteMessages(...args) {
      calls.events.push("delete");
      calls.deletes.push(args.map(arg => Array.isArray(arg) ? Array.from(arg) : arg));
    },
  };
  const hdr = { messageId: "old-draft-id", flags: 0, folder };
  const identities = [
    { key: "identity-1", email: "sender@example.test", fullName: "Sender", draftFolder: DRAFTS_URI },
    { key: "identity-2", email: "other@example.test", fullName: "Other", draftFolder: DRAFTS_URI },
  ];
  const findIdentity = value => value
    ? identities.find(id => id.key === value || id.email === String(value).toLowerCase()) || null
    : null;
  const sandbox = {
    Ci,
    TextDecoder,
    atob: globalThis.atob,
    btoa: globalThis.btoa,
    Services: { prefs: makeDirectSendPrefs() },
    Components: { isSuccessCode: status => status === 0 },
    ChromeUtils: { generateQI: () => () => {} },
    NetUtil: {
      readInputStreamToString(stream, count) {
        const chunk = stream.data.slice(stream.pos, stream.pos + count);
        stream.pos += chunk.length;
        return chunk;
      },
    },
    MailServices: { accounts: { accounts: [{ key: "account-1", identities }] }, headerParser },
    console: { log: console.log, warn() {}, error() {} },
    isToolEnabled: name => !(options.disabledTools || []).includes(name),
    isSkipReviewBlocked: () => true,
    hasRecordedEncryption: () => options.recordedEncryption === true,
    classifyRawMessageReadSafety: () => options.safety || "clear",
    findIdentity,
    Cc: {
      "@mozilla.org/messengercompose/composeparams;1": { createInstance: () => ({}) },
      "@mozilla.org/messengercompose/composefields;1": { createInstance: () => ({
        headers: new Map(), attachments: [],
        setHeader(name, value) { this.headers.set(name, value); },
        addAttachment(value) { this.attachments.push(value); },
      }) },
      "@mozilla.org/timer;1": { createInstance: () => ({ initWithCallback() {}, cancel() {} }) },
      "@mozilla.org/messengercompose/send;1": { createInstance: () => ({
        createAndSendMessage(...args) {
          calls.sends.push(args);
          calls.events.push("save");
          args[3].messageId = "<new-draft-id@example.test>";
          args[12].onStopCopy(options.saveStatus ?? 0);
        },
      }) },
    },
    findMessage(messageId, folderPath) {
      calls.finds.push({ messageId, folderPath });
      if (options.findError) return { error: options.findError };
      return { msgHdr: hdr, folder };
    },
    getAccessibleFolder: () => ({ folder }),
    setComposeIdentity(params, from) {
      calls.froms.push(from);
      const identity = from ? findIdentity(from) : identities[0];
      if (!identity) return { error: `unknown identity: ${from}` };
      params.identity = identity;
      return "";
    },
    resolveComposeFormat: (_identity, isHtml) => ({ useHtml: isHtml === true, format: 0 }),
    // Mirrors formatBodyHtml's newline stripping, so tests see which path ran.
    buildBodyWithSignature(body, _identity, useHtml, isHtml, includeSignature) {
      calls.bodies.push({ body, useHtml, isHtml, includeSignature });
      return useHtml ? (body || "").replace(/\n/g, "") : body || "";
    },
    formatBodyHtml: (body, isHtml) => isHtml ? body : `<p>${body}</p>`,
    stripHtml: html => html.replace(/<[^>]*>/g, ""),
    // Real descriptors are file URLs; names are what updateDraft relies on.
    filePathsToAttachDescs(entries, { dryRun = false } = {}) {
      if (dryRun) calls.dryRuns.push(entries);
      if (options.attachmentError) throw new Error(options.attachmentError);
      const descs = (entries || []).map(entry => typeof entry === "string"
        ? { url: `file://${entry}`, name: path.posix.basename(entry) }
        : { ...entry });
      return { descs, failed: [] };
    },
    descsToMsgAttachments: descs => descs,
  };
  vm.createContext(sandbox);
  vm.runInContext([
    snippet("INLINE ATTACHMENT BASE64 HELPERS"),
    snippet("TWO DIGIT PADDING"), snippet("DIRECT SEND ENCRYPTION GUARD"),
    snippet("RAW MIME PARSING HELPERS"), snippet("RAW MIME ATTACHMENT HELPERS"),
    snippet("DRAFT HELPERS"), snippet("SAVE DRAFT TOOL"), snippet("UPDATE DRAFT TOOL"),
    snippet("DIRECT SEND HELPER"), snippet("TOOL CALL DISPATCH"),
    // Production versions use Thunderbird's MIME converter and btoa directly.
    "function decodeMimeHeaderValue(value) { return value ? (decodeRawMimeEncodedWords(value) ?? value) : \"\"; }",
    "function encodeByteStringToBase64(value) { return btoa(value); }",
  ].join("\n"), sandbox);
  return {
    calls, hdr,
    update(args = {}) {
      return sandbox.dispatchTool("updateDraft", { messageId: "old-draft-id", folderPath: DRAFTS_URI, ...args });
    },
  };
}

function savedFields(calls) {
  assert.equal(calls.sends.length, 1, "exactly one save");
  return calls.sends[0][3];
}

function assertUntouched(calls) {
  assert.equal(calls.sends.length, 0, "must not save a draft");
  assert.equal(calls.deletes.length, 0, "must not delete the old draft");
}

describe("updateDraft keeps the fields it is not given", () => {
  it("changes only the subject of an HTML draft with threading and an attachment", async () => {
    const raw = draft({
      headers: ["In-Reply-To: <parent@example.test>", "References: <root@example.test>\r\n <parent@example.test>"],
      contentType: "text/html; charset=UTF-8", body: HTML_BODY, attachments: [PDF],
    });
    const { update, calls, hdr } = loadUpdateDraft({ raw });
    const result = await update({ subject: "New plans" });
    assert.equal(result.success, true, result.error);
    assert.deepEqual(Object.keys(result).sort(), ["attachments", "changed", "folderPath", "message", "messageId", "success"]);
    assert.equal(result.messageId, "new-draft-id@example.test");
    assert.equal(result.folderPath, DRAFTS_URI);
    assert.deepEqual(Array.from(result.changed), ["subject"]);
    assert.deepEqual(Array.from(result.attachments), ["report.pdf"]);

    const fields = savedFields(calls);
    assert.equal(fields.to, "\"Doe, Jane\" <jane@example.test>, bob@example.test");
    assert.equal(fields.cc, "carol@example.test");
    assert.equal(fields.bcc, "dave@example.test");
    assert.equal(fields.subject, "New plans");
    assert.equal(fields.headers.get("In-Reply-To"), "<parent@example.test>");
    assert.equal(fields.references, "<root@example.test> <parent@example.test>");
    // The stored HTML is saved as is: no signature, no newline stripping in <pre>.
    assert.equal(calls.sends[0][8], "text/html");
    assert.equal(calls.sends[0][9], HTML_BODY);
    assert.equal(calls.bodies.length, 0);
    assert.deepEqual(fields.attachments.map(att => ({ ...att })), [PDF]);
    assert.deepEqual(calls.froms, ["identity-1"]);
    assert.deepEqual(calls.events, ["save", "delete"], "the old draft goes only after the new one is stored");
    assert.deepEqual(calls.deletes, [[[hdr], null, true, false, null, false]]);
  });

  it("keeps a plain-text body byte for byte, flowed soft breaks included", async () => {
    const body = "First line that flows \r\non here.\r\n\r\n-- \r\nSender";
    const { update, calls } = loadUpdateDraft({ raw: draft({ body }) });
    const result = await update({ to: "new@example.test" });
    assert.equal(result.success, true, result.error);
    assert.deepEqual(Array.from(result.changed), ["to"]);
    const fields = savedFields(calls);
    assert.equal(fields.to, "new@example.test");
    assert.equal(fields.subject, "Café plans");
    assert.equal(calls.sends[0][8], "text/plain");
    assert.equal(calls.sends[0][9], body);
    assert.equal(calls.bodies[0].includeSignature, false, "no signature is appended");
  });

  it("sends a new body through saveDraft's own formatting", async () => {
    const raw = draft({ contentType: "text/html; charset=UTF-8", body: HTML_BODY });
    const { update, calls } = loadUpdateDraft({ raw });
    const result = await update({ body: "<p>New</p>\n<p>text</p>" });
    assert.deepEqual(Array.from(result.changed), ["body"]);
    assert.deepEqual(calls.bodies, [{ body: "<p>New</p>\n<p>text</p>", useHtml: true, isHtml: true, includeSignature: false }]);
    assert.equal(calls.sends[0][9], "<p>New</p><p>text</p>");
  });

  it("converts the stored body when only isHtml is given", async () => {
    const raw = draft({ contentType: "text/html; charset=UTF-8", body: "<p>Hi there</p>" });
    const { update, calls } = loadUpdateDraft({ raw });
    const result = await update({ isHtml: false });
    assert.deepEqual(Array.from(result.changed), ["isHtml"]);
    assert.equal(calls.sends[0][8], "text/plain");
    assert.equal(calls.sends[0][9], "Hi there");
  });

  it("changes the identity only when from names another one", async () => {
    const { update, calls } = loadUpdateDraft();
    const result = await update({ from: "other@example.test" });
    assert.deepEqual(Array.from(result.changed), ["from"]);
    assert.deepEqual(calls.froms, ["other@example.test"]);
    assert.match((await loadUpdateDraft().update({ from: "identity-1" })).error, /Nothing to change/);
  });

  it("falls back to the From address when the draft has no identity key", async () => {
    const raw = draft().replace("X-Identity-Key: identity-1\r\n", "").replace("Sender <sender@example.test>", "Other <other@example.test>");
    const { update, calls } = loadUpdateDraft({ raw });
    assert.equal((await update({ subject: "x" })).success, true);
    assert.deepEqual(calls.froms, ["identity-2"]);
  });
});

describe("updateDraft attachments", () => {
  it("adds, replaces by name and removes attachments, carrying the bytes of the others", async () => {
    const raw = draft({ attachments: [PDF, TXT] });
    const { update, calls } = loadUpdateDraft({ raw });
    const newPdf = { name: "report.pdf", contentType: "application/pdf", base64: "TkVX" };
    const result = await update({ addAttachments: [newPdf, "/files/extra.csv"], removeAttachments: [] });
    assert.equal(result.success, true, result.error);
    assert.deepEqual(Array.from(result.changed), ["attachments"]);
    assert.deepEqual(Array.from(result.attachments), ["notes.txt", "report.pdf", "extra.csv"]);
    const saved = savedFields(calls).attachments.map(att => ({ ...att }));
    assert.deepEqual(saved, [TXT, newPdf, { url: "file:///files/extra.csv", name: "extra.csv" }]);
    assert.deepEqual(calls.dryRuns, [[newPdf, "/files/extra.csv"]], "added items are inspected before anything is saved");
  });

  it("removes attachments by name", async () => {
    const { update, calls } = loadUpdateDraft({ raw: draft({ attachments: [PDF, TXT] }) });
    const result = await update({ removeAttachments: ["report.pdf"] });
    assert.deepEqual(Array.from(result.attachments), ["notes.txt"]);
    assert.deepEqual(savedFields(calls).attachments.map(att => att.name), ["notes.txt"]);
  });

  it("carries an attached message whole", async () => {
    const eml = Buffer.from("Subject: inner\r\n\r\nInner body\r\n").toString("base64");
    const raw = draft({ attachments: [{ name: "fwd.eml", contentType: "message/rfc822", base64: eml }] });
    const { update, calls } = loadUpdateDraft({ raw });
    assert.equal((await update({ subject: "x" })).success, true);
    assert.deepEqual(savedFields(calls).attachments.map(att => ({ ...att })), [{ name: "fwd.eml", contentType: "message/rfc822", base64: eml }]);
  });
});

describe("updateDraft refusals", () => {
  it("refuses a draft that is not found", async () => {
    const { update, calls } = loadUpdateDraft({ findError: "Message not found" });
    assert.equal((await update({ subject: "x" })).error, "Message not found");
    assertUntouched(calls);
  });

  it("refuses a message outside a Drafts-flagged folder", async () => {
    const { update, calls } = loadUpdateDraft({ draftsFlag: false });
    assert.match((await update({ subject: "x" })).error, /Drafts flag/);
    assertUntouched(calls);
  });

  it("refuses an attachment name the draft does not have", async () => {
    const { update, calls } = loadUpdateDraft({ raw: draft({ attachments: [PDF] }) });
    const result = await update({ removeAttachments: ["report.pdf", "missing.doc"] });
    assert.match(result.error, /no attachment named "missing\.doc"/);
    assertUntouched(calls);
  });

  it("refuses a call that would change nothing", async () => {
    for (const args of [{}, { subject: "Café plans", cc: "carol@example.test", body: "Hello", isHtml: false }]) {
      const { update, calls } = loadUpdateDraft();
      assert.match((await update(args)).error, /Nothing to change/);
      assertUntouched(calls);
    }
  });

  for (const [label, options] of [
    ["recorded encryption", { recordedEncryption: true }],
    ["protected MIME", { safety: "encrypted" }],
    ["unverifiable MIME", { safety: "unknown" }],
  ]) {
    it(`refuses a draft with ${label}`, async () => {
      const { update, calls } = loadUpdateDraft(options);
      assert.match((await update({ subject: "x" })).error, /encrypted or signed draft/);
      assertUntouched(calls);
    });
  }

  it("refuses a draft scheduled by Send Later", async () => {
    const { update, calls } = loadUpdateDraft({ raw: draft({ headers: ["X-Send-Later-At: Fri, 1 Jan 2027 01:00:00 +0000"] }) });
    assert.match((await update({ subject: "x" })).error, /scheduled by Send Later/);
    assertUntouched(calls);
  });

  it("refuses a draft whose HTML shows inline images", async () => {
    const related = [
      "Content-Type: multipart/related; boundary=\"r1\"", "",
      "--r1", "Content-Type: text/html; charset=UTF-8", "", "<img src=\"cid:img1@example.test\">",
      "--r1", "Content-Type: image/png", "Content-ID: <img1@example.test>", "Content-Transfer-Encoding: base64", "", "iVBORw0KGgo=",
      "--r1--",
    ].join("\r\n");
    const raw = draft().replace(/Content-Type: text\/plain[\s\S]*$/, `${related}\r\n`);
    const { update, calls } = loadUpdateDraft({ raw });
    assert.match((await update({ subject: "x" })).error, /inline images/);
    assertUntouched(calls);
  });

  it("refuses when updateDraft is disabled while the draft is read", async () => {
    const { update, calls } = loadUpdateDraft({ disabledTools: ["updateDraft"] });
    assert.match((await update({ subject: "x" })).error, /disabled/);
    assertUntouched(calls);
  });

  it("keeps the old draft when the new one cannot be saved", async () => {
    const { update, calls } = loadUpdateDraft({ saveStatus: 0x80004005 });
    assert.match((await update({ subject: "x" })).error, /Save failed/);
    assert.equal(calls.deletes.length, 0);
  });
});

describe("updateDraft registration", () => {
  it("is a messages update tool whose draft is named by id and folder", () => {
    const tool = loadToolSchema().buildTools().find(entry => entry.name === "updateDraft");
    assert.equal(tool.group, "messages");
    assert.equal(tool.crud, "update");
    assert.deepEqual(Array.from(tool.inputSchema.required), ["messageId", "folderPath"]);
    const saveDraft = loadToolSchema().buildTools().find(entry => entry.name === "saveDraft");
    assert.equal(JSON.stringify(tool.inputSchema.properties.addAttachments.items),
      JSON.stringify(saveDraft.inputSchema.properties.attachments.items), "same item shapes as saveDraft's attachments");
  });

  it("is enabled exactly when saveDraft is, unless disabled itself", () => {
    const scope = {};
    vm.createContext(scope);
    vm.runInContext(fs.readFileSync(path.resolve(__dirname, "../extension/tool-access.js"), "utf8"), scope);
    const { isEnabled, introducedIn } = scope.ToolAccess;
    const none = new Set();
    assert.equal(isEnabled("updateDraft", [], none), true);
    assert.equal(isEnabled("updateDraft", ["saveDraft"], none), false);
    assert.equal(isEnabled("updateDraft", ["updateDraft"], none), false);
    assert.equal(introducedIn.updateDraft, "0.10.0");
  });
});
