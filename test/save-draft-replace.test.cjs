"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { loadThunderbirdHeaderParser } = require("./helpers/thunderbird-header-parser.cjs");
const { makeDirectSendPrefs, prefTypes } = require("./helpers/direct-send-prefs.cjs");
const { SEND_LATER_NOW, SEND_LATER_READY, SEND_LATER_HEADER_PARSER, makeSendLaterClock } = require("./helpers/send-later.cjs");

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");
const DRAFTS_URI = "imap://user@example.test/Drafts";
const DEFAULT_FCC = "mailbox://nobody@Local%20Folders/Sent";
const CUSTOM_FCC = "imap://user@example.test/Custom-Sent";
const SPACED_FCC = "imap://user@example.test/0. Notifications/[Mathematics]";
const LOCAL_CUSTOM_FCC = "mailbox://nobody@Local%20Folders/Custom-Sent";
const OTHER_ACCOUNT_FCC = "imap://archive@example.test/Project-Sent";
const OLD_ID = "old-draft-id";
const NEW_ID = "new-draft@example.test";
const OLD_KEY = 1;
const NEW_KEY = 2;
const NSMSGKEY_NONE = 0xffffffff;
const SEND_AT = "2027-02-01T12:00:00Z";
const OTHER_DRAFTS_URI = "imap://other@example.test/Drafts";
const PLAIN_DRAFT = { replaceMessageId: undefined, replaceFolderPath: undefined };
const Ci = {
  nsIPrefBranch: prefTypes,
  nsIMsgCompType: { New: 0, Draft: 9 },
  nsIMsgCompSendFormat: { Unset: 4 },
  nsIMsgComposeParams: Symbol("nsIMsgComposeParams"),
  nsIMsgCompDeliverMode: { Now: 0, SaveAsDraft: 4 },
  nsMsgMessageFlags: { Expunged: 8, IMAPDeleted: 0x200000 },
  nsMsgFolderFlags: {
    Drafts: 0x400, Sent: 0x200, Queue: 0x800, Virtual: 0x20, ImapNoselect: 0x01000000,
  },
  nsITimer: { TYPE_ONE_SHOT: 0 },
};

// Same source-marker sandbox pattern as privacy-messages.test.cjs. The complete
// saveDraft -> sendMessageDirectly path runs, including modern/legacy send slots.
function snippet(name) {
  const start = source.indexOf(`// BEGIN ${name}`);
  const end = source.indexOf(`// END ${name}`, start);
  assert.ok(start >= 0 && end > start, `Missing production marker: ${name}`);
  return source.slice(start, end);
}

function makeFileableFolder(URI, overrides = {}) {
  const isLocal = URI.startsWith("mailbox://");
  return {
    URI,
    isServer: false,
    canFileMessages: true,
    flags: 0,
    server: { type: isLocal ? "none" : "imap" },
    accountKey: isLocal ? "account-local" : "account-1",
    getFlag(flag) { return (this.flags & flag) !== 0; },
    isSpecialFolder(flag) { return (this.flags & flag) !== 0; },
    ...overrides,
  };
}

function loadDraftTools(options = {}) {
  const clock = makeSendLaterClock();
  const calls = {
    finds: [], accessible: [], flags: [], sends: [], attachments: [], bodies: [],
    timerCancels: 0, queueTimers: [], deletes: [], views: [], refreshes: [], reads: [],
    readOptions: [],
  };
  const folder = options.folder || {
    URI: DRAFTS_URI,
    server: { type: options.serverType || "none" },
    accountKey: "account-1",
    updateFolder() { assert.fail("draft visibility must use waitForFolderRefresh"); },
    getUriForMsg: hdr => `mailbox-message://drafts#${hdr.messageKey}`,
    getFlag(flag) { calls.flags.push(flag); return options.draftsFlag !== false; },
  };
  const hdr = {
    messageId: options.originalId ?? OLD_ID, messageKey: OLD_KEY, subject: "Old subject", recipients: "old@example.test",
    folder: Object.hasOwn(options, "headerFolder") ? options.headerFolder : folder,
  };
  const loc = { folderPath: folder.URI, key: OLD_KEY, id: hdr.messageId };
  const rows = new Map([[OLD_KEY, hdr]]);
  const successor = { messageId: NEW_ID, messageKey: NEW_KEY, folder, ...options.successor };
  if (options.preExistingSuccessor) rows.set(successor.messageKey, successor);
  folder.msgDatabase = {
    listAllKeys: () => options.snapshot ? options.snapshot(rows) : [...rows.keys()],
    getMsgHdrForMessageID: id => options.indexSuccessor && id === NEW_ID
      ? successor : [...rows.values()].find(row => row.messageId === id),
    containsKey: key => rows.has(key),
    getMsgHdrForKey: key => rows.get(key),
  };
  folder.deleteMessages = (headers, ...args) => {
    calls.deletes.push([Array.from(headers), ...args]);
    if (options.deleteError) throw options.deleteError;
    if (options.markOldDeleted) headers[0].flags |= Ci.nsMsgMessageFlags.IMAPDeleted;
    else if (!options.keepOld) rows.delete(headers[0].messageKey);
  };
  const { headerParser, mimeConverter } = loadThunderbirdHeaderParser();
  const identity = Object.hasOwn(options, "identity") ? options.identity : {
    key: "identity-1", email: "sender@example.test", fullName: "Sender", draftFolder: DRAFTS_URI,
    doFcc: true, fccFolderURI: DEFAULT_FCC,
  };
  const accounts = options.accounts || [{ key: "account-1", identities: [identity] }];
  const foldersByUri = new Map();
  for (const candidate of options.folders || []) {
    foldersByUri.set(candidate.lookupUri || candidate.URI, candidate);
  }
  const destination = options.destination || folder;
  // Build an independent persisted message from the native compose fields.
  // Mutations below model lost headers or parts in a successful copy.
  function serializeSavedDraft([, sender, accountKey, fields, , , , , type, body]) {
    const lines = ["Message-ID: " + fields.messageId, "X-Identity-Key: " + sender.key];
    if (accountKey) lines.push("X-Account-Key: " + accountKey);
    const add = (name, value, structured = true) => {
      if (!value) return;
      const encoded = name === "FCC" || /[^\p{ASCII}]/u.test(value)
        ? mimeConverter.encodeMimePartIIStr_UTF8(value, structured, name.length + 2, 72) : value;
      lines.push(name + ": " + encoded);
    };
    for (const name of ["From", "To", "Cc", "Bcc"]) add(name, fields[name.toLowerCase()]);
    add("Reply-To", fields.replyTo);
    add("Subject", fields.subject, false);
    add("FCC", fields.fcc || (sender.doFcc && (sender.fccFolderURI || sender.fccFolder)), false);
    add("References", fields.references);
    for (const [name, value] of fields.headers) add(name, value, false);
    lines.push("MIME-Version: 1.0");
    const mixed = fields.attachments.length > 0;
    if (mixed) lines.push('Content-Type: multipart/mixed; boundary="saved"', "", "--saved");
    lines.push("Content-Type: " + type + "; charset=UTF-8");
    const bytes = Buffer.from(body.replace(/\r?\n/g, "\r\n"));
    if (options.savedBodyEncoding === "base64") {
      lines.push("Content-Transfer-Encoding: base64", "", bytes.toString("base64"));
    } else if (options.savedBodyEncoding === "quoted-printable") {
      lines.push("Content-Transfer-Encoding: quoted-printable", "", bytes.toString("hex").replace(/../g, "=$&"));
    } else {
      lines.push("", bytes.toString());
    }
    for (const att of fields.attachments) {
      lines.push("--saved", "Content-Type: " + att.contentType, 'Content-Disposition: attachment; filename="' + att.name + '"',
        "Content-Transfer-Encoding: base64", "", att.base64 || att.content);
    }
    if (mixed) lines.push("--saved--");
    const saved = Buffer.from([...lines, ""].join("\r\n")).toString("latin1");
    return options.transformSavedRaw ? options.transformSavedRaw(saved) : saved;
  }
  const isAccountAllowed = key => {
    if (options.accountDenied) return false;
    if (options.allowedAccounts) return options.allowedAccounts.includes(key);
    return true;
  };
  const sandbox = {
    Ci, NSMSGKEY_NONE,
    Date: clock.Date, TextDecoder, atob, btoa,
    Services: {
      io: { offline: options.offline === true },
      prefs: makeDirectSendPrefs(options.prefs),
      wm: { getEnumerator: () => options.composeWindows || [] },
    },
    MESSAGE_READ_TIMEOUT_MS: 120000,
    VIEW_READBACK_TIMEOUT_MS: 5000,
    isSkipReviewBlocked: () => options.blocked === true,
    isToolEnabled: name => !(options.disabledTools || []).includes(name),
    isAccountAllowed,
    __tbMcpSendLaterInfo: Object.hasOwn(options, "info") ? options.info : SEND_LATER_READY,
    Components: { isSuccessCode: status => status === 0 },
    ChromeUtils: { generateQI: () => () => {} },
    MailServices: {
      accounts: { accounts },
      mimeConverter,
      headerParser: options.headerParser || {
        parseDecodedHeader: (value, preserveGroups) => preserveGroups
          ? headerParser.parseDecodedHeader(value, true)
          : SEND_LATER_HEADER_PARSER.parseDecodedHeader(value, false),
        parseEncodedHeaderW: headerParser.parseEncodedHeaderW.bind(headerParser),
        makeMimeHeader: headerParser.makeMimeHeader.bind(headerParser),
      },
    },
    console,
    Cc: {
      "@mozilla.org/messengercompose/composeparams;1": { createInstance: () => ({}) },
      "@mozilla.org/messengercompose/composefields;1": { createInstance: () => ({
        headers: new Map(), attachments: [],
        setHeader(name, value) { this.headers.set(name, value); },
        getRawHeader(name) {
          const value = this.headers.get(name);
          return options.normalizeHeader ? options.normalizeHeader(value) : value;
        },
        addAttachment(value) { this.attachments.push(value); },
      }) },
      "@mozilla.org/timer;1": { createInstance: () => ({
        initWithCallback() {}, cancel() { calls.timerCancels++; },
      }) },
      "@mozilla.org/messengercompose/send;1": { createInstance: () => ({
        createAndSendMessage(...args) {
          calls.sends.push(args);
          if (options.legacy && args.length === 16) {
            throw Object.assign(new Error("Not enough arguments"), { result: 0x80570001 });
          }
          const listener = args[args.length === 16 ? 12 : 14];
          args[3].messageId = options.noMessageId ? "" : `<${successor.messageId}>`;
          const complete = () => {
            if (!options.noSuccessor) rows.set(successor.messageKey, successor);
            options.onCopy?.(rows);
            if (options.copiedKey !== undefined) listener.setMessageKey(options.copiedKey);
            listener.onStopCopy(options.copyStatus ?? 0);
          };
          return options.copyPending ? options.copyPending.then(complete) : complete();
        },
      }) },
    },
    refreshTimer(ms, callback) {
      const timer = { callback, cancelled: false, cancel() { this.cancelled = true; } };
      if (ms === 30000) calls.queueTimers.push(timer);
      else queueMicrotask(() => { clock.now += ms; callback(); });
      return timer;
    },
    isLocalMessageStore: candidate => candidate.server?.type === "none",
    isFolderAccessible: candidate => !!candidate && isAccountAllowed(candidate.accountKey || "account-1"),
    waitForFolderRefresh(_folder, timeoutMs) {
      calls.refreshes.push(timeoutMs);
      options.onRefresh?.(rows, successor);
      return Promise.resolve({ status: "loaded" });
    },
    readLocatedMessage(location) {
      if (options.accountDenied || !sandbox.isFolderAccessible(folder)) return { error: "Account access denied" };
      const msgHdr = rows.get(location.key);
      return msgHdr?.messageId === location.id ? { msgHdr, folder, location } : { error: "Message not found at original key" };
    },
    async closeViewsShowingMessages(targets) {
      calls.views.push(Array.from(targets));
      options.onClose?.(rows);
      return { attempted: [], closed: [], stillOpen: [] };
    },
    reportClosedMessageViews() {},
    readOuterHeaders: () => Object.hasOwn(options, "outerHeaders") ? options.outerHeaders
      : Object.fromEntries([...hdr.headers || []].map(([name, value]) => [name.toLowerCase(), [value]])),
    getLiveMessageHeader: (db, key, id) => {
      const row = db.getMsgHdrForKey(key);
      return row?.messageId === id && !(row.flags & Ci.nsMsgMessageFlags.Expunged) ? row : null;
    },
    hasRecordedEncryption: () => options.recordedEncryption === true,
    classifyRawMessageReadSafety: raw => options.classifyRaw
      ? options.classifyRaw(raw) : (options.safety || "clear"),
    isSameStoredMessage: (a, b) => a === b,
    findIdentity(value) {
      for (const account of accounts) {
        if (!isAccountAllowed(account.key)) continue;
        for (const id of account.identities || []) {
          if (id && (id.key === value || (id.email || "").toLowerCase() === String(value || "").toLowerCase())) {
            return id;
          }
        }
      }
      return null;
    },
    formatBodyHtml: text => `<p>${text}</p>`,
    findMessage(messageId, folderPath) {
      calls.finds.push({ messageId, folderPath });
      if (options.findThrows) throw options.findThrows;
      if (options.findError) return { error: options.findError };
      const found = sandbox.readLocatedMessage(loc);
      if (!found.msgHdr || messageId !== loc.id) return { error: "Draft not found" };
      return options.lookupPending ? options.lookupPending.then(() => found) : found;
    },
    getAccessibleFolder(uri) {
      calls.accessible.push(uri);
      if (options.accessThrows) throw options.accessThrows;
      if (options.accessError) return { error: options.accessError };
      if (options.accountDenied) return { error: "Account access denied" };
      if (foldersByUri.has(uri)) {
        const matched = foldersByUri.get(uri);
        if (!sandbox.isFolderAccessible(matched)) {
          return { error: `Account not accessible for folder: ${uri}` };
        }
        return { folder: matched };
      }
      if (uri === destination.URI || uri === folder.URI) {
        if (!sandbox.isFolderAccessible(destination)) {
          return { error: `Account not accessible for folder: ${uri}` };
        }
        return { folder: destination };
      }
      return { error: `Folder not found: ${uri}` };
    },
    setComposeIdentity(params, from) {
      calls.from = from;
      params.identity = (from && sandbox.findIdentity(from)) || identity;
      return options.identityError ? { error: options.identityError } : null;
    },
    resolveComposeFormat: (_identity, isHtml) => ({ useHtml: isHtml === true, format: 0 }),
    buildBodyWithSignature(body, selectedIdentity, useHtml, isHtml, includeSignature) {
      calls.bodies.push({ body, selectedIdentity, useHtml, isHtml, includeSignature });
      return body || "";
    },
    materializeAttachmentDescs: descs => descs.map(({ inlineBase64: _bytes, ...desc }) => desc),
    filePathsToAttachDescs(attachments = [], { dryRun = false } = {}) {
      calls.attachments.push(attachments);
      if (options.attachmentError) throw new Error(options.attachmentError);
      return {
        descs: dryRun ? (attachments || []).map(a => typeof a === "string"
          ? { name: path.basename(a) } : { ...a, inlineBase64: a.base64 || a.content }) : attachments || [],
        failed: [],
      };
    },
    descsToMsgAttachments: descs => descs,
  };
  vm.createContext(sandbox);
  vm.runInContext([
    snippet("OUTBOX DESTINATION GUARD"),
    snippet("OUTBOUND INLINE IMAGE HELPERS"), snippet("CUSTOM HEADER HELPERS"), snippet("OUTBOUND ATTACHMENT LIMITS"),
    snippet("TWO DIGIT PADDING"), snippet("DIRECT SEND ENCRYPTION GUARD"),
    snippet("MESSAGE ID LOOKUP HELPERS"), snippet("INLINE ATTACHMENT BASE64 HELPERS"),
    snippet("INLINE IMAGE CONTENT HELPERS"), snippet("MESSAGE TEXT CONVERSION"),
    snippet("RAW MIME PARSING HELPERS"), snippet("RAW MIME ATTACHMENT HELPERS"),
    snippet("DRAFT HELPERS"), snippet("SAVE DRAFT TOOL"), snippet("UPDATE DRAFT TOOL"),
    snippet("DIRECT SEND HELPER"), snippet("TOOL CALL DISPATCH"),
    'function decodeMimeHeaderValue(value) { return MailServices.mimeConverter.decodeMimeHeader(value); }',
    'function encodeByteStringToBase64(value) { return btoa(value); }',
  ].join("\n"), sandbox);
  sandbox.stripHtml = html => {
    calls.convertedHtml = html;
    return html.replace(/<[^>]*>/g, "");
  };
  sandbox.readCompleteRawMessage = (msgHdr, readOpts) => {
    calls.reads.push(msgHdr);
    calls.readOptions.push(readOpts);
    if (msgHdr === successor) {
      readOpts.checkAccess();
      options.onReadback?.();
      if (options.readbackError) throw options.readbackError;
      return Promise.resolve(options.savedRaw ?? serializeSavedDraft(calls.sends.at(-1)));
    }
    return options.rawPending || Promise.resolve(options.raw);
  };
  return {
    api: sandbox, calls, hdr, successor, identity, clock, rows,
    save(args = {}) {
      return sandbox.dispatchTool("saveDraft", {
        to: "new@example.test", subject: "New subject", body: "New body", isHtml: false,
        replaceMessageId: OLD_ID, replaceFolderPath: DRAFTS_URI, ...args,
      });
    },
    update(args) {
      return sandbox.dispatchTool("updateDraft", { messageId: OLD_ID, folderPath: DRAFTS_URI, ...args });
    },
  };
}

function assertNoComposeSideEffects(calls) {
  assert.equal(calls.sends.length, 0, "must not submit a draft or replacement header");
  assert.equal(calls.attachments.length, 0, "must reject before attachment processing");
  assert.equal(calls.bodies.length, 0, "must reject before reading or appending a signature");
}

describe("saveDraft replacement", () => {
  for (const legacy of [false, true]) {
    it(`saves anew and removes the verified predecessor, legacy=${legacy}`, async () => {
      const { save, calls, hdr, identity } = loadDraftTools({ legacy });
      const result = await save({ from: "sender@example.test" });
      assert.equal(result.success, true);
      assert.equal(result.message, "Draft replaced");
      assert.equal(result.replaceVerified, true);
      assert.equal(result.messageId, NEW_ID);
      assert.equal(result.folderPath, DRAFTS_URI);
      assert.deepEqual(calls.finds, [{ messageId: OLD_ID, folderPath: DRAFTS_URI }]);
      assert.deepEqual(calls.flags, [Ci.nsMsgFolderFlags.Drafts]);
      assert.ok(calls.accessible.includes(DRAFTS_URI));
      assert.equal(calls.from, "sender@example.test");
      assert.equal(calls.sends.length, legacy ? 2 : 1);
      const args = calls.sends.at(-1);
      assert.equal(args.length, legacy ? 18 : 16);
      assert.equal(args[1], identity);
      assert.equal(args[2], "account-1");
      assert.equal(args[6], Ci.nsIMsgCompDeliverMode.SaveAsDraft);
      assert.equal(args[7], null);
      assert.deepEqual(calls.views, [[hdr]]);
      assert.deepEqual(calls.deletes, [[[hdr], null, true, false, null, false]]);
      assert.equal(args[8], "text/plain");
      assert.equal(args[9], "New body");
      assert.equal(args.at(-1), Ci.nsIMsgCompType.Draft);
      assert.equal(calls.bodies[0].includeSignature, false);
      assert.equal(calls.timerCancels, 1);
    });
  }

  it("replaces all supplied content and attachments while preserving supplied threading", async () => {
    const { save, calls, hdr } = loadDraftTools();
    const attachment = { name: "new.txt", content: "bmV3" };
    const result = await save({
      to: "new@example.test", subject: "Corrected", body: "Corrected body",
      cc: "cc@example.test", bcc: "bcc@example.test", attachments: [attachment],
      inReplyTo: "<parent@example.test>", references: "<root@example.test> <parent@example.test>",
      includeSignature: true,
    });
    assert.equal(result.success, true);
    const fields = calls.sends[0][3];
    assert.equal(fields.to, "new@example.test");
    assert.equal(fields.cc, "cc@example.test");
    assert.equal(fields.bcc, "bcc@example.test");
    assert.equal(fields.subject, "Corrected");
    assert.equal(fields.body, "Corrected body");
    assert.equal(fields.headers.get("In-Reply-To"), "<parent@example.test>");
    assert.equal(fields.references, "<root@example.test> <parent@example.test>");
    assert.deepEqual(fields.attachments, [attachment]);
    assert.equal(calls.bodies[0].includeSignature, true);
    assert.equal(hdr.subject, "Old subject", "the old header must not be edited directly");
  });

  it("does not silently retain omitted recipients or attachments from the old draft", async () => {
    const { save, calls } = loadDraftTools();
    const result = await save({ to: undefined, subject: undefined, body: undefined });
    assert.equal(result.success, true);
    const fields = calls.sends[0][3];
    for (const key of ["to", "cc", "bcc", "subject", "body"]) assert.equal(fields[key], "");
    assert.deepEqual(fields.attachments, []);
  });

  it("still creates a new draft when no replacement is requested", async () => {
    const { save, calls } = loadDraftTools();
    const result = await save(PLAIN_DRAFT);
    assert.equal(result.success, true);
    assert.equal(result.message, "Draft saved");
    assert.equal(calls.finds.length, 0);
    assert.equal(calls.sends[0][7], null);
    assert.equal(calls.sends[0].at(-1), Ci.nsIMsgCompType.New);
    assert.equal(calls.bodies[0].includeSignature, true);
  });

  it("requires the replacement folder instead of silently appending a new draft", async () => {
    const { save, calls } = loadDraftTools();
    assert.match((await save({ replaceFolderPath: undefined })).error, /requires replaceFolderPath/);
    assert.equal(calls.finds.length, 0);
    assertNoComposeSideEffects(calls);
  });

  for (const replaceMessageId of [null, "", "  ", 42, {}, []]) {
    it(`rejects malformed replacement ID ${JSON.stringify(replaceMessageId)}`, async () => {
      const { save, calls } = loadDraftTools();
      assert.match((await save({ replaceMessageId })).error, /replaceMessageId.*non-empty/i);
      assertNoComposeSideEffects(calls);
    });
  }

  for (const name of ["Inbox", "Trash", "Drafts"]) {
    it(`refuses an unflagged ${name} folder even when its URI matches the identity`, async () => {
      const folder = { URI: `imap://user@example.test/${name}`, getFlag: () => false };
      const { save, calls } = loadDraftTools({ folder, identity: { draftFolder: folder.URI } });
      assert.match((await save({ replaceFolderPath: folder.URI })).error, /Drafts flag/);
      assertNoComposeSideEffects(calls);
    });
  }

  for (const getFlag of [undefined, () => { throw new Error("flag unavailable"); }]) {
    it(`fails closed when the folder Drafts flag is ${getFlag ? "unreadable" : "missing"}`, async () => {
      const { save, calls } = loadDraftTools({ folder: { URI: DRAFTS_URI, getFlag } });
      assert.match((await save()).error, /Drafts flag/);
      assertNoComposeSideEffects(calls);
    });
  }

  for (const headerFolder of [undefined, { URI: "imap://user@example.test/Inbox", getFlag: () => true }]) {
    it(`rejects an actual message folder that is ${headerFolder ? "different from the lookup folder" : "missing"}`, async () => {
      const { save, calls } = loadDraftTools({ headerFolder });
      assert.match((await save()).error, /no longer live in the requested Drafts folder/);
      assertNoComposeSideEffects(calls);
    });
  }

  it("checks the actual message folder's Drafts flag even when the lookup folder is flagged", async () => {
    const { save, calls } = loadDraftTools({ headerFolder: { URI: DRAFTS_URI, getFlag: () => false } });
    assert.match((await save()).error, /Drafts flag/);
    assertNoComposeSideEffects(calls);
  });

  for (const findError of ["Message not found", "Account not accessible for folder"]) {
    it(`honors findMessage rejection: ${findError}`, async () => {
      const { save, calls } = loadDraftTools({ findError });
      assert.equal((await save()).error, findError);
      assertNoComposeSideEffects(calls);
    });
  }

  it("does not submit a replacement after a lookup exception", async () => {
    const { save, calls } = loadDraftTools({ findThrows: new Error("lookup failed") });
    assert.match((await save()).error, /lookup failed/);
    assertNoComposeSideEffects(calls);
  });

  it("requires a configured Drafts destination for the selected identity", async () => {
    const { save, calls } = loadDraftTools({ identity: { fccFolder: DRAFTS_URI, draftsFolder: DRAFTS_URI } });
    assert.match((await save()).error, /no configured Drafts folder/);
    assertNoComposeSideEffects(calls);
  });

  for (const options of [
    { accessError: `Account not accessible for folder: ${OTHER_DRAFTS_URI}` },
    { accessThrows: new Error(`Cannot open ${OTHER_DRAFTS_URI}`) },
  ]) {
    it(`rejects an inaccessible identity destination without exposing it (${options.accessError ? "result" : "exception"})`, async () => {
      const { save, calls } = loadDraftTools({ ...options, identity: { draftFolder: OTHER_DRAFTS_URI } });
      const result = await save();
      assert.match(result.error, /Drafts folder is not accessible/);
      assert.doesNotMatch(JSON.stringify(result), /other@example/);
      assertNoComposeSideEffects(calls);
    });
  }

  it("refuses a flagged Drafts folder belonging to a different identity", async () => {
    const { save, calls } = loadDraftTools({
      identity: { draftFolder: OTHER_DRAFTS_URI }, destination: { URI: OTHER_DRAFTS_URI },
    });
    assert.match((await save()).error, /outside the selected identity.*Drafts folder/);
    assertNoComposeSideEffects(calls);
  });

  it("stops replacement if identity selection fails", async () => {
    const { save, calls } = loadDraftTools({ identityError: "No permitted identity" });
    assert.equal((await save()).error, "No permitted identity");
    assertNoComposeSideEffects(calls);
  });

  it("does not pass a replacement header to Thunderbird after attachment preparation fails", async () => {
    const { save, calls } = loadDraftTools({ attachmentError: "Attachment preparation failed" });
    assert.match((await save()).error, /Attachment preparation failed/);
    assert.equal(calls.sends.length, 0);
  });
});

describe("new draft visibility", () => {
  const imapFolder = { serverType: "imap" };
  const delayedImap = { ...imapFolder, noSuccessor: true };
  const refreshAttemptMs = 3000;

  for (const [label, prepare] of [
    ["the copy callback precedes indexing"],
    ["the first copy creates Drafts", options => {
      options.accessError = "Folder not found";
      options.onCopy = () => { delete options.accessError; };
    }],
    ["Drafts has no open database before the first copy", (_options, h) => {
      const { folder } = h.hdr;
      const db = folder.msgDatabase;
      Object.defineProperty(folder, "msgDatabase", {
        get() {
          if (!h.calls.refreshes.length) throw new Error("Drafts database is unopened");
          return db;
        },
      });
    }],
  ]) {
    it(`refreshes IMAP Drafts when ${label}`, async () => {
      const options = { ...delayedImap, onRefresh: (rows, successor) => rows.set(NEW_KEY, successor) };
      const h = loadDraftTools(options);
      h.rows.clear();
      prepare?.(options, h);
      const result = await h.save(PLAIN_DRAFT);
      assert.equal(result.success, true, result.error);
      assert.equal(result.messageId, NEW_ID);
      assert.equal(result.folderPath, DRAFTS_URI);
      assert.deepEqual(h.calls.refreshes, [refreshAttemptMs]);
      assert.equal(h.hdr.folder.msgDatabase.getMsgHdrForMessageID(result.messageId)?.messageKey, NEW_KEY);
      assert.equal(result.saveVerified, undefined);
    });
  }

  for (const [label, options] of [
    ["the draft is already indexed", imapFolder],
    ["the draft is already indexed without a key snapshot", { ...imapFolder, snapshot: () => null }],
    ["Drafts is local", { noSuccessor: true }],
    ["Thunderbird is offline", { ...delayedImap, offline: true }],
    ["Drafts has no updateFolder method", { ...delayedImap, folder: { URI: DRAFTS_URI, server: { type: imapFolder.serverType } } }],
  ]) {
    it(`returns immediately without refreshing when ${label}`, async () => {
      const h = loadDraftTools(options);
      const result = await h.save(PLAIN_DRAFT);
      assert.equal(result.success, true, result.error);
      assert.equal(result.messageId, NEW_ID);
      assert.deepEqual(h.calls.refreshes, []);
      assert.equal(h.clock.now, SEND_LATER_NOW);
    });
  }

  it("returns the successful save and its Message-ID after the visibility deadline", async () => {
    const h = loadDraftTools(delayedImap);
    const result = await h.save(PLAIN_DRAFT);
    assert.equal(result.success, true, result.error);
    assert.equal(result.messageId, NEW_ID);
    assert.equal(result.message, "Draft saved");
    assert.deepEqual(h.calls.refreshes, [refreshAttemptMs, refreshAttemptMs]);
    assert.equal(h.clock.now - SEND_LATER_NOW, refreshAttemptMs * 2);
    assert.equal(h.rows.has(NEW_KEY), false);
  });

  it("omits the Drafts path if account access changes during the visibility wait", async () => {
    const options = { ...delayedImap };
    options.onRefresh = () => { options.accountDenied = true; };
    const h = loadDraftTools(options);
    const result = await h.save(PLAIN_DRAFT);
    assert.equal(result.success, true, result.error);
    assert.equal(result.messageId, NEW_ID);
    assert.equal(result.folderPath, undefined);
    assert.deepEqual(h.calls.refreshes, [refreshAttemptMs]);
  });
});

describe("replacing scheduled drafts", () => {
  const uuidHeader = "X-Send-Later-Uuid";
  const atHeader = "X-Send-Later-At";
  const oldAt = "Fri, 1 Jan 2027 01:00:00 +0000";
  const newAt = SEND_AT;

  for (const legacy of [false, true]) {
    for (const sendAt of [newAt, undefined, null]) {
      it(`replaces the old schedule with ${sendAt}, legacy=${legacy}`, async () => {
        const h = loadDraftTools({ legacy });
        h.hdr.headers = new Map([[uuidHeader, "old-instance"], [atHeader, oldAt]]);
        const result = await h.save({ sendAt });
        assert.equal(result.success, true, result.error);
        const native = h.calls.sends.at(-1);
        assert.equal(native[6], Ci.nsIMsgCompDeliverMode.SaveAsDraft);
        assert.equal(native[7], null);
        assert.equal(result.replaceVerified, true);
        const fields = native[3];
        if (sendAt) {
          assert.equal(result.sendAt, new Date(newAt).toISOString());
          assert.equal(fields.headers.get(uuidHeader), SEND_LATER_READY.uuid);
          assert.equal(Date.parse(fields.headers.get(atHeader)), Date.parse(newAt));
        } else {
          assert.equal(result.sendAt, undefined);
          assert.equal(fields.headers.has(uuidHeader), false);
          assert.equal(fields.headers.has(atHeader), false);
        }
        assert.equal(h.hdr.headers.get(atHeader), oldAt, "never rewrite the old header in place");
      });
    }
  }

  for (const [label, change, error] of [
    ["sendMail is disabled", { disabledTools: ["sendMail"] }, /requires the sendMail tool/],
    ["Block skipReview is enabled", { blocked: true }, /blocks skipReview/],
  ]) {
    it(`refuses to schedule when ${label} during replacement lookup`, async () => {
      let finishLookup;
      const options = { lookupPending: new Promise(resolve => { finishLookup = resolve; }) };
      const h = loadDraftTools(options);
      const pending = h.save({ sendAt: newAt });
      await new Promise(setImmediate);
      assert.equal(h.calls.finds.length, 1, "replacement lookup has begun");
      Object.assign(options, change);
      finishLookup();
      assert.match((await pending).error, error);
      assertNoComposeSideEffects(h.calls);
    });
  }

  const refusals = [
    ["safety block", { blocked: true }, {}],
    ["disabled sender", { disabledTools: ["sendMail"] }, {}],
    ["missing Send Later", { info: null }, {}],
    ["stale Send Later", { info: { ...SEND_LATER_READY, checkedAt: SEND_LATER_NOW - 180001 } }, {}],
    ["encryption", { prefs: { "mail.identity.default.encryptionpolicy": 1 } }, {}],
    ["missing original", { findError: "Original missing" }, {}],
    ["inaccessible destination", { accessError: "Account restricted" }, {}],
    ["wrong Drafts folder", { destination: { URI: OTHER_DRAFTS_URI } }, {}],
    ["invalid date", {}, { sendAt: "2027-02-30T12:00:00Z" }],
    ["missing recipients", {}, { to: "" }],
    ["empty address group", { headerParser: { parseDecodedHeader: () => [] } }, { to: "undisclosed-recipients:;" }],
  ];
  for (const [label, options, args] of refusals) {
    it(`leaves the existing scheduled draft untouched on ${label}`, async () => {
      const h = loadDraftTools(options);
      h.hdr.headers = new Map([[uuidHeader, SEND_LATER_READY.uuid], [atHeader, oldAt]]);
      const result = await h.save({ sendAt: newAt, ...args });
      assert.equal(typeof result.error, "string");
      assertNoComposeSideEffects(h.calls);
      assert.equal(h.hdr.subject, "Old subject");
      assert.deepEqual([...h.hdr.headers], [[uuidHeader, SEND_LATER_READY.uuid], [atHeader, oldAt]]);
    });
  }
});

describe("draft replacement read-back", () => {
  for (const options of [
    { noSuccessor: true },
    { noMessageId: true },
    { successor: { messageId: OLD_ID } },
    { successor: { messageKey: OLD_KEY }, noSuccessor: true, indexSuccessor: true },
    { successor: { flags: Ci.nsMsgMessageFlags.Expunged } },
    { successor: { flags: Ci.nsMsgMessageFlags.IMAPDeleted } },
    { successor: { folder: { URI: OTHER_DRAFTS_URI } } },
  ]) {
    it(`preserves the predecessor after an ambiguous copy callback, ${JSON.stringify(options)}`, async () => {
      const h = loadDraftTools(options);
      const result = await h.save();
      assert.equal(result.replaceVerified, false);
      assert.match(result.warning, /distinct new draft.*previous draft was preserved/i);
      assert.doesNotMatch(result.message, /Draft replaced/);
      assert.equal(h.rows.get(OLD_KEY), h.hdr);
      assert.deepEqual(h.calls.deletes, []);
      assert.deepEqual(h.calls.views, []);
    });
  }

  it("preserves the predecessor when an abandoned copy only finds a pre-existing successor ID", async () => {
    const h = loadDraftTools({ preExistingSuccessor: true, noSuccessor: true, copiedKey: NEW_KEY });
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /distinct new draft.*previous draft was preserved/i);
    assert.equal(h.rows.get(OLD_KEY), h.hdr);
    assert.equal(h.rows.get(NEW_KEY).messageId, NEW_ID);
    assert.deepEqual(h.calls.deletes, []);
  });

  it("preserves the predecessor when the callback reports a different copy key", async () => {
    const h = loadDraftTools({ copiedKey: NEW_KEY + 1 });
    assert.equal((await h.save()).replaceVerified, false);
    assert.deepEqual(h.calls.deletes, []);
  });

  for (const snapshot of [() => null, () => { throw new Error("snapshot unavailable"); }]) {
    it(`fails verification when the pre-save snapshot is unavailable (${snapshot})`, async () => {
      const h = loadDraftTools({ snapshot });
      const result = await h.save();
      assert.equal(result.replaceVerified, false);
      assert.match(result.warning, /snapshot.*previous draft was preserved/i);
      assert.deepEqual(h.calls.deletes, []);
    });
  }

  it("confirms removal of a predecessor that IMAP marks deleted", async () => {
    const h = loadDraftTools({ serverType: "imap", markOldDeleted: true, copiedKey: NEW_KEY });
    assert.equal((await h.save()).replaceVerified, true);
    assert.equal(h.rows.get(OLD_KEY).flags, Ci.nsMsgMessageFlags.IMAPDeleted);
    assert.equal(h.calls.refreshes.length, 0);
  });

  it("polls delayed IMAP storage and retries a refresh before removing the predecessor", async () => {
    const options = { serverType: "imap", noSuccessor: true };
    const h = loadDraftTools(options);
    options.onRefresh = (rows, successor) => {
      if (h.calls.refreshes.length === 2) rows.set(NEW_KEY, successor);
    };
    assert.equal((await h.save()).replaceVerified, true);
    assert.equal(h.calls.refreshes.length, 2);
    assert.equal(h.rows.has(OLD_KEY), false);
  });

  it("bounds IMAP verification and preserves the predecessor if the successor stays missing", async () => {
    const h = loadDraftTools({ serverType: "imap", noSuccessor: true });
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /previous draft was preserved/);
    assert.equal(h.clock.now - SEND_LATER_NOW, 15000);
    assert.equal(h.calls.refreshes.length, 5);
    assert.equal(h.rows.get(OLD_KEY), h.hdr);
    assert.deepEqual(h.calls.deletes, []);
  });

  it("preserves the old draft if the new draft disappears while closing views", async () => {
    const h = loadDraftTools({ onClose: rows => rows.delete(NEW_KEY) });
    assert.equal((await h.save()).replaceVerified, false);
    assert.equal(h.rows.get(OLD_KEY), h.hdr);
    assert.deepEqual(h.calls.deletes, []);
  });

  it("does not delete a different header reusing the predecessor key", async () => {
    const unrelated = { messageId: "unrelated", messageKey: OLD_KEY };
    const h = loadDraftTools({ onClose: rows => rows.set(OLD_KEY, unrelated) });
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /original key/);
    assert.deepEqual(h.calls.deletes, []);
    assert.equal(h.rows.get(OLD_KEY), unrelated);
  });

  for (const options of [{ deleteError: new Error("Delete failed") }, { keepOld: true }]) {
    it(`warns that both schedules may remain when removal ${options.keepOld ? "is unconfirmed" : "throws"}`, async () => {
      const h = loadDraftTools(options);
      const result = await h.save({ sendAt: SEND_AT });
      assert.equal(result.replaceVerified, false);
      assert.match(result.warning, /Both the old and new scheduled drafts may remain eligible to send/);
      assert.equal(h.rows.get(OLD_KEY), h.hdr);
      assert.ok(h.rows.get(NEW_KEY));
    });
  }

  it("preserves the predecessor when save access is revoked during verification", async () => {
    const options = {};
    options.onClose = () => { options.disabledTools = ["saveDraft"]; };
    const h = loadDraftTools(options);
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /'saveDraft' is disabled/);
    assert.equal(h.rows.get(OLD_KEY), h.hdr);
    assert.deepEqual(h.calls.deletes, []);
  });
});

describe("Send Later verification", () => {
  for (const [options, verified] of [
    [{ copiedKey: NEW_KEY }, true],
    [{ noSuccessor: true }, false],
    [{ preExistingSuccessor: true, noSuccessor: true, copiedKey: NEW_KEY }, false],
    [{ copiedKey: NEW_KEY + 1 }, false],
    [{ snapshot: () => null }, false],
  ]) {
    it(`checks the new scheduled draft before reporting confirmation, ${JSON.stringify(options)}`, async () => {
      const h = loadDraftTools(options);
      const result = await h.save({ replaceMessageId: undefined, sendAt: SEND_AT });
      assert.equal(result.saveVerified, verified);
      assert.equal(result.sendAt, SEND_AT.replace("Z", ".000Z"));
      if (verified) assert.match(result.message, /Draft saved, scheduled by Send Later/);
      else {
        assert.match(result.warning, /Could not verify the new scheduled draft/);
        assert.doesNotMatch(result.message, /scheduled by Send Later/);
      }
    });
  }

  it("warns that a previous schedule may still send when an unscheduling replacement cannot remove it", async () => {
    const h = loadDraftTools({ keepOld: true, outerHeaders: { "x-send-later-at": [SEND_AT] } });
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /previous scheduled draft may remain eligible to send/i);
    assert.equal(h.rows.get(OLD_KEY), h.hdr);
  });

  it("warns about a possible schedule when a remote predecessor has no readable outer headers", async () => {
    const h = loadDraftTools({ noSuccessor: true, outerHeaders: null });
    const result = await h.save();
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /If it was scheduled, it may remain eligible to send/);
  });
});

const RAW_HEADERS = [
  "From: Sender <sender@example.test>",
  "To: Jane <jane@example.test>",
  "Cc: carol@example.test",
  "Bcc: bcc@example.test",
  "Subject: =?UTF-8?Q?Caf=C3=A9_plans?=",
  "X-Identity-Key: identity-1",
  "In-Reply-To: <parent@example.test>",
  "References: <root@example.test>\r\n <parent@example.test>",
  "MIME-Version: 1.0",
];
const CRLF = "\r\n";
const makeRawDraft = (body = "Stored body", contentType = "text/plain", headers = []) =>
  [...RAW_HEADERS, ...headers, `Content-Type: ${contentType}`, "", body, ""].join(CRLF);

const MIME_BOUNDARY = "draft-boundary";
const makeMultipart = (parts, subtype = "mixed") => makeRawDraft(
  [...parts.flatMap(part => [`--${MIME_BOUNDARY}`, ...part]), `--${MIME_BOUNDARY}--`].join(CRLF),
  `multipart/${subtype}; boundary="${MIME_BOUNDARY}"`
);
const PLAIN_PART = ["Content-Type: text/plain", "", "Body"];
const PDF_ATTACHMENT = { name: "notes.pdf", contentType: "application/pdf", base64: "JVBERg==" };
const PDF_PART = [
  `Content-Type: ${PDF_ATTACHMENT.contentType}`,
  `Content-Disposition: attachment; filename="${PDF_ATTACHMENT.name}"`,
  "Content-Transfer-Encoding: base64", "", PDF_ATTACHMENT.base64,
];
const DRAFT_INFO = "X-Mozilla-Draft-Info: internal/draft; vcard=0; receipt=0; DSN=0; deliveryformat=";

describe("updateDraft", () => {
  it("round-trips outer custom headers with their original case", async () => {
    const headerName = "X-ProJect";
    const value = "Atlas: version 2";
    const reserved = "X-Mozilla-Status";
    const raw = makeRawDraft("Stored body\r\nX-Body-Only: ignore", undefined, [
      `${headerName}: ${value}`, `${reserved}: 0000`, "X-Tracking:123",
    ]);
    const h = loadDraftTools({ raw });
    const result = await h.update({ subject: "Change" });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    const headers = h.calls.sends[0][3].headers;
    assert.equal(headers.get(headerName), value);
    assert.equal(headers.get("X-Tracking"), "123");
    assert.equal(headers.has(reserved), false);
    assert.equal(headers.has("X-Body-Only"), false);
  });

  for (const [label, headers, error] of [
    ["duplicates", ["X-Project: Atlas", "x-project: Vega"], /more than once/],
    ["excess headers", Array.from({ length: 11 }, (_, i) => `X-Project-${i}: Atlas`), /at most 10/],
    ["non-ASCII", ["X-Project: Café"], /printable ASCII/],
    ["control characters", ["X-Project: Atlas\tVega"], /printable ASCII/],
    ["folded values", [`X-Project: Atlas${CRLF} Vega`], /multiple lines/],
    ["invalid names", ["X-Project_Name: Atlas"], /letters, digits or hyphens/],
    ["overlong values", [`X-Project: ${"A".repeat(998)}`], /998-character/],
  ]) {
    it(`keeps the predecessor when custom headers contain ${label}`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, headers) });
      const result = await h.update({ subject: "Change" });
      assert.match(result.error, /custom X- headers that updateDraft cannot preserve/);
      assert.match(result.error, error);
      assertNoComposeSideEffects(h.calls);
      assert.equal(h.calls.deletes.length, 0);
      assert.equal(h.rows.get(h.hdr.messageKey), h.hdr);
    });
  }

  it("keeps the predecessor when Thunderbird would rewrite a valid ASCII custom header value", async () => {
    const h = loadDraftTools({
      raw: makeRawDraft(undefined, undefined, ["X-Project: Atlas  Vega"]),
      normalizeHeader: value => value.replace(/ +/g, " "),
    });
    const result = await h.update({ subject: "Change" });
    assert.match(result.error, /could not round-trip X-Project/);
    assert.equal(h.calls.sends.length + h.calls.bodies.length + h.calls.deletes.length, 0);
    assert.equal(h.rows.get(h.hdr.messageKey), h.hdr);
  });

  it("updates the subject while preserving body, identity, recipients, threading and attachment bytes", async () => {
    const html = "<pre>First line\nSecond line</pre>";
    const attachment = { name: "notes.txt", contentType: "text/plain", base64: "bm90ZXM=" };
    const parts = [
      "--draft-boundary", "Content-Type: text/html", "", html,
      "--draft-boundary", "Content-Type: text/plain", 'Content-Disposition: attachment; filename="notes.txt"',
      "Content-Transfer-Encoding: base64", "", attachment.base64, "--draft-boundary--",
    ];
    const h = loadDraftTools({ raw: makeRawDraft(parts.join(CRLF), 'multipart/mixed; boundary="draft-boundary"') });
    const result = await h.update({ subject: "New subject", cc: "" });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    assert.deepEqual(Array.from(result.changed), ["cc", "subject"]);
    assert.deepEqual(Array.from(result.attachments), [attachment.name]);
    const args = h.calls.sends[0];
    const fields = args[3];
    assert.match(fields.to, /jane@example.test/);
    assert.equal(fields.cc, "");
    assert.equal(fields.bcc, "bcc@example.test");
    assert.equal(fields.subject, "New subject");
    assert.equal(fields.headers.get("In-Reply-To"), "<parent@example.test>");
    assert.equal(fields.references, "<root@example.test> <parent@example.test>");
    assert.deepEqual(fields.attachments.map(item => ({ ...item })), [attachment]);
    assert.equal(h.calls.from, h.identity.key);
    assert.equal(args[8], "text/html");
    assert.equal(args[9], html);
    assert.equal(h.calls.bodies.length, 0);
    assert.equal(h.calls.finds.length, 1);
  });

  it("allows an actually empty plain-text body and can add an attachment", async () => {
    const h = loadDraftTools({ raw: makeRawDraft("") });
    const attachment = { name: "new.txt", contentType: "text/plain", base64: "bmV3" };
    const result = await h.update({ addAttachments: [attachment] });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    assert.equal(h.calls.sends[0][9], "");
    assert.equal(h.calls.sends[0][3].subject, "Café plans");
    assert.deepEqual(Array.from(result.attachments), [attachment.name]);
  });

  for (const [label, options, pattern] of [
    ["unsupported MIME body", { raw: makeRawDraft("body", "text/calendar") }, /Could not extract a supported body/],
    ["unextractable multipart", { raw: makeRawDraft("body", 'multipart/mixed; boundary="missing"') }, /Could not extract a supported body/],
    ["unclear raw safety", { safety: "unknown" }, /protected or unverifiable/],
    ["recorded encryption", { recordedEncryption: true }, /protected or unverifiable/],
    ["Send Later state", { raw: makeRawDraft("", "text/plain", ["X-Send-Later-Uuid: test"]) }, /Send Later/],
    ["OpenPGP state", { raw: makeRawDraft("", "text/plain", ["X-OpenPGP-Draft-Status: test"]) }, /protected/],
    ["Enigmail state", { raw: makeRawDraft("", "text/plain", ["X-Enigmail-Draft-Status:"]) }, /protected/],
    ["inline CID reference", { raw: makeRawDraft('<img src="cid:image@example.test">', "text/html") }, /inline images/],
  ]) {
    it(`refuses ${label} before saving`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(), ...options });
      assert.match((await h.update({ subject: "Change" })).error, pattern);
      assertNoComposeSideEffects(h.calls);
    });
  }

  for (const [name, part, error] of [
    ["second plain body", PLAIN_PART, /every part/],
    ["named text without disposition", ['Content-Type: text/plain; name="note.txt"', "", "Note"], /every part/],
    ["unnamed attached message", ["Content-Type: message/rfc822", "", "From: a@example.test", "", "Attached"], /every part/],
    ["nested signed part", [
      'Content-Type: multipart/signed; boundary="signed"', "",
      "--signed", ...PLAIN_PART,
      "--signed", "Content-Type: application/pgp-signature", "", "Signature",
      "--signed--",
    ], /protected/],
  ]) {
    it(`refuses an unpreservable MIME shape with a ${name}`, async () => {
      const h = loadDraftTools({ raw: makeMultipart([PLAIN_PART, part, PDF_PART]) });
      assert.match((await h.update({ subject: "Change" })).error, error);
      assertNoComposeSideEffects(h.calls);
    });
  }

  it("preserves an empty multipart text body and the PDF beside it", async () => {
    // The boundary immediately follows the header separator; there is no body line.
    const h = loadDraftTools({ raw: makeMultipart([PLAIN_PART.slice(0, 2), PDF_PART]) });
    const result = await h.update({ subject: "Change" });
    assert.equal(result.replaceVerified, true, result.error);
    assert.equal(h.calls.sends[0][9], "");
    assert.equal(h.calls.sends[0][8], "text/plain");
    assert.deepEqual(h.calls.sends[0][3].attachments.map(item => ({ ...item })), [PDF_ATTACHMENT]);
  });

  it("uses the HTML body of a plain/HTML alternative", async () => {
    const html = "<p>A body</p>";
    const h = loadDraftTools({ raw: makeMultipart([PLAIN_PART.slice(0, 2), ["Content-Type: text/html", "", html]], "alternative") });
    assert.equal((await h.update({ subject: "Change" })).replaceVerified, true);
    assert.equal(h.calls.sends[0][9], html);
  });

  for (const [name, headers, error] of [
    ["secondary Fcc2", [`Fcc2: ${CUSTOM_FCC}`], /fcc2/i],
    ["disposition receipt", ["Disposition-Notification-To: receipts@example.test"], /disposition-notification-to/i],
    ["return receipt", ["Return-Receipt-To: receipts@example.test"], /return-receipt-to/i],
    ["draft settings", [`${DRAFT_INFO}0; receipt=1; vcard=1; DSN=1; attachreminder=1`], /X-Mozilla-Draft-Info/i],
    ["delivery format override", [`${DRAFT_INFO}2`], /X-Mozilla-Draft-Info/i],
    ["unknown active setting", [`${DRAFT_INFO}0; new-flag=1`], /X-Mozilla-Draft-Info/i],
  ]) {
    it(`refuses to drop ${name}`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, headers) });
      assert.match((await h.update({ subject: "Change" })).error, error);
      assertNoComposeSideEffects(h.calls);
    });
  }

  for (const property of ["fccFolderURI", "fccFolder"]) {
    it(`allows an ordinary draft with the identity's default Fcc from ${property}`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, [`FCC: ${DEFAULT_FCC}`]) });
      delete h.identity.fccFolderURI;
      h.identity[property] = DEFAULT_FCC;
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, true, result.error);
      assert.equal(h.calls.sends[0][3].subject, "Change");
      assert.equal(h.calls.sends[0][3].fcc, undefined);
    });
  }

  for (const [label, headers, doFcc] of [
    ["a no-copy override", ["Fcc: nocopy://"], true],
    ["duplicate Fcc headers", [`Fcc: ${DEFAULT_FCC}`, `FCC: ${DEFAULT_FCC}`], true],
    ["a non-empty Fcc with identity copying disabled", [`Fcc: ${DEFAULT_FCC}`], false],
    ["an empty override when filing is enabled", ["Fcc:"], true],
    ["an unavailable custom Sent folder", ["Fcc: mailbox://nobody@Local%20Folders/Missing-Sent"], true],
  ]) {
    it(`refuses ${label}`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, headers) });
      h.identity.doFcc = doFcc;
      assert.match((await h.update({ subject: "Change" })).error, /Fcc/i);
      assertNoComposeSideEffects(h.calls);
      assert.deepEqual(h.calls.deletes, []);
    });
  }

  it("allows an empty Fcc with identity copying disabled", async () => {
    const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, ["Fcc:"]) });
    h.identity.doFcc = false;
    assert.equal((await h.update({ subject: "Change" })).replaceVerified, true);
  });

  it("allows default Thunderbird draft settings", async () => {
    const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, [`${DRAFT_INFO}${Ci.nsIMsgCompSendFormat.Unset}; attachreminder=0`]) });
    assert.equal((await h.update({ subject: "Change" })).replaceVerified, true);
  });

  it("refuses an implicit From alias rewrite and permits an explicit identity change", async () => {
    const raw = makeRawDraft().replace("Sender <sender@example.test>", "Sender <alias@example.test>");
    const h = loadDraftTools({ raw });
    assert.match((await h.update({ subject: "Change" })).error, /stored From address differs/i);
    assertNoComposeSideEffects(h.calls);
    const result = await h.update({ from: h.identity.key });
    assert.equal(result.replaceVerified, true, result.error);
    assert.deepEqual(Array.from(result.changed), ["from"]);
  });

  it("decodes raw UTF-8 bytes for every address header", async () => {
    const name = "Zoë";
    const raw = makeRawDraft()
      .replace("Sender <sender@example.test>", `${name} <SENDER@example.test>`)
      .replace("Jane <jane@example.test>", `${name} <jane@example.test>`)
      .replace("carol@example.test", `${name} <carol@example.test>`)
      .replace("bcc@example.test", `${name} <bcc@example.test>`);
    const h = loadDraftTools({ raw: Buffer.from(raw, "utf8").toString("latin1") });
    const result = await h.update({ subject: "Change" });
    assert.equal(result.replaceVerified, true, result.error);
    const { headerParser } = loadThunderbirdHeaderParser();
    const fields = h.calls.sends[0][3];
    for (const header of ["to", "cc", "bcc"]) {
      assert.equal(headerParser.parseEncodedHeaderW(fields[header])[0].name, name);
    }
    assert.equal(h.calls.from, h.identity.key);
  });

  for (const [field, original] of [
    ["to", "Jane <jane@example.test>"], ["cc", "carol@example.test"], ["bcc", "bcc@example.test"],
  ]) {
    it(`refuses to flatten an omitted ${field} address group but allows replacing it`, async () => {
      const raw = makeRawDraft().replace(original, `Team: ${original};`);
      const h = loadDraftTools({ raw });
      assert.match((await h.update({ subject: "Change" })).error, new RegExp(`address group in ${field}`));
      assertNoComposeSideEffects(h.calls);
      const result = await h.update({ [field]: "new@example.test" });
      assert.equal(result.replaceVerified, true, result.error);
      assert.equal(h.calls.sends[0][3][field], "new@example.test");
    });
  }

  it("refuses HTML-to-text conversion above Gecko's parser budget", async () => {
    const html = `<p>${"x".repeat(2 * 1024 * 1024)}</p>`;
    const h = loadDraftTools({ raw: makeRawDraft(html, "text/html") });
    assert.match((await h.update({ isHtml: false })).error, /too large to convert.*truncating/i);
    assert.equal(h.calls.convertedHtml, undefined);
    assert.equal(h.calls.sends.length, 0);
    assert.deepEqual(h.calls.deletes, []);
  });

  for (const useQueryInterface of [false, true]) {
    it(`refuses a matching initializing compose window, QI required=${useQueryInterface}`, async () => {
      const options = { raw: makeRawDraft() };
      const h = loadDraftTools(options);
      const uri = h.hdr.folder.getUriForMsg(h.hdr);
      const args = useQueryInterface ? {
        QueryInterface(iface) {
          assert.equal(iface, Ci.nsIMsgComposeParams);
          return { type: Ci.nsIMsgCompType.Draft, originalMsgURI: uri };
        },
      } : { composeFields: { draftId: uri } };
      options.composeWindows = [{ gMsgCompose: null, arguments: [args] }];
      assert.match((await h.update({ subject: "Change" })).error, /open in a Thunderbird compose window/);
      assertNoComposeSideEffects(h.calls);
    });
  }

  it("refuses a matching open compose but permits another draft's compose", async () => {
    const options = { raw: makeRawDraft() };
    const h = loadDraftTools(options);
    const compFields = { draftId: h.hdr.folder.getUriForMsg(h.hdr) + "?fetchCompleteMessage=true" };
    options.composeWindows = [{ gMsgCompose: { compFields } }];
    assert.match((await h.update({ subject: "Change" })).error, /open in a Thunderbird compose window/);
    assertNoComposeSideEffects(h.calls);
    compFields.draftId = "mailbox-message://other#1";
    assert.equal((await h.update({ subject: "Change" })).replaceVerified, true);
  });

  for (const revoke of [{ disabledTools: ["saveDraft"] }, { disabledTools: ["updateDraft"] }, { accountDenied: true }]) {
    it(`rechecks access after raw read, ${JSON.stringify(revoke)}`, async () => {
      let finishRead;
      const options = { rawPending: new Promise(resolve => { finishRead = resolve; }) };
      const h = loadDraftTools(options);
      const update = h.update({ subject: "Change" });
      await new Promise(setImmediate);
      assert.equal(h.calls.reads.length, 1);
      Object.assign(options, revoke);
      finishRead(makeRawDraft());
      assert.match((await update).error, /disabled|access denied/);
      assertNoComposeSideEffects(h.calls);
    });
  }
  for (const revoke of [{ disabledTools: ["saveDraft"] }, { disabledTools: ["updateDraft"] }, { accountDenied: true }]) {
    it(`withholds all update metadata when access is revoked mid-save, ${JSON.stringify(revoke)}`, async () => {
      let finishCopy;
      const options = {
        raw: makeMultipart([PLAIN_PART, PDF_PART]),
        copyPending: new Promise(resolve => { finishCopy = resolve; }),
      };
      const h = loadDraftTools(options);
      const pending = h.update({ subject: "Change" });
      await new Promise(setImmediate);
      assert.equal(h.calls.sends.length, 1);
      Object.assign(options, revoke);
      finishCopy();
      const result = await pending;
      assert.deepEqual(Object.keys(result), ["error"]);
      assert.match(result.error, /disabled|access denied/);
      assert.deepEqual(h.calls.deletes, []);
    });
  }
});

describe("updateDraft Reply-To and custom Fcc preservation", () => {
  const LONG_REFS = Array.from({ length: 24 }, (_, i) => `<thread-msg-${String(i).padStart(2, "0")}@example.test>`).join(" ");

  it("preserves Reply-To equal to From and distinct Reply-To with default Sent behavior", async () => {
    for (const [label, replyToHeader, expectedEmail, expectedName] of [
      ["equal with display name", "Reply-To: Sender <sender@example.test>", "sender@example.test", "Sender"],
      ["equal bare address", "Reply-To: sender@example.test", "sender@example.test", ""],
      ["distinct display name", 'Reply-To: "Doe, Jane" <reply@example.test>', "reply@example.test", "Doe, Jane"],
      ["RFC 2047 Q Unicode", "Reply-To: =?UTF-8?Q?Zo=C3=AB_M=C3=BCller?= <reply@example.test>", "reply@example.test", "Zoë Müller"],
      ["RFC 2047 B CJK", "Reply-To: =?UTF-8?B?5byg5LiJ?= <reply@example.test>", "reply@example.test", "张三"],
      ["Unicode EAI/IDN mailbox", "Reply-To: =?UTF-8?Q?Zo=C3=AB?= <zoë@münchen.example>", "zoë@münchen.example", "Zoë"],
      ["quoted specials in display name", 'Reply-To: "Team: Support (West)" <support@example.test>', "support@example.test", "Team: Support (West)"],
    ]) {
      const raw = Buffer.from(makeRawDraft("Body text\r\n-- \r\nSignature", "text/plain", [
        replyToHeader, "X-Project: Atlas",
      ]), "utf8").toString("latin1");
      const h = loadDraftTools({ raw });
      const result = await h.update({ subject: "Updated subject" });
      assert.equal(result.replaceVerified, true, `${label}: ${result.error || result.warning}`);
      const fields = h.calls.sends[0][3];
      const { headerParser } = loadThunderbirdHeaderParser();
      const parsed = headerParser.parseEncodedHeaderW(fields.replyTo);
      assert.equal(parsed.length, 1, label);
      assert.equal(parsed[0].name, expectedName, label);
      assert.equal(parsed[0].email, expectedEmail, label);
      assert.equal(fields.fcc, undefined, `${label}: default Sent must remain unset`);
      assert.equal(fields.subject, "Updated subject");
      assert.match(fields.to, /jane@example.test/);
      assert.equal(fields.cc, "carol@example.test");
      assert.equal(fields.bcc, "bcc@example.test");
      assert.equal(fields.headers.get("In-Reply-To"), "<parent@example.test>");
      assert.equal(fields.references, "<root@example.test> <parent@example.test>");
      assert.equal(fields.headers.get("X-Project"), "Atlas");
      assert.deepEqual(h.calls.reads, [h.hdr, h.successor, h.hdr]);
      assert.equal(h.calls.reads[1], h.successor);
      assert.equal(typeof h.calls.readOptions[1]?.checkAccess, "function");
      assert.equal(Number.isFinite(h.calls.readOptions[1]?.deadline), true);
    }
  });

  it("preserves raw UTF-8 multi-address folded Reply-To", async () => {
    const raw = Buffer.from(makeRawDraft(undefined, undefined, [
      `Reply-To: Zoë <reply@example.test>,${CRLF} 张三 <team@example.test>`,
    ]), "utf8").toString("latin1");
    const h = loadDraftTools({ raw });
    const result = await h.update({ subject: "Change" });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    const { headerParser } = loadThunderbirdHeaderParser();
    const parsed = headerParser.parseEncodedHeaderW(h.calls.sends[0][3].replyTo);
    assert.deepEqual(Array.from(parsed, ({ name, email }) => ({ name, email })), [
      { name: "Zoë", email: "reply@example.test" },
      { name: "张三", email: "team@example.test" },
    ]);
  });

  for (const [label, uri, folderOverrides, doFcc] of [
    ["same-account IMAP custom Fcc", CUSTOM_FCC, { accountKey: "account-1", server: { type: "imap" } }, true],
    ["legitimate cross-account Local Folders Fcc", LOCAL_CUSTOM_FCC, { accountKey: "account-local", server: { type: "none" } }, true],
    ["legitimate cross-account accessible mail account Fcc", OTHER_ACCOUNT_FCC, { accountKey: "account-2", server: { type: "imap" } }, true],
    ["percent-encoded Unicode Fcc", "imap://user@example.test/Sent-%E4%B8%AD%E6%96%87", { accountKey: "account-1", server: { type: "imap" } }, true],
  ]) {
    it(`preserves ${label}`, async () => {
      const target = makeFileableFolder(uri, folderOverrides);
      const h = loadDraftTools({
        raw: makeRawDraft(undefined, undefined, [`Fcc: ${uri}`]),
        folders: [target],
        accounts: [
          { key: "account-1", identities: [] },
          { key: "account-2", identities: [] },
          { key: "account-local", identities: [] },
        ],
      });
      h.api.MailServices.accounts.accounts[0].identities.push(h.identity);
      h.identity.doFcc = doFcc;
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, true, result.error || result.warning);
      assert.equal(h.calls.sends[0][3].fcc, uri);
      assert.equal(h.calls.sends[0][3].replyTo, undefined);
      assert.equal(h.calls.reads[1], h.successor);
    });
  }

  for (const [label, uri, folded] of [
    ["IMAP folder with brackets", SPACED_FCC],
    ["IMAP modified UTF-7", "imap://user@example.test/1. EC/&Ahs-"],
    ["Local Folders", "mailbox://nobody@Local%20Folders/Sent Items"],
    ["folded ASCII", SPACED_FCC + "/Archive/1. EC/Sent Items", true],
    ["folded RFC 2047", SPACED_FCC + "/1. EC/项目文件夹", true],
  ]) {
    it(`keeps the exact spaced Fcc through two verified updates: ${label}`, async () => {
      const target = makeFileableFolder(uri);
      let raw = makeRawDraft(undefined, undefined, [Buffer.from(`Fcc: ${uri}`).toString("latin1")]);
      let messageId = OLD_ID;
      for (const edit of [1, 2]) {
        const h = loadDraftTools({
          raw, originalId: messageId, folders: [target],
          successor: { messageId: `edit-${edit}@example.test` },
          transformSavedRaw(saved) {
            raw = saved; // Reopen exactly the MIME that passed readback.
            return saved;
          },
        });
        const result = await h.update({ messageId, subject: `Edit ${edit}` });
        assert.equal(result.replaceVerified, true, result.error || result.warning);
        assert.equal(result.messageId, h.successor.messageId);
        assert.equal(h.calls.sends[0][3].fcc, uri);
        assert.ok(h.calls.accessible.includes(uri));
        assert.deepEqual(h.calls.reads, [h.hdr, h.successor, h.hdr]);
        assert.deepEqual(h.calls.deletes[0][0], [h.hdr]);
        if (folded) assert.match(raw, /^FCC: .+\r\n /m);
        messageId = result.messageId;
      }
    });
  }

  for (const [label, makeFccHeader] of [
    ["raw UTF-8 Unicode Fcc URI", uri => Buffer.from(`Fcc: ${uri}`, "utf8").toString("latin1")],
    ["RFC 2047 folded Unicode Fcc URI", uri => {
      const { mimeConverter } = loadThunderbirdHeaderParser();
      return `FCC: ${mimeConverter.encodeMimePartIIStr_UTF8(uri, false, 6, 72)}`;
    }],
  ]) {
    it(`preserves ${label}`, async () => {
      const uri = "imap://user@example.test/项目文件夹/子文件夹/2026-Sent-Archive-VeryLongFolderName";
      const target = makeFileableFolder(uri, { accountKey: "account-1", server: { type: "imap" } });
      const raw = makeRawDraft(undefined, undefined, [makeFccHeader(uri)]);
      const h = loadDraftTools({ raw, folders: [target] });
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, true, result.error || result.warning);
      assert.equal(h.calls.sends[0][3].fcc, uri);
    });
  }

  it("preserves Reply-To and custom Fcc together with Cc/Bcc, long References, HTML signature, attachments and X-headers on non-offline IMAP", async () => {
    const html = "<p>Body text</p><div class=\"moz-signature\">-- <br>Sender Sig</div>";
    const parts = [
      "--draft-boundary", "Content-Type: text/html", "", html,
      "--draft-boundary", ...PDF_PART, "--draft-boundary--",
    ];
    const target = makeFileableFolder(LOCAL_CUSTOM_FCC, { accountKey: "account-local", server: { type: "none" } });
    const raw = [
      "From: Sender <sender@example.test>",
      "To: Jane <jane@example.test>",
      "Cc: Carol <carol@example.test>",
      "Bcc: Secret <bcc@example.test>",
      "Reply-To: =?UTF-8?Q?Zo=C3=AB?= <reply@example.test>",
      `FCC: ${LOCAL_CUSTOM_FCC}`,
      "Subject: Original subject",
      "X-Identity-Key: identity-1",
      "X-Account-Key: account-1",
      "X-Project: Atlas",
      "In-Reply-To: <thread-msg-23@example.test>",
      `References: ${LONG_REFS.replace(/ /g, `${CRLF} `)}`,
      "MIME-Version: 1.0",
      'Content-Type: multipart/mixed; boundary="draft-boundary"',
      "", parts.join(CRLF), "",
    ].join(CRLF);
    const h = loadDraftTools({
      raw, serverType: "imap", outerHeaders: null, folders: [target],
    });
    const result = await h.update({ subject: "New subject" });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    assert.deepEqual(Array.from(result.changed), ["subject"]);
    assert.deepEqual(Array.from(result.attachments), [PDF_ATTACHMENT.name]);
    const args = h.calls.sends[0];
    const fields = args[3];
    assert.equal(fields.subject, "New subject");
    assert.equal(fields.replyTo, "Zoë <reply@example.test>");
    assert.equal(fields.fcc, LOCAL_CUSTOM_FCC);
    assert.equal(fields.to, "Jane <jane@example.test>");
    assert.equal(fields.cc, "Carol <carol@example.test>");
    assert.equal(fields.bcc, "Secret <bcc@example.test>");
    assert.equal(fields.headers.get("In-Reply-To"), "<thread-msg-23@example.test>");
    assert.equal(fields.references, LONG_REFS);
    assert.equal(fields.headers.get("X-Project"), "Atlas");
    assert.equal(args[8], "text/html");
    assert.equal(args[9], html);
    assert.deepEqual(fields.attachments.map(item => ({ ...item })), [PDF_ATTACHMENT]);
    assert.deepEqual(h.calls.reads, [h.hdr, h.successor, h.hdr]);
  });

  it("allows explicit from naming the unchanged identity on a draft with Reply-To and custom Fcc", async () => {
    const target = makeFileableFolder(CUSTOM_FCC);
    const h = loadDraftTools({
      raw: makeRawDraft(undefined, undefined, ["Reply-To: reply@example.test", `Fcc: ${CUSTOM_FCC}`]),
      folders: [target],
    });
    const result = await h.update({ from: "sender@example.test", subject: "Change" });
    assert.equal(result.replaceVerified, true, result.error || result.warning);
    assert.deepEqual(Array.from(result.changed), ["subject"]);
    assert.equal(h.calls.from, h.identity.key);
    assert.equal(h.calls.sends[0][3].replyTo, "reply@example.test");
    assert.equal(h.calls.sends[0][3].fcc, CUSTOM_FCC);
  });

  it("ignores caller-supplied Reply-To and Fcc on saveDraft and updateDraft", async () => {
    const forged = { replyTo: "wrong@example.test", fcc: CUSTOM_FCC };
    const first = loadDraftTools();
    const next = loadDraftTools({ raw: makeRawDraft() });
    assert.equal((await first.save({ ...PLAIN_DRAFT, ...forged })).success, true);
    assert.equal((await next.update({ subject: "Edited", ...forged })).replaceVerified, true);
    for (const args of [...first.calls.sends, ...next.calls.sends]) {
      assert.equal(args[3].replyTo, undefined);
      assert.equal(args[3].fcc, undefined);
    }
  });

  for (const [label, headers] of [
    ["multiple Reply-To headers", ["Reply-To: a@example.test", "Reply-To: b@example.test"]],
    ["empty Reply-To", ["Reply-To:"]],
    ["whitespace Reply-To", ["Reply-To:   "]],
    ["address group", ["Reply-To: Team: a@example.test, b@example.test;"]],
    ["empty address group", ["Reply-To: undisclosed-recipients:;"]],
    ["non-email token", ["Reply-To: not-an-email"]],
    ["empty angle brackets", ["Reply-To: Name <>"]],
    ["invalid double-dot domain", ["Reply-To: a@example..test"]],
    ["invalid leading-dot domain", ["Reply-To: a@.example.test"]],
    ["space inside angle brackets", ["Reply-To: <bad email@example.test>"]],
    ["multiple unquoted @ signs", ["Reply-To: a@b@c.test"]],
    ["trailing comma", ["Reply-To: a@example.test,"]],
    ["semicolon separator", ["Reply-To: a@example.test; b@example.test"]],
    ["trailing garbage after >", ["Reply-To: <a@example.test> extra"]],
    ["multiple angle pairs", ["Reply-To: Name <a@example.test> <b@example.test>"]],
    ["unquoted comment", ["Reply-To: a@example.test (Comment)"]],
    ["unterminated quote", ['Reply-To: "Jane <a@example.test>']],
    ["NUL control char", ["Reply-To: a@example.test\x00"]],
    ["invalid non-UTF-8 byte", ["Reply-To: Zo\xff <a@example.test>"]],
    ["undecodable RFC 2047 charset", ["Reply-To: =?UNKNOWN-CHARSET?B?YWJj?= <a@example.test>"]],
    ["malformed RFC 2047 Q-encoding", ["Reply-To: =?UTF-8?Q?Broken=ZZ?= <a@example.test>"]],
    ["corrupt RFC 2047 UTF-8 bytes", ["Reply-To: =?UTF-8?Q?=FF?= <a@example.test>"]],
    ["encoded newline", ["Reply-To: =?UTF-8?Q?bad=0Abcc?= <a@example.test>"]],
    ["encoded NUL", ["Reply-To: =?UTF-8?B?YWJjAA==?= <a@example.test>"]],
    ["mixed valid and invalid", ["Reply-To: a@example.test, bad"]],
  ]) {
    it(`rejects invalid Reply-To: ${label}`, async () => {
      const h = loadDraftTools({ raw: makeRawDraft(undefined, undefined, headers) });
      assert.match((await h.update({ subject: "Change" })).error, /Reply-To/i);
      assertNoComposeSideEffects(h.calls);
      assert.deepEqual(h.calls.deletes, []);
    });
  }

  for (const [label, value] of [
    ["space in scheme", "im ap://user@example.test/Sent Items"],
    ["space in authority", "imap://user @example.test/Sent Items"],
    ["empty path", "imap://user@example.test/"],
    ["blank path", "imap://user@example.test/   "],
    ["leading space in path", "imap://user@example.test/ Sent Items"],
    ["trailing space", SPACED_FCC + " "],
    ["trailing tab", SPACED_FCC + "\t"],
    ["tab", SPACED_FCC.replace(" ", "\t")],
    ["bare CR", SPACED_FCC + "\rOther"],
    ["bare LF", SPACED_FCC + "\nOther"],
    ["invalid continuation", SPACED_FCC + "\r\nOther"],
    ["C0 control", SPACED_FCC + "\x1f"],
    ["DEL", SPACED_FCC + "\x7f"],
    ["non-breaking space", SPACED_FCC.replace(" ", "\xc2\xa0")],
    ["encoded tab", "=?UTF-8?Q?imap://user@example.test/Sent=09Items?="],
    ["encoded DEL", "=?UTF-8?Q?imap://user@example.test/Sent=7FItems?="],
    ["encoded CRLF", `=?UTF-8?B?${Buffer.from(SPACED_FCC + CRLF).toString("base64")}?=`],
    ["invalid escape", SPACED_FCC + "%GG"],
    ["incomplete escape", SPACED_FCC + "%2"],
    ["escaped NUL", SPACED_FCC + "%00"],
    ["escaped LF", SPACED_FCC + "%0A"],
    ["escaped CR", SPACED_FCC + "%0d"],
    ["two destinations", `${SPACED_FCC} ${LOCAL_CUSTOM_FCC}`],
    ["two headers", `${SPACED_FCC}\r\nFCC: ${SPACED_FCC}`],
  ]) {
    it(`rejects malformed Fcc before folder lookup: ${label}`, async () => {
      const h = loadDraftTools({
        raw: makeRawDraft(undefined, undefined, [`Fcc: ${value}`]),
        folders: [makeFileableFolder(SPACED_FCC)],
      });
      assert.match((await h.update({ subject: "Change" })).error, /custom or multiple Fcc/i);
      assert.deepEqual(h.calls.accessible, []);
      assertNoComposeSideEffects(h.calls);
      assert.deepEqual(h.calls.deletes, []);
    });
  }

  for (const [label, uri, folderStub, extraOptions] of [
    ["no-copy override (uppercase)", "NOCOPY://", null],
    ["non-URI text", "Custom-Sent", null],
    ["control character in Fcc", `${CUSTOM_FCC}\x00`, null],
    ["invalid raw UTF-8 in Fcc", "imap://user@example.test/Bad\xff", null],
    ["undecodable RFC 2047 Fcc", "=?UNKNOWN-CHARSET?B?YWJj?=", null],
    ["missing folder", CUSTOM_FCC, null],
    ["restricted cross-account folder", "imap://secret@corp.test/Sent",
      makeFileableFolder("imap://secret@corp.test/Sent", { accountKey: "account-secret" }),
      { allowedAccounts: ["account-1"] }],
    ["restricted Local Folders", LOCAL_CUSTOM_FCC,
      makeFileableFolder(LOCAL_CUSTOM_FCC, { accountKey: "account-local" }),
      { allowedAccounts: ["account-1"] }],
    ["URI mismatch on resolved folder", CUSTOM_FCC,
      makeFileableFolder("imap://user@example.test/Other-Sent", { lookupUri: CUSTOM_FCC })],
    ["percent-encoded alias of a spaced folder", SPACED_FCC,
      makeFileableFolder(SPACED_FCC.replace(" ", "%20"), { lookupUri: SPACED_FCC })],
    ["account root", "imap://user@example.test",
      makeFileableFolder("imap://user@example.test", { isServer: true })],
    ["Outbox folder", "mailbox://nobody@Local%20Folders/Unsent%20Messages",
      makeFileableFolder("mailbox://nobody@Local%20Folders/Unsent%20Messages", { flags: Ci.nsMsgFolderFlags.Queue })],
    ["subfolder inside Outbox", "mailbox://nobody@Local%20Folders/Unsent%20Messages/Sub",
      makeFileableFolder("mailbox://nobody@Local%20Folders/Unsent%20Messages/Sub", {
        isSpecialFolder: flag => flag === Ci.nsMsgFolderFlags.Queue,
      })],
    ["virtual saved-search folder", "imap://user@example.test/SavedSearch",
      makeFileableFolder("imap://user@example.test/SavedSearch", { flags: Ci.nsMsgFolderFlags.Virtual })],
    ["non-selectable IMAP folder", "imap://user@example.test/Namespace",
      makeFileableFolder("imap://user@example.test/Namespace", { flags: Ci.nsMsgFolderFlags.ImapNoselect })],
    ["non-fileable read-only folder", CUSTOM_FCC,
      makeFileableFolder(CUSTOM_FCC, { canFileMessages: false })],
    ["missing folder flags", CUSTOM_FCC,
      makeFileableFolder(CUSTOM_FCC, { flags: undefined })],
    ["unreadable folder flags", CUSTOM_FCC,
      Object.defineProperty(makeFileableFolder(CUSTOM_FCC), "flags", { get() { throw new Error("unreadable"); } })],
    ["NNTP newsgroup folder", "news://news.example.test/comp.mail",
      makeFileableFolder("news://news.example.test/comp.mail", { server: { type: "nntp" } })],
    ["RSS feed folder", "mailbox://nobody@Feeds/News",
      makeFileableFolder("mailbox://nobody@Feeds/News", { server: { type: "rss" } })],
  ]) {
    it(`rejects invalid/unsafe custom Fcc: ${label}`, async () => {
      const h = loadDraftTools({
        raw: makeRawDraft(undefined, undefined, [`Fcc: ${uri}`]),
        folders: folderStub ? [folderStub] : [],
        ...extraOptions,
      });
      const result = await h.update({ subject: "Change" });
      assert.match(result.error, /Fcc/i);
      assert.doesNotMatch(JSON.stringify(result), /secret@corp\.test/);
      assertNoComposeSideEffects(h.calls);
      assert.deepEqual(h.calls.deletes, []);
    });
  }

  it("does not fall back to a matching email for an ambiguous or inaccessible sender", async () => {
    const raw = makeRawDraft(undefined, undefined, ["Reply-To: reply@example.test"]);
    const key = "X-Identity-Key: identity-1";
    for (const [stored, pattern] of [
      [key + CRLF + key, /X-Identity-Key/], ["X-Identity-Key:", /X-Identity-Key/],
      ["X-Identity-Key: stale", /X-Identity-Key/], ["X-Identity-Key: sender@example.test", /X-Identity-Key/],
      ["X-Identity-Key: restricted", /X-Identity-Key/], ["", /cannot resolve/i],
      [key + CRLF + "X-Account-Key: other", /X-Account-Key/],
      [key + CRLF + "X-Account-Key: account-1" + CRLF + "X-Account-Key: account-1", /X-Account-Key/],
      [key + CRLF + "In-Reply-To: <extra@example.test>", /multiple threading/],
      [key + CRLF + "References: <extra@example.test>", /multiple threading/],
    ]) {
      const h = loadDraftTools({
        raw: raw.replace(key + CRLF, stored ? stored + CRLF : ""), allowedAccounts: ["account-1"],
      });
      h.api.MailServices.accounts.accounts.push({ key: "other", identities: [{ ...h.identity, key: "restricted" }] });
      assert.match((await h.update({ subject: "Change" })).error, pattern, stored);
      assertNoComposeSideEffects(h.calls);
    }
    const one = loadDraftTools({ raw: raw.replace(key + CRLF, "") });
    assert.equal((await one.update({ subject: "Change" })).replaceVerified, true);
  });

  it("rejects identity changes, ambiguous explicit From and alias rewrites", async () => {
    for (const headers of [["Reply-To: reply@example.test"], ["Fcc: " + CUSTOM_FCC]]) {
      const raw = makeRawDraft(undefined, undefined, headers);
      const options = { raw, folders: [makeFileableFolder(CUSTOM_FCC)] };
      const h = loadDraftTools(options);
      const other = { ...h.identity, key: "id2", email: "other@example.test" };
      h.api.MailServices.accounts.accounts[0].identities.push(other, { ...other, key: "id3" });
      assert.match((await h.update({ from: "id2" })).error, /Cannot change sender identity/);
      assert.match((await h.update({ from: other.email })).error, /Multiple accessible/);
      options.raw = raw.replace("sender@example.test", "alias@example.test");
      assert.match((await h.update({ from: h.identity.key })).error, /Cannot change sender identity/);
      assertNoComposeSideEffects(h.calls);
    }
  });

  for (const [label, extraHeaders, transformSavedRaw, pattern] of [
    ["dropped Reply-To", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^Reply-To:.*\r\n/m, ""), /Reply-To/i],
    ["altered Reply-To display name", ["Reply-To: =?UTF-8?Q?Zo=C3=AB?= <reply@example.test>"],
      raw => raw.replace(/^Reply-To:.*\r\n/m, "Reply-To: Zoe <reply@example.test>\r\n"), /Reply-To/i],
    ["unexpected injected Reply-To on custom Fcc", [`Fcc: ${CUSTOM_FCC}`],
      raw => raw.replace("MIME-Version:", "Reply-To: surprise@example.test\r\nMIME-Version:"), /unexpected Reply-To/i],
    ["TB 162 silent default Fcc override on custom Fcc", [`Fcc: ${CUSTOM_FCC}`],
      raw => raw.replace(/^FCC:.*\r\n/m, `FCC: ${DEFAULT_FCC}\r\n`), /Fcc header does not match/i],
    ["dropped Fcc on custom Fcc", [`Fcc: ${CUSTOM_FCC}`],
      raw => raw.replace(/^FCC:.*\r\n/m, ""), /Fcc header is missing/i],
    ["percent-encoded space in stored Fcc", [`Fcc: ${SPACED_FCC}`],
      raw => raw.replace(SPACED_FCC, SPACED_FCC.replace(" ", "%20")), /Fcc header does not match/i],
    ["trailing space in stored Fcc", [`Fcc: ${SPACED_FCC}`],
      raw => raw.replace(SPACED_FCC, SPACED_FCC + " "), /Fcc header does not match/i],
    ["duplicate stored Fcc", [`Fcc: ${SPACED_FCC}`],
      raw => raw.replace(SPACED_FCC, `${SPACED_FCC}\r\nFcc: ${SPACED_FCC}`), /multiple Fcc/i],
    ["server-side Fcc rewrite on Reply-To + default Sent", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^FCC:.*\r\n/m, "FCC: imap://other@example.test/Wrong-Sent\r\n"), /default Sent folder/i],
    ["unexpected Fcc2 header", ["Reply-To: reply@example.test"],
      raw => raw.replace("MIME-Version:", `FCC2: ${CUSTOM_FCC}\r\nMIME-Version:`), /fcc2/i],
    ["TB 162 truncated long References", ["Reply-To: reply@example.test", `Fcc: ${CUSTOM_FCC}`],
      raw => raw.replace(/^References:.*\r\n/m, "References: <root@example.test>\r\n"), /References/i],
    ["dropped In-Reply-To", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^In-Reply-To:.*\r\n/m, ""), /In-Reply-To/i],
    ["wrong X-Identity-Key", ["Reply-To: reply@example.test"],
      raw => raw.replace("X-Identity-Key: identity-1", "X-Identity-Key: identity-other"), /X-Identity-Key/],
    ["wrong From address", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^From:.*\r\n/m, "From: other@example.test\r\n"), /From header/],
    ["dropped Cc recipient", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^Cc:.*\r\n/m, ""), /cc header/i],
    ["dropped Bcc recipient", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^Bcc:.*\r\n/m, ""), /bcc header/i],
    ["altered Subject", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^Subject:.*\r\n/m, "Subject: Wrong\r\n"), /Subject/],
    ["dropped custom X- header", ["Reply-To: reply@example.test", "X-Project: Atlas"],
      raw => raw.replace(/^X-Project:.*\r\n/m, ""), /X-Project/],
  ]) {
    it(`retains the original draft on readback mismatch: ${label}`, async () => {
      const h = loadDraftTools({
        raw: makeRawDraft(undefined, undefined, extraHeaders),
        folders: [makeFileableFolder(CUSTOM_FCC), makeFileableFolder(SPACED_FCC)],
        transformSavedRaw,
      });
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, false, label);
      assert.match(result.warning, pattern, label);
      assert.match(result.warning, /previous draft was preserved/i);
      assert.deepEqual(h.calls.deletes, []);
      assert.deepEqual(h.calls.views, []);
      assert.equal(h.rows.get(OLD_KEY), h.hdr);
    });
  }

  it("retains the original draft when readback fails or returns unsafe/empty MIME", async () => {
    for (const [label, extra] of [
      ["readback error", { readbackError: new Error("IMAP stream timeout") }],
      ["empty saved MIME", { savedRaw: "" }],
      ["unclear safety on saved MIME", { classifyRaw: raw => raw.includes("Subject: Change") ? "unknown" : "clear" }],
    ]) {
      const h = loadDraftTools({
        raw: makeRawDraft(undefined, undefined, ["Reply-To: reply@example.test"]),
        ...extra,
      });
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, false, label);
      assert.match(result.warning, /previous draft was preserved/i, label);
      assert.deepEqual(h.calls.deletes, []);
      assert.equal(h.rows.get(OLD_KEY), h.hdr);
    }
  });

  for (const phase of ["onReadback", "onClose"]) {
    for (const [label, mutate] of [
      ["successor disappeared", h => h.rows.delete(NEW_KEY)],
      ["predecessor changed at the same key", (_, options) => { options.raw += "edited"; }],
      ["predecessor opened in compose", (h, options) => {
        const draftId = h.hdr.folder.getUriForMsg(h.hdr);
        options.composeWindows = [{ gMsgCompose: { compFields: { draftId } } }];
      }],
      ["identity email changed", h => { h.identity.email = "other@example.test"; }],
      ["Drafts folder changed", h => { h.identity.draftFolder = OTHER_DRAFTS_URI; }],
      ["default Sent changed", h => { h.identity.fccFolderURI = CUSTOM_FCC; }],
      ["sender removed", h => { h.api.MailServices.accounts.accounts[0].identities = []; }],
      ["filing folder replaced", (_, options) => { options.folders[0].canFileMessages = false; }],
    ]) {
      it(`keeps the original when ${label} during ${phase}`, async () => {
        const options = {
          raw: makeRawDraft(undefined, undefined, ["Reply-To: reply@example.test", `Fcc: ${CUSTOM_FCC}`]),
          folders: [makeFileableFolder(CUSTOM_FCC)],
        };
        const h = loadDraftTools(options);
        options[phase] = () => mutate(h, options);
        const result = await h.update({ subject: "Change" });
        assert.ok(result.error || (result.replaceVerified === false && result.warning));
        assert.deepEqual(h.calls.deletes, []);
        assert.equal(h.rows.get(OLD_KEY), h.hdr);
      });
    }

    for (const revoke of [{ disabledTools: ["saveDraft"] }, { disabledTools: ["updateDraft"] },
      { accountDenied: true }, { allowedAccounts: ["account-1"] }]) {
      it(`withholds metadata when access changes during ${phase}: ${JSON.stringify(revoke)}`, async () => {
        const options = {
          raw: makeRawDraft(undefined, undefined, [`Fcc: ${OTHER_ACCOUNT_FCC}`]),
          folders: [makeFileableFolder(OTHER_ACCOUNT_FCC, { accountKey: "account-2" })],
          [phase]: () => Object.assign(options, revoke),
        };
        const h = loadDraftTools(options);
        const result = await h.update({ subject: "Change" });
        assert.deepEqual(Object.keys(result), ["error"]);
        assert.doesNotMatch(result.error, /archive@example\.test/);
        assert.deepEqual(h.calls.deletes, []);
      });
    }
  }

  it("checks bytes of an added attachment using the content alias", async () => {
    const h = loadDraftTools({
      raw: makeRawDraft(undefined, undefined, ["Reply-To: reply@example.test"]),
      transformSavedRaw: raw => raw.replace("ZXh0cmE=", "b3RoZXI="),
    });
    const result = await h.update({
      addAttachments: [{ name: "added.txt", contentType: "text/plain", content: "ZXh0cmE=" }],
    });
    assert.equal(result.replaceVerified, false);
    assert.match(result.warning, /attachments/i);
    assert.deepEqual(h.calls.deletes, []);
  });

  it("verifies persisted MIME body, signature, and attachments across transfer encodings and intentional edits", async () => {
    const sigHtml = "<p>Hello Café</p><div class=\"moz-signature\">-- <br>Sig</div>";
    const makeHtmlMultipart = (headers = []) => [
      ...RAW_HEADERS, ...headers,
      'Content-Type: multipart/mixed; boundary="draft-boundary"', "",
      "--draft-boundary", "Content-Type: text/html; charset=UTF-8", "", sigHtml,
      "--draft-boundary", ...PDF_PART,
      "--draft-boundary--", "",
    ].join(CRLF);

    for (const savedBodyEncoding of [undefined, "quoted-printable", "base64"]) {
      const target = makeFileableFolder(CUSTOM_FCC);
      const raw = Buffer.from(makeHtmlMultipart(["Reply-To: reply@example.test", `Fcc: ${CUSTOM_FCC}`]), "utf8").toString("latin1");
      const h = loadDraftTools({ raw, folders: [target], savedBodyEncoding });
      const result = await h.update({ subject: "Subject only" });
      assert.equal(result.replaceVerified, true, `${savedBodyEncoding}: ${result.error || result.warning}`);
      assert.equal(h.calls.deletes.length, 1);
    }

    // Intentional edits (body replacement, format conversion, adding/removing attachments) still verify cleanly.
    {
      const target = makeFileableFolder(CUSTOM_FCC);
      const raw = Buffer.from(makeHtmlMultipart(["Reply-To: reply@example.test", `Fcc: ${CUSTOM_FCC}`]), "utf8").toString("latin1");
      const added = { name: "extra.txt", contentType: "text/plain", base64: "ZXh0cmE=" };
      const h = loadDraftTools({ raw, folders: [target] });
      const result = await h.update({
        body: "Edited plain body", isHtml: false,
        removeAttachments: [PDF_ATTACHMENT.name], addAttachments: [added],
      });
      assert.equal(result.replaceVerified, true, result.error || result.warning);
      assert.deepEqual(Array.from(result.attachments), [added.name]);
    }
  });

  for (const [label, extraHeaders, transformSavedRaw, pattern] of [
    ["replaced signature/body in persisted MIME", ["Reply-To: reply@example.test"],
      raw => raw.replace("Stored body", "Tampered body without signature"), /body or signature/i],
    ["altered attachment bytes in persisted MIME", ["Reply-To: reply@example.test"],
      raw => raw.replace(PDF_ATTACHMENT.base64, "QkFEIQ=="), /attachments/i],
    ["renamed attachment in persisted MIME", ["Reply-To: reply@example.test"],
      raw => raw.replace(`filename="${PDF_ATTACHMENT.name}"`, 'filename="tampered.pdf"'), /attachments/i],
    ["dropped attachment in persisted MIME", ["Reply-To: reply@example.test"],
      raw => raw.replace(/--saved\r\nContent-Type: application\/pdf[\s\S]*?--saved--/, "--saved--"), /attachments/i],
    ["missing successor Message-ID header", ["Reply-To: reply@example.test"],
      raw => raw.replace(/^Message-ID:.*\r\n/m, ""), /Message-ID/i],
    ["mismatched successor Message-ID header", ["Reply-To: reply@example.test"],
      raw => raw.replace(`Message-ID: <${NEW_ID}>`, "Message-ID: <different@example.test>"), /Message-ID/i],
    ["missing original default Fcc on Reply-To draft", ["Reply-To: reply@example.test", `FCC: ${DEFAULT_FCC}`],
      raw => raw.replace(/^FCC:.*\r\n/m, ""), /Fcc header is missing/i],
    ["changed original default Fcc on Reply-To draft", ["Reply-To: reply@example.test", `FCC: ${DEFAULT_FCC}`],
      raw => raw.replace(`FCC: ${DEFAULT_FCC}`, "FCC: imap://user@example.test/Other-Sent"), /default Sent folder/i],
  ]) {
    it(`retains the original draft on persisted MIME mismatch: ${label}`, async () => {
      const raw = label.includes("attachment")
        ? [
          ...RAW_HEADERS, ...extraHeaders,
          'Content-Type: multipart/mixed; boundary="draft-boundary"', "",
          "--draft-boundary", ...PLAIN_PART,
          "--draft-boundary", ...PDF_PART,
          "--draft-boundary--", "",
        ].join(CRLF)
        : makeRawDraft(undefined, undefined, extraHeaders);
      const h = loadDraftTools({ raw, transformSavedRaw });
      const result = await h.update({ subject: "Change" });
      assert.equal(result.replaceVerified, false, label);
      assert.match(result.warning, pattern, label);
      assert.match(result.warning, /previous draft was preserved/i);
      assert.deepEqual(h.calls.deletes, []);
      assert.equal(h.rows.get(OLD_KEY), h.hdr);
    });
  }

});

describe("draft write queue", () => {
  it("queues a save behind the complete update operation, including the initial raw read", async () => {
    let finishRead;
    const h = loadDraftTools({ rawPending: new Promise(resolve => { finishRead = resolve; }) });
    const update = h.update({ subject: "Update" });
    const save = h.save({ subject: "Save", replaceMessageId: undefined });
    await new Promise(setImmediate);
    assert.equal(h.calls.reads.length, 1);
    assert.equal(h.calls.sends.length, 0);

    finishRead(makeRawDraft());
    assert.equal((await update).replaceVerified, true);
    assert.equal((await save).success, true);
    assert.deepEqual(h.calls.sends.map(args => args[3].subject), ["Update", "Save"]);
  });

  it("fails an expired wait while blocked, skips it when released, and recovers after a rejection", async () => {
    let finishRead;
    const h = loadDraftTools({ rawPending: new Promise(resolve => { finishRead = resolve; }) });
    const blocked = h.update({ subject: "Blocked" });
    const expired = h.save({ subject: "Expired", replaceMessageId: undefined });
    await new Promise(setImmediate);
    h.calls.queueTimers[1].callback();
    assert.match((await expired).error, /busy.*timed out in the queue/);
    assert.equal(h.calls.sends.length, 0);

    const rejected = h.api.enqueueDraftWrite(() => Promise.reject(new Error("task rejected")));
    const next = h.save({ subject: "Next", replaceMessageId: undefined });
    finishRead(makeRawDraft("body", "text/calendar"));
    assert.match((await blocked).error, /Could not extract/);
    assert.match((await rejected).error, /task rejected/);
    assert.equal((await next).success, true);
    assert.deepEqual(h.calls.sends.map(args => args[3].subject), ["Next"]);
  });
});
