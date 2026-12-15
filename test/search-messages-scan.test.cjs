"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const { spawnSync } = require("node:child_process");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { loadRefreshRuntime } = require("./helpers/refresh-runtime.cjs");
const { makeImapFolder, makeMailSession } = require("./helpers/imap-folder.cjs");
const { loadThunderbirdHeaderParser } = require("./helpers/thunderbird-header-parser.cjs");
const recipientRowFixtures = require("./helpers/recipient-row-fixtures.cjs");

const FOLDER_FLAGS = { Virtual: 0x20, Inbox: 0x1000, AllMail: 0x8000, ImapNoselect: 0x01000000 };
const SYNC_WAIT_MS = 5000;
const SEARCH_BUDGET_MS = 20000;
const UPDATE_MS = 40;
const VALIDATION_CHUNK_SIZE = 250;
const HEADER_READ_MS = 1000;
const EXPUNGED = 0x8;
const OFFLINE = 0x80;
const FAILURE = 0x80004005;
const DECRYPTION_OKAY = 0x00020000;
const CONFIRMED_REFRESH = { status: "loaded", updateConfirmed: true, joinedInFlight: false };

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");

function snippet(startMarker, endMarker) {
  const start = source.indexOf(startMarker);
  const end = source.indexOf(endMarker, start + startMarker.length);
  assert.ok(start >= 0 && end > start, `Production markers missing: ${startMarker}`);
  return source.slice(start, end);
}

function constant(name) {
  const match = source.match(new RegExp(`^const ${name} = [^\\n]+;`, "m"));
  assert.ok(match, `Production constant missing: ${name}`);
  return match[0];
}

function makeFolder(name, { account = "account1", count = 0, messages, children = [], isServer = false, legacy = false } = {}) {
  const stats = { idLookups: 0, refreshes: 0, databaseReads: 0, snapshots: 0, headerReads: 0, contentReads: 0, propertyReads: 0 };
  const hooks = {};
  let generation = 0;
  const headers = new Map();
  const folder = {
    URI: `imap://${account}/${name}`,
    prettyName: name,
    account,
    isServer,
    subFolders: children,
    get hasSubFolders() { return children.length > 0; },
    invalidateDatabase() { generation++; },
    headers,
    stats,
    hooks,
    get msgDatabase() {
      stats.databaseReads++;
      if (hooks.database) hooks.database();
      const openedGeneration = generation;
      const assertLive = () => assert.equal(openedGeneration, generation, "Stale database used after a yield");
      const database = {
        getMsgHdrForMessageID(id) {
          assertLive();
          stats.idLookups++;
          return hooks.direct ? hooks.direct(id) : Array.from(headers.values()).find(hdr => hdr.messageId === id);
        },
        getThreadContainingMsgHdr(hdr) {
          assertLive();
          return hooks.thread?.(hdr);
        },
        listAllKeys() {
          assertLive();
          stats.snapshots++;
          if (hooks.snapshot) hooks.snapshot();
          return Array.from(headers.keys());
        },
        enumerateMessages() { assert.fail("A search must not open a native message enumerator"); },
      };
      database[legacy ? "ContainsKey" : "containsKey"] = key => {
        assertLive();
        return headers.has(key);
      };
      database[legacy ? "GetMsgHdrForKey" : "getMsgHdrForKey"] = key => {
        assertLive();
        stats.headerReads++;
        if (hooks.header) hooks.header(key);
        return headers.get(key);
      };
      return database;
    },
  };
  const rows = messages || Array.from({ length: count }, (_, index) => ({ messageId: `m-${index}@example.com`, date: (index + 1) * 1000000 }));
  rows.forEach((row, index) => {
    const properties = { preview: "A preview", keywords: "custom junk $label1", ...row.properties };
    const header = {
      messageKey: index + 1,
      messageId: `m-${index}@example.com`,
      threadId: index,
      date: (index + 1) * 1000000,
      subject: "Raw subject",
      author: "Raw author",
      recipients: "Raw recipient",
      ccList: "copy@example.com",
      flags: 0,
      isRead: false,
      isFlagged: true,
      folder,
      getStringProperty(name) { stats.propertyReads++; return properties[name] || ""; },
      ...row,
    };
    for (const [field, fallback] of [["mime2DecodedSubject", "Decoded subject"], ["mime2DecodedAuthor", "Alice Smith"], ["mime2DecodedRecipients", "Bob Jones"]]) {
      Object.defineProperty(header, field, {
        configurable: true,
        get() { stats.contentReads++; return row[field] ?? fallback; },
      });
    }
    headers.set(header.messageKey, header);
  });
  return folder;
}

function makeHarness({ roots = [makeFolder("INBOX", { count: 3 })], onYield, glodaItems, glodaLimit = 20000, waitForGloda = false, allowEncrypted = false, refreshDelay = 0, exitCode = 0, offline = false } = {}) {
  const folders = new Map();
  function addFolder(folder) {
    folders.set(folder.URI, folder);
    for (const child of folder.subFolders) {
      child.parent = folder;
      addFolder(child);
    }
  }
  roots.forEach(addFolder);
  const accounts = roots.map(root => ({ key: root.account, incomingServer: { type: "imap", rootFolder: root } }));
  for (const folder of folders.values()) folder.server = accounts.find(account => account.key === folder.account).incomingServer;
  const allowedAccounts = new Set(accounts.map(account => account.key));
  const disabledTools = new Set();
  const session = makeMailSession();
  const { headerParser, mimeConverter } = loadThunderbirdHeaderParser();
  let notifyingFolder = false;
  const fireFolderEvent = session.mailSession.fire;
  session.mailSession.fire = (...args) => {
    notifyingFolder = true;
    try { fireFolderEvent(...args); } finally { notifyingFolder = false; }
  };
  const searchers = [];
  let yields = 0;
  let harness;
  class GlodaMsgSearcher {
    constructor(listener) {
      this.listener = listener;
      this.retrievalLimit = glodaLimit;
      searchers.push(this);
    }
    getCollection() {
      if (!waitForGloda) queueMicrotask(() => this.listener?.onQueryCompleted({ items: glodaItems || [] }));
    }
  }
  const { runtime, clock, timers } = loadRefreshRuntime({
    blocks: ["REFRESH FOLDER TOOL", "MESSAGE HEADER LIMITS"],
    onMainThreadTurn() {
      for (const folder of folders.values()) folder.invalidateDatabase();
    },
    globals: {
      isToolEnabled: name => !disabledTools.has(name),
      GlodaMsgSearcher,
      Services: {
        io: { offline },
        prefs: { getBoolPref: (name, fallback) => name.endsWith(".allowEncryptedMessages") ? allowEncrypted : fallback },
        tm: {
          dispatchToMainThread(resolve) {
            const folderCompletion = notifyingFolder;
            clock.mainThread.push(() => {
              // Refresh completion also dispatches a turn; mutation hooks here
              // describe cooperative search yields, not provider notifications.
              if (!folderCompletion) {
                yields++;
                if (onYield) onYield(harness);
              }
              resolve();
            });
          },
        },
      },
      Ci: { nsMsgMessageFlags: { Expunged: EXPUNGED, Offline: OFFLINE }, nsMsgFolderFlags: FOLDER_FLAGS,
        nsIFolderListener: { event: 0x80 }, nsIMsgImapMailFolder: "imap", nsIMsgMailNewsUrl: "mail-url" },
      NetUtil: { readInputStreamToString: (stream, count) => stream.read(count) },
      MailServices: {
        mailSession: session.mailSession,
        mimeConverter,
        headerParser,
        folderLookup: { getFolderForURL: uri => folders.get(uri) },
        accounts: { accounts, findAccountForServer: server => accounts.find(account => account.incomingServer === server) },
      },
      isAccountAllowed: key => allowedAccounts.has(key),
      getAllowedAccountIds: () => allowedAccounts.size ? Array.from(allowedAccounts) : ["__denied__"],
      buildTools: () => ["searchMessages", "searchByThread", "getUnsubscribeInfo", "inboxInventory"].map(name => ({ name, group: "messages" })),
    },
  });
  for (const folder of folders.values()) {
    makeImapFolder({ folder, clock, runtime, session, delay: refreshDelay, exitCode,
      onRefresh(current) { current.stats.refreshes++; },
      onUpdate(current) { current.hooks.update?.(); },
      onUpdateComplete(current, status, url) { current.hooks.sync?.(status, url); },
    });
  }
  const keywordStart = source.indexOf("const INTERNAL_KEYWORDS = new Set([");
  const keywordEnd = source.indexOf("]);", keywordStart);
  assert.ok(keywordStart >= 0 && keywordEnd > keywordStart);
  vm.runInContext([
    ...["DEFAULT_MAX_RESULTS", "MAX_SEARCH_RESULTS_CAP", "SEARCH_YIELD_EVERY", "SEARCH_TIME_BUDGET_MS", "SEARCH_SYNC_TIMEOUT_MS", "PREF_ALLOW_ENCRYPTED_MESSAGES"].map(constant),
    snippet("// BEGIN PRIVACY PREFERENCE HELPERS", "// END PRIVACY PREFERENCE HELPERS"),
    snippet("// BEGIN RAW MIME PARSING HELPERS", "// END RAW MIME PARSING HELPERS"),
    snippet("// BEGIN MESSAGE ID LOOKUP HELPERS", "// END MESSAGE ID LOOKUP HELPERS"),
    snippet("// BEGIN RAW MIME ATTACHMENT HELPERS", "// END RAW MIME ATTACHMENT HELPERS"),
    snippet("// BEGIN PROTECTED SUBJECT HELPERS", "// END PROTECTED SUBJECT HELPERS"),
    source.slice(keywordStart, keywordEnd + 3),
    snippet("// BEGIN SEARCH RESULT HELPERS", "// END SEARCH RESULT HELPERS"),
    snippet("function isFolderAccessible(", "function toColumnarTable("),
    snippet("function getUserTags(", "// BEGIN OUTBOUND ATTACHMENT CONVERSION"),
    snippet("function openFolder(", "// BEGIN MESSAGE SEARCH"),
    snippet("// BEGIN MESSAGE SEARCH", "// END MESSAGE SEARCH"),
    snippet("// BEGIN MESSAGE HEADER READ TOOLS", "// END MESSAGE HEADER READ TOOLS"),
    snippet("// BEGIN UNSUBSCRIBE HEADER PARSER", "// END UNSUBSCRIBE INFO TOOL"),
    snippet("// BEGIN INBOX INVENTORY TOOL", "// END INBOX INVENTORY TOOL"),
    snippet("// BEGIN MAILBOX ADDRESS PATTERNS", "// END MAILBOX ADDRESS PATTERNS"),
    snippet("// BEGIN MCP TEXT SANITIZATION", "// END MCP TEXT SANITIZATION"),
    snippet("// BEGIN TOOL DISPATCH", "// END TOOL DISPATCH"),
  ].join("\n"), runtime);
  harness = {
    folders, roots, allowedAccounts, disabledTools, timers, searchers, runtime, clock, ...session,
    advance(milliseconds) { clock.elapse(milliseconds); },
    setAllowEncrypted(value) { allowEncrypted = value; },
    get yields() { return yields; },
    async finishCount(rows, { deadline = clock.now + SEARCH_BUDGET_MS, dedupByMessageId = true } = {}) {
      const pending = runtime.finishSearchResults(rows, 0, 0, "asc", true, dedupByMessageId, { deadline, truncated: false });
      await clock.flush();
      return JSON.parse(JSON.stringify(await pending));
    },
    async search(args = {}) {
      const pending = runtime.callTool("searchMessages", { query: "", folderPath: roots[0].URI, ...args });
      await clock.advance(0);
      const result = await pending;
      return JSON.parse(JSON.stringify(result));
    },
  };
  return harness;
}

describe("searchMessages production scan and pagination", () => {
  it("sorts all matches before pagination and reaches both ends beyond 10000", async () => {
    const folder = makeFolder("Archive", { count: 10023 });
    const h = makeHarness({ roots: [folder] });
    const oldest = await h.search({ offset: 0, maxResults: 2, sortOrder: "asc" });
    const newest = await h.search({ offset: 0, maxResults: 2, sortOrder: "desc" });
    const deep = await h.search({ offset: 10020, maxResults: 5, sortOrder: "asc" });
    assert.deepEqual(oldest.messages.map(row => row.id), ["m-0@example.com", "m-1@example.com"]);
    assert.deepEqual(newest.messages.map(row => row.id), ["m-10022@example.com", "m-10021@example.com"]);
    assert.deepEqual(deep.messages.map(row => row.id), ["m-10020@example.com", "m-10021@example.com", "m-10022@example.com"]);
    for (const page of [oldest, newest, deep]) {
      assert.equal(page.totalMatches, 10023);
      assert.equal(page.truncated, undefined);
      assert.ok(page.messages.every(row => !("_dateTs" in row) && !("_messageKey" in row)));
    }
    assert.equal(oldest.hasMore, true);
    assert.equal(deep.hasMore, false);
    assert.ok(h.yields > 0);
  });

  it("returns exact counts past the old collection cap without hydrating content", async () => {
    const folder = makeFolder("Archive", { count: 10011 });
    const h = makeHarness({ roots: [folder] });
    assert.deepEqual(await h.search({ countOnly: true }), { count: 10011, folderRefresh: CONFIRMED_REFRESH });
    assert.equal(folder.stats.contentReads, 0);
    assert.equal(folder.stats.propertyReads, 0);
  });

  it("hydrates only the requested page while preserving output fields and tag filtering", async () => {
    const folder = makeFolder("Archive", { count: 1200 });
    const h = makeHarness({ roots: [folder] });
    const page = await h.search({ offset: 1000, maxResults: 2, sortOrder: "asc" });
    assert.equal(folder.stats.contentReads, 6);
    assert.equal(folder.stats.propertyReads, 4);
    assert.deepEqual(page.messages[0], {
      id: "m-1000@example.com", threadId: 1000,
      subject: "Decoded subject", author: "Alice Smith", recipients: "Bob Jones", ccList: "copy@example.com",
      date: new Date(1001000).toISOString(), folder: "Archive", folderPath: folder.URI,
      read: false, flagged: true, tags: ["custom", "$label1"], preview: "A preview",
    });
  });

  it("keeps the bare-array shape for complete searches without offset", async () => {
    const h = makeHarness();
    const result = await h.search({ maxResults: 1 });
    assert.ok(Array.isArray(result));
    assert.equal(result[0].id, "m-2@example.com");
  });

  it("yields on nonmatching headers and reacquires databases without enumerators", async () => {
    const folder = makeFolder("Archive", { count: 751, legacy: true });
    const h = makeHarness({ roots: [folder] });
    assert.deepEqual(await h.search({ query: "no such content" }), []);
    assert.equal(h.yields, 3);
    assert.equal(folder.stats.snapshots, 1);
    assert.equal(folder.stats.headerReads, 751);
    assert.equal(folder.stats.databaseReads, 5);
  });

  it("excludes expunged rows returned by listAllKeys without claiming truncation", async () => {
    const folder = makeFolder("Archive", { messages: [{ flags: EXPUNGED }, {}, { flags: EXPUNGED }, {}] });
    const h = makeHarness({ roots: [folder] });
    assert.deepEqual(await h.search({ countOnly: true }), { count: 2, folderRefresh: CONFIRMED_REFRESH });
    assert.deepEqual((await h.search()).map(row => row.id), ["m-3@example.com", "m-1@example.com"]);
  });

  it("deduplicates across all folders before deep pagination", async () => {
    const inbox = makeFolder("Inbox", { count: 10003 });
    const allMail = makeFolder("All Mail", { count: 10003 });
    const root = makeFolder("Root", { isServer: true, children: [inbox, allMail] });
    const h = makeHarness({ roots: [root] });
    const page = await h.search({ offset: 10000, maxResults: 5, sortOrder: "asc" });
    assert.equal(page.totalMatches, 10003);
    assert.equal(page.hasMore, false);
    assert.deepEqual(page.messages.map(row => row.id), ["m-10000@example.com", "m-10001@example.com", "m-10002@example.com"]);
    assert.ok(page.messages.every(row => row.folderPath === inbox.URI));
    assert.ok(page.messages.every(row => row.dupLocations.length === 1 && row.dupLocations[0] === allMail.URI));
    assert.deepEqual(await h.search({ countOnly: true, dedupByMessageId: false }), { count: 20006 });
  });

  it("preserves query operators, AND tokens, decoded headers, preview and cheap filters", async () => {
    const folder = makeFolder("Inbox", { messages: [
      { mime2DecodedSubject: "Projekt Żółw", mime2DecodedAuthor: "Alice Smith", date: Date.parse("2025-01-02T12:00:00Z") * 1000,
        properties: { preview: "Budget review", keywords: "project=20alpha" } },
      { mime2DecodedSubject: "Budget", mime2DecodedAuthor: "Bob Jones", isRead: true, isFlagged: false,
        date: Date.parse("2025-01-03T12:00:00Z") * 1000 },
    ] });
    const h = makeHarness({ roots: [folder] });
    for (const query of ["alice budget", "from:alice smith", "subject:projekt żółw", "to:bob jones", "cc:copy@example.com"]) {
      const rows = await h.search({ query, unreadOnly: true, flaggedOnly: true, tag: "project=20alpha", startDate: "2025-01-02", endDate: "2025-01-02" });
      assert.deepEqual(rows.map(row => row.id), ["m-0@example.com"]);
    }
    for (const query of ["subject:budget", "alice missing", "   ", "from:"]) {
      assert.deepEqual(await h.search({ query, unreadOnly: true }), []);
    }
  });
});

describe("searchMessages counts and folder freshness", () => {
  it("excludes rows that vanish after collection from both counts and listings", async () => {
    // Fresh, identical fixtures per run: First's message 2 disappears while
    // the scan has moved on to Second, i.e. after it was collected.
    function run(args) {
      const first = makeFolder("First", { messages: [1, 2, 3].map(n => ({ messageId: `first-${n}@example.com`, date: n * 1000000 })) });
      const second = makeFolder("Second", { messages: [4, 5].map(n => ({ messageId: `second-${n}@example.com`, date: n * 1000000 })) });
      const root = makeFolder("Root", { isServer: true, children: [first, second] });
      const h = makeHarness({ roots: [root], onYield() { if (first.stats.snapshots > 0) first.headers.delete(2); } });
      return h.search({ folderPath: null, ...args });
    }
    const count = await run({ countOnly: true });
    const listing = await run({ offset: 0, maxResults: 50 });
    assert.deepEqual(listing.messages.map(row => row.id).sort(), ["first-1@example.com", "first-3@example.com", "second-4@example.com", "second-5@example.com"]);
    assert.equal(count.count, listing.messages.length);
    assert.equal(count.truncated, true);
  });

  for (const mode of ["count", "page", "array"]) it(`scans ${mode} results after the named folder's update and preserves its response shape`, async () => {
    const folder = makeFolder("Drafts", { count: 13 });
    folder.hooks.sync = () => {
      // The server already expunged six drafts; the database learns it on sync.
      for (const key of [1, 2, 3, 4, 5, 6]) folder.headers.delete(key);
    };
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS });
    const pending = h.search(mode === "count" ? { countOnly: true } : mode === "page" ? { offset: 0 } : {});
    assert.equal(folder.stats.snapshots, 0);
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    if (mode === "array") {
      assert.ok(Array.isArray(result));
      assert.equal(result.length, 7);
      assert.deepEqual(Object.keys(result), Array.from({ length: 7 }, (_, n) => String(n)));
    } else {
      assert.equal(mode === "count" ? result.count : result.messages.length, 7);
      assert.deepEqual(result.folderRefresh, CONFIRMED_REFRESH);
      assert.equal(result.truncated, undefined);
    }
    assert.equal(folder.imapUpdateCalls, 1);
    assert.equal(folder.stats.refreshes, 0, "a synced folder needs no second, unawaited refresh");
    assert.equal(h.listeners.size, 0);
  });

  it("a sync that never reports back delays a scoped search only until its timeout", async () => {
    const folder = makeFolder("Drafts", { count: 3 });
    const h = makeHarness({ roots: [folder], refreshDelay: null });
    const pending = h.search({ countOnly: true });
    assert.equal(folder.stats.snapshots, 0);
    await h.clock.advance(SYNC_WAIT_MS);
    const result = await pending;
    assert.equal(h.clock.now, SYNC_WAIT_MS);
    assert.equal(result.count, 3);
    assert.equal(result.folderRefresh.status, "timeout");
    assert.equal(result.truncated, undefined, "cached scan completeness is separate from freshness");
    assert.equal(folder.stats.refreshes, 1, "an unconfirmed sync keeps the usual refresh");
    folder.finishUrl(folder.updateUrl);
    await h.clock.flush();
    assert.equal(h.listeners.size, 0);
    assert.equal(result.folderRefresh.status, "timeout", "late completion cannot change the returned result");
  });

  it("lets a failing update URL win over the preceding loaded event", async () => {
    const folder = makeFolder("Inbox", { count: 3 });
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS, exitCode: FAILURE });
    const pending = h.search({ offset: 0 });
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    assert.equal(result.messages.length, 3);
    assert.equal(result.folderRefresh.status, "error");
    assert.match(result.folderRefresh.error, /0x80004005/);
    assert.equal(result.truncated, undefined);
    assert.equal(folder.stats.refreshes, 1);
    assert.equal(h.listeners.size, 0);
  });

  it("waits for a trailing update after an already-running update discards the listener", async () => {
    const folder = makeFolder("Inbox", { count: 3 });
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS });
    folder.hooks.sync = () => folder.headers.delete(1);
    folder.updateFolder();
    const pending = h.search({ countOnly: true });
    assert.equal(folder.urlListener, null);
    await h.clock.advance(UPDATE_MS);
    assert.equal(folder.stats.snapshots, 0);
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    assert.equal(result.count, 2);
    assert.equal(result.folderRefresh.status, "loaded");
    assert.equal(result.folderRefresh.updateConfirmed, true);
    assert.equal(h.clock.now, 2 * UPDATE_MS);
    assert.equal(folder.stats.refreshes, 1, "the confirmed trailing update suppresses the fallback");
  });

  for (const busy of [false, true]) it(`finds newly delivered mail after ${busy ? "a native busy update" : "synchronous loading"}`, async () => {
    const folder = makeFolder("Inbox", { messages: [{ mime2DecodedSubject: "Fresh delivery" }] });
    const delivered = folder.headers.get(1);
    folder.headers.clear();
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS });
    if (busy) folder.updateFolder();
    else folder.synchronousLoads = 1;
    const nativeUrl = folder.updateUrl;
    // The update already in progress has an older server snapshot. Only a new
    // SELECT includes the delivery that happened immediately before this call.
    folder.hooks.sync = (_status, url) => { if (url !== nativeUrl) folder.headers.set(1, delivered); };
    const count = h.search({ query: "subject:fresh delivery", countOnly: true });
    const page = h.search({ query: "subject:fresh delivery", offset: 0 });
    await h.clock.flush();
    if (busy) await h.clock.advance(UPDATE_MS);
    assert.equal(folder.stats.snapshots, 0, "neither caller may scan the old snapshot");
    assert.equal(folder.headers.size, 0);
    await h.clock.advance(UPDATE_MS);
    const result = await count;
    assert.equal(result.count, 1);
    assert.equal(result.folderRefresh.updateConfirmed, true);
    assert.equal((await page).messages.length, 1);
    assert.equal((await page).folderRefresh.joinedInFlight, true);
    assert.equal(folder.imapUpdateCalls, busy ? 3 : 2);
    assert.equal(folder.stats.refreshes, busy ? 1 : 0);
    assert.equal(h.listeners.size, 0);
  });

  it("charges the trailing update to the remaining search budget", async () => {
    const h = makeHarness({ refreshDelay: UPDATE_MS });
    const remaining = UPDATE_MS + UPDATE_MS / 2;
    let firstLookup = true;
    h.runtime.MailServices.folderLookup.getFolderForURL = uri => {
      if (firstLookup) {
        firstLookup = false;
        h.advance(SEARCH_BUDGET_MS - remaining);
        h.roots[0].updateFolder();
      }
      return h.folders.get(uri);
    };
    const pending = h.search({ countOnly: true });
    await h.clock.advance(remaining);
    const result = await pending;
    assert.equal(result.folderRefresh.status, "timeout");
    assert.notEqual(result.folderRefresh.updateConfirmed, true);
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.clock.now, SEARCH_BUDGET_MS);
    assert.equal(h.roots[0].imapUpdateCalls, 3);
    assert.equal(h.roots[0].stats.snapshots, 0);
    await h.clock.advance(UPDATE_MS / 2);
    assert.equal(h.listeners.size, 0);
  });

  for (const offline of [false, true]) it(`returns promptly with cached results while ${offline ? "offline" : "busy fetching a body"}`, async () => {
    const folder = makeFolder("Inbox", { count: 3 });
    const h = makeHarness({ roots: [folder], offline });
    if (!offline) folder.urlRunning = true;
    const result = await h.search({ countOnly: true });
    assert.equal(result.count, 3);
    assert.equal(h.clock.now, 0);
    assert.equal(result.truncated, undefined);
    if (offline) assert.match(result.folderRefresh.error, /offline/);
    else assert.match(result.folderRefresh.warning, /No update ran/);
    assert.notEqual(result.folderRefresh.updateConfirmed, true);
    assert.equal(folder.stats.refreshes, 1);
    assert.equal(h.listeners.size, 0);
    assert.equal(h.clock.activeTimers.length, 0);
  });

  for (const exitCode of [0, FAILURE]) it(`ignores an unrelated URL consuming the listener (exit ${exitCode})`, async () => {
    const folder = makeFolder("Inbox", { count: 3 });
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS });
    const pending = h.search({ countOnly: true });
    const unrelated = { updatingFolder: false, QueryInterface() { return this; } };
    folder.finishUrl(unrelated, exitCode);
    await h.clock.flush();
    assert.equal(folder.stats.snapshots, 0);
    h.mailSession.fire({ URI: "imap://other/Inbox" });
    h.mailSession.fire(folder, "CompactCompleted");
    await h.clock.flush();
    assert.equal(folder.stats.snapshots, 0);
    await h.clock.advance(UPDATE_MS);
    assert.equal(folder.stats.snapshots, 0);
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    assert.equal(result.folderRefresh.status, "loaded");
    assert.equal(result.folderRefresh.updateConfirmed, true);
    assert.equal(folder.stats.refreshes, 0);
  });

  it("continues with the cache after synchronous startup failure", async () => {
    const h = makeHarness();
    h.roots[0].updateFolderWithListener = () => { throw new Error("Update unavailable"); };
    const result = await h.search({ countOnly: true });
    assert.equal(result.count, 3);
    assert.match(result.folderRefresh.error, /Update unavailable/);
    assert.equal(h.clock.now, 0);
    assert.equal(h.listeners.size, 0);
  });

  it("shares the refresh operation with another scoped search", async () => {
    const h = makeHarness({ refreshDelay: UPDATE_MS });
    const first = h.search({ countOnly: true });
    const second = h.search({ offset: 0 });
    await h.clock.advance(UPDATE_MS);
    assert.equal((await first).folderRefresh.joinedInFlight, false);
    assert.equal((await second).folderRefresh.joinedInFlight, true);
    assert.equal(h.roots[0].imapUpdateCalls, 1);
    assert.equal(h.listeners.size, 0);
  });

  for (const remaining of [0, 200, SYNC_WAIT_MS - UPDATE_MS]) it(`caps the wait at the remaining ${remaining} ms of the search budget`, async () => {
    const h = makeHarness({ refreshDelay: null });
    let firstLookup = true;
    h.runtime.MailServices.folderLookup.getFolderForURL = uri => {
      if (firstLookup) { firstLookup = false; h.advance(SEARCH_BUDGET_MS - remaining); }
      return h.folders.get(uri);
    };
    const pending = h.search({ countOnly: true });
    await h.clock.advance(remaining);
    const result = await pending;
    assert.equal(h.clock.now, SEARCH_BUDGET_MS);
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.roots[0].stats.headerReads, 0);
    if (remaining) {
      assert.equal(result.folderRefresh.status, "timeout");
      assert.ok(h.timers.some(timer => timer.delay === remaining));
    } else {
      assert.equal(result.folderRefresh, undefined);
      assert.equal(h.roots[0].imapUpdateCalls, 0);
    }
  });

  it("charges the wait against the scan budget", async () => {
    const folder = makeFolder("Slow", { count: 100 });
    const h = makeHarness({ roots: [folder], refreshDelay: null });
    folder.hooks.header = () => h.advance(HEADER_READ_MS);
    const pending = h.search({ query: "never matches", countOnly: true });
    await h.clock.advance(SYNC_WAIT_MS);
    const result = await pending;
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.clock.now, SEARCH_BUDGET_MS);
    assert.equal(folder.stats.headerReads, (SEARCH_BUDGET_MS - SYNC_WAIT_MS) / HEADER_READ_MS);
  });

  it("charges synchronous refresh startup to both wait and search budgets", async () => {
    const h = makeHarness({ refreshDelay: null });
    const folder = h.roots[0];
    const startupMs = SEARCH_BUDGET_MS + UPDATE_MS;
    folder.hooks.update = () => h.advance(startupMs);
    const result = await h.search({ countOnly: true });
    assert.equal(h.clock.now, startupMs, "native work is not interruptible, but adds no further wait");
    assert.equal(result.folderRefresh.status, "timeout");
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.databaseReads, 0);
    folder.finishUrl(folder.updateUrl);
    await h.clock.flush();
    assert.equal(h.listeners.size, 0);
  });

  for (const type of ["none", "pop3", "ews", "graph", "owl"]) it(`does not add a wait to ${type} folders`, async () => {
    const h = makeHarness({ refreshDelay: null });
    h.roots[0].server.type = type;
    const result = await h.search({ countOnly: true });
    assert.equal(result.count, 3);
    assert.equal(result.folderRefresh, undefined);
    assert.equal(h.roots[0].imapUpdateCalls, 0);
    assert.equal(h.clock.activeTimers.length, 0);
  });

  for (const kind of ["root", "virtual", "no-select"]) it(`skips the ${kind} wait without changing cached search traversal`, async () => {
    const child = makeFolder("Child", { messages: [{ messageId: "child@example.com" }] });
    const folder = makeFolder("Parent", { count: 2, children: [child], isServer: kind === "root" });
    folder.flags = kind === "virtual" ? FOLDER_FLAGS.Virtual : kind === "no-select" ? FOLDER_FLAGS.ImapNoselect : 0;
    const h = makeHarness({ roots: [folder], refreshDelay: null });
    const result = await h.search({ countOnly: true });
    assert.equal(result.count, kind === "root" ? 1 : 3);
    assert.equal(result.folderRefresh, undefined);
    assert.equal(h.listeners.size, 0);
    assert.equal(folder.stats.refreshes, 1);
    assert.equal(child.stats.refreshes, 1);
    assert.equal(h.clock.now, 0);
  });

  it("waits only for the named parent, leaving descendants on background refresh", async () => {
    const child = makeFolder("Child", { messages: [{ messageId: "child@example.com" }] });
    const parent = makeFolder("Parent", { count: 2, children: [child] });
    const h = makeHarness({ roots: [parent], refreshDelay: UPDATE_MS });
    const pending = h.search({ countOnly: true });
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    assert.equal(result.count, 3);
    assert.equal(parent.stats.refreshes, 0);
    assert.equal(child.stats.refreshes, 1);
    assert.equal(child.updatingFolder, true);
    assert.equal(h.clock.now, UPDATE_MS);
  });

  it("rechecks account access after the wait before touching the database", async () => {
    const h = makeHarness({ refreshDelay: UPDATE_MS });
    const pending = h.search({ countOnly: true });
    h.allowedAccounts.clear();
    await h.clock.advance(UPDATE_MS);
    const result = await pending;
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.roots[0].stats.databaseReads, 0);
  });

  it("rechecks encrypted-content permission after the wait", async () => {
    const folder = makeFolder("Private", { messages: [{
      mime2DecodedSubject: "Secret", getUint32Property: () => DECRYPTION_OKAY,
    }] });
    const h = makeHarness({ roots: [folder], refreshDelay: UPDATE_MS, allowEncrypted: true });
    const pending = h.search({ query: "subject:secret", countOnly: true });
    h.setAllowEncrypted(false);
    await h.clock.advance(UPDATE_MS);
    assert.equal((await pending).count, 0);
    assert.equal(folder.stats.contentReads, 2, "only public author/recipient fields were decoded");
  });

  it("leaves searchBody on the Gloda path without any folder refresh", async () => {
    const folder = makeFolder("Inbox", { count: 1 });
    const glodaItems = [{ folderMessage: folder.headers.get(1) }];
    const h = makeHarness({ roots: [folder], refreshDelay: null, glodaItems });
    const result = await h.search({ query: "body", searchBody: true, countOnly: true });
    assert.equal(result.count, 1);
    assert.equal(result.folderRefresh, undefined);
    assert.equal(folder.imapUpdateCalls, 0);
    assert.equal(folder.stats.refreshes, 0);
  });
});

describe("searchMessages rows cap address lists", () => {
  const LONG = ["a@x.example", "\"Doe, John\" <j@x.example>", "c@x.example", "d@x.example", "e@x.example"].join(", ");
  const SHORTENED = 'a@x.example, "Doe, John" <j@x.example>, c@x.example (+2 more)';
  const ENCODED_THREE = "=?UTF-8?Q?Doe=2C_John?= <j@x.example>, b@x.example, c@x.example";
  const DECODED_THREE = "Doe, John <j@x.example>, b@x.example, c@x.example";

  function recipientFields(raw = LONG, display = raw) {
    return { recipients: raw, mime2DecodedRecipients: display, ccList: raw };
  }

  function recordParserCalls(harness) {
    const parser = harness.runtime.MailServices.headerParser;
    const calls = { parse: [], render: [] };
    for (const [method, values] of [["parseEncodedHeaderW", calls.parse], ["makeMimeHeader", calls.render]]) {
      const original = parser[method];
      parser[method] = function (value, ...args) {
        values.push(value);
        return original.call(this, value, ...args);
      };
    }
    return calls;
  }

  for (const fullRecipients of [undefined, false, null]) {
    it(`preserves 0/1/3-mailbox lists exactly and caps 4 when fullRecipients is ${fullRecipients}`, async () => {
      const unchanged = ["", "  One (Sales) <one@x.example>  ", ' "Doe, Jane" <j@x.example>, second@x.example, third@x.example  ', "Undisclosed:;"];
      const four = "one@x.example, two@x.example, three@x.example, four@x.example";
      const folder = makeFolder("Inbox", { messages: [...unchanged, four].map(value => recipientFields(value)) });
      const h = makeHarness({ roots: [folder] });
      const args = { sortOrder: "asc", ...(fullRecipients === undefined ? {} : { fullRecipients }) };
      const rows = await h.search(args);
      assert.equal(rows.length, unchanged.length + 1);
      for (let index = 0; index < unchanged.length; index++) {
        assert.equal(rows[index].recipients, unchanged[index]);
        assert.equal(rows[index].ccList, unchanged[index]);
      }
      assert.equal(rows.at(-1).recipients, "one@x.example, two@x.example, three@x.example (+1 more)");
      assert.equal(rows.at(-1).ccList, rows.at(-1).recipients);
    });
  }

  it("shows the first three addresses and how many more, keeping quoted names whole", async () => {
    const folder = makeFolder("Inbox", { messages: [{ ...recipientFields(), ccList: "f@x.example, g@x.example" }] });
    const [row] = await makeHarness({ roots: [folder] }).search();
    assert.equal(row.recipients, SHORTENED);
    assert.equal(row.ccList, "f@x.example, g@x.example", "short lists stay untouched");
  });

  it("counts the original encoded comma as a name, preserving genuine three-mailbox output byte for byte", async () => {
    const folder = makeFolder("Inbox", { messages: [recipientFields(ENCODED_THREE, DECODED_THREE)] });
    const h = makeHarness({ roots: [folder] });
    // These are the actual Thunderbird parser results behind the original bug.
    const parser = h.runtime.MailServices.headerParser;
    assert.equal(parser.parseEncodedHeaderW(ENCODED_THREE).length, 3);
    assert.equal(parser.parseDecodedHeader(DECODED_THREE, false).length, 4);
    const calls = recordParserCalls(h);
    const [row] = await h.search();
    assert.equal(row.recipients, DECODED_THREE);
    assert.equal(row.ccList, ENCODED_THREE, "short Cc keeps its existing raw representation");
    assert.deepEqual(calls.parse, [ENCODED_THREE, ENCODED_THREE]);
    assert.equal(calls.render.length, 0);
  });

  it("selects and renders encoded-comma mailboxes correctly when there are more than three", async () => {
    const raw = `${ENCODED_THREE}, d@x.example, e@x.example`;
    const display = `${DECODED_THREE}, d@x.example, e@x.example`;
    const folder = makeFolder("Inbox", { messages: [recipientFields(raw, display)] });
    const [row] = await makeHarness({ roots: [folder] }).search();
    const expected = '"Doe, John" <j@x.example>, b@x.example, c@x.example (+2 more)';
    assert.equal(row.recipients, expected);
    assert.equal(row.ccList, expected);
  });

  it("handles B-encoded Unicode, escaped quotes, comments and groups with the real parser", async () => {
    const raw = '=?UTF-8?B?Wm/Dqw==?= <z@x.example>, "A \\"Quote\\"" <q@x.example>, Team: c@x.example (third), d@x.example, e@x.example;';
    const display = raw.replace("=?UTF-8?B?Wm/Dqw==?=", "Zoë");
    const folder = makeFolder("Inbox", { messages: [recipientFields(raw, display)] });
    const [row] = await makeHarness({ roots: [folder] }).search();
    const expected = 'Zoë <z@x.example>, "A \\"Quote\\"" <q@x.example>, third <c@x.example> (+2 more)';
    assert.equal(row.recipients, expected);
    assert.equal(row.ccList, expected);
  });

  for (const searchBody of [false, true]) {
    for (const fixture of recipientRowFixtures) {
      it(`counts only real mailboxes through ${searchBody ? "Gloda" : "ordinary search"}: ${fixture.raw}`, async () => {
        const { mimeConverter } = loadThunderbirdHeaderParser();
        const display = mimeConverter.decodeMimeHeader(fixture.raw, null, false, true);
        const folder = makeFolder("Inbox", { messages: [recipientFields(fixture.raw, display)] });
        const glodaItems = [{ folderMessage: folder.headers.get(1) }];
        const h = makeHarness({ roots: [folder], glodaItems });
        const calls = recordParserCalls(h);
        for (const fullRecipients of [undefined, false, null, true]) {
          const args = { query: searchBody ? "body" : "", searchBody };
          if (fullRecipients !== undefined) args.fullRecipients = fullRecipients;
          const [row] = await h.search(args);
          const summary = fullRecipients === true ? undefined : fixture.summary;
          assert.equal(row.recipients, summary ?? display);
          assert.equal(row.ccList, summary ?? fixture.raw);
        }
        assert.equal(calls.parse.length, 6, "full mode bypasses the parser");
        assert.equal(calls.render.length, fixture.mailboxes > 3 ? 6 : 0, "short fields are never re-rendered");
      });
    }

    it(`returns exact full lists without parser work through ${searchBody ? "Gloda completion" : "ordinary search dispatch"}`, async () => {
      const raw = `  ${ENCODED_THREE}, d@x.example, e@x.example  `;
      const display = `  ${DECODED_THREE}, d@x.example, e@x.example  `;
      const folder = makeFolder("Inbox", { messages: [recipientFields(raw, display)] });
      const glodaItems = [{ folderMessage: folder.headers.get(1) }];
      const h = makeHarness({ roots: [folder], glodaItems });
      const calls = recordParserCalls(h);
      for (const offset of [undefined, 0]) {
        const result = await h.search({ query: searchBody ? "body" : "", searchBody, offset, fullRecipients: true });
        const [row] = Array.isArray(result) ? result : result.messages;
        assert.equal(row.recipients, display);
        assert.equal(row.ccList, raw);
      }
      assert.deepEqual(calls, { parse: [], render: [] });
    });

    it(`formats only the returned page through ${searchBody ? "Gloda" : "ordinary search"}`, async () => {
      const folder = makeFolder("Inbox", { messages: Array.from({ length: 100 }, () => recipientFields()) });
      const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
      const h = makeHarness({ roots: [folder], glodaItems });
      const calls = recordParserCalls(h);
      const args = { query: searchBody ? "body" : "", searchBody, maxResults: 1, sortOrder: "asc" };
      const page = await h.search({ ...args, offset: 73 });
      assert.equal(page.messages[0].id, "m-73@example.com");
      assert.equal(page.messages[0].recipients, SHORTENED);
      assert.equal(page.messages[0].ccList, SHORTENED);
      assert.equal(page.totalMatches, 100);
      assert.equal(page.hasMore, true);
      assert.deepEqual(calls.parse, [LONG, LONG]);
      assert.equal(calls.render.length, 2);
      assert.ok(Object.keys(page.messages[0]).every(key => !key.startsWith("_")));
      calls.parse.length = calls.render.length = 0;
      assert.deepEqual((await h.search({ ...args, offset: 100 })).messages, []);
      assert.equal((await h.search({ ...args, countOnly: true })).count, 100);
      const full = await h.search({ ...args, offset: 73, fullRecipients: true });
      assert.equal(full.messages[0].recipients, LONG);
      assert.deepEqual(calls, { parse: [], render: [] });
      if (searchBody) {
        assert.equal(page.truncated, true);
        assert.match(page.message, /completeness cannot be verified/);
        assert.equal(page.folderRefresh, undefined);
      } else {
        assert.equal(page.truncated, undefined);
        assert.deepEqual(page.folderRefresh, CONFIRMED_REFRESH);
      }
    });

    for (const paged of [false, true]) {
      it(`keeps before/failing/after rows when either field fails parsing or real emission (${searchBody ? "Gloda" : "ordinary"}, ${paged ? "page" : "array"})`, async () => {
        for (const failure of ["parse", "render"]) {
          for (const field of ["recipients", "ccList"]) {
            const raw = failure === "parse" ? `${ENCODED_THREE}, d@x.example`
              : `${"A".repeat(901)} <a@x.example>, b@x.example, c@x.example, d@x.example`;
            const display = failure === "parse" ? `${DECODED_THREE}, d@x.example` : raw;
            const broken = field === "recipients" ? { recipients: raw, mime2DecodedRecipients: display } : { ccList: raw };
            const folder = makeFolder("Inbox", { messages: [recipientFields(), { ...recipientFields(), ...broken }, recipientFields()] });
            const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
            const h = makeHarness({ roots: [folder], glodaItems });
            const parser = h.runtime.MailServices.headerParser;
            if (failure === "parse") {
              const parse = parser.parseEncodedHeaderW;
              parser.parseEncodedHeaderW = function (value) {
                if (value === raw) throw new Error("Header parser failed");
                return parse.call(this, value);
              };
            } else {
              assert.throws(() => parser.makeMimeHeader(parser.parseEncodedHeaderW(raw).slice(0, 3)), /Cannot encode .* due to length/);
            }
            const result = await h.search({ query: searchBody ? "body" : "", searchBody, sortOrder: "asc", ...(paged ? { offset: 0 } : {}) });
            const rows = paged ? result.messages : result;
            assert.deepEqual(rows.map(row => row.id), ["m-0@example.com", "m-1@example.com", "m-2@example.com"], `${failure}: ${field}`);
            assert.equal(rows[1][field], field === "recipients" ? display : raw);
            const other = field === "recipients" ? "ccList" : "recipients";
            assert.equal(rows[1][other], SHORTENED, "a failed field does not suppress the other summary");
            for (const row of [rows[0], rows[2]]) {
              assert.equal(row.recipients, SHORTENED);
              assert.equal(row.ccList, SHORTENED);
            }
            if (paged) {
              assert.equal(result.totalMatches, 3);
              assert.equal(result.hasMore, false);
              assert.equal(result.truncated, searchBody ? true : undefined);
              if (searchBody) assert.match(result.message, /completeness cannot be verified/);
              else assert.deepEqual(result.folderRefresh, CONFIRMED_REFRESH);
            }
          }
        }
      });
    }
  }

  it("keeps both full fields when the parser is unavailable or returns no address array", async () => {
    for (const parser of [{}, { parseEncodedHeaderW: () => null }]) {
      const raw = `${ENCODED_THREE}, d@x.example`;
      const display = `${DECODED_THREE}, d@x.example`;
      const folder = makeFolder("Inbox", { messages: [recipientFields(raw, display)] });
      const h = makeHarness({ roots: [folder] });
      h.runtime.MailServices.headerParser = parser;
      const [row] = await h.search();
      assert.equal(row.recipients, display);
      assert.equal(row.ccList, raw);
    }
  });

  it("keeps a row when reading its original To header fails, and bypasses that getter in full mode", async () => {
    for (const fullRecipients of [false, true]) {
      const folder = makeFolder("Inbox", { messages: [recipientFields(), recipientFields(), recipientFields()] });
      let rawReads = 0;
      Object.defineProperty(folder.headers.get(2), "recipients", {
        get() { rawReads++; throw new Error("Original header unavailable"); },
      });
      const result = await makeHarness({ roots: [folder] }).search({ offset: 0, sortOrder: "asc", fullRecipients });
      assert.deepEqual(result.messages.map(row => row.id), ["m-0@example.com", "m-1@example.com", "m-2@example.com"]);
      assert.equal(result.messages[1].recipients, LONG);
      assert.equal(result.messages[1].ccList, fullRecipients ? LONG : SHORTENED);
      assert.equal(result.totalMatches, 3);
      assert.equal(result.truncated, undefined);
      assert.equal(rawReads, fullRecipients ? 0 : 1);
    }
  });

  it("matches hidden fifth To/Cc recipients with either output setting", async () => {
    const folder = makeFolder("Inbox", { messages: [recipientFields()] });
    const h = makeHarness({ roots: [folder] });
    for (const query of ["to:e@x.example", "cc:e@x.example"]) {
      for (const fullRecipients of [false, true]) {
        const rows = await h.search({ query, fullRecipients });
        assert.equal(rows.length, 1);
        assert.equal(rows[0].recipients, fullRecipients ? LONG : SHORTENED);
        assert.equal(rows[0].ccList, fullRecipients ? LONG : SHORTENED);
      }
      assert.equal((await h.search({ query, countOnly: true })).count, 1);
    }
  });

  it("preserves dedup locations and account restrictions in capped and full modes", async () => {
    const first = makeFolder("Inbox", { messages: [{ ...recipientFields(), messageId: "duplicate@example.com" }] });
    const second = makeFolder("Archive", { messages: [{ ...recipientFields(), messageId: "duplicate@example.com" }] });
    const privateFolder = makeFolder("Private", { account: "private", messages: [recipientFields()] });
    for (const fullRecipients of [false, true]) {
      const h = makeHarness({ roots: [first, second, privateFolder] });
      h.allowedAccounts.delete("private");
      const result = await h.search({ folderPath: undefined, offset: 0, fullRecipients });
      assert.equal(result.totalMatches, 1);
      assert.equal(result.messages.length, 1);
      assert.equal(result.messages[0].recipients, fullRecipients ? LONG : SHORTENED);
      assert.deepEqual(result.messages[0].dupLocations, [second.URI]);
      assert.doesNotMatch(JSON.stringify(result), /imap:\/\/private/);
    }
  });
});

describe("searchMessages production budget, mutations and access", () => {
  for (const mode of ["array", "page", "count"]) {
    it(`preserves the ${mode} response contract when time-limited`, async () => {
      const h = makeHarness({ roots: [makeFolder("Archive", { count: 700 })], onYield(runtime) { runtime.advance(SEARCH_BUDGET_MS); } });
      const result = await h.search({ maxResults: 2, ...(mode === "page" ? { offset: 999 } : {}), ...(mode === "count" ? { countOnly: true } : {}) });
      if (mode === "array") {
        assert.ok(Array.isArray(result));
        assert.equal(result.length, 2);
        assert.deepEqual(Object.keys(result), ["0", "1"]);
        return;
      }
      assert.equal(result.truncated, true);
      assert.match(result.message, /20-second.*partial/);
      // Collection exhausted the budget, so no candidates can be revalidated.
      if (mode === "count") assert.equal(result.count, 0);
      else {
        assert.equal(result.hasMore, false);
        assert.equal(result.totalMatches, VALIDATION_CHUNK_SIZE);
        assert.equal(result.messages.length, 0);
      }
    });
  }

  it("terminates pagination through time-limited header results independently of truncation", async () => {
    const h = makeHarness({ roots: [makeFolder("Archive", { count: 700 })], onYield(runtime) { runtime.advance(SEARCH_BUDGET_MS); } });
    let offset = 0;
    let pages = 0;
    let result;
    do {
      result = await h.search({ offset, maxResults: 100, sortOrder: "asc" });
      assert.equal(result.truncated, true);
      assert.equal(result.totalMatches, VALIDATION_CHUNK_SIZE);
      assert.equal(result.hasMore, offset + result.messages.length < result.totalMatches);
      offset += result.messages.length;
      assert.ok(++pages <= 3, "Pagination must stop at the collected total");
    } while (result.hasMore);
    assert.equal(offset, VALIDATION_CHUNK_SIZE);
    assert.equal(pages, 3);
    const beyond = await h.search({ offset, maxResults: 100 });
    assert.deepEqual(beyond.messages, []);
    assert.equal(beyond.hasMore, false);
    assert.equal(beyond.truncated, true);
  });

  it("checks the deadline within a chunk, including nonmatches", async () => {
    const folder = makeFolder("Slow", { count: 200 });
    const h = makeHarness({ roots: [folder] });
    folder.hooks.header = () => h.advance(2000);
    const result = await h.search({ query: "never matches", countOnly: true });
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.headerReads, 10);
  });

  it("reports a native key snapshot that consumed the budget before scanning headers", async () => {
    const folder = makeFolder("Slow", { count: 20 });
    const h = makeHarness({ roots: [folder] });
    folder.hooks.snapshot = () => h.advance(25000);
    const result = await h.search({ countOnly: true });
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.headerReads, 0);
  });

  it("continues past removed or failing keys and marks incomplete results", async () => {
    const folder = makeFolder("Archive", { count: 300 });
    folder.hooks.header = key => { if (key === 270) throw new Error("Unreadable header"); };
    const h = makeHarness({ roots: [folder], onYield() { folder.headers.delete(251); } });
    const result = await h.search({ offset: 0, maxResults: 200 });
    assert.equal(result.totalMatches, 298);
    assert.equal(result.truncated, true);
    assert.equal(result.messages[0].id, "m-299@example.com");
    assert.ok(result.messages.every(row => !["m-250@example.com", "m-269@example.com"].includes(row.id)));
  });

  it("does not hydrate a key reused for a different message during a yield", async () => {
    const folder = makeFolder("Archive", { count: 251 });
    const h = makeHarness({ roots: [folder], onYield() { folder.headers.get(1).messageId = "replacement@example.com"; } });
    const result = await h.search({ offset: 0, maxResults: 1, sortOrder: "asc" });
    assert.equal(result.truncated, true);
    assert.deepEqual(result.messages, []);
    assert.equal(result.hasMore, false, "An empty page must not keep the caller's loop running");
  });

  it("continues into sibling folders after a database failure", async () => {
    const broken = makeFolder("Broken", { count: 1 });
    broken.hooks.database = () => { throw new Error("Database unavailable"); };
    const inbox = makeFolder("Inbox", { count: 1 });
    const root = makeFolder("Root", { isServer: true, children: [broken, inbox] });
    const h = makeHarness({ roots: [root] });
    const result = await h.search({ offset: 0 });
    assert.equal(result.truncated, true);
    assert.deepEqual(result.messages.map(row => row.folderPath), [inbox.URI]);
  });

  for (const countOnly of [false, true]) {
    it(`rechecks revoked accounts before returning ${countOnly ? "counts" : "messages and duplicate locations"}`, async () => {
      const revoked = makeFolder("Private", { account: "private", count: 2 });
      const safe = makeFolder("Safe", { account: "safe", count: 1 });
      const h = makeHarness({ roots: [revoked, safe], onYield(runtime) { runtime.allowedAccounts.delete("private"); } });
      const result = await h.search({ folderPath: null, offset: 0, countOnly });
      assert.equal(result.truncated, true);
      if (countOnly) assert.equal(result.count, 1);
      else {
        assert.equal(result.messages.length, 1);
        assert.equal(result.messages[0].folderPath, safe.URI);
        assert.equal(result.messages[0].dupLocations, undefined);
        assert.ok(!JSON.stringify(result).includes(revoked.URI));
      }
    });
  }

  it("stops the current folder when its account is revoked during a chunk yield", async () => {
    const folder = makeFolder("Private", { count: 500 });
    const h = makeHarness({ roots: [folder], onYield(runtime) { runtime.allowedAccounts.clear(); } });
    const result = await h.search({ countOnly: true });
    assert.equal(result.truncated, true);
    assert.equal(result.count, 0);
    assert.equal(folder.stats.headerReads, VALIDATION_CHUNK_SIZE);
  });

  it("denies an inaccessible explicit folder before refresh or database access", async () => {
    const folder = makeFolder("Private", { count: 1 });
    const h = makeHarness({ roots: [folder] });
    h.allowedAccounts.clear();
    assert.match((await h.search()).error, /Account not accessible/);
    assert.equal(folder.stats.databaseReads, 0);
    assert.equal(folder.stats.refreshes, 0);
  });

  it("preserves IMAP refresh for unscoped recursive searches and honors includeSubfolders", async () => {
    const child = makeFolder("Nested", { count: 1 });
    const inbox = makeFolder("Inbox", { count: 1, children: [child] });
    const root = makeFolder("Root", { isServer: true, children: [inbox] });
    const h = makeHarness({ roots: [root] });
    await h.search({ folderPath: null });
    for (const folder of [root, inbox, child]) assert.equal(folder.stats.refreshes, 1);
    await h.search({ folderPath: inbox.URI, includeSubfolders: false });
    assert.equal(inbox.stats.refreshes, 1, "the scoped call suppresses a second refresh after confirmation");
    assert.equal(child.stats.refreshes, 1);
  });

  it("keeps final untrusted-text sanitization while preserving identifiers", async () => {
    const folder = makeFolder("In\u200bbox", { messages: [{ messageId: "id\u200b@example.com", mime2DecodedSubject: "Hello\u200bthere", properties: { preview: "A\u202eB" } }] });
    const h = makeHarness({ roots: [folder] });
    const [row] = await h.search();
    assert.equal(row.subject, "Hellothere");
    assert.equal(row.preview, "AB");
    assert.equal(row.folder, "Inbox");
    assert.equal(row.folderPath, folder.URI);
    assert.equal(row.id, "id\u200b@example.com");
  });
});

describe("searchMessages cooperative count finalization", () => {
  function collectedRows(folder) {
    return Array.from(folder.headers.values(), header => ({
      id: header.messageId, folderPath: folder.URI, _messageKey: header.messageKey, _dateTs: header.date,
    }));
  }

  it("yields while rechecking, reacquiring each chunk's database without hydrating content", async () => {
    const folder = makeFolder("Large", { count: 751, legacy: true });
    const h = makeHarness({ roots: [folder] });
    assert.deepEqual(await h.finishCount(collectedRows(folder)), { count: 751 });
    assert.equal(h.yields, 3);
    assert.equal(folder.stats.databaseReads, 4);
    assert.equal(folder.stats.headerReads, 751);
    assert.equal(folder.stats.contentReads, 0);
    assert.equal(folder.stats.propertyReads, 0);
    assert.equal(folder.stats.snapshots, 0, "recheck only the collected candidate keys");
  });

  it("refuses to publish a count when the tool is disabled during validation", async () => {
    const folder = makeFolder("Inbox", { count: VALIDATION_CHUNK_SIZE + 1 });
    const h = makeHarness({ roots: [folder], onYield: harness => harness.disabledTools.add("searchMessages") });
    const result = await h.finishCount(collectedRows(folder));
    assert.deepEqual(result, { error: "Tool 'searchMessages' is disabled in extension options" });
    assert.equal(folder.stats.headerReads, VALIDATION_CHUNK_SIZE, "no more keys read after revocation");
  });

  it("rejects deleted, expunged, reused and unreadable keys after a validation yield", async () => {
    const folder = makeFolder("Changing", { count: 751 });
    const h = makeHarness({ roots: [folder], onYield() {
      folder.headers.delete(251);
      folder.headers.get(252).flags = EXPUNGED;
      folder.headers.get(253).messageId = "new-message@example.com";
    } });
    folder.hooks.header = key => { if (key === 254) throw new Error("Unreadable row"); };
    const result = await h.finishCount(collectedRows(folder));
    assert.equal(result.count, 747);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.databaseReads, 4);
  });

  it("does not reopen a failing database for every candidate and continues to another folder", async () => {
    const broken = makeFolder("Broken", { count: 300 });
    const safe = makeFolder("Safe", { messages: [{ messageId: "safe@example.com" }] });
    const h = makeHarness({ roots: [broken, safe] });
    broken.hooks.database = () => { throw new Error("Database unavailable"); };
    const result = await h.finishCount([...collectedRows(broken), ...collectedRows(safe)]);
    assert.equal(result.count, 1);
    assert.equal(result.truncated, true);
    assert.equal(broken.stats.databaseReads, 2);
    assert.equal(broken.stats.headerReads, 0);
  });

  it("stops within a validation chunk when native header reads consume the deadline", async () => {
    const folder = makeFolder("Slow", { count: 100 });
    const h = makeHarness({ roots: [folder] });
    folder.hooks.header = () => h.advance(HEADER_READ_MS);
    const result = await h.finishCount(collectedRows(folder));
    assert.equal(result.count, SEARCH_BUDGET_MS / HEADER_READ_MS);
    assert.equal(result.truncated, true);
    assert.match(result.message, /20-second.*partial/);
    assert.equal(h.clock.now, SEARCH_BUDGET_MS);
    assert.equal(folder.stats.headerReads, result.count);
  });

  it("keeps only previously validated rows when the budget expires during a yield", async () => {
    const folder = makeFolder("Large", { count: 751 });
    const h = makeHarness({ roots: [folder], onYield(runtime) { runtime.advance(SEARCH_BUDGET_MS); } });
    const result = await h.finishCount(collectedRows(folder));
    assert.equal(result.count, VALIDATION_CHUNK_SIZE);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.headerReads, VALIDATION_CHUNK_SIZE);
    assert.equal(folder.stats.databaseReads, 1);
  });

  it("does no database work if validation starts after the deadline", async () => {
    const h = makeHarness();
    let lookups = 0;
    h.runtime.MailServices.folderLookup.getFolderForURL = uri => { lookups++; return h.folders.get(uri); };
    const result = await h.finishCount(collectedRows(h.roots[0]), { deadline: 0 });
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(lookups, 0);
    assert.equal(h.roots[0].stats.databaseReads, 0);
  });

  it("checks the deadline again after opening a native database", async () => {
    const h = makeHarness();
    h.roots[0].hooks.database = () => h.advance(SEARCH_BUDGET_MS);
    const result = await h.finishCount(collectedRows(h.roots[0]));
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.roots[0].stats.databaseReads, 1);
    assert.equal(h.roots[0].stats.headerReads, 0);
  });

  it("does not open a database when resolving its access used the remaining budget", async () => {
    const h = makeHarness();
    let lookups = 0;
    h.runtime.MailServices.folderLookup.getFolderForURL = uri => {
      // Initial filtering precedes the validation chunk's fresh access lookup.
      if (++lookups === 2) h.advance(SEARCH_BUDGET_MS);
      return h.folders.get(uri);
    };
    const result = await h.finishCount(collectedRows(h.roots[0]));
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.roots[0].stats.databaseReads, 0);
    assert.equal(h.roots[0].stats.headerReads, 0);
  });

  for (const revoke of [false, true]) it(`finalizes many folders without post-deadline lookups (revoke=${revoke})`, async () => {
    const roots = Array.from({ length: VALIDATION_CHUNK_SIZE + 1 }, (_, index) =>
      makeFolder(`Folder-${index}`, { messages: [{ messageId: `unique-${index}@example.com` }] }));
    const h = makeHarness({ roots, onYield(runtime) {
      if (revoke) runtime.allowedAccounts.clear();
      runtime.advance(SEARCH_BUDGET_MS);
    } });
    let lookupsAfterDeadline = 0;
    h.runtime.MailServices.folderLookup.getFolderForURL = uri => {
      if (h.clock.now >= SEARCH_BUDGET_MS) {
        lookupsAfterDeadline++;
        h.advance(UPDATE_MS);
      }
      return h.folders.get(uri);
    };
    const result = await h.finishCount(roots.flatMap(collectedRows));
    assert.equal(result.count, revoke ? 0 : VALIDATION_CHUNK_SIZE);
    assert.equal(result.truncated, true);
    assert.equal(lookupsAfterDeadline, 0);
    assert.equal(h.clock.now, SEARCH_BUDGET_MS);
  });

  it("removes earlier contributions from an account revoked during validation", async () => {
    const privateFolder = makeFolder("Private", { account: "private", count: 300 });
    const safe = makeFolder("Safe", { account: "safe", messages: [{ messageId: "safe@example.com" }] });
    const h = makeHarness({ roots: [privateFolder, safe], onYield(runtime) { runtime.allowedAccounts.delete("private"); } });
    const result = await h.finishCount([...collectedRows(privateFolder), ...collectedRows(safe)]);
    assert.equal(result.count, 1);
    assert.equal(result.truncated, true);
    assert.equal(privateFolder.stats.headerReads, VALIDATION_CHUNK_SIZE);
    assert.equal(privateFolder.stats.databaseReads, 1, "no database is opened after revocation");
  });

  it("preserves unrestricted account access when the configured allow-list is empty", async () => {
    const h = makeHarness();
    h.runtime.getAllowedAccountIds = () => [];
    assert.deepEqual(await h.finishCount(collectedRows(h.roots[0])), { count: 3 });
  });

  for (const dedupByMessageId of [true, false]) it(`respects dedupByMessageId=${dedupByMessageId} before validation`, async () => {
    const first = makeFolder("First", { count: 2 });
    const second = makeFolder("Second", { count: 2 });
    const h = makeHarness({ roots: [first, second] });
    const result = await h.finishCount([...collectedRows(first), ...collectedRows(second)], { dedupByMessageId });
    assert.equal(result.count, dedupByMessageId ? 2 : 4);
    assert.equal(result.truncated, undefined);
    assert.equal(first.stats.headerReads + second.stats.headerReads, result.count);
  });

  it("does not hydrate content merely to reproduce a listing-only failure", async () => {
    const folder = makeFolder("Inbox", { count: 3 });
    folder.headers.get(2).getStringProperty = () => { throw new Error("Unreadable preview"); };
    const h = makeHarness({ roots: [folder] });
    assert.equal((await h.search({ countOnly: true, maxResults: 1 })).count, 3);
    assert.equal(folder.stats.contentReads, 0);
    const page = await h.search({ offset: 0 });
    assert.equal(page.messages.length, 2);
    assert.equal(page.totalMatches, 3);
    assert.equal(page.truncated, true);
  });
});

describe("searchMessages count handle collection during pending yields", () => {
  // The child uses fresh handles, without the ordinary harness's strong header
  // maps, and executes the same production snapshot as the other scan tests.
  const retentionSource = [
    ...["SEARCH_YIELD_EVERY", "SEARCH_TIME_BUDGET_MS", "PREF_ALLOW_ENCRYPTED_MESSAGES"].map(constant),
    snippet("// BEGIN PRIVACY PREFERENCE HELPERS", "// END PRIVACY PREFERENCE HELPERS"),
    snippet("// BEGIN SEARCH RESULT HELPERS", "// END SEARCH RESULT HELPERS"),
    snippet("function isFolderAccessible(", "function toColumnarTable("),
  ].join("\n");

  for (const scenario of ["single-folder", "many-folders"]) {
    it(`collects count databases and headers before resuming ${scenario}`, () => {
      const child = spawnSync(process.execPath, [
        "--expose-gc", path.resolve(__dirname, "helpers/search-count-retention.cjs"), scenario,
      ], { input: retentionSource, encoding: "utf8", timeout: 15000 });
      assert.ifError(child.error);
      assert.equal(child.signal, null, child.stderr);
      assert.equal(child.status, 0, child.stderr);
      // An unfinished async child can exit successfully without doing its work.
      assert.deepEqual(JSON.parse(child.stdout), { scenario, checkedYields: 3, ok: true });
    });
  }
});

describe("searchMessages production Gloda collection", () => {
  for (const offset of [undefined, null]) {
    it(`keeps plain arrays without completeness fields when offset is ${offset}`, async () => {
      const folder = makeFolder("Archive", { count: 2 });
      const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
      const h = makeHarness({ roots: [folder], glodaItems, glodaLimit: 2 });
      const result = await h.runtime.callTool("searchMessages", { query: "body query", searchBody: true, folderPath: folder.URI, offset });
      assert.ok(Array.isArray(result));
      assert.deepEqual(Array.from(result, row => row.id), ["m-1@example.com", "m-0@example.com"]);
      assert.deepEqual(Object.keys(result), ["0", "1"]);
      assert.equal(result.truncated, undefined);
      assert.equal(result.message, undefined);
      assert.equal(result.hasMore, undefined);
    });
  }

  it("keeps an empty array when an unpaginated Gloda search times out", async () => {
    const h = makeHarness({ waitForGloda: true });
    const pending = h.search({ query: "body query", searchBody: true });
    h.advance(SEARCH_BUDGET_MS);
    h.timers[0].fire();
    assert.deepEqual(await pending, []);
  });

  it("terminates pagination through Gloda candidates while keeping truncation separate", async () => {
    const folder = makeFolder("Archive", { count: 5 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems, glodaLimit: 5 });
    const ids = [];
    let offset = 0;
    let pages = 0;
    let result;
    do {
      result = await h.search({ query: "body query", searchBody: true, offset, maxResults: 2, sortOrder: "asc" });
      assert.equal(result.truncated, true);
      assert.equal(result.totalMatches, 5);
      assert.equal(result.hasMore, offset + result.messages.length < result.totalMatches);
      ids.push(...result.messages.map(row => row.id));
      offset += result.messages.length;
      assert.ok(++pages <= 3, "Pagination must stop at the collected total");
    } while (result.hasMore);
    assert.deepEqual(ids, Array.from({ length: 5 }, (_, index) => `m-${index}@example.com`));
    for (const beyondOffset of [5, 10]) {
      const beyond = await h.search({ query: "body query", searchBody: true, offset: beyondOffset });
      assert.deepEqual(beyond.messages, []);
      assert.equal(beyond.hasMore, false);
      assert.equal(beyond.truncated, true);
    }
  });

  it("sorts and paginates beyond 10000 Gloda matches without applying a first-N cap", async () => {
    const folder = makeFolder("Archive", { count: 10003 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems });
    const page = await h.search({ query: "body query", searchBody: true, offset: 10000, sortOrder: "asc", maxResults: 5 });
    assert.equal(page.totalMatches, 10003);
    assert.equal(page.truncated, true);
    assert.equal(page.hasMore, false);
    assert.deepEqual(page.messages.map(row => row.id), ["m-10000@example.com", "m-10001@example.com", "m-10002@example.com"]);
    assert.ok(h.yields > 0);
    assert.equal(folder.stats.contentReads, 9);
    assert.equal(h.timers[0].canceled, true);
  });

  for (const countOnly of [false, true]) {
    it(`reports Gloda's retrieval ceiling before filtering ${countOnly ? "counts" : "rows"}`, async () => {
      const folder = makeFolder("Archive", { messages: [{ isRead: true }, {}, { isRead: true }] });
      const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
      const h = makeHarness({ roots: [folder], glodaItems, glodaLimit: 3 });
      const result = await h.search({ query: "body query", searchBody: true, unreadOnly: true, offset: 0, countOnly });
      assert.equal(result.truncated, true);
      assert.match(result.message, /relevance-limited candidate set/);
      if (countOnly) assert.equal(result.count, 1);
      else { assert.equal(result.messages.length, 1); assert.equal(result.hasMore, false); }
    });
  }

  it("does not claim completeness for a collection below Gloda's retrieval limit", async () => {
    const folder = makeFolder("Archive", { count: 2 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems, glodaLimit: 3 });
    const result = await h.search({ query: "body query", searchBody: true, offset: 0 });
    assert.equal(result.messages.length, 2);
    assert.equal(result.truncated, true);
    assert.equal(result.hasMore, false);
    assert.match(result.message, /completeness cannot be verified/);
  });

  it("returns partial results when Gloda never completes and detaches late callbacks", async () => {
    const h = makeHarness({ waitForGloda: true });
    const pending = h.search({ query: "body query", searchBody: true, countOnly: true });
    assert.equal(h.timers[0].delay, SEARCH_BUDGET_MS);
    h.advance(SEARCH_BUDGET_MS);
    h.timers[0].fire();
    const result = await pending;
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(h.searchers[0].listener, null);
    assert.equal(h.timers[0].canceled, true);
  });

  it("handles timeout during cooperative Gloda processing without a second completion", async () => {
    const folder = makeFolder("Archive", { count: 600 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems, onYield(runtime) { runtime.advance(SEARCH_BUDGET_MS); runtime.timers[0].fire(); } });
    const result = await h.search({ query: "body query", searchBody: true, countOnly: true });
    assert.equal(result.truncated, true);
    assert.equal(result.count, 0, "the expired budget leaves no time to revalidate Gloda candidates");
    assert.equal(h.timers[0].canceled, true);
  });

  it("filters access again after Gloda processing yields", async () => {
    const folder = makeFolder("Private", { count: 300 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems, onYield(runtime) { runtime.allowedAccounts.clear(); } });
    const result = await h.search({ query: "body query", searchBody: true, offset: 0 });
    assert.equal(result.truncated, true);
    assert.deepEqual(result.messages, []);
  });

  it("bounds asynchronous Gloda count validation and ignores late completion callbacks", async () => {
    const folder = makeFolder("Archive", { count: 600 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    let lateListener;
    const h = makeHarness({ roots: [folder], glodaItems, onYield(runtime) {
      if (folder.stats.headerReads > 0) {
        assert.equal(runtime.searchers[0].listener, null);
        runtime.advance(SEARCH_BUDGET_MS);
        runtime.timers[0].fire();
        lateListener.onQueryCompleted({ items: glodaItems });
      }
    } });
    const pending = h.search({ query: "body", searchBody: true, countOnly: true });
    lateListener = h.searchers[0].listener;
    const result = await pending;
    assert.equal(result.count, VALIDATION_CHUNK_SIZE);
    assert.equal(result.truncated, true);
    assert.equal(folder.stats.headerReads, VALIDATION_CHUNK_SIZE);
    assert.equal(h.timers[0].canceled, true);
  });

  it("handles rejected asynchronous finalization after detaching Gloda's listener", async () => {
    const folder = makeFolder("Archive", { count: 300 });
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems });
    const dispatch = h.runtime.Services.tm.dispatchToMainThread;
    h.runtime.Services.tm.dispatchToMainThread = callback => {
      if (folder.stats.headerReads > 0) throw new Error("Cannot schedule validation");
      dispatch(callback);
    };
    const result = await h.search({ query: "body", searchBody: true, countOnly: true });
    assert.match(result.error, /Cannot schedule validation/);
    assert.equal(h.searchers[0].listener, null);
    assert.equal(h.timers[0].canceled, true);
  });
});

describe("searchMessages protects subjects of encrypted mail", () => {
  const ENCRYPTED_RAW = "Subject: =?utf-8?q?Encrypted_Message?=\r\nContent-Type: multipart/encrypted; boundary=b\r\n\r\n--b--\r\n";
  const protectedRow = (subject) => ({
    mime2DecodedSubject: subject, flags: OFFLINE, getUint32Property: name => (name === "enigmail" ? DECRYPTION_OKAY : 0),
  });

  function makeProtectedFolder(rows) {
    const folder = makeFolder("Private", { messages: rows });
    folder.rawReads = 0;
    folder.getMsgInputStream = () => {
      folder.rawReads++;
      let offset = 0;
      return {
        available: () => ENCRYPTED_RAW.length - offset,
        read(count) { const chunk = ENCRYPTED_RAW.slice(offset, offset + count); offset += chunk.length; return chunk; },
        close() {},
      };
    };
    return folder;
  }

  it("returns the transmitted subject without a preview and leaves other rows unchanged", async () => {
    const folder = makeProtectedFolder([protectedRow("Secret plans"), { mime2DecodedSubject: "Lunch" }]);
    const h = makeHarness({ roots: [folder] });
    const page = await h.search({ offset: 0, sortOrder: "asc" });
    assert.equal(page.messages[0].subject, "Encrypted Message");
    assert.equal(page.messages[0].preview, undefined);
    assert.equal(page.messages[0].encryptedContentWithheld, true);
    assert.equal(page.messages[1].subject, "Lunch");
    assert.equal(page.messages[1].preview, "A preview");
    assert.equal(page.messages[1].encryptedContentWithheld, undefined);
    assert.doesNotMatch(JSON.stringify(page), /Secret plans/);
    assert.equal(folder.rawReads, 1);
  });

  it("preserves subject privacy while shortening or returning full recipient fields", async () => {
    const recipients = "a@x.example, b@x.example, c@x.example, d@x.example";
    for (const fullRecipients of [false, true]) {
      const folder = makeProtectedFolder([{
        ...protectedRow("Secret plans"), recipients, mime2DecodedRecipients: recipients, ccList: recipients,
      }]);
      const result = await makeHarness({ roots: [folder] }).search({ offset: 0, fullRecipients });
      const [row] = result.messages;
      assert.equal(row.recipients, fullRecipients ? recipients : "a@x.example, b@x.example, c@x.example (+1 more)");
      assert.equal(row.ccList, row.recipients);
      assert.equal(row.subject, "Encrypted Message");
      assert.equal(row.preview, undefined);
      assert.equal(row.encryptedContentWithheld, true);
      assert.doesNotMatch(JSON.stringify(result), /Secret plans/);
      assert.equal(folder.rawReads, 1);
      assert.deepEqual(result.folderRefresh, CONFIRMED_REFRESH);
    }
  });

  it("does not match cached subjects or previews of encrypted mail", async () => {
    const folder = makeProtectedFolder([protectedRow("Secret plans"), { mime2DecodedSubject: "Secret lunch" }]);
    const h = makeHarness({ roots: [folder] });
    for (const query of ["secret", "subject:secret", "preview"]) {
      const result = await h.search({ query, offset: 0 });
      assert.deepEqual(result.messages.map(row => row.id), ["m-1@example.com"], query);
    }
    const byAuthor = await h.search({ query: "alice", offset: 0 });
    assert.equal(byAuthor.totalMatches, 2);
    const allowed = makeHarness({ roots: [makeProtectedFolder([protectedRow("Secret plans")])], allowEncrypted: true });
    const opted = await allowed.search({ query: "secret", offset: 0 });
    assert.equal(opted.messages[0].subject, "Secret plans");
    assert.equal(opted.messages[0].encryptedContentWithheld, undefined);
  });

  it("reads stored messages only for protected rows on the returned page", async () => {
    const folder = makeProtectedFolder(Array.from({ length: 300 }, () => protectedRow("Secret plans")));
    const h = makeHarness({ roots: [folder] });
    assert.deepEqual(await h.search({ countOnly: true }), { count: 300, folderRefresh: CONFIRMED_REFRESH });
    assert.equal(folder.rawReads, 0);
    const page = await h.search({ offset: 0, maxResults: 2 });
    assert.equal(page.messages.length, 2);
    assert.ok(page.messages.every(row => row.subject === "Encrypted Message" && row.encryptedContentWithheld === true));
    assert.equal(folder.rawReads, 2);
  });

  it("excludes encrypted mail from body-search matches unless opted in", async () => {
    for (const allowEncrypted of [false, true]) {
      const folder = makeProtectedFolder([protectedRow("Secret plans"), { mime2DecodedSubject: "Secret lunch" }]);
      const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
      const h = makeHarness({ roots: [folder], glodaItems, allowEncrypted });
      const result = await h.search({ query: "secret", searchBody: true, offset: 0, sortOrder: "asc" });
      if (allowEncrypted) {
        assert.deepEqual(result.messages.map(row => row.subject), ["Secret plans", "Secret lunch"]);
      } else {
        assert.deepEqual(result.messages.map(row => row.id), ["m-1@example.com"]);
        assert.doesNotMatch(JSON.stringify(result), /Secret plans/);
      }
      assert.equal(folder.rawReads, 0);
    }
  });

  for (const countOnly of [false, true]) it(`removes protected-text matches collected before opt-out from ${countOnly ? "counts" : "pages"}`, async () => {
    const folder = makeProtectedFolder(Array.from({ length: 300 }, () => protectedRow("Secret plans")));
    const h = makeHarness({ roots: [folder], allowEncrypted: true, onYield(runtime) { runtime.setAllowEncrypted(false); } });
    const result = await h.search({ query: "secret", countOnly, offset: 0 });
    assert.equal(result.truncated, true);
    if (countOnly) assert.equal(result.count, 0);
    else {
      assert.deepEqual(result.messages, []);
      assert.equal(result.totalMatches, 0);
    }
    assert.equal(folder.rawReads, 0);
  });

  for (const query of ["subject:secret", "alice secret", "preview"]) it(`removes earlier validated protected-text matches after opt-out (${query})`, async () => {
    const size = 300;
    const folder = makeProtectedFolder(Array.from({ length: size }, () => protectedRow("Secret plans")));
    const h = makeHarness({ roots: [folder], allowEncrypted: true, onYield(runtime) {
      if (folder.stats.headerReads > size) runtime.setAllowEncrypted(false);
    } });
    const result = await h.search({ query, countOnly: true });
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(folder.rawReads, 0);
    assert.equal(folder.stats.headerReads, size + VALIDATION_CHUNK_SIZE, "no more protected candidates are read after opt-out");
  });

  for (const query of ["", "alice", "from:alice"]) it(`preserves permitted metadata counts through opt-out (query ${JSON.stringify(query)})`, async () => {
    const size = 300;
    const folder = makeProtectedFolder(Array.from({ length: size }, () => protectedRow("Secret plans")));
    const h = makeHarness({ roots: [folder], allowEncrypted: true, onYield(runtime) { runtime.setAllowEncrypted(false); } });
    const result = await h.search({ query, countOnly: true });
    assert.equal(result.count, size);
    assert.equal(result.truncated, undefined);
    assert.equal(folder.rawReads, 0);
    if (!query) {
      assert.equal(folder.stats.contentReads, 0);
      assert.equal(folder.stats.propertyReads, 0);
    }
  });

  for (const phase of ["collection", "validation"]) it(`rechecks encrypted-content permission during Gloda ${phase}`, async () => {
    const folder = makeProtectedFolder(Array.from({ length: 300 }, () => protectedRow("Secret plans")));
    const glodaItems = Array.from(folder.headers.values(), folderMessage => ({ folderMessage }));
    const h = makeHarness({ roots: [folder], glodaItems, allowEncrypted: true, onYield(runtime) {
      if (phase === "collection" || folder.stats.headerReads > 0) runtime.setAllowEncrypted(false);
    } });
    const result = await h.search({ query: "secret", searchBody: true, countOnly: true });
    assert.equal(result.count, 0);
    assert.equal(result.truncated, true);
    assert.equal(folder.rawReads, 0);
    assert.equal(folder.stats.contentReads, 0);
  });
});

describe("indexed Message-ID search", () => {
  const ID = "Case%2b+Still@Example.org";
  const ENCODED_ID = encodeURIComponent(`<${ID}>`);

  it("preserves case and literal escapes, uses only indexes, and paginates deduplicated locations", async () => {
    const allMail = makeFolder("All Mail", { messages: [{ messageId: ID, date: 3_000_000 }] });
    allMail.flags = FOLDER_FLAGS.AllMail;
    const inbox = makeFolder("Inbox", { messages: [{ messageId: ID, date: 2_000_000 }] });
    inbox.flags = FOLDER_FLAGS.Inbox;
    const ordinary = makeFolder("Project", { messages: [{ messageId: ID }] });
    const expunged = makeFolder("Expunged", { messages: [{ messageId: ID, flags: EXPUNGED }] });
    const root = makeFolder("Root", { isServer: true, children: [allMail, ordinary, inbox, expunged] });
    const h = makeHarness({ roots: [root] });

    for (const query of [`mid:${ID}`, `MessageID:<${ID}>`, `mid:${ENCODED_ID}`]) {
      const first = await h.search({ query, offset: 0 });
      assert.equal(first.totalMatches, 1, query);
      assert.equal(first.messages[0].id, ID);
      assert.equal(first.messages[0].folderPath, inbox.URI);
      assert.deepEqual(first.messages[0].dupLocations, [ordinary.URI, allMail.URI]);
    }
    const project = await h.search({ query: `mid:${ID}`, folderPath: ordinary.URI, includeSubfolders: false });
    assert.equal(project[0].folderPath, ordinary.URI);
    assert.deepEqual(await h.search({ query: `mid:${ID.toLowerCase()}` }), []);
    assert.deepEqual(await h.search({ query: `mid:${ID}`, countOnly: true }), { count: 1 });
    const all = await h.search({ query: `mid:${ID}`, dedupByMessageId: false, maxResults: 1, offset: 1 });
    assert.equal(all.messages[0].folderPath, inbox.URI);
    assert.equal(all.totalMatches, 3);
    assert.equal(all.hasMore, true);
    for (const folder of [root, ...root.subFolders]) {
      assert.equal(folder.stats.snapshots, 0);
      assert.equal(folder.stats.refreshes, 0);
    }
    assert.equal(root.stats.databaseReads, 0);
    assert.ok(h.yields > 0);
  });

  it("rejects malformed, URI and control operands and disallows body searches before opening a folder", async () => {
    const h = makeHarness();
    for (const invalid of ["", "no-domain", "mid://user@example.org", "imap-message://user@example.org",
      "x @example.org", "x@example.org ", " x@example.org", "x\u0000@example.org", "x%2500%2540example.org",
      "x%00%40example.org", "x%20%40example.org"]) {
      assert.match((await h.search({ query: `mid:${invalid}` })).error, /expected an RFC Message-ID/i, invalid);
    }
    assert.match((await h.search({ query: `messageid:${ID}`, searchBody: true })).error, /cannot be combined with searchBody/);
    assert.equal(h.roots[0].stats.databaseReads, 0);
    assert.equal(h.searchers.length, 0);
  });

  it("rechecks access to earlier hits and withholds cached encrypted subjects", async () => {
    const encrypted = {
      messageId: ID, mime2DecodedSubject: "Secret subject",
      getUint32Property: () => DECRYPTION_OKAY,
    };
    const first = makeFolder("A", { messages: [encrypted] });
    const other = makeFolder("B", { account: "account2", messages: [encrypted] });
    const h = makeHarness({ roots: [first, other], onYield: harness => harness.allowedAccounts.delete(first.account) });
    const hit = await h.search({ query: `mid:${ID}`, folderPath: undefined, offset: 0 });
    assert.equal(hit.totalMatches, 1);
    assert.equal(hit.messages[0].folderPath, other.URI);
    assert.equal(hit.messages[0].dupLocations, undefined);
    assert.equal(hit.messages[0].encryptedContentWithheld, true);
    assert.equal(hit.messages[0].preview, undefined);
    assert.doesNotMatch(JSON.stringify(hit), /Secret subject/);
  });

  it("refuses to return earlier hits after Tool Access is revoked between folders", async () => {
    const first = makeFolder("First", { messages: [{ messageId: ID }] });
    const other = makeFolder("Other", { account: "account2" });
    const h = makeHarness({ roots: [first, other], onYield: harness => harness.disabledTools.add("searchMessages") });
    const result = await h.search({ query: `mid:${ID}`, folderPath: undefined, offset: 0 });
    assert.deepEqual(result, { error: "Tool 'searchMessages' is disabled in extension options" });
    assert.equal(first.stats.contentReads, 0);
  });

  it("marks an index failure truncated and a clean miss complete", async () => {
    const folder = makeFolder("Inbox");
    const h = makeHarness({ roots: [folder] });
    const args = { query: `mid:${ID}`, offset: 0 };
    assert.equal((await h.search(args)).truncated, undefined);
    folder.hooks.direct = () => { throw new Error("Index unreadable"); };
    const result = await h.search(args);
    assert.equal(result.truncated, true);
    assert.deepEqual(result.messages, []);
    assert.deepEqual(await h.search({ ...args, countOnly: true }), {
      count: 0, truncated: true, message: result.message,
    });
    assert.equal(folder.stats.snapshots, 0);
  });

  it("honors the search deadline between folders", async () => {
    const inbox = makeFolder("Inbox", { messages: [{ messageId: ID }] });
    const root = makeFolder("Root", { isServer: true, children: [inbox] });
    const h = makeHarness({ roots: [root], onYield: harness => harness.advance(SEARCH_BUDGET_MS) });
    const page = await h.search({ query: `mid:${ID}`, offset: 0 });
    assert.equal(page.truncated, true);
    assert.deepEqual(page.messages, []);
    assert.equal(inbox.stats.databaseReads, 0);
  });
});

describe("exact parsed address search", () => {
  it("matches a quoted local part and excludes the same text in a display name", async () => {
    const mailbox = '"a b"@example.org';
    const spoof = '=?UTF-8?Q?=22a_b=22=40example.org?= <someone@example.net>';
    const folder = makeFolder("Inbox", { messages: [
      { author: 'Owner <"A B"@example.org>' },
      { author: spoof, mime2DecodedAuthor: `${mailbox} <someone@example.net>` },
      { author: "a@example.org", mime2DecodedAuthor: "a@example.org" },
    ] });
    const h = makeHarness({ roots: [folder] });
    for (const operand of [mailbox, `mailto:${mailbox}`]) {
      const rows = await h.search({ query: `from:${operand}` });
      assert.deepEqual(rows.map(row => row.id), ["m-0@example.com"]);
    }
    const redundantQuotes = await h.search({ query: 'from:"a"@example.org' });
    assert.deepEqual(redundantQuotes.map(row => row.id), ["m-2@example.com"]);
  });

  for (const [operator, field, decodedField] of [
    ["from", "author", "mime2DecodedAuthor"],
    ["to", "recipients", "mime2DecodedRecipients"],
    ["cc", "ccList", "ccList"],
  ]) {
    it(`compares ${operator}: to parsed addresses and preserves partial matching`, async () => {
      const spoofingName = "=?UTF-8?Q?ann=40example.com?= <evil@example.org>";
      const real = "=?UTF-8?Q?Ann_=C5=BB=C3=B3=C5=82=C4=87?= <ANN@example.com>";
      const folder = makeFolder("Inbox", { messages: [
        { [field]: real, [decodedField]: decodedField === field ? real : "Ann Żółć <ANN@example.com>" },
        { [field]: "Jo Ann <joann@example.com>", [decodedField]: "Jo Ann <joann@example.com>" },
        { [field]: spoofingName, [decodedField]: decodedField === field ? spoofingName : "ann@example.com <evil@example.org>" },
      ] });
      const h = makeHarness({ roots: [folder] });
      for (const operand of ["ANN@EXAMPLE.COM", "mailto:ann@example.com"]) {
        const rows = await h.search({ query: `${operator}:${operand}` });
        assert.deepEqual(rows.map(row => row.id), ["m-0@example.com"]);
      }
      const partial = await h.search({ query: `${operator}:jo ann` });
      assert.deepEqual(partial.map(row => row.id), ["m-1@example.com"]);
      const domains = await h.search({ query: `${operator}:example.com` });
      assert.ok(domains.some(row => row.id === "m-1@example.com"));
    });
  }
});

describe("folder-scoped message lookups and threads", () => {
  async function thread(h, folder, args = {}) {
    const pending = h.runtime.callTool("searchByThread", { messageId: "<m-0@example.com>", folderPath: folder.URI, ...args });
    await h.clock.flush();
    return JSON.parse(JSON.stringify(await pending));
  }
  it("snapshots native members of thread zero and hydrates a capped page including the anchor", async () => {
    const folder = makeFolder("Inbox", { messages: [
      { threadId: 0 }, { threadId: 0 }, { threadId: 0, flags: EXPUNGED }, { threadId: 9 },
    ] });
    folder.hooks.thread = () => ({ numChildren: 3, getChildKeyAt: index => index + 1 });
    const h = makeHarness({ roots: [folder] });
    const result = await thread(h, folder);
    assert.equal(result.threadId, 0);
    assert.deepEqual(result.thread.map(row => row.id), ["m-1@example.com", "m-0@example.com"]);
    assert.equal(result.total, 2);
    assert.equal(result.truncated, false);
    const capped = await thread(h, folder, { maxResults: 1 });
    assert.deepEqual(capped.thread.map(row => row.id), ["m-0@example.com"]);
    assert.equal(capped.truncated, true);
    assert.equal(capped.notScanned, undefined);
    assert.equal(folder.stats.snapshots, 0);
  });

  it("cooperatively finds an unindexed anchor and scans members when the thread object is unavailable", async () => {
    const folder = makeFolder("Archive", { count: VALIDATION_CHUNK_SIZE + 2 });
    const last = folder.headers.get(VALIDATION_CHUNK_SIZE + 2);
    last.threadId = 0;
    last.getUint32Property = () => DECRYPTION_OKAY;
    folder.hooks.direct = () => null;
    const h = makeHarness({ roots: [folder] });
    const result = await thread(h, folder, { messageId: `<${last.messageId}>` });
    assert.equal(result.anchorId, last.messageId);
    assert.equal(result.threadId, 0);
    assert.deepEqual(result.thread.map(row => row.id), [last.messageId, "m-0@example.com"]);
    assert.equal(result.thread[0].encryptedContentWithheld, true);
    assert.equal(folder.stats.snapshots, 2);
    assert.ok(h.yields >= 2);
  });

  it("does not return a thread after the anchor key is reused during a yield", async () => {
    const folder = makeFolder("Inbox", { count: VALIDATION_CHUNK_SIZE + 1 });
    const h = makeHarness({ roots: [folder], onYield() { folder.headers.get(1).messageId = "reused@example.com"; } });
    assert.match((await thread(h, folder)).error, /anchor changed/);
  });

  it("reports an incomplete message lookup and revalidates resolved keys without scanning", async () => {
    const folder = makeFolder("Inbox", { count: VALIDATION_CHUNK_SIZE + 1 });
    const h = makeHarness({ roots: [folder], onYield: harness => harness.advance(SEARCH_BUDGET_MS) });
    const found = await h.runtime.findMessage("<m-0@example.com>", folder.URI);
    assert.equal(found.msgHdr.messageKey, 1);
    const lookups = folder.stats.idLookups;
    folder.headers.get(1).messageId = "reused@example.com";
    assert.match(h.runtime.getMessageReadAccessError("getMessage", found.location), /Message not found/);
    assert.equal(folder.stats.idLookups, lookups);
    assert.equal(folder.stats.snapshots, 0);

    const unavailable = h.runtime.findMessage("missing@example.org", folder.URI);
    await h.clock.flush();
    const result = await unavailable;
    assert.equal(result.notScanned, true);
    assert.match(result.error, /time budget/);
  });
});

describe("getUnsubscribeInfo stored outer headers", () => {
  const ID = "unsubscribe@example.org";
  const TARGET = "https://sender.example.org/unsub";
  const HEADER_LIMIT = 16 * 1024;
  const LIST_HEADER = "List-Unsubscribe: ";
  const POST_HEADER = "List-Unsubscribe-Post: List-Unsubscribe=One-Click";
  const BODY = "\r\n\r\nText body\r\n";
  const TRUNCATED = /first 16 KiB/;

  function storedFolder(raw, flags = OFFLINE) {
    const folder = makeFolder("Inbox", { messages: [{ messageId: ID, flags }] });
    const calls = { local: 0, legacy: 0, closed: 0, bytes: 0 };
    function stream() {
      let at = 0;
      return {
        available: () => raw.length - at,
        read(count) {
          const chunk = raw.slice(at, at + count);
          at += chunk.length;
          calls.bytes += chunk.length;
          return chunk;
        },
        close() { calls.closed++; },
      };
    }
    folder.getLocalMsgStream = () => { calls.local++; return stream(); };
    folder.getMsgInputStream = () => { calls.legacy++; return stream(); };
    const h = makeHarness({ roots: [folder] });
    return { h, folder, calls, read: () => h.runtime.callTool("getUnsubscribeInfo", { messageId: `<${ID}>`, folderPath: folder.URI }) };
  }

  it("uses the bounded stored stream and skips nested and escaped comments", async () => {
    const raw = `>>From - sender: transport-envelope\r\n${LIST_HEADER}(a (b) <https://ignore.example.org>)\r\n \t(\\)) <${TARGET}>, <mailto:leave@example.org?subject=Unsubscribe>\r\n${POST_HEADER}${BODY}`;
    const { h, folder, calls, read } = storedFolder(raw);
    folder.server.type = "owl";
    const result = await read();
    assert.equal(result.id, ID);
    assert.equal(result.hasUnsubscribe, true);
    assert.deepEqual(Array.from(result.https, item => item.uri), [TARGET]);
    assert.equal(result.mailto.address, "leave@example.org");
    assert.equal(result.mailto.subject, "Unsubscribe");
    assert.equal(result.oneClick, true);
    assert.match(result.warnings[0], /sender-advertised.*does not verify.*DKIM/);
    assert.equal(result.warnings.length, 1);
    assert.deepEqual(calls, { local: 1, legacy: 0, closed: 1, bytes: raw.length });
    assert.equal(folder.stats.refreshes, 0);
    assert.equal(h.yields, 0);
  });

  it("refuses headers that cross 16 KiB and never inspects a nested body's headers", async () => {
    const raw = `Subject: ${"x".repeat(HEADER_LIMIT)}\r\n${LIST_HEADER}<${TARGET}>${BODY}`;
    const oversized = storedFolder(raw);
    assert.match((await oversized.read()).error, TRUNCATED);
    assert.equal(oversized.calls.bytes, HEADER_LIMIT);
    assert.equal(oversized.calls.closed, 1);
    const nested = storedFolder(`Content-Type: message/rfc822\r\n\r\n${LIST_HEADER}<${TARGET}>\r\n${POST_HEADER}${BODY}`);
    const result = await nested.read();
    assert.equal(result.hasUnsubscribe, false);
    assert.equal(result.oneClick, false);
  });

  it("withholds recorded-encrypted rows before opening a stream and refuses uncached remote rows", async () => {
    const raw = `${LIST_HEADER}<${TARGET}>${BODY}`;
    const encrypted = storedFolder(raw);
    encrypted.folder.headers.get(1).getUint32Property = () => DECRYPTION_OKAY;
    const result = await encrypted.read();
    assert.equal(result.encryptedContentWithheld, true);
    assert.equal(result.https, undefined);
    assert.equal(encrypted.calls.local + encrypted.calls.legacy, 0);
    encrypted.h.setAllowEncrypted(true);
    assert.equal((await encrypted.read()).hasUnsubscribe, true);

    const uncached = storedFolder(raw, 0);
    assert.match((await uncached.read()).error, /available offline/);
    assert.equal(uncached.calls.local + uncached.calls.legacy, 0);
    assert.equal(uncached.folder.stats.refreshes, 0);
  });

  it("uses the TB 128/140 stream fallback only for an unimplemented bounded stream", async () => {
    const raw = `${LIST_HEADER}<${TARGET}>${BODY}`;
    const { folder, calls, read } = storedFolder(raw);
    folder.getLocalMsgStream = () => { throw new Error("NS_ERROR_NOT_IMPLEMENTED"); };
    assert.equal((await read()).hasUnsubscribe, true);
    assert.equal(calls.legacy, 1);
    folder.getLocalMsgStream = () => { throw new Error("offline copy missing"); };
    assert.match((await read()).error, TRUNCATED);
    assert.equal(calls.legacy, 1);
  });

  it("stops a legacy stream at the known stored size or an intervening mbox separator", async () => {
    const incomplete = "Subject: short original\n";
    assert.equal(incomplete.length, 24);
    const next = `From - next record\n${LIST_HEADER}<${TARGET}>${BODY}`;
    for (const size of [{ offlineMessageSize: incomplete.length, messageSize: 100 },
      { offlineMessageSize: 0, messageSize: incomplete.length }, {}]) {
      const { folder, calls, read } = storedFolder(incomplete + next);
      delete folder.getLocalMsgStream;
      Object.assign(folder.headers.get(1), size);
      const result = await read();
      assert.match(result.error, TRUNCATED);
      assert.equal(result.https, undefined);
      assert.equal(calls.legacy, 1);
      assert.equal(calls.closed, 1);
      if (size.messageSize) assert.equal(calls.bytes, incomplete.length);
    }
    const escaped = storedFolder(`>From - original record\n${incomplete}${next}`);
    delete escaped.folder.getLocalMsgStream;
    assert.match((await escaped.read()).error, TRUNCATED);
  });

  it("rejects recipient-changing mailto fields and rebuilds the URI from validated fields", async () => {
    const address = "leave+list@example.org";
    const fieldValue = "second@example.org";
    for (const name of ["to", "cc", "bcc", "from", "reply-to", "%63C"]) {
      const { read } = storedFolder(`${LIST_HEADER}<mailto:${address}?${name}=${fieldValue}>${BODY}`);
      const result = await read();
      assert.equal(result.mailto, null, name);
      assert.equal(result.rejected[0].reason, "invalid-mailto-fields", name);
    }
    const { read } = storedFolder(`${LIST_HEADER}<mailto:${address}?ignored=discard&subject=Leave%20list&body=One%0ATwo>${BODY}`);
    const result = await read();
    assert.equal(result.mailto.address, address);
    assert.equal(result.mailto.subject, "Leave list");
    assert.equal(result.mailto.body, "One\nTwo");
    assert.equal(result.mailto.uri, "mailto:leave%2Blist@example.org?subject=Leave%20list&body=One%0ATwo");
    assert.deepEqual(Array.from(result.mailto.ignoredFields), ["ignored"]);
  });

  it("reports rejected URI entries and does not infer one-click from a duplicate POST header", async () => {
    const raw = `${LIST_HEADER}<http://example.org>, <https://127.0.0.1/unsub>, <${TARGET}>\r\n${POST_HEADER}\r\n${POST_HEADER}${BODY}`;
    const { read } = storedFolder(raw);
    const result = await read();
    assert.deepEqual(Array.from(result.https, item => item.uri), [TARGET]);
    assert.deepEqual(Array.from(result.rejected, item => item.reason), ["insecure-scheme", "not-a-public-dns-name"]);
    assert.equal(result.oneClick, false);
  });
});

describe("inboxInventory sender counts", () => {
  const DAY_MS = 86400000;
  const at = milliseconds => milliseconds * 1000;
  const mail = (author, extra = {}) => ({ author, date: at(DAY_MS), ...extra });

  async function inventory(h, args = {}) {
    const pending = h.runtime.callTool("inboxInventory", args);
    await h.clock.flush();
    return JSON.parse(JSON.stringify(await pending));
  }

  it("groups by sender domain with counts, unread totals and date range, reading no subject or preview", async () => {
    const folder = makeFolder("Archive", { messages: [
      mail("Ann <ann@example.org>", { date: at(3 * DAY_MS) }),
      mail("Bob <BOB@Example.ORG>", { date: at(DAY_MS), isRead: true }),
      mail("news@example.net", { date: 0 }),
      mail("undisclosed sender"),
      mail("gone@example.org", { flags: EXPUNGED }),
    ] });
    const result = await inventory(makeHarness({ roots: [folder] }), { folderPath: folder.URI });
    assert.deepEqual(result, {
      groupBy: "domain",
      groups: [
        { sender: "example.org", count: 2, unread: 1, oldestDate: new Date(DAY_MS).toISOString(), newestDate: new Date(3 * DAY_MS).toISOString() },
        { sender: "example.net", count: 1, unread: 1, oldestDate: null, newestDate: null },
        { sender: null, count: 1, unread: 1, oldestDate: new Date(DAY_MS).toISOString(), newestDate: new Date(DAY_MS).toISOString() },
      ],
      totalGroups: 3, totalMessages: 4, foldersScanned: 1, truncated: false,
    });
    assert.equal(folder.stats.contentReads, 0);
    assert.equal(folder.stats.propertyReads, 0);
  });

  it("groups by parsed address and reports groups beyond maxGroups without claiming lost counts", async () => {
    const folder = makeFolder("Archive", { messages: [
      mail("rare@example.org"),
      // The decoded display name contains address syntax that is not the sender.
      mail("=?UTF-8?Q?fake=40example=2Enet=2C_Ann?= <ann@example.org>"),
      mail('"Doe, Ann" <Ann@example.org>'),
    ] });
    const result = await inventory(makeHarness({ roots: [folder] }), { folderPath: folder.URI, groupBy: "address", maxGroups: 1 });
    assert.deepEqual(result.groups.map(row => [row.sender, row.count]), [["ann@example.org", 2]]);
    assert.equal(result.totalGroups, 2);
    assert.equal(result.totalMessages, 3);
    assert.equal(result.truncated, false);
  });

  it("defaults to accessible Inboxes and adds subfolders only on request", async () => {
    function makeAccount(account, sender) {
      const nested = makeFolder("INBOX/Lists", { account, messages: [mail(`list@${sender}`)] });
      const inbox = makeFolder("INBOX", { account, messages: [mail(`ann@${sender}`)], children: [nested] });
      const sent = makeFolder("Sent", { account, messages: [mail("me@example.com")] });
      const root = makeFolder("Root", { account, isServer: true, children: [inbox, sent] });
      root.getFolderWithFlags = flag => flag === FOLDER_FLAGS.Inbox ? inbox : null;
      return root;
    }
    const h = makeHarness({ roots: [makeAccount("account1", "example.org"), makeAccount("account2", "example.net")] });
    h.allowedAccounts.delete("account2");
    const inboxes = await inventory(h);
    assert.deepEqual(inboxes.groups.map(row => [row.sender, row.count]), [["example.org", 1]]);
    const nested = await inventory(h, { includeSubfolders: true });
    assert.deepEqual(nested.groups.map(row => [row.sender, row.count]), [["example.org", 2]]);
    assert.equal(nested.foldersScanned, 2);
    assert.match((await inventory(h, { folderPath: h.roots[1].URI, includeSubfolders: true })).error, /not accessible/);
  });

  it("skips folders that store no messages and refuses them as the only target", async () => {
    const virtual = Object.assign(makeFolder("Saved", { count: 2 }), { flags: FOLDER_FLAGS.Virtual });
    const container = Object.assign(makeFolder("Container", { count: 2 }), { flags: FOLDER_FLAGS.ImapNoselect });
    const archive = makeFolder("Archive", { messages: [mail("ann@example.org")] });
    const root = makeFolder("Root", { isServer: true, children: [virtual, container, archive] });
    const h = makeHarness({ roots: [root] });
    const result = await inventory(h, { folderPath: root.URI, includeSubfolders: true });
    assert.equal(result.totalMessages, 1);
    assert.equal(result.foldersScanned, 1);
    assert.equal(result.truncated, false);
    for (const folder of [root, virtual, container]) {
      assert.match((await inventory(h, { folderPath: folder.URI })).error, /stores no messages itself/);
    }
  });

  it("limits counts to daysBack", async () => {
    const folder = makeFolder("Archive", { messages: [
      mail("old@example.org", { date: at(10 * DAY_MS) }), mail("new@example.org", { date: at(19 * DAY_MS) }),
    ] });
    const h = makeHarness({ roots: [folder] });
    h.advance(20 * DAY_MS);
    const result = await inventory(h, { folderPath: folder.URI, groupBy: "address", daysBack: 2 });
    assert.deepEqual(result.groups.map(row => row.sender), ["new@example.org"]);
  });

  it("yields during large scans and marks counts cut off by the time budget", async () => {
    const folder = makeFolder("Archive", { count: 3 * VALIDATION_CHUNK_SIZE + 1 });
    const complete = makeHarness({ roots: [folder] });
    const result = await inventory(complete, { folderPath: folder.URI });
    assert.equal(result.totalMessages, 3 * VALIDATION_CHUNK_SIZE + 1);
    assert.equal(result.truncated, false);
    assert.equal(complete.yields, 3);

    const slow = makeHarness({ roots: [folder], onYield: h => h.advance(SEARCH_BUDGET_MS) });
    const partial = await inventory(slow, { folderPath: folder.URI });
    assert.equal(partial.totalMessages, VALIDATION_CHUNK_SIZE);
    assert.equal(partial.truncated, true);
    assert.match(partial.message, /20-second time budget/);
    assert.doesNotMatch(partial.message, /could not be read/);
  });

  it("drops an account revoked during a yield and honors a tool disabled meanwhile", async () => {
    const roots = ["account1", "account2"].map((account, index) => {
      const inbox = makeFolder("INBOX", { account, messages: [mail(`ann@${account}.example`), mail(`bob@${account}.example`)].slice(index) });
      inbox.getFolderWithFlags = () => inbox;
      return inbox;
    });
    const revoked = await inventory(makeHarness({ roots, onYield: h => h.allowedAccounts.delete("account1") }));
    assert.deepEqual(revoked.groups.map(row => row.sender), ["account2.example"]);
    assert.equal(revoked.totalMessages, 1);
    assert.equal(revoked.foldersScanned, 1);
    assert.equal(revoked.truncated, true);
    assert.match(revoked.message, /became unavailable/);

    const disabled = await inventory(makeHarness({ roots, onYield: h => h.disabledTools.add("inboxInventory") }));
    assert.deepEqual(disabled, { error: "Tool 'inboxInventory' is disabled in extension options" });
  });

  it("reports an unreadable folder without losing the others", async () => {
    const broken = makeFolder("Broken", { count: 2 });
    broken.hooks.snapshot = () => { throw new Error("summary file is missing"); };
    const archive = makeFolder("Archive", { messages: [mail("ann@example.org")] });
    const root = makeFolder("Root", { isServer: true, children: [broken, archive] });
    const result = await inventory(makeHarness({ roots: [root] }), { folderPath: root.URI, includeSubfolders: true });
    assert.deepEqual(result.groups.map(row => [row.sender, row.count]), [["example.org", 1]]);
    assert.equal(result.truncated, true);
    assert.match(result.message, /could not be read/);
  });
});
