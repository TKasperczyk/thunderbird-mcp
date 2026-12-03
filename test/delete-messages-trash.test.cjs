"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const Ci = {
  nsIImapIncomingServer: Symbol("nsIImapIncomingServer"),
  nsMsgFolderFlags: {
    Trash: 0x00000100,
    Drafts: 0x00000400,
  },
  nsMsgImapDeleteModels: {
    IMAPDelete: 0,
    MoveToTrash: 1,
    DeleteNoTrash: 2,
  },
};

function loadDeleteMessages(dependencies) {
  const apiPath = path.resolve(__dirname, "../extension/mcp_server/api.js");
  const source = fs.readFileSync(apiPath, "utf8");
  const startMarker = "function isTrashOrDescendant(folder) {";
  const endMarker = "// BEGIN UPDATE MESSAGE TOOL";
  const start = source.indexOf(startMarker);
  const end = source.indexOf(endMarker, start);
  assert.ok(start >= 0, "deleteMessages start marker missing");
  assert.ok(end > start, "deleteMessages end marker missing");

  const snippet = source.slice(start, end);
  const sandbox = {
    findMessagesForMutation: dependencies.findMessagesForMutation,
    findTrashFolder: dependencies.findTrashFolder,
    MailServices: dependencies.MailServices,
    Services: { wm: { getEnumerator: dependencies.getEnumerator } },
    getMessageReadAccessError: () => null,
    getAccessibleFolder: () => ({ folder: dependencies.folder }),
    getLiveMessageHeader: () => dependencies.header,
    refreshTimer: (ms, callback) => {
      dependencies.clock.now += ms;
      queueMicrotask(callback);
      return { cancel() {} };
    },
    Date: class extends Date { static now() { return dependencies.clock.now; } },
    Ci,
  };
  vm.createContext(sandbox);
  const viewStart = source.indexOf("// BEGIN MESSAGE VIEW HELPERS");
  const viewEnd = source.indexOf("// END MESSAGE VIEW HELPERS", viewStart);
  vm.runInContext(
    `${source.slice(viewStart, viewEnd)}
${snippet}
this.deleteMessages = deleteMessages;`,
    sandbox
  );
  return sandbox;
}

function makeHarness({
  isDrafts = false,
  isTrash = false,
  isTrashDescendant = false,
  trashFolder = null,
  serverType = "imap",
  deleteModel = Ci.nsMsgImapDeleteModels.MoveToTrash,
  withViews = false,
} = {}) {
  const header = { messageId: "message-1@example.com", messageKey: 123 };
  const deleteCalls = [];
  const copyCalls = [];
  const trashLookups = [];
  const specialFolderChecks = [];
  const queryInterfaceCalls = [];
  const trashAncestor = isTrashDescendant ? {
    getFlag(flag) {
      return flag === Ci.nsMsgFolderFlags.Trash;
    },
    isSpecialFolder(flag, checkAncestors) {
      return this.getFlag(flag) || Boolean(checkAncestors && this.parent?.isSpecialFolder(flag, true));
    },
    parent: null,
  } : null;
  const folder = {
    URI: "imap://account/INBOX",
    getFlag(flag) {
      return (flag === Ci.nsMsgFolderFlags.Drafts && isDrafts) ||
        (flag === Ci.nsMsgFolderFlags.Trash && isTrash);
    },
    isSpecialFolder(flag, checkAncestors) {
      specialFolderChecks.push([flag, checkAncestors]);
      return this.getFlag(flag) || Boolean(checkAncestors && this.parent?.isSpecialFolder(flag, true));
    },
    parent: trashAncestor,
    server: {
      type: serverType,
      deleteModel,
      QueryInterface(interfaceType) {
        queryInterfaceCalls.push(interfaceType);
        if (interfaceType !== Ci.nsIImapIncomingServer) {
          throw new Error("Unexpected interface");
        }
        return this;
      },
    },
    deleteMessages(...args) {
      deleteCalls.push(args);
    },
  };
  header.folder = folder;
  const makeTab = (name, tabId, message = header) => ({ mode: { name }, tabId, message });
  const unrelated = { ...header, messageId: "unrelated@example.com" };
  const targetTab = makeTab("mailMessageTab", 1, { ...header });
  const unrelatedTab = makeTab("mailMessageTab", 2, unrelated);
  const folderTab = makeTab("mail3PaneTab", 3);
  const tabmail = {
    tabInfo: [targetTab, unrelatedTab, folderTab],
    closeTab(tab) { this.tabInfo.splice(this.tabInfo.indexOf(tab), 1); },
  };
  const makeWindow = (id, gMessage, veto = false) => ({
    windowUtils: { outerWindowID: id },
    document: { getElementById: () => ({ contentWindow: { gMessage } }) },
    closed: false,
    close() { if (!veto) queueMicrotask(() => { this.closed = true; }); },
  });
  const targetWindow = makeWindow(2, header);
  const vetoedWindow = makeWindow(3, header, true);
  const unrelatedWindow = makeWindow(4, unrelated);
  const compose = makeWindow(5, header);
  const enumeratedTypes = [];
  const windows = withViews ? {
    "mail:3pane": [{ windowUtils: { outerWindowID: 1 }, document: { getElementById: () => tabmail } }],
    "mail:messageWindow": [targetWindow, vetoedWindow, unrelatedWindow],
    msgcompose: [compose],
  } : {};
  const api = loadDeleteMessages({
    header, folder, clock: { now: 0 },
    getEnumerator(type) {
      enumeratedTypes.push(type);
      return windows[type] || [];
    },
    findMessagesForMutation: async () => ({ folder, headers: [header], notFound: [] }),
    findTrashFolder(sourceFolder) {
      trashLookups.push(sourceFolder);
      return trashFolder;
    },
    MailServices: {
      copy: {
        copyMessages(...args) {
          copyCalls.push(args);
        },
      },
    },
  });

  return {
    copyCalls,
    deleteCalls,
    deleteMessages: api.deleteMessages,
    closeViews: api.closeViewsShowingMessages,
    views: { tabmail, targetTab, unrelatedTab, folderTab, targetWindow, vetoedWindow, unrelatedWindow, compose, enumeratedTypes },
    folder,
    header,
    queryInterfaceCalls,
    specialFolderChecks,
    trashLookups,
  };
}

function toPlainObject(value) {
  return JSON.parse(JSON.stringify(value));
}

describe("deleteMessages trash lookup", () => {
  it("fails without deleting when a non-Drafts folder has no reachable Trash", async () => {
    const harness = makeHarness({ withViews: true });

    const result = await harness.deleteMessages(
      [harness.header.messageId],
      "imap://account/INBOX"
    );

    assert.deepStrictEqual(toPlainObject(result), { error: "Trash folder not found" });
    assert.deepEqual(harness.views.enumeratedTypes, []);
    assert.equal(harness.views.targetWindow.closed, false);
    assert.deepStrictEqual(harness.queryInterfaceCalls, [Ci.nsIImapIncomingServer]);
    assert.equal(harness.trashLookups.length, 1);
    assert.equal(harness.trashLookups[0], harness.folder);
    assert.equal(harness.deleteCalls.length, 0);
    assert.equal(harness.copyCalls.length, 0);
  });

  it("keeps the regular move-style delete when Trash is reachable", async () => {
    const trashFolder = { URI: "imap://account/Trash" };
    const harness = makeHarness({ trashFolder });

    const result = await harness.deleteMessages(
      [harness.header.messageId],
      "imap://account/INBOX"
    );

    assert.deepStrictEqual(toPlainObject(result), { success: true, deleted: 1 });
    assert.deepStrictEqual(harness.queryInterfaceCalls, [Ci.nsIImapIncomingServer]);
    assert.equal(harness.trashLookups.length, 1);
    assert.equal(harness.deleteCalls.length, 1);
    assert.equal(harness.deleteCalls[0][0][0], harness.header);
    assert.deepStrictEqual(harness.deleteCalls[0].slice(1), [null, false, true, null, false]);
    assert.equal(harness.copyCalls.length, 0);
  });

  for (const [location, options, folderPath] of [
    ["Trash", { isTrash: true }, "imap://account/Trash"],
    ["a Trash descendant", { isTrashDescendant: true }, "imap://account/Trash/Nested"],
  ]) {
    it(`allows permanent deletion from ${location} without another Trash folder`, async () => {
      const harness = makeHarness(options);

      const result = await harness.deleteMessages(
        [harness.header.messageId],
        folderPath
      );

      assert.deepStrictEqual(toPlainObject(result), { success: true, deleted: 1 });
      assert.deepStrictEqual(harness.specialFolderChecks, [[Ci.nsMsgFolderFlags.Trash, true]]);
      assert.equal(harness.queryInterfaceCalls.length, 0);
      assert.equal(harness.trashLookups.length, 0);
      assert.equal(harness.deleteCalls.length, 1);
      assert.deepStrictEqual(harness.deleteCalls[0].slice(1), [null, false, true, null, false]);
      assert.equal(harness.copyCalls.length, 0);
    });
  }

  for (const [modelName, deleteModel] of [
    ["IMAPDelete", Ci.nsMsgImapDeleteModels.IMAPDelete],
    ["DeleteNoTrash", Ci.nsMsgImapDeleteModels.DeleteNoTrash],
  ]) {
    it(`allows the IMAP ${modelName} model to delete without Trash`, async () => {
      const harness = makeHarness({ deleteModel });

      const result = await harness.deleteMessages(
        [harness.header.messageId],
        "imap://account/INBOX"
      );

      assert.deepStrictEqual(toPlainObject(result), { success: true, deleted: 1 });
      assert.deepStrictEqual(harness.queryInterfaceCalls, [Ci.nsIImapIncomingServer]);
      assert.equal(harness.trashLookups.length, 0);
      assert.equal(harness.deleteCalls.length, 1);
      assert.deepStrictEqual(harness.deleteCalls[0].slice(1), [null, false, true, null, false]);
      assert.equal(harness.copyCalls.length, 0);
    });
  }

  it("keeps the Drafts fallback delete when Trash is unavailable", async () => {
    const harness = makeHarness({ isDrafts: true });

    const result = await harness.deleteMessages(
      [harness.header.messageId],
      "imap://account/Drafts"
    );

    assert.deepStrictEqual(toPlainObject(result), { success: true, deleted: 1 });
    assert.equal(harness.trashLookups.length, 1);
    assert.equal(harness.deleteCalls.length, 1);
    assert.equal(harness.copyCalls.length, 0);
  });

  it("keeps the explicit Drafts move when Trash is reachable", async () => {
    const trashFolder = { URI: "imap://account/Trash" };
    const harness = makeHarness({ isDrafts: true, trashFolder });

    const result = await harness.deleteMessages(
      [harness.header.messageId],
      "imap://account/Drafts"
    );

    assert.deepStrictEqual(toPlainObject(result), {
      success: true,
      deleted: 1,
      movedToTrash: true,
    });
    assert.equal(harness.deleteCalls.length, 0);
    assert.equal(harness.copyCalls.length, 1);
    assert.equal(harness.copyCalls[0][0], harness.folder);
    assert.equal(harness.copyCalls[0][1][0], harness.header);
    assert.equal(harness.copyCalls[0][2], trashFolder);
    assert.deepStrictEqual(harness.copyCalls[0].slice(3), [true, null, null, false]);
  });
});

describe("deleteMessages closes only matching message views", () => {
  it("reports closed and vetoed views separately and leaves other tabs and windows open", async () => {
    const h = makeHarness({ withViews: true, isTrash: true });
    const result = await h.deleteMessages([h.header.messageId], h.folder.URI);
    assert.deepEqual(toPlainObject(result), {
      success: true,
      deleted: 1,
      closedViews: ["tab:1:1", "window:2"],
      stillOpenViews: ["window:3"],
    });
    const { tabmail, targetWindow, vetoedWindow, unrelatedWindow, compose, unrelatedTab, folderTab } = h.views;
    assert.deepEqual(tabmail.tabInfo, [unrelatedTab, folderTab]);
    assert.equal(targetWindow.closed, true);
    for (const win of [vetoedWindow, unrelatedWindow, compose]) assert.equal(win.closed, false);
    assert.equal(h.deleteCalls.length, 1);
  });

  it("reports every attempted closure even when a window vetoes close", async () => {
    const h = makeHarness({ withViews: true });
    const views = await h.closeViews([h.header]);
    assert.deepEqual(toPlainObject(views), {
      attempted: ["tab:1:1", "window:2", "window:3"],
      closed: ["tab:1:1", "window:2"],
      stillOpen: ["window:3"],
    });
  });
});
