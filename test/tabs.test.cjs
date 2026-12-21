'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const { it } = require('node:test');
const vm = require('node:vm');
const { loadPrivacyRuntime } = require('./helpers/privacy-access.cjs');

const source = fs.readFileSync(require.resolve('../extension/mcp_server/api.js'), 'utf8');

function harness() {
  const windows = [];
  let serial = 0;
  let now = 0;
  const folder = { URI: 'mailbox://inbox', name: 'Inbox' };
  const message = { folder, messageKey: 3, messageId: 'm', subject: 'Subject' };
  const scope = {
    Services: {
      uuid: { generateUUID: () => String(++serial) },
      wm: { getEnumerator: () => windows, getMostRecentWindow: () => windows[0] },
    },
    isToolEnabled: () => true,
    isFolderAccessible: f => f === folder,
    getAccessibleFolder: path => path === folder.URI ? { folder } : { error: 'Denied' },
    getAllowedAccountIds: () => [],
    isPrivacyOptInEnabled: () => false,
    isPrivacyScopeRestricted: () => false,
    isAddressBookAccessRestricted: () => false,
    PREF_ALLOW_ALL_CALENDARS: 'calendar',
    PREF_ALLOW_ENCRYPTED_MESSAGES: 'encrypted',
    ENCRYPTED_DISPLAY_ERROR: 'Encrypted display disabled',
    MESSAGE_READ_TIMEOUT_MS: 30000,
    Date: class extends Date { static now() { return now; } },
    refreshTimer(ms, callback) { now += ms; callback(); },
    getMessageReadAccessError: () => null,
    readCompleteRawMessage: async () => 'clear',
    classifyRawMessageReadSafety: raw => raw,
    hasRecordedEncryption: hdr => hdr.encrypted,
    withholdProtectedSubject: row => Object.assign(row, { subject: 'Hidden', encryptedContentWithheld: true }),
    getMessage: async () => ({ body: 'Example' }),
  };
  vm.runInNewContext(source.slice(source.indexOf('// BEGIN MESSAGE VIEW HELPERS'),
    source.indexOf('function getRecentMessages(')), scope);
  function windowWith(...tabs) {
    const mail = {
      tabInfo: tabs,
      currentTabInfo: tabs[0],
      switchToTab(tab) { this.currentTabInfo = tab; },
      moveTabTo(tab, index) {
        const from = tabs.indexOf(tab);
        tabs.splice(from, 1);
        tabs.splice(index > from ? index - 1 : index, 0, tab);
      },
      closeTab(tab) { tabs.splice(tabs.indexOf(tab), 1); },
      openTab(name) {
        const tab = { mode: { name }, folder, canClose: true };
        tabs.push(tab);
        this.switchToTab(tab);
        return tab;
      },
    };
    const win = {
      document: { getElementById: () => mail },
      focus() {
        windows.splice(windows.indexOf(this), 1);
        windows.unshift(this);
      },
    };
    windows.push(win);
    return mail;
  }
  const main = { mode: { name: 'mail3PaneTab' }, folder, first: true };
  const tab = { mode: { name: 'mailMessageTab' }, message, canClose: true };
  const mail = windowWith(main, tab);
  return { scope, mail, tab, folder, message, windowWith };
}

it('distinguishes identical messages in two windows and selects by stable ID', async () => {
  const { scope, tab, windowWith } = harness();
  windowWith({ ...tab });
  const [main, one, two] = scope.listTabs().tabs;
  assert.ok(main.current && two.active && !two.current);
  assert.notEqual(one.windowId, two.windowId);
  assert.notEqual(one.tabId, two.tabId);
  assert.equal((await scope.activateTab(two.tabId)).current, true);
  assert.equal((await scope.getTab({})).tabId, two.tabId);
  assert.equal((await scope.getTab(one)).message.body, 'Example');
  assert.ok((await scope.activateTab('stale')).error);
});

it('requires confirmed mail window selection even if the target tab was already selected', async () => {
  const { scope, tab, windowWith } = harness();
  windowWith({ ...tab });
  const target = scope.listTabs().tabs[2];
  const win = scope.Services.wm.getEnumerator()[1];
  const focus = win.focus.bind(win);
  win.focus = () => {};
  assert.match((await scope.activateTab(target.tabId)).error, /confirm/);
  scope.refreshTimer = (ms, callback) => { focus(); callback(); };
  assert.equal((await scope.activateTab(target.tabId)).current, true);
});

it('checks recorded and raw protection before activating an open message or folder', async () => {
  for (const mode of ['mailMessageTab', 'mail3PaneTab']) {
    for (const kind of ['recorded', 'encrypted', 'unknown']) {
      const { scope, tab, mail, folder, message } = harness();
      tab.mode.name = mode;
      tab.folder = folder;
      message.encrypted = kind === 'recorded';
      scope.readCompleteRawMessage = async () => kind === 'recorded' ? 'clear' : kind;
      const id = scope.listTabs().tabs[1].tabId;
      assert.match((await scope.activateTab(id)).error, /Encrypted/);
      assert.equal(mail.currentTabInfo, mail.tabInfo[0]);
      scope.isPrivacyOptInEnabled = () => true;
      assert.equal((await scope.activateTab(id)).current, true);
    }
  }
});

it('rejects changed message keys and revoked access during activation', async () => {
  for (const kind of ['key', 'tool', 'account', 'permission']) {
    const { scope, mail, tab } = harness();
    const id = scope.listTabs().tabs[1].tabId;
    scope.isPrivacyOptInEnabled = () => true;
    scope.readCompleteRawMessage = async () => {
      if (kind === 'key') tab.message.messageKey++;
      if (kind === 'tool') scope.isToolEnabled = name => name !== 'activateTab';
      if (kind === 'account') scope.isFolderAccessible = () => false;
      if (kind === 'permission') scope.isPrivacyOptInEnabled = () => false;
      return 'encrypted';
    };
    assert.ok((await scope.activateTab(id)).error, kind);
    assert.equal(mail.currentTabInfo, mail.tabInfo[0]);
  }
});

it('uses the exact stored key and discards a read when the current message changes', async () => {
  const { scope, mail, tab, message } = harness();
  mail.switchToTab(tab);
  scope.getMessage = async (id, path, save, format, raw, images, request) => {
    assert.equal(request.location.key, 3);
    assert.equal(request.toolName, 'getTab');
    assert.equal(format, 'text');
    tab.message = { ...message, messageKey: 4 };
    return { body: 'Do not return' };
  };
  const result = await scope.getTab({ bodyFormat: 'text' });
  assert.match(result.error, /changed/);
  assert.equal(result.message, undefined);
});

it('hides restricted messages and protects cached subjects and tab titles', async () => {
  const { scope, message } = harness();
  message.encrypted = true;
  const info = scope.listTabs().tabs[1];
  assert.equal(info.subject, 'Hidden');
  assert.equal(info.title, 'Hidden');
  message.folder = { URI: 'mailbox://hidden' };
  assert.equal(scope.listTabs().tabs.length, 1);
  assert.ok((await scope.getTab(info)).error);
  assert.ok((await scope.closeTabs([info.tabId])).error);
});

it('protects the first tab, editors and stale IDs before closing anything', async () => {
  const { scope, mail } = harness();
  const book = mail.openTab('addressBookTab');
  book.browser = { contentWindow: { detailsPane: { isEditing: true } } };
  mail.openTab('calendarEvent');
  const [main, msg, addressBook, editor] = scope.listTabs().tabs;
  const close = (...tabIds) => scope.closeTabs(tabIds);
  for (const id of [main.tabId, addressBook.tabId, editor.tabId, 'unknown']) {
    assert.ok((await close(msg.tabId, id)).error);
    assert.equal(mail.tabInfo.length, 4);
  }
  book.browser.contentWindow.detailsPane.isEditing = false;
  const result = await close(msg.tabId, msg.tabId, addressBook.tabId);
  assert.deepEqual([...result.closed], [msg.tabId, addressBook.tabId]);
  assert.equal(result.stillOpen.length, 0);
  assert.ok((await close(msg.tabId)).error);
});

it('checks special scopes, reuses calendar tabs and validates folder arguments', async () => {
  const { scope, folder } = harness();
  const calendar = await scope.openTab({ type: 'calendar' });
  assert.ok(calendar.tabId);
  assert.equal((await scope.openTab({ type: 'calendar' })).tabId, calendar.tabId);
  scope.isPrivacyScopeRestricted = () => true;
  scope.isAddressBookAccessRestricted = () => true;
  for (const type of ['addressBook', 'calendar']) assert.ok((await scope.openTab({ type })).error);
  assert.ok((await scope.activateTab(calendar.tabId)).error);
  assert.ok((await scope.openTab({ type: 'message', folderPath: folder.URI })).error);
  assert.ok((await scope.openTab({ type: 'folder', folderPath: 'denied' })).error);
  assert.equal((await scope.openTab({ type: 'folder', folderPath: folder.URI })).folderPath, folder.URI);
});

it('moves in both directions across a protected slot without changing selection', () => {
  const { scope, mail, tab } = harness();
  const editor = mail.openTab('calendarEvent');
  const calendar = mail.openTab('calendar');
  mail.switchToTab(tab);
  const [, message, fixed, end] = scope.listTabs().tabs;
  assert.equal(fixed.movable, false);
  assert.equal(end.index, 3);
  assert.ok(scope.moveTab(message.tabId, 0).error);
  assert.ok(scope.moveTab(message.tabId, 2).error);
  assert.ok(scope.moveTab(message.tabId, 8).error);
  assert.ok(scope.moveTab(fixed.tabId, 1).error);
  assert.ok(!scope.moveTab(message.tabId, 3).error);
  assert.deepEqual(mail.tabInfo.slice(1), [calendar, editor, tab]);
  assert.equal(mail.currentTabInfo, tab);
  assert.ok(!scope.moveTab(message.tabId, 1).error);
  assert.deepEqual(mail.tabInfo.slice(1), [tab, editor, calendar]);
});

it('moves directly to the last slot and restores a displaced selection', () => {
  const { scope, mail, tab } = harness();
  const other = mail.openTab('mailMessageTab');
  other.message = { ...tab.message };
  const calendar = mail.openTab('calendar');
  const native = mail.moveTabTo;
  const calls = [];
  mail.moveTabTo = (item, index) => {
    calls.push([item, index]);
    native(item, index);
    mail.switchToTab(item);
  };
  const id = scope.listTabs().tabs[1].tabId;
  assert.ok(!scope.moveTab(id, 3).error);
  assert.deepEqual(calls, [[tab, 4]]);
  assert.deepEqual(mail.tabInfo.slice(1), [other, calendar, tab]);
  assert.equal(mail.currentTabInfo, calendar);
});

it('preserves inaccessible tabs and ignores their metadata when sorting', () => {
  const { scope, mail, tab } = harness();
  const hidden = mail.openTab('mailMessageTab');
  hidden.message = { ...tab.message, folder: { URI: 'denied' } };
  const calendar = mail.openTab('calendar');
  assert.deepEqual(Array.from(scope.listTabs().tabs, t => t.index), [0, 1, 3]);
  assert.ok(!scope.sortTabs({ sortBy: 'type' }).error);
  assert.deepEqual(mail.tabInfo.slice(1), [calendar, hidden, tab]);
});

it('sorts by mail fields, keeps ties stable and puts missing fields last', () => {
  const { scope, mail, tab, folder } = harness();
  folder.server = { prettyName: 'Office' };
  scope.isFolderAccessible = () => true;
  Object.assign(tab.message, { date: 3000000, isRead: true, author: 'Alice', subject: 'Issue 10' });
  const calendar = mail.openTab('calendar');
  const other = mail.openTab('mailMessageTab');
  other.message = {
    folder: { URI: 'other', name: 'Sent', server: { prettyName: 'Home' } },
    date: 1000000, isRead: false, author: 'Zoe', subject: 'Issue 2',
  };
  for (const [sortBy, first] of Object.entries({
    date: other, sender: tab, subject: other, account: other, folder: tab, read: other,
  })) {
    const last = first === tab ? other : tab;
    assert.ok(!scope.sortTabs({ sortBy }).error);
    assert.deepEqual(mail.tabInfo.slice(1), [first, last, calendar]);
    scope.sortTabs({ sortBy, sortOrder: 'desc' });
    assert.deepEqual(mail.tabInfo.slice(1), [last, first, calendar]);
  }
  scope.sortTabs({ sortBy: 'date', sortOrder: 'desc', unreadFirst: true });
  assert.deepEqual(mail.tabInfo.slice(1), [other, tab, calendar]);
  scope.sortTabs({ sortBy: 'type' });
  assert.deepEqual(mail.tabInfo.slice(1), [calendar, other, tab]);
  assert.equal(mail.currentTabInfo, other);
});

it('limits a custom order to the chosen slots and window', () => {
  const { scope, mail, tab, windowWith } = harness();
  const middle = mail.openTab('calendar');
  const end = { ...tab };
  mail.tabInfo.push(end);
  windowWith({ ...tab });
  const [main, a, , b, elsewhere] = scope.listTabs().tabs;
  for (const tabIds of [[a, a], [main, b], [a, elsewhere], [b, { tabId: 'stale' }]]) {
    assert.ok(scope.sortTabs({ tabIds: tabIds.map(t => t.tabId) }).error);
  }
  assert.ok(scope.sortTabs({}).error);
  assert.ok(scope.sortTabs({ windowId: elsewhere.windowId, tabIds: [a.tabId] }).error);
  assert.deepEqual(mail.tabInfo.slice(1), [tab, middle, end]);
  const ids = [b.tabId, a.tabId];
  assert.deepEqual([...scope.sortTabs({ tabIds: ids }).tabIds], ids);
  assert.deepEqual(mail.tabInfo.slice(1), [end, middle, tab]);
  mail.moveTabTo = () => {};
  assert.ok(scope.sortTabs({ tabIds: ids.reverse() }).error);
});

it('restores fixed slots after a partial swap including exceptions after a move', () => {
  for (const kind of ['refused', 'throw-before', 'throw-after', 'undo-denied']) {
    const { scope, mail, tab } = harness();
    const editor = mail.openTab('calendarEvent');
    const calendar = mail.openTab('calendar');
    const [, first, , last] = scope.listTabs().tabs;
    const native = mail.moveTabTo;
    let count = 0;
    mail.moveTabTo = (item, index) => {
      count++;
      if (count === 2 && kind === 'throw-before') throw new Error();
      if (count === 2 && kind === 'refused') return -1;
      if (count >= 2 && kind === 'undo-denied') return -1;
      native(item, index);
      if (count === 2 && kind === 'throw-after') throw new Error();
    };
    const result = scope.sortTabs({ tabIds: [last.tabId, first.tabId] });
    if (kind === 'undo-denied') {
      assert.match(result.error, /check the current order/);
    } else {
      assert.match(result.error, /restored/);
      assert.deepEqual(mail.tabInfo.slice(1), [tab, editor, calendar]);
    }
    assert.equal(mail.currentTabInfo, calendar);
  }
});

it('enforces tab dependencies for tool discovery and execution', async () => {
  for (const [disabled, blocked] of [
    ['getMessageHeaders', ['listTabs', 'getTab', 'closeTabs', 'activateTab', 'openTab', 'moveTab', 'sortTabs']],
    ['getMessage', ['getTab']],
    ['displayMessage', ['openTab', 'activateTab']],
  ]) {
    const runtime = loadPrivacyRuntime({ initial: { PREF_DISABLED_TOOLS: JSON.stringify([disabled]) } });
    const names = (await runtime.http('tools/list')).result.tools.map(t => t.name);
    for (const name of blocked) {
      assert.ok(!names.includes(name));
      const result = await runtime.http('tools/call', { name, arguments: {} });
      assert.match(result.error.message, /disabled/);
    }
  }
});
