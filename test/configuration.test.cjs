'use strict';

const { it } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const source = fs.readFileSync(require.resolve('../extension/mcp_server/api.js'), 'utf8');
function section(name) {
  return source.split('// BEGIN ' + name)[1].split('// END ' + name)[0];
}

function setup() {
  const values = new Map([['mail.uidensity', 1], ['mail.biff.show_alert', true]]);
  const identity = { key: 'id1', htmlSigText: 'old' };
  const server = { type: 'imap', key: 's1', biffMinutes: 10 };
  const account = { key: 'a1', incomingServer: server, identities: [identity] };
  const prefs = {
    getIntPref: k => values.get(k), getBoolPref: k => values.get(k),
    setIntPref: (k, v) => values.set(k, v), setBoolPref: (k, v) => values.set(k, v),
    prefHasUserValue: k => values.has(k), prefIsLocked: () => false, savePrefFile() {},
  };
  const context = {
    prefs, values, identity, server, Services: { prefs }, getAccessibleAccounts: () => [account],
    getAllowedAccountIds: () => [], isPrivacyOptInEnabled: () => false,
    MailServices: { tags: { getAllTags: () => [] } },
  };
  vm.runInNewContext(section('CONFIGURATION SCHEMAS') + section('PROFILE CONFIGURATION'), context);
  return context;
}

function setupAuth() {
  const c = setup();
  const queue = [];
  Object.assign(c, {
    isPrivacyOptInEnabled: () => true, isToolEnabled: () => true,
    stripInvisibleCharacters: v => v, queue,
    Ci: { nsMsgSocketType: { SSL: 3, alwaysSTARTTLS: 2 }, nsMsgAuthMethod: { OAuth2: 10, passwordCleartext: 3 } },
    Cr: { NS_ERROR_ABORT: -1 }, Components: { isSuccessCode: code => code === 0 },
    ChromeUtils: { generateQI: () => () => {} },
  });
  Object.assign(c.Services, {
    uuid: { generateUUID: () => 'request' }, tm: { dispatchToMainThread: fn => queue.push(fn) },
    wm: { getMostRecentWindow: () => ({}) },
  });
  vm.runInNewContext(section('NATIVE SETUP'), c);
  return c;
}

it('keeps POP3 server copies regardless of Thunderbird deletion defaults', async () => {
  const c = setupAuth();
  c.MailServices.accounts = { findServer: () => null };
  c.MailServices.outgoingServer = { findServer: () => null };
  c.identity.email = 'existing@example.org';
  c.Services.prompt = { confirmEx: () => 0 };
  let saved;
  class AccountConfig {
    incoming = { deleteByAgeFromServer: true, deleteOnServerWhenLocalDelete: true };
    outgoing = {};
    identity = {};
  }
  c.ChromeUtils.importESModule = () => ({
    AccountConfig, CreateInBackend: { createAccountInBackend(config) { saved = config.incoming; return { key: 'a2' }; } },
  });
  const endpoint = { hostname: 'mail.example.org', port: 995, authentication: 'password', security: 'tls' };
  const job = { status: 'pending', deadline: Date.now() + 10000 };
  await c.provisionAccount({}, job, { protocol: 'pop3', email: 'new@example.org', fullName: 'Test',
    incoming: endpoint, outgoing: { ...endpoint, port: 465 } });
  assert.equal(job.status, 'configured');
  assert.equal(saved.leaveMessagesOnServer, true);
  assert.equal(saved.deleteByAgeFromServer, false);
  assert.equal(saved.deleteOnServerWhenLocalDelete, false);
});

it('passes the mail window to incoming and SMTP verification on Thunderbird 160 and 161', async () => {
  const c = setupAuth();
  const msgWindow = {};
  c.Services.wm.getMostRecentWindow = () => ({ msgWindow });
  c.getAccessibleAccounts()[0].defaultIdentity = c.identity;
  const verifyLogon = (listener, context) => {
    assert.equal(context, msgWindow);
    listener.OnStopRunningUrl(null, 0);
  };
  Object.assign(c.server, { socketType: 3, authMethod: 3, verifyLogon });
  c.MailServices.outgoingServer = { getServerByIdentity: () => ({ socketType: 2, authMethod: 3, verifyLogon }) };
  for (const service of ['incoming', 'smtp']) {
    const job = { service, status: 'pending', deadline: Date.now() + 10000 };
    await c.nativeSetup(job, { accountId: 'a1' });
    assert.equal(job.status, 'authenticated');
  }
});

it('uses native SMTP selection when the default identity has no explicit server', async () => {
  const c = setupAuth();
  const account = c.getAccessibleAccounts()[0];
  account.defaultIdentity = { smtpServerKey: '' };
  c.MailServices.outgoingServer = { getServerByIdentity(identity) {
    assert.equal(identity, account.defaultIdentity);
    return { socketType: 3, authMethod: 3, verifyLogon: listener => listener.OnStopRunningUrl(null, 0) };
  } };
  const job = { service: 'smtp', status: 'pending', deadline: Date.now() + 10000 };
  await c.nativeSetup(job, { accountId: account.key });
  assert.equal(job.status, 'authenticated');
});

it('never attributes unrelated calendar or address book creation to a wizard', async () => {
  for (const service of ['calendar', 'addressBook']) {
    const c = setupAuth();
    const dialog = { open: true, closed: false, querySelector: () => ({ isConnected: true }) };
    c.Services.wm.getMostRecentWindow = () => ({
      openDialog: () => dialog, document: { querySelector: () => ({ modal: dialog }) },
    });
    const resources = [];
    c.cal = { manager: { getCalendars: () => resources } };
    c.MailServices.ab = { directories: resources };
    const job = { service, status: 'pending', deadline: Date.now() + 10000 };
    await c.nativeSetup(job, {});
    resources.push({ UID: 'new', id: 'new' });
    assert.equal(c.setupStatus(job).status, 'pending');
    dialog.open = false;
    dialog.closed = true;
    assert.equal(c.setupStatus(job).status, 'unconfirmed');
  }
});

it('uses native interactive verification without reading credentials or returning server output', () => {
  const c = setupAuth();
  Object.assign(c.server, { socketType: 3, authMethod: 3, verifyLogon(listener, interactive) {
    assert.equal(interactive, true);
    listener.OnStopRunningUrl({ errorMessage: 'private' }, 0);
  } });
  Object.defineProperty(c.server, 'password', { get() { throw new Error('password access'); } });
  const result = c.handleSetup('requestAuthentication', { service: 'incoming', accountId: 'a1' });
  assert.equal(result.status, 'pending');
  assert.ok(c.handleSetup('requestAuthentication', { service: 'calendar' }).error);
  c.queue.shift()();
  const status = c.handleSetup('getAuthenticationStatus', result);
  assert.equal(status.status, 'authenticated');
  assert.doesNotMatch(JSON.stringify(status), /private/);
});

it('cancellation and expiry reject late success callbacks', () => {
  const c = setupAuth();
  const request = c.handleSetup('requestAuthentication', { service: 'incoming', accountId: 'a1' });
  assert.equal(c.handleSetup('cancelAuthentication', request).status, 'cancelled');
  c.queue.shift()();
  assert.equal(c.handleSetup('getAuthenticationStatus', request).status, 'cancelled');
  const job = { status: 'pending', deadline: Date.now() - 1000 };
  c.finishSetup(job, 'authenticated');
  assert.equal(job.status, 'expired');
});

it('requires TLS endpoints with valid ports and hostnames', () => {
  const c = setupAuth();
  const endpoint = { hostname: 'mail.example.org', port: 993, authentication: 'oauth2', security: 'tls' };
  const make = patch => c.mailServerConfig({ ...endpoint, ...patch }, 'imap', 'qa@example.org');
  assert.equal(make({}).auth, 10);
  assert.equal(make({ security: 'starttls' }).socketType, 2);
  for (const patch of [{ port: 0 }, { port: 65536 }, { hostname: 'user@host' }, { security: 'none' }]) {
    assert.throws(() => make(patch));
  }
});

it('rejects credentials in setup arguments at the HTTP validation boundary', async () => {
  const runtime = require('./helpers/privacy-access.cjs').loadPrivacyRuntime();
  for (const field of ['password', 'accessToken', 'otp']) {
    const response = await runtime.http('tools/call', { name: 'createAccount',
      arguments: { email: 'qa@example.org', fullName: 'Sample User', [field]: 'private' } });
    assert.match(response.error.message, /Unknown parameter/);
    assert.doesNotMatch(response.error.message, /private/);
  }
  assert.equal(runtime.calls.length, 0);
});

it('copies automatic recipient and sent copy settings and asks for local key selection', () => {
  const c = setupAuth();
  const account = c.getAccessibleAccounts()[0];
  account.defaultIdentity = Object.assign(c.identity, {
    email: 'main@example.org', doCc: true, doCcList: 'cc@example.org', doBcc: true,
    doBccList: 'bcc@example.org', doFcc: false, signMail: true, encryptionPolicy: 2,
  });
  const alias = { key: 'id2', copy() {} };
  account.addIdentity = item => account.identities.push(item);
  c.MailServices.accounts = { createIdentity: () => alias, saveAccountInfo() {} };
  vm.runInNewContext(section('PROFILE RESOURCES'), c);
  const request = { accountId: 'a1', email: 'alias@example.org', fullName: 'Alias' };
  const preview = c.createIdentity(request);
  assert.equal(preview.automaticBcc, true);
  assert.doesNotMatch(JSON.stringify(preview), /bcc@example/);
  assert.equal(account.identities.length, 1);
  const result = c.createIdentity({ ...request, apply: true });
  assert.match(result.userAction, /OpenPGP.*S\/MIME/);
  for (const key of ['doCc', 'doCcList', 'doBcc', 'doBccList', 'doFcc']) assert.equal(alias[key], c.identity[key]);
});

it('creates each named local resource once and enforces the contact write switch', () => {
  const c = setupAuth();
  const directories = [], calendars = [];
  c.Ci.nsIAbManager = { JS_DIRECTORY_TYPE: 101 };
  c.isContactWriteAllowed = () => false;
  c.MailServices.ab = {
    directories,
    newAddressBook(dirName, _uri, dirType) {
      directories.push({ dirName, dirType, UID: 'book1' });
      return 0;
    },
    getDirectoryFromId: n => directories[n],
  };
  c.Services.io = { newURI: v => v };
  c.cal = { manager: {
    getCalendars: () => calendars,
    registerCalendar: obj => calendars.push(obj),
    createCalendar: type => ({
      type, id: 'calendar1', setProperty(k, v) { this[k] = v; }, getProperty(k) { return this[k]; },
    }),
  } };
  vm.runInNewContext(section('PROFILE RESOURCES'), c);
  assert.ok(c.createAddressBook({ name: 'Work' }).error);
  c.isContactWriteAllowed = () => true;
  assert.equal(c.createAddressBook({ name: 'Work' }).created, true);
  assert.equal(c.createAddressBook({ name: 'Work' }).created, false);
  assert.equal(directories.length, 1);
  const desired = { name: 'Work', color: '#113355', suppressAlarms: true };
  assert.equal(c.configureCalendar(desired).applied, false);
  assert.equal(calendars.length, 0);
  assert.equal(c.configureCalendar({ ...desired, apply: true }).applied, true);
  assert.equal(c.configureCalendar({ ...desired, apply: true }).applied, false);
  assert.equal(calendars.length, 1);
  assert.equal(calendars[0].color, desired.color);
});

it('blocks all configuration tools by default even if the tool catalog enables them', async () => {
  const runtime = require('./helpers/privacy-access.cjs').loadPrivacyRuntime();
  for (const name of ['getConfiguration', 'applyConfiguration', 'createAccount', 'requestAuthentication',
    'getAuthenticationStatus', 'cancelAuthentication', 'openSettings', 'createAddressBook', 'createIdentity', 'configureCalendar']) {
    assert.match((await runtime.callTool(name, {})).error, /Allow profile configuration/);
  }
  assert.equal(runtime.calls.length, 0);
});

it('previews a bounded set of accessible headers without persisting or applying filters', () => {
  const headers = [{ protected: true }, { match: true }, {}];
  const folder = {
    msgDatabase: { enumerateMessages: () => headers },
    server: { getFilterList: () => ({ createFilter: () => ({ MatchHdr: h => h.match }) }) },
  };
  const ctx = {
    getAccessibleFolder: () => ({ folder }), Ci: { nsMsgFolderFlags: { Virtual: 1, ImapNoselect: 2 } },
    buildTerms() {}, PREF_ALLOW_ENCRYPTED_MESSAGES: 'encrypted', isPrivacyOptInEnabled: () => false,
    hasRecordedEncryption: h => h.protected,
  };
  vm.runInNewContext(section('FILTER PREVIEW'), ctx);
  const conditions = [{ attrib: 'subject', op: 'contains', value: 'test' }];
  assert.deepEqual({ ...ctx.previewFilter({ conditions }) }, { scanned: 3, matched: 1, skipped: 1, truncated: false });
  headers.push(...Array(1000).fill({}));
  assert.equal(ctx.previewFilter({ conditions }).truncated, true);
  assert.ok(ctx.previewFilter({ conditions: [{ op: 'isInAB' }] }).error);
  folder.flags = 1;
  assert.ok(ctx.previewFilter({ conditions }).error);
});

it('previews folder view changes and refuses stale paths or unknown columns', () => {
  const columns = [{ id: 'subjectCol', sortKey: 'bySubject' }, { id: 'dateCol', sortKey: 'byDate' }];
  const pane = {
    threadPane: { columns, persistColumnStates() {}, updateColumns() {}, restoreSortIndicator() {} },
    paneLayout: { folderPaneSplitter: { isCollapsed: false } },
    gViewWrapper: { primarySortColumnId: 'dateCol', showThreaded: true },
  };
  const ctx = {
    Ci: { nsMsgFolderFlags: { Virtual: 1 } },
    Services: { wm: { getMostRecentWindow: () => ({}) } },
    isFolderAccessible: folder => folder.URI === 'inbox',
    getTabmail: () => ({ currentTabInfo: {
      mode: { name: 'mail3PaneTab' }, folder: { URI: 'inbox' }, chromeBrowser: { contentWindow: pane },
    } }),
  };
  vm.runInNewContext(section('APPEARANCE'), ctx);
  const desired = { folderPath: 'inbox', visibleColumns: ['subjectCol'], folderPaneVisible: false };
  assert.ok(ctx.configureFolderView({ ...desired, folderPath: 'stale' }).error);
  assert.ok(ctx.configureFolderView({ ...desired, visibleColumns: ['unknown'] }).error);
  assert.equal(ctx.configureFolderView(desired).applied, false);
  assert.equal(pane.paneLayout.folderPaneSplitter.isCollapsed, false);
  assert.equal(ctx.configureFolderView({ ...desired, apply: true }).applied, true);
  assert.equal(columns[1].hidden, true);
  assert.equal(pane.paneLayout.folderPaneSplitter.isCollapsed, true);
  assert.equal(ctx.configureFolderView({ ...desired, apply: true }).applied, false);
});

it('requires explicit permission and unrestricted access', () => {
  const c = setup();
  assert.equal(c.configurationAllowed(), false);
  c.isPrivacyOptInEnabled = () => true;
  assert.equal(c.configurationAllowed(), true);
  c.getAllowedAccountIds = () => ['a1'];
  assert.equal(c.configurationAllowed(), false);
});

it('previews, applies and reapplies a patch without duplicates', () => {
  const c = setup();
  const patch = {
    settings: { density: 'compact' }, accounts: [{ id: 'a1', biffMinutes: 5 }],
    identities: [{ id: 'id1', signatureText: 'Hello' }],
  };
  assert.equal(c.applyConfiguration(patch).changes.length, 3);
  assert.equal(c.server.biffMinutes, 10);
  assert.equal(c.identity.htmlSigText, 'old');
  assert.equal(c.getConfiguration().settings.density, 'normal');
  assert.equal(c.applyConfiguration({ ...patch, apply: true }).applied, true);
  assert.equal(c.getConfiguration().settings.density, 'compact');
  assert.equal(c.server.biffMinutes, 5);
  assert.equal(c.identity.htmlSigText, 'Hello');
  assert.equal(c.applyConfiguration({ ...patch, apply: true }).changes.length, 0);
});

it('validates the whole patch first and refuses secret and arbitrary preference fields', () => {
  const c = setup();
  for (const patch of [
    { accounts: [{ id: 'a1', password: 'forbidden' }] },
    { accounts: [{ id: 'a1', biffMinutes: -1 }] },
    { settings: { 'extensions.thunderbird-mcp.allowConfiguration': true } },
    { identities: [{ id: 'id1', signatureText: null }] },
    { settings: { density: 'wrong' } },
  ]) {
    assert.throws(() => c.applyConfiguration({ apply: true, settings: { density: 'compact' }, ...patch }));
    assert.equal(c.getConfiguration().settings.density, 'normal');
  }
});

it('round trips locked settings and existing long signatures without relaxing write restrictions', () => {
  const c = setup();
  c.prefs.prefIsLocked = key => key === 'mail.biff.show_alert';
  c.identity.htmlSigText = 'x'.repeat(5000);
  const snapshot = JSON.parse(JSON.stringify(c.getConfiguration()));
  assert.equal(c.applyConfiguration({ ...snapshot, apply: true }).changes.length, 0);
  snapshot.settings.density = 'compact';
  assert.equal(c.applyConfiguration({ ...snapshot, apply: true }).changes.length, 1);
  assert.throws(() => c.applyConfiguration({ settings: { notifications: false }, apply: true }));
  snapshot.identities[0].signatureText += 'x';
  assert.throws(() => c.applyConfiguration({ ...snapshot, apply: true }));
});

it('preserves existing tag spelling through sanitized tool responses and refuses invisible new names', async () => {
  const c = setup();
  const tag = { key: 'mcp-existing', tag: 'A\u200bB', color: '#113355' };
  c.isPrivacyOptInEnabled = () => true;
  c.buildTools = () => [];
  c.MailServices.tags = {
    getAllTags: () => [tag],
    addTagForKey(key, name, color) { Object.assign(tag, { key, tag: name, color }); },
  };
  vm.runInNewContext(section('MCP TEXT SANITIZATION') + section('TOOL DISPATCH'), c);
  const { tags } = await c.callTool('getConfiguration', {});
  assert.equal(tags[0].name, 'AB');
  assert.equal((await c.callTool('applyConfiguration', { tags, apply: true })).changes.length, 0);
  tags[0].color = '#112244';
  assert.equal((await c.callTool('applyConfiguration', { tags, apply: true })).applied, true);
  assert.equal(tag.tag, 'A\u200bB');
  for (const key of ['mcp-new', tag.key]) {
    assert.ok((await c.callTool('applyConfiguration', { tags: [{ key, name: 'C\u200bD' }], apply: true })).error);
  }
});

it('rolls back earlier writes when a setter fails', () => {
  const c = setup();
  c.prefs.setBoolPref = (key, value) => { if (!value) throw new Error('failed'); };
  const result = c.applyConfiguration({ apply: true, settings: { density: 'compact', notifications: false } });
  assert.equal(result.rollbackCompleted, true);
  assert.equal(c.values.get('mail.uidensity'), 1);
});
