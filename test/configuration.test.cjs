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
