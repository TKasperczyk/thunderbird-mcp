'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function runtime() {
  let serial = 0;
  let allowed = true;
  const windows = [];
  const scope = {
    Services: {
      wm: { getEnumerator: () => windows },
      uuid: { generateUUID: () => String(++serial) },
    },
    Ci: { nsIMsgCompType: { New: 0 } },
    getAccessibleAccounts: () => allowed ? [{ identities: [{ key: 'id1' }] }] : [],
  };
  const api = fs.readFileSync(require.resolve('../extension/mcp_server/api.js'), 'utf8');
  vm.runInNewContext(api.split('// BEGIN LIVE COMPOSE')[1].split('// END LIVE COMPOSE')[0], scope);

  function open() {
    const subject = { value: 'Same title', dispatchEvent(event) { this.event = event.type; } };
    let range;
    const commands = [];
    const signature = { closest: () => null, parentElement: { isContentEditable: true } };
    const selection = {
      rangeCount: 0,
      removeAllRanges() { range = null; this.rangeCount = 0; },
      addRange(r) { range = r; this.rangeCount++; },
    };
    const doc = {
      defaultView: { NodeFilter: { SHOW_TEXT: 4 } },
      body: { isContentEditable: true, innerHTML: 'Original', querySelectorAll: () => [signature] },
      createRange: () => ({
        setStartBefore(node) { assert.equal(node, signature); this.start = doc.body.innerHTML.length; },
        selectNodeContents() { this.start = 0; this.end = doc.body.innerHTML.length; },
        collapse(start) {
          if (start) this.end = this.start;
          else this.start = this.end;
        },
        setStart(node, start) { this.start = start; },
        setEnd(node, end) { this.end = end; },
      }),
      createTreeWalker() {
        const node = { data: doc.body.innerHTML, parentElement: { isContentEditable: true, closest: () => null } };
        const nodes = [node];
        return { nextNode: () => nodes.shift() };
      },
      getSelection: () => selection,
      execCommand(command, ui, value) {
        commands.push(command);
        const text = doc.body.innerHTML;
        doc.body.innerHTML = text.slice(0, range.start) + value + text.slice(range.end);
        return true;
      },
    };
    const win = {
      subject, doc, commands,
      Event: class { constructor(type) { this.type = type; } },
      gMsgCompose: { type: 0, editor: {}, identity: { key: 'id1' } },
      document: { getElementById: () => subject },
      getBrowser: () => ({ contentDocument: doc }),
    };
    windows.push(win);
    return win;
  }
  return { open, windows, restrict() { allowed = false; }, list: scope.listComposeWindows, edit: scope.updateComposeWindow };
}

describe('editing a live composition', () => {
  it('targets the listed window after reordering and keeps the editor contents private', () => {
    const r = runtime();
    const first = r.open();
    const second = r.open();
    const [a, b] = r.list();
    assert.notEqual(a.windowId, b.windowId);
    assert.deepEqual(Object.keys(b).sort(), ['identity', 'revision', 'subject', 'windowId']);
    r.windows.reverse();
    assert.ok(r.edit({ ...b, appendText: '\n<literal>', subject: 'Edited' }).success);
    assert.equal(first.doc.body.innerHTML, 'Original');
    assert.equal(first.subject.value, 'Same title');
    assert.equal(second.doc.body.innerHTML, 'Original\n<literal>');
    assert.deepEqual(second.commands, ['insertText']);
    assert.equal(second.subject.event, 'input');
    assert.equal(second.gMsgCompose.bodyModified, true);
    assert.equal(second.gContentChanged, true);
    assert.ok(r.edit({ ...b, appendText: 'again' }).error);
  });

  it('skips quoted signatures and appends at the end when no own signature exists', () => {
    const r = runtime();
    const w = r.open();
    const [own] = w.doc.body.querySelectorAll();
    const quoted = { closest: selector => selector.includes('blockquote'), parentElement: own.parentElement };
    for (const signatures of [[quoted, own], [quoted], []]) {
      w.doc.body.querySelectorAll = () => signatures;
      const before = w.doc.body.innerHTML;
      assert.ok(r.edit({ ...r.list()[0], appendText: ' link' }).success);
      assert.equal(w.doc.body.innerHTML, before + ' link');
    }
  });

  for (const throws of [false, true]) {
    it(`restores a backward selection when the editor ${throws ? 'throws' : 'refuses'}`, () => {
      const r = runtime();
      const w = r.open();
      const selection = w.doc.getSelection();
      const original = [{}, 5, {}, 2];
      let restored;
      Object.assign(selection, {
        rangeCount: 1, anchorNode: original[0], anchorOffset: 5, focusNode: original[2], focusOffset: 2,
        setBaseAndExtent(...args) { restored = args; },
      });
      w.doc.execCommand = () => {
        if (throws) throw new Error('forced failure');
        return false;
      };
      const edit = () => r.edit({ ...r.list()[0], find: 'Orig', replacement: 'test', subject: 'Changed' });
      if (throws) assert.throws(edit, /forced failure/);
      else assert.ok(edit().error);
      assert.deepEqual(restored, original);
      assert.equal(w.subject.value, 'Same title');
      assert.equal(w.gContentChanged, undefined);
    });
  }

  it('rejects stale subject, body, identity, locked, closed and restricted windows', () => {
    for (const change of [
      w => { w.subject.value = 'user edit'; },
      w => { w.doc.body.innerHTML = 'new text'; },
      w => { w.gCurrentIdentity = { key: 'other' }; },
      w => { w.gWindowLocked = true; },
      w => { w.closed = true; },
      w => { w.gMsgCompose.type = 1; },
      w => { w.gSaveOperationInProgress = true; },
      w => { w.gSendOperationInProgress = true; },
      (w, r) => r.restrict(),
    ]) {
      const r = runtime();
      const w = r.open();
      const [old] = r.list();
      change(w, r);
      assert.ok(r.edit({ ...old, appendText: 'blocked' }).error);
      assert.deepEqual(w.commands, []);
      assert.equal(w.gContentChanged, undefined);
    }
  });

  it('requires an unambiguous exact match before changing any field', () => {
    const r = runtime();
    const w = r.open();
    const [target] = r.list();
    for (const args of [
      { find: 'i', replacement: 'x' }, { find: 'z', replacement: 'x' },
      { find: 'Orig' }, { replacement: 'x' }, { subject: 'a\nb' },
      { appendText: 'x', find: 'Orig', replacement: '' },
    ]) {
      assert.ok(r.edit({ ...target, subject: 'Updated', ...args }).error);
      assert.equal(w.subject.value, 'Same title');
    }
    assert.ok(r.edit({ ...target, find: 'Orig', replacement: 'ord' }).success);
    assert.equal(w.doc.body.innerHTML, 'ordinal');
    assert.ok(r.edit({ ...r.list()[0], find: 'al', replacement: '' }).success);
    assert.equal(w.doc.body.innerHTML, 'ordin');
    assert.deepEqual(w.commands, ['insertText', 'delete']);
  });
});
