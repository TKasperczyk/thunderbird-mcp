"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");

function snippet(name) {
  const start = source.indexOf(`// BEGIN ${name}`);
  const end = source.indexOf(`// END ${name}`, start);
  assert.ok(start >= 0 && end > start, `Missing production marker: ${name}`);
  return source.slice(start, end);
}

function loadHelpers() {
  const sandbox = {};
  vm.runInNewContext(
    `${snippet("COMPOSE EMPTY CARET BLOCK")}\nthis.helpers = { findEmptyCaretBlock, removeEmptyCaretBlock };`,
    sandbox,
  );
  return sandbox.helpers;
}

// Just enough DOM for the helpers: element/text nodes, parent links,
// textContent, classList, querySelector by tag name, and a collapsed selection.
class FakeNode {
  constructor(nodeName, { text = "", classes = [], children = [] } = {}) {
    this.nodeName = nodeName;
    this.nodeType = nodeName === "#text" ? 3 : 1;
    this.text = text;
    this.classes = new Set(classes);
    this.classList = { contains: c => this.classes.has(c) };
    this.parentNode = null;
    this.childNodes = [];
    for (const child of children) this.append(child);
  }
  append(child) { child.parentNode = this; this.childNodes.push(child); return child; }
  get textContent() {
    return this.nodeType === 3 ? this.text : this.childNodes.map(c => c.textContent).join("");
  }
  get isConnected() {
    let node = this;
    while (node.parentNode) node = node.parentNode;
    return node.nodeName === "#document";
  }
  get previousSibling() {
    if (!this.parentNode) return null;
    const siblings = this.parentNode.childNodes;
    return siblings[siblings.indexOf(this) - 1] || null;
  }
  get nextSibling() {
    if (!this.parentNode) return null;
    const siblings = this.parentNode.childNodes;
    return siblings[siblings.indexOf(this) + 1] || null;
  }
  contains(node) {
    for (let n = node; n; n = n.parentNode) if (n === this) return true;
    return false;
  }
  querySelector(selector) {
    const tags = selector.split(",").map(s => s.trim().toUpperCase());
    const walk = node => {
      for (const child of node.childNodes) {
        if (tags.includes(child.nodeName)) return child;
        const found = walk(child);
        if (found) return found;
      }
      return null;
    };
    return walk(this);
  }
  remove() {
    if (!this.parentNode) return;
    const siblings = this.parentNode.childNodes;
    siblings.splice(siblings.indexOf(this), 1);
    this.parentNode = null;
  }
}

const p = (...children) => new FakeNode("P", { children });
const text = t => new FakeNode("#text", { text: t });
const br = () => new FakeNode("BR");

function makeDoc(bodyChildren) {
  const doc = new FakeNode("#document");
  const body = doc.append(new FakeNode("BODY", { children: bodyChildren }));
  const selection = {
    anchorNode: null,
    isCollapsed: true,
    collapse(node) { this.anchorNode = node; },
  };
  return { body, getSelection: () => selection, selection };
}

// Simulates Gecko inserting block content before the caret paragraph, which
// stays in place, empty, with the caret in it.
function insertBlocksBefore(doc, target, blocks) {
  const siblings = doc.body.childNodes;
  const index = siblings.indexOf(target);
  for (const [i, block] of blocks.entries()) {
    block.parentNode = doc.body;
    siblings.splice(index + i, 0, block);
  }
}

describe("reply body insertion: empty caret paragraph", () => {
  it("removes the empty paragraph left after block content", () => {
    const { findEmptyCaretBlock, removeEmptyCaretBlock } = loadHelpers();
    const caretP = p(br());
    const signature = new FakeNode("DIV", { classes: ["moz-signature"], children: [text("-- sig")] });
    const doc = makeDoc([caretP, signature]);
    doc.selection.anchorNode = caretP;

    const found = findEmptyCaretBlock(doc);
    assert.equal(found, caretP);
    const thanks = p(text("Thanks"));
    insertBlocksBefore(doc, caretP, [p(text("Hi")), thanks]);

    assert.equal(removeEmptyCaretBlock(doc, found), true);
    assert.deepEqual(doc.body.childNodes.map(n => n.textContent), ["Hi", "Thanks", "-- sig"]);
    assert.equal(doc.selection.anchorNode, thanks, "caret moves to the end of the reply text");
  });

  it("removes the empty half when Gecko splits the caret paragraph", () => {
    const { findEmptyCaretBlock, removeEmptyCaretBlock } = loadHelpers();
    const caretP = p(br());
    const doc = makeDoc([caretP]);
    doc.selection.anchorNode = caretP;
    const found = findEmptyCaretBlock(doc);

    // Original paragraph receives the first block, a new empty one follows.
    caretP.childNodes = [];
    caretP.append(text("Hi"));
    const thanks = doc.body.append(p(text("Thanks")));
    const tail = doc.body.append(p(br()));
    doc.selection.anchorNode = thanks.childNodes[0];

    assert.equal(removeEmptyCaretBlock(doc, found), true);
    assert.equal(tail.isConnected, false);
    assert.deepEqual(doc.body.childNodes.map(n => n.textContent), ["Hi", "Thanks"]);
  });

  it("keeps the paragraph when the inserted text ended up in it", () => {
    const { findEmptyCaretBlock, removeEmptyCaretBlock } = loadHelpers();
    const caretP = p(br());
    const doc = makeDoc([caretP]);
    doc.selection.anchorNode = caretP;
    const found = findEmptyCaretBlock(doc);
    caretP.append(text("Thanks"));

    assert.equal(removeEmptyCaretBlock(doc, found), false);
    assert.equal(caretP.isConnected, true);
  });

  it("does nothing when the caret was not in an empty paragraph", () => {
    const { findEmptyCaretBlock, removeEmptyCaretBlock } = loadHelpers();
    const written = p(text("draft text"));
    const doc = makeDoc([written, p(br())]);
    doc.selection.anchorNode = written.childNodes[0];

    const found = findEmptyCaretBlock(doc);
    assert.equal(found, null);
    assert.equal(removeEmptyCaretBlock(doc, found), false);
    assert.equal(doc.body.childNodes.length, 2);
  });

  it("never treats signature, cite prefix or image blocks as empty", () => {
    const { findEmptyCaretBlock } = loadHelpers();
    for (const block of [
      new FakeNode("DIV", { classes: ["moz-signature"] }),
      new FakeNode("DIV", { classes: ["moz-cite-prefix"] }),
      p(new FakeNode("IMG")),
      new FakeNode("BLOCKQUOTE"),
    ]) {
      const doc = makeDoc([block]);
      doc.selection.anchorNode = block;
      assert.equal(findEmptyCaretBlock(doc), null, block.nodeName);
    }
  });

  it("ignores a caret directly in <body>", () => {
    const { findEmptyCaretBlock } = loadHelpers();
    const doc = makeDoc([p(br())]);
    doc.selection.anchorNode = doc.body;
    assert.equal(findEmptyCaretBlock(doc), null);
  });
});
