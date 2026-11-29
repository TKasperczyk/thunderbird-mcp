"use strict";

const { describe, it, after } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { makeAllowedTempDir } = require("./helpers/fixture-dir.cjs");
const { loadToolSchema } = require("./helpers/tool-schema.cjs");

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");
const WINDOWS = process.platform === "win32";
const ROOT = makeAllowedTempDir("tb-mcp-save-");
after(() => fs.rmSync(ROOT, { recursive: true, force: true }));
let fixtureCount = 0;

function snippet(name) {
  const start = source.indexOf(`// BEGIN ${name}`);
  const end = source.indexOf(`// END ${name}`, start);
  assert.ok(start >= 0 && end > start, `Missing production marker: ${name}`);
  return source.slice(start, end);
}

// nsIFile on the real file system. As in Gecko, normalize() resolves links
// on POSIX but only cleans the syntax on Windows.
class LocalFile {
  constructor(p) { this.path = p; }
  initWithPath(p) {
    if (!path.isAbsolute(p)) throw new Error("NS_ERROR_FILE_UNRECOGNIZED_PATH");
    this.path = p;
  }
  clone() { return new LocalFile(this.path); }
  append(name) { this.path = path.join(this.path, name); }
  get parent() { const up = path.dirname(this.path); return up === this.path ? null : new LocalFile(up); }
  get leafName() { return path.basename(this.path); }
  exists() { return fs.existsSync(this.path); }
  isDirectory() { return fs.statSync(this.path).isDirectory(); }
  isSymlink() { return fs.lstatSync(this.path).isSymbolicLink(); }
  isReadable() { return this.exists(); }
  get target() { return this.isSymlink() ? fs.realpathSync(this.path) : this.path; }
  normalize() { this.path = WINDOWS ? path.resolve(this.path) : fs.realpathSync(this.path); }
  create(_type, mode) { fs.mkdirSync(this.path, { mode }); }
  remove(recursive) { fs.rmSync(this.path, { recursive }); }
}

// A latin-1 byte string, as Thunderbird's message streams deliver it.
const latin1 = text => Buffer.from(text, "utf8").toString("latin1");
const PDF_BYTES = Buffer.from("%PDF-1.4\n%\xe2\xe3\n", "latin1");
const INNER = "From: sender@example.test\r\nTo: rcpt@example.test\r\nSubject: Inner\r\n\r\nOriginal message\r\n";
function certifiedMessage() {
  return [
    "From: posta-certificata@example.test",
    "To: rcpt@example.test",
    "Subject: =?UTF-8?Q?POSTA_CERTIFICATA:_Caf=C3=A9/plans?=",
    "MIME-Version: 1.0",
    "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha-256; boundary=\"s1\"",
    "",
    "--s1",
    "Content-Type: multipart/mixed; boundary=\"m1\"",
    "",
    "--m1",
    "Content-Type: text/plain; charset=UTF-8",
    "Content-Transfer-Encoding: 8bit",
    "",
    latin1("Messaggio di posta certificata"),
    "--m1",
    "Content-Type: application/pdf; name=\"report.pdf\"",
    "Content-Disposition: attachment; filename=\"report.pdf\"",
    "Content-Transfer-Encoding: base64",
    "",
    PDF_BYTES.toString("base64"),
    "--m1",
    "Content-Type: text/plain; name=\"notes.txt\"",
    "Content-Disposition: attachment; filename=\"notes.txt\"",
    "",
    "first",
    "--m1",
    "Content-Type: text/plain; name=\"NOTES.txt\"",
    "Content-Disposition: attachment; filename=\"NOTES.txt\"",
    "",
    "second",
    "--m1",
    "Content-Type: message/rfc822; name=\"postacert.eml\"",
    "Content-Disposition: inline; filename=\"postacert.eml\"",
    "",
    INNER,
    "--m1--",
    "",
    "--s1",
    "Content-Type: application/pkcs7-signature; name=\"smime.p7s\"",
    "Content-Disposition: attachment; filename=\"smime.p7s\"",
    "Content-Transfer-Encoding: base64",
    "",
    "MIAGCSqGSIb3DQEHAqCAMIACAQEx",
    "--s1--",
    "",
  ].join("\r\n");
}
const PLAIN = "From: a@example.test\r\nSubject: Hello\r\nContent-Type: text/plain\r\n\r\nBody \xe9\r\n";

function loadSaveMessage(options = {}) {
  const dir = path.join(ROOT, `case${++fixtureCount}`);
  fs.mkdirSync(dir);
  const raw = options.raw ?? PLAIN;
  const calls = { reads: 0, finds: 0 };
  const folder = {
    URI: "mailbox://nobody@Local%20Folders/Inbox",
    server: { type: "none" },
    getMsgInputStream() {
      calls.reads++;
      return { data: raw, pos: 0, available() { return this.data.length - this.pos; }, close() {} };
    },
  };
  const hdr = {
    messageId: "msg-1@example.test", flags: 0, folder,
    // 2026-01-31 09:05:07 local time, in PRTime microseconds.
    date: options.date ?? new Date(2026, 0, 31, 9, 5, 7).getTime() * 1000,
    mime2DecodedSubject: options.subject ?? "Hello: world/again",
  };
  // Output streams on the real file system: PR_EXCL maps to "wx", and the
  // safe stream writes a temporary file that finish() renames into place.
  function outputStream(safe) {
    return {
      QueryInterface() { return this; },
      init(file, flags) {
        this.target = file.path;
        this.path = safe ? `${file.path}.tmp` : file.path;
        this.fd = fs.openSync(this.path, flags & 0x80 ? "wx" : "w");
      },
      write(bytes) {
        if (options.failWrite && path.basename(this.target) === options.failWrite) throw new Error("disk full");
        fs.writeSync(this.fd, Buffer.from(bytes));
      },
      finish() { fs.closeSync(this.fd); this.fd = null; fs.renameSync(this.path, this.target); },
      close() {
        if (this.fd === null) return;
        fs.closeSync(this.fd);
        this.fd = null;
        if (safe) fs.rmSync(this.path);
      },
    };
  }
  const sandbox = {
    Ci: { nsIFile: { DIRECTORY_TYPE: 1 }, nsIFileOutputStream: {}, nsIBinaryOutputStream: {}, nsISafeOutputStream: {} },
    Cr: {},
    TextDecoder,
    atob: globalThis.atob,
    btoa: globalThis.btoa,
    Services: { appinfo: { OS: WINDOWS ? "WINNT" : "Linux" } },
    Components: { isSuccessCode: status => status === 0 },
    NetUtil: {
      readInputStreamToString(stream, count) {
        const chunk = stream.data.slice(stream.pos, stream.pos + count);
        stream.pos += chunk.length;
        return chunk;
      },
    },
    Cc: {
      "@mozilla.org/file/local;1": { createInstance: () => new LocalFile("") },
      "@mozilla.org/network/file-output-stream;1": { createInstance: () => outputStream(false) },
      "@mozilla.org/network/safe-file-output-stream;1": { createInstance: () => outputStream(true) },
      "@mozilla.org/binaryoutputstream;1": { createInstance: () => ({
        setOutputStream(stream) { this.stream = stream; },
        writeByteArray(bytes) { this.stream.write(bytes); },
      }) },
    },
    console: { log: console.log, warn() {}, error() {} },
    isToolEnabled: name => !(options.disabledTools || []).includes(name),
    isPrivacyOptInEnabled: () => options.allowEncrypted === true,
    classifyRawMessageReadSafety: () => options.safety || "clear",
    getThunderbirdProfileRoots: () => options.profileRoots || [],
    findMessage() {
      calls.finds++;
      return options.findError ? { error: options.findError } : { msgHdr: hdr, folder };
    },
  };
  vm.createContext(sandbox);
  vm.runInContext([
    snippet("SENSITIVE ATTACHMENT PATH HELPERS"), snippet("TWO DIGIT PADDING"),
    source.match(/^const formatLocalDay = .*$/m)[0],
    "const PREF_ALLOW_ENCRYPTED_MESSAGES = 'allowEncryptedMessages';",
    "function createLocalFile(path) { const file = Cc['@mozilla.org/file/local;1'].createInstance(Ci.nsIFile); file.initWithPath(path); return file; }",
    snippet("RAW MIME PARSING HELPERS"), snippet("RAW MIME ATTACHMENT HELPERS"),
    snippet("SAVE MESSAGE TOOL"), snippet("TOOL CALL DISPATCH"),
    "function decodeMimeHeaderValue(value) { return value ? (decodeRawMimeEncodedWords(value) ?? value) : \"\"; }",
  ].join("\n"), sandbox);
  return {
    dir, calls,
    save(args = {}) {
      return sandbox.dispatchTool("saveMessage", { messageId: hdr.messageId, folderPath: folder.URI, directory: dir, ...args });
    },
  };
}

const read = file => fs.readFileSync(file).toString("latin1");
const listing = dir => fs.readdirSync(dir).sort();

describe("saveMessage writes files, never content", () => {
  it("saves the raw source byte for byte under a name from the local date and subject", async () => {
    const { save, dir } = loadSaveMessage();
    const result = await save();
    assert.equal(result.success, true, result.error);
    assert.deepEqual(Object.keys(result).sort(), ["bytes", "messageId", "path", "success"]);
    assert.equal(result.path, path.join(dir, "2026-01-31_09-05-07 Hello_ world_again.eml"));
    assert.equal(result.bytes, PLAIN.length);
    assert.equal(read(result.path), PLAIN);
    assert.deepEqual(listing(dir), ["2026-01-31_09-05-07 Hello_ world_again.eml"]);
  });

  it("writes attachments and attached messages, but not the detached signature", async () => {
    const { save, dir } = loadSaveMessage({ raw: certifiedMessage() });
    const result = await save({ fileName: "receipt.eml", includeAttachments: true });
    assert.equal(result.success, true, result.error);
    assert.equal(read(result.path), certifiedMessage());
    const folder = path.join(dir, "receipt_attachments");
    assert.deepEqual(listing(dir), ["receipt.eml", "receipt_attachments"]);
    assert.deepEqual(Array.from(result.attachments, att => ({ ...att })), [
      { name: "report.pdf", contentType: "application/pdf", path: path.join(folder, "report.pdf"), bytes: PDF_BYTES.length },
      { name: "notes.txt", contentType: "text/plain", path: path.join(folder, "notes.txt"), bytes: 5 },
      // Names that differ only in case would collide on Windows and macOS.
      { name: "NOTES.txt", contentType: "text/plain", path: path.join(folder, "NOTES_2.txt"), bytes: 6 },
      { name: "postacert.eml", contentType: "message/rfc822", path: path.join(folder, "postacert.eml"), bytes: INNER.length },
    ]);
    assert.deepEqual(fs.readFileSync(path.join(folder, "report.pdf")), PDF_BYTES);
    assert.equal(read(path.join(folder, "postacert.eml")), INNER);
  });

  it("returns an empty list and creates no folder when there are no attachments", async () => {
    const { save, dir } = loadSaveMessage();
    const result = await save({ fileName: "plain.eml", includeAttachments: true });
    assert.deepEqual(Array.from(result.attachments), []);
    assert.deepEqual(listing(dir), ["plain.eml"]);
  });

  it("falls back to the date alone, then to message.eml, and keeps names off Windows devices", async () => {
    const name = async options => path.basename((await loadSaveMessage(options).save()).path);
    assert.equal(await name({ subject: "" }), "2026-01-31_09-05-07.eml");
    assert.equal(await name({ subject: "", date: 0 }), "message.eml");
    assert.equal(await name({ subject: "CON", date: 0 }), "_CON.eml");
    assert.equal(await name({ subject: ` ..${"x".repeat(200)}`, date: 0 }), `${"x".repeat(150)}.eml`);
  });
});

describe("saveMessage refuses unsafe targets", () => {
  for (const fileName of ["../escape.eml", "sub/x.eml", "sub\\x.eml", "C:x.eml", "CON.eml", "nul", ".hidden.eml", "x.eml.", "x.eml ", " x.eml", "a\tb.eml", ""]) {
    it(`refuses fileName ${JSON.stringify(fileName)} before reading the message`, async () => {
      const { save, dir, calls } = loadSaveMessage();
      const result = await save({ fileName });
      assert.match(result.error, /fileName must be a plain file name/);
      assert.equal(calls.reads, 0);
      assert.deepEqual(listing(dir), []);
    });
  }

  it("refuses an existing file unless overwrite is true, then replaces it", async () => {
    const { save, dir } = loadSaveMessage();
    const file = path.join(dir, "kept.eml");
    fs.writeFileSync(file, "old");
    const refused = await save({ fileName: "kept.eml" });
    assert.match(refused.error, /File already exists/);
    assert.equal(fs.readFileSync(file, "utf8"), "old");
    const replaced = await save({ fileName: "kept.eml", overwrite: true });
    assert.equal(replaced.success, true, replaced.error);
    assert.equal(read(file), PLAIN);
    assert.deepEqual(listing(dir), ["kept.eml"], "no temporary file is left behind");
  });

  it("refuses an existing attachments folder unless overwrite is true", async () => {
    const { save, dir } = loadSaveMessage({ raw: certifiedMessage() });
    fs.mkdirSync(path.join(dir, "receipt_attachments"));
    const refused = await save({ fileName: "receipt.eml", includeAttachments: true });
    assert.match(refused.error, /Attachments folder already exists/);
    assert.deepEqual(listing(dir), ["receipt_attachments"]);
    const replaced = await save({ fileName: "receipt.eml", includeAttachments: true, overwrite: true });
    assert.equal(replaced.success, true, replaced.error);
    assert.equal(replaced.attachments.length, 4);
  });

  it("refuses dot directories, the Thunderbird profile, missing and relative directories", async () => {
    const ctx = loadSaveMessage();
    const hidden = path.join(ctx.dir, ".secret");
    const profile = path.join(ctx.dir, "profile");
    fs.mkdirSync(hidden);
    fs.mkdirSync(path.join(profile, "sub"), { recursive: true });
    const guarded = loadSaveMessage({ profileRoots: [profile] });
    assert.match((await ctx.save({ directory: hidden })).error, /Sensitive directory blocked/);
    assert.match((await guarded.save({ directory: path.join(profile, "sub") })).error, /Sensitive directory blocked/);
    assert.match((await ctx.save({ directory: path.join(ctx.dir, "missing") })).error, /Directory not found/);
    assert.match((await ctx.save({ directory: "relative" })).error, /absolute path/);
    assert.equal(ctx.calls.reads + guarded.calls.reads, 0);
    assert.deepEqual(listing(hidden), []);
  });

  it("refuses a directory that resolves into a protected one through a link", async () => {
    const { save, dir, calls } = loadSaveMessage();
    const hidden = path.join(dir, ".secret");
    fs.mkdirSync(hidden);
    // A junction on Windows (no privilege needed), a directory symlink elsewhere.
    fs.symlinkSync(hidden, path.join(dir, "link"), "junction");
    const result = await save({ directory: path.join(dir, "link") });
    assert.match(result.error, WINDOWS ? /junction directory blocked/ : /Sensitive directory blocked/);
    assert.equal(calls.reads, 0);
    assert.deepEqual(listing(hidden), []);
  });

  it("refuses to replace a file through a symbolic link", { skip: WINDOWS && "creating file symlinks needs a privilege on Windows" }, async () => {
    const { save, dir } = loadSaveMessage();
    const outside = path.join(dir, "outside.txt");
    fs.writeFileSync(outside, "keep");
    fs.symlinkSync(outside, path.join(dir, "link.eml"));
    const result = await save({ fileName: "link.eml", overwrite: true });
    assert.match(result.error, /Symlinked file blocked/);
    assert.equal(fs.readFileSync(outside, "utf8"), "keep");
  });
});

describe("saveMessage follows the read rules of getMessage", () => {
  it("refuses encrypted or unverifiable messages unless encrypted access is allowed", async () => {
    for (const safety of ["encrypted", "unknown"]) {
      const { save, dir } = loadSaveMessage({ safety });
      assert.match((await save()).error, /cannot be saved while encrypted message access is off/);
      assert.deepEqual(listing(dir), []);
    }
    const allowed = loadSaveMessage({ safety: "encrypted", allowEncrypted: true });
    assert.equal((await allowed.save()).success, true);
  });

  it("stops when the tool is disabled or the message cannot be found", async () => {
    const disabled = loadSaveMessage({ disabledTools: ["saveMessage"] });
    assert.match((await disabled.save()).error, /Tool 'saveMessage' is disabled/);
    assert.deepEqual(listing(disabled.dir), []);
    const missing = loadSaveMessage({ findError: "Message not found" });
    assert.equal((await missing.save()).error, "Message not found");
  });

  it("removes the files it created when a write fails", async () => {
    const { save, dir } = loadSaveMessage({ raw: certifiedMessage(), failWrite: "postacert.eml" });
    const result = await save({ fileName: "receipt.eml", includeAttachments: true });
    assert.equal(result.error, "disk full");
    assert.deepEqual(listing(dir), []);
  });
});

describe("saveMessage schema", () => {
  it("requires the message, its folder and a directory", () => {
    const tool = loadToolSchema().buildTools().find(t => t.name === "saveMessage");
    assert.deepEqual(Array.from(tool.inputSchema.required), ["messageId", "folderPath", "directory"]);
    assert.deepEqual(Object.keys(tool.inputSchema.properties).sort(),
      ["directory", "fileName", "folderPath", "includeAttachments", "messageId", "overwrite"]);
    assert.equal(tool.group, "messages");
  });
});
