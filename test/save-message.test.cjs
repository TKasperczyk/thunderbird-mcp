'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { it } = require('node:test');
const { handleMessage, readBridgeConfig, saveMessageToDisk } = require('./helpers/bridge.cjs');
const { makeAllowedTempDir } = require('./helpers/fixture-dir.cjs');
const { loadPrivacyRuntime } = require('./helpers/privacy-access.cjs');

const SAVE_ROOT = 'THUNDERBIRD_MCP_SAVE_ROOT';
const WINDOWS = process.platform === 'win32';
const SUBJECT = 'Release notes';
const BOUNDARY = 'boundary.with+punctuation';
const MULTIPART = [
  'Subject: Release notes',
  'Content-Type: multipart/mixed;',
  ` boundary="${BOUNDARY}"`,
  '',
  `--${BOUNDARY}`,
  'Content-Type: text/plain; charset=iso-8859-1',
  '',
  'caf\xe9',
  `--${BOUNDARY}--`,
  '',
].join('\r\n');
const SINGLE_PART = 'Subject: Release notes\r\n\r\ncaf\xe9';

function fixture(t) {
  const tmp = makeAllowedTempDir('tb-mcp-save-');
  t.after(() => fs.rmSync(tmp, { recursive: true, force: true }));
  const root = path.join(tmp, 'saves');
  const destDir = path.join(root, 'archives', 'new');
  fs.mkdirSync(root, { mode: 0o700 });
  return {
    tmp, root, destDir,
    args: { messageId: 'message@example.test', folderPath: 'mailbox://local/Inbox', destDir },
    options: { saveRoot: root, osImpl: { tmpdir: () => tmp, homedir: () => tmp } },
  };
}

function exportFile(tmp, filename, content) {
  const directory = path.join(tmp, 'thunderbird-mcp', 'message_example_test');
  fs.mkdirSync(directory, { recursive: true });
  const filePath = path.join(directory, filename);
  fs.writeFileSync(filePath, content);
  return filePath;
}

function toolResponse(data) {
  return { result: { content: [{ type: 'text', text: JSON.stringify(data) }] } };
}

function messageReader({ rawSource = MULTIPART, subject = SUBJECT, attachments = [] } = {}) {
  return async request => {
    assert.equal(request.params.name, 'getMessage');
    const args = request.params.arguments;
    assert.ok(args.messageId);
    assert.ok(args.folderPath);
    return toolResponse(args.rawSource ? { rawSource, subject } : { attachments });
  };
}

it('advertises saveMessage only with a save root and getMessage in the extension list', async (t) => {
  const { root } = fixture(t);
  const list = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' });
  const original = await loadPrivacyRuntime().http('tools/list');
  const disabled = await loadPrivacyRuntime({ initial: { PREF_DISABLED_TOOLS: '["getMessage"]' } }).http('tools/list');
  const off = await handleMessage(list, readBridgeConfig({ [SAVE_ROOT]: '' }), async () => original);
  assert.deepEqual(off, original);
  const on = readBridgeConfig({ [SAVE_ROOT]: root });
  const response = await handleMessage(list, on, async () => original);
  assert.deepEqual(response.result.tools.slice(0, -1), original.result.tools);
  assert.equal(response.result.tools.at(-1).name, 'saveMessage');
  assert.deepEqual(await handleMessage(list, on, async () => disabled), disabled);
});

it('gates PDF discovery and refuses extra arguments before reading mail', async (t) => {
  const { root, args } = fixture(t);
  const list = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' });
  const original = { result: { tools: [{ name: 'getMessage' }] } };
  const config = readBridgeConfig({ [SAVE_ROOT]: root, THUNDERBIRD_MCP_PDF_PYTHON: process.execPath });
  const response = await handleMessage(list, config, async () => original);
  assert.equal(response.result.tools.at(-1).name, 'exportMessagePdf');
  const disabled = { result: { tools: [] } };
  assert.deepEqual(await handleMessage(list, config, async () => disabled), disabled);
  for (const extra of [{ overwrite: true }, { headers: 'raw' }, { embedAttachments: 'true' }]) {
    const request = JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/call',
      params: { name: 'exportMessagePdf', arguments: { ...args, ...extra } } });
    const result = await handleMessage(request, config, () => assert.fail('Unexpected forwarding'));
    assert.match(result.error.message, /Invalid PDF options|Unexpected PDF argument/);
  }
});

it('exports a PDF through the optional interpreter without writing an EML', {
  skip: !process.env.TEST_PDF_PYTHON,
}, async (t) => {
  const { root, args } = fixture(t);
  const request = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/call',
    params: { name: 'exportMessagePdf', arguments: args } });
  const config = readBridgeConfig({ [SAVE_ROOT]: root, THUNDERBIRD_MCP_PDF_PYTHON: process.env.TEST_PDF_PYTHON });
  const response = await handleMessage(request, config, messageReader());
  assert.ifError(response.error);
  const { pdfPath } = JSON.parse(response.result.content[0].text);
  assert.equal(fs.readFileSync(pdfPath).subarray(0, 5).toString(), '%PDF-');
  assert.deepEqual(fs.readdirSync(args.destDir), [`${SUBJECT}.pdf`]);
});

it('refuses dispatch without a save root, including the legacy toggle', async (t) => {
  const { args, destDir } = fixture(t);
  const warnings = [];
  const config = readBridgeConfig({ THUNDERBIRD_MCP_SAVE_MESSAGE: '1' }, warning => warnings.push(warning));
  assert.match(warnings[0], /THUNDERBIRD_MCP_SAVE_MESSAGE.*THUNDERBIRD_MCP_SAVE_ROOT/);
  const response = await handleMessage(JSON.stringify({
    jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'saveMessage', arguments: args },
  }), config, () => assert.fail('Unexpected forwarding'));
  assert.match(response.error.message, /disabled.*THUNDERBIRD_MCP_SAVE_ROOT/);
  assert.ok(!fs.existsSync(destDir));
});

it('rejects invalid roots, network destinations, and lexical escapes with zero filesystem calls', async () => {
  const calls = [];
  const fsImpl = new Proxy({}, { get: (_, key) => (...args) => {
    calls.push([key, ...args]);
    throw new Error('Unexpected filesystem call');
  } });
  const baseArgs = { messageId: 'm', folderPath: 'f' };
  const winRoot = 'C:\\saves';
  const networkPaths = ['\\\\server\\share', '//server/share', '\\\\?\\C:\\saves', '\\\\.\\C:\\saves', '/\\server/share'];
  for (const pathImpl of [path.win32, path.posix]) {
    const root = pathImpl === path.win32 ? winRoot : '/saves';
    const outside = pathImpl === path.win32 ? 'C:\\saves-copy' : '/saves-copy';
    for (const saveRoot of ['relative', ...networkPaths]) {
      await assert.rejects(saveMessageToDisk({
        args: { ...baseArgs, destDir: root }, saveRoot, pathImpl, fsImpl,
      }), /THUNDERBIRD_MCP_SAVE_ROOT must be an absolute local path/);
    }
    const invalidDestinations = ['relative', `${root}/archive `, ...networkPaths, ...networkPaths.map(value => `  ${value}`)];
    if (pathImpl === path.win32) invalidDestinations.push('C:sub', '\\saves');
    for (const destDir of invalidDestinations) {
      await assert.rejects(saveMessageToDisk({
        args: { ...baseArgs, destDir }, saveRoot: root, pathImpl, fsImpl,
      }), /destDir must be a trimmed absolute local path/);
    }
    await assert.rejects(saveMessageToDisk({
      args: { ...baseArgs, destDir: outside }, saveRoot: root, pathImpl, fsImpl,
    }), /destDir is outside THUNDERBIRD_MCP_SAVE_ROOT/);
  }
  assert.deepEqual(calls, []);
});

it('checks canonical Windows path segments case-sensitively and ignores drive-letter case', async () => {
  const saveRoot = 'C:\\Exports';
  const args = { messageId: 'm', folderPath: 'f', destDir: 'c:\\exports\\archive' };
  let canonicalDest = 'C:\\exports\\archive';
  const fsImpl = {
    realpathSync: requested => requested === saveRoot ? saveRoot : canonicalDest,
    statSync: () => ({ isDirectory: () => true }),
  };
  const options = { args, saveRoot, pathImpl: path.win32, fsImpl };
  await assert.rejects(saveMessageToDisk({
    ...options, fetchMessage: () => assert.fail('Unexpected getMessage for a sibling directory'),
  }), /destDir resolves outside THUNDERBIRD_MCP_SAVE_ROOT/);

  canonicalDest = 'c:\\Exports\\archive';
  await assert.rejects(saveMessageToDisk({
    ...options, fetchMessage: async () => toolResponse({ error: 'Accepted the canonical destination' }),
  }), /Accepted the canonical destination/);
});

it('rejects credential files, credential directories, project instructions, and profiles', async (t) => {
  const { args, root, options } = fixture(t);
  const fsImpl = new Proxy({}, { get: (_, key) => assert.fail(`Unexpected filesystem access: ${String(key)}`) });
  for (const invalid of ['.bashrc', '.ssh/', 'project/CLAUDE.md', '.thunderbird/profile']) {
    const dir = path.join(root, invalid);
    await assert.rejects(saveMessageToDisk({ ...options, fsImpl, args: { ...args, destDir: dir } }), /Sensitive save directory/);
    await assert.rejects(saveMessageToDisk({
      ...options, fsImpl, saveRoot: dir, args: { ...args, destDir: dir },
    }), /Invalid THUNDERBIRD_MCP_SAVE_ROOT.*Sensitive save directory/);
  }
  // An attachment named like project instructions must not replace the file.
  fs.mkdirSync(args.destDir, { recursive: true });
  const instructions = path.join(args.destDir, 'CLAUDE.md');
  fs.writeFileSync(instructions, 'original');
  const filePath = exportFile(path.dirname(root), 'att', 'replacement');
  const result = await saveMessageToDisk({
    ...options,
    args: { ...args, saveEml: false, saveAttachments: true, overwrite: true },
    fetchMessage: messageReader({ attachments: [{ name: path.basename(instructions), filePath }] }),
  });
  assert.match(result.skippedAttachments[0].reason, /Sensitive save filename/);
  assert.equal(fs.readFileSync(instructions, 'utf8'), 'original');
});

it('refuses an escaped symlink ancestor and a resolved sensitive directory', { skip: WINDOWS }, async (t) => {
  const { tmp, root, args, options } = fixture(t);
  const outside = path.join(tmp, 'outside');
  const sensitive = path.join(root, '.ssh');
  fs.mkdirSync(outside);
  fs.mkdirSync(sensitive);
  for (const [target, error] of [[outside, /resolves outside/], [sensitive, /Sensitive save directory/]]) {
    const link = path.join(root, path.basename(target).replace(/^\./, '') + '-link');
    fs.symlinkSync(target, link, 'dir');
    await assert.rejects(saveMessageToDisk({
      ...options, args: { ...args, destDir: path.join(link, 'missing') },
      fetchMessage: () => assert.fail('Unexpected getMessage'),
    }), error);
    assert.deepEqual(fs.readdirSync(target), []);
  }
});

it('preserves Latin-1 bytes and uses private modes for recursively created directories and saved files', { skip: WINDOWS }, async (t) => {
  const { args, destDir, options } = fixture(t);
  const filePath = exportFile(path.dirname(options.saveRoot), 'notes.txt', 'notes');
  const result = await saveMessageToDisk({
    ...options, args: { ...args, saveAttachments: true },
    fetchMessage: messageReader({ attachments: [{ name: 'notes.txt', filePath }] }),
  });
  assert.equal(result.emlCompleteness, 'verified');
  assert.equal(result.partial, false);
  assert.equal(result.emlPath, path.join(destDir, SUBJECT + '.eml'));
  assert.deepEqual(fs.readFileSync(result.emlPath), Buffer.from(MULTIPART, 'latin1'));
  const mode = target => fs.statSync(target).mode & 0o777;
  for (const dir of [destDir, path.dirname(destDir)]) assert.equal(mode(dir), 0o700);
  for (const file of [result.emlPath, ...result.attachments]) assert.equal(mode(file), 0o600);
});

it('sanitizes dot-prefixed and reserved names, falls back, and caps long names with extensions', async (t) => {
  const { args, options } = fixture(t);
  for (const [name, expected] of [['.hidden', 'hidden.eml'], ['...', 'message.eml'], ['COM¹', '_COM¹.eml']]) {
    const result = await saveMessageToDisk({
      ...options, args: { ...args, emlFilename: name }, fetchMessage: messageReader({ rawSource: SINGLE_PART }),
    });
    assert.equal(result.emlCompleteness, 'unverifiable');
    assert.equal(path.basename(result.emlPath), expected);
  }
  const result = await saveMessageToDisk({
    ...options, args: { ...args, emlFilename: 'é'.repeat(300) }, fetchMessage: messageReader(),
  });
  const name = path.basename(result.emlPath);
  assert.ok(Buffer.byteLength(name) <= 255);
  assert.ok(name.endsWith('.eml'));
});

it('prevents case-only and NFC collisions across the .eml and attachments with overwrite enabled', async (t) => {
  const { args, tmp, options } = fixture(t);
  const filenames = ['CAFE\u0301.EML', 'café.eml', 'CAFE\u0301 (2).eml', 'reportς.txt', 'REPORTΣ.TXT'];
  const attachments = filenames.map((name, index) => ({ name, filePath: exportFile(tmp, `part-${index}`, name) }));
  const normalized = value => value.toLowerCase().normalize('NFC').replace(/ς/g, 'σ');
  const findMatch = destination => fs.readdirSync(path.dirname(destination))
    .find(file => normalized(file) === normalized(path.basename(destination)));
  const fsImpl = {
    ...fs,
    copyFileSync(source, destination, flags) {
      assert.equal(flags, fs.constants.COPYFILE_EXCL);
      if (findMatch(destination)) throw Object.assign(new Error('Case-folding filesystem collision'), { code: 'EEXIST' });
      return fs.copyFileSync(source, destination, flags);
    },
    lstatSync(destination) {
      const existing = findMatch(destination);
      return fs.lstatSync(existing ? path.join(path.dirname(destination), existing) : destination);
    },
    renameSync: () => assert.fail('Tried to overwrite a file from this call'),
  };
  const result = await saveMessageToDisk({
    ...options, fsImpl, args: { ...args, saveAttachments: true, overwrite: true },
    fetchMessage: messageReader({ subject: 'Café', attachments }),
  });
  const outputs = [result.emlPath, ...result.attachments];
  assert.equal(outputs.length, filenames.length + 1);
  assert.equal(new Set(outputs.map(normalized)).size, outputs.length);
  assert.deepEqual(fs.readFileSync(result.emlPath), Buffer.from(MULTIPART, 'latin1'));
  assert.deepEqual(result.attachments.map(file => fs.readFileSync(file, 'utf8')), filenames);
});

it('safely replaces a destination symlink when overwriting and preserves it otherwise', { skip: WINDOWS }, async (t) => {
  const { tmp, destDir, args, options } = fixture(t);
  fs.mkdirSync(destDir, { recursive: true });
  const victim = path.join(tmp, 'untouched');
  const eml = path.join(destDir, SUBJECT + '.eml');
  fs.writeFileSync(victim, 'untouched');
  fs.symlinkSync(victim, eml);
  const save = overwrite => saveMessageToDisk({ ...options, args: { ...args, overwrite }, fetchMessage: messageReader() });
  await assert.rejects(save(false), /File already exists/);
  assert.ok(fs.lstatSync(eml).isSymbolicLink());
  const result = await save(true);
  assert.ok(!fs.lstatSync(eml).isSymbolicLink());
  assert.equal(result.emlPath, eml);
  assert.equal(fs.readFileSync(victim, 'utf8'), 'untouched');
});

it('does not create destDir on extension errors, withheld content, or incomplete source', async (t) => {
  const { args, destDir, options } = fixture(t);
  const disabled = loadPrivacyRuntime({ initial: { PREF_DISABLED_TOOLS: '["getMessage"]' } });
  const failures = [
    [request => disabled.http(request.method, request.params), /Tool is disabled: getMessage/],
    [async () => toolResponse({ error: 'Offline download failed' }), /Offline download failed/],
    [async () => toolResponse({ encryptedContentWithheld: true }), /Encrypted message content was withheld/],
    [messageReader({ rawSource: '' }), /getMessage returned no rawSource/],
    [messageReader({ rawSource: MULTIPART.slice(0, MULTIPART.lastIndexOf(`--${BOUNDARY}--`)) }), /missing closing MIME boundary/],
    [messageReader({ rawSource: MULTIPART.trimEnd() + '\rtruncated' }), /missing closing MIME boundary/],
    [messageReader({ rawSource: MULTIPART + `--${BOUNDARY}\r\n` }), /misplaced closing MIME boundary/],
    [messageReader({ rawSource: 'Content-Type: multipart/mixed\r\n\r\nbody' }), /missing multipart boundary/],
    [messageReader({ rawSource: 'Subject: cutoff' }), /missing end of headers/],
  ];
  for (const [fetchMessage, error] of failures) {
    await assert.rejects(saveMessageToDisk({ ...options, args, fetchMessage }), error);
    assert.ok(!fs.existsSync(destDir));
  }
  await assert.rejects(saveMessageToDisk({
    ...options, args: { ...args, saveAttachments: true },
    fetchMessage: request => request.params.arguments.rawSource
      ? messageReader()(request) : toolResponse({ encryptedContentWithheld: true }),
  }), /withheld/);
  assert.ok(!fs.existsSync(destDir));
});

it('saves a message returned by Thunderbird even when its source contains encryption markers', async (t) => {
  const { args, options } = fixture(t);
  const sources = [
    'Subject: Example in documentation\r\n\r\nAn example starts with:\r\n-----BEGIN PGP MESSAGE-----\r\n',
    'Content-Type: application/pkcs7-mime; smime-type=enveloped-data\r\n\r\nCiphertext',
  ];
  for (const [index, rawSource] of sources.entries()) {
    const saved = await saveMessageToDisk({
      ...options, args: { ...args, emlFilename: `source-${index}` }, fetchMessage: messageReader({ rawSource }),
    });
    assert.equal(fs.readFileSync(saved.emlPath, 'latin1'), rawSource);
  }
});

it('surfaces Thunderbird attachment extraction diagnostics before creating destDir', async (t) => {
  const { args, destDir, options } = fixture(t);
  const bodyNote = 'attachments could not be parsed from the signed message';
  const readSource = messageReader();
  await assert.rejects(saveMessageToDisk({
    ...options, args: { ...args, saveAttachments: true },
    fetchMessage: request => request.params.arguments.rawSource
      ? readSource(request) : toolResponse({ bodyNote, attachments: [] }),
  }), { message: `Thunderbird could not extract attachments: ${bodyNote}` });
  assert.ok(!fs.existsSync(destDir));
});

it('copies verified exports and lists reasons for outside sources and partial write failures', async (t) => {
  const { tmp, args, options } = fixture(t);
  const outside = path.join(tmp, 'outside.txt');
  const goodName = 'good.txt';
  const failedName = 'full.txt';
  fs.writeFileSync(outside, 'outside');
  const attachments = [
    { name: goodName, filePath: exportFile(tmp, goodName, 'good') },
    { name: path.basename(outside), filePath: outside },
    { name: 'missing.txt', error: 'External attachment link refused' },
    { name: failedName, filePath: exportFile(tmp, failedName, 'failed') },
  ];
  const fsImpl = { ...fs, copyFileSync(source, destination, flags) {
    if (path.basename(destination) === failedName) throw new Error('Destination disk full');
    fs.copyFileSync(source, destination, flags);
  } };
  const result = await saveMessageToDisk({
    ...options, fsImpl, args: { ...args, saveAttachments: true }, fetchMessage: messageReader({ attachments }),
  });
  assert.equal(result.partial, true);
  assert.equal(result.emlCompleteness, 'verified');
  assert.deepEqual(result.attachments.map(file => path.basename(file)), [goodName]);
  assert.deepEqual(result.skippedAttachments.map(item => item.reason), [
    'Attachment is outside Thunderbird export roots', 'External attachment link refused', 'Destination disk full',
  ]);
  assert.equal(fs.readFileSync(result.attachments[0], 'utf8'), 'good');
  assert.deepEqual(fs.readdirSync(args.destDir).sort(), [path.basename(result.emlPath), goodName].sort());
});

it('reports a written .eml as partial if read-back detects changed bytes', async (t) => {
  const { args, options } = fixture(t);
  const fsImpl = { ...fs, readFileSync: () => Buffer.alloc(MULTIPART.length) };
  const result = await saveMessageToDisk({ ...options, fsImpl, args, fetchMessage: messageReader() });
  assert.ok(fs.existsSync(result.emlPath));
  assert.equal(result.partial, true);
  assert.match(result.error, /did not match the source bytes/);
  assert.equal(result.emlCompleteness, undefined);
});
