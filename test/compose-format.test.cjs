"use strict";

const { describe, it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { makeDirectSendAttachments, assertNoAttachmentEffects } = require("./helpers/direct-send-attachments.cjs");
const { makeDirectSendPrefs, prefTypes, clearOriginalRawFixture, composeHeaderParser } = require("./helpers/direct-send-prefs.cjs");

const source = fs.readFileSync(path.resolve(__dirname, "../extension/mcp_server/api.js"), "utf8");
const formats = { Default: 0, HTML: 1, PlainText: 2, OppositeOfDefault: 3 };
const types = { New: 0, Reply: 1, ReplyAll: 2, ForwardAsAttachment: 3, ForwardInline: 4, Draft: 9 };
const tools = [["sendMail", types.New], ["replyToMessage", types.Reply], ["forwardMessage", types.ForwardInline]];
const body = "Hello <b>there</b>\n&bye";
const hdrId = "original@example.test";
const signature = "Sender signature";
const MIB = 1024 * 1024;
const cid = "Logo@example.test";
const cidHtml = `<img src="cid:${cid}">`;
const imagePath = "/fixture/Documents/image.lnk";
const shortcutName = "logo.lnk";
const imageType = "image/gif";
const imageBytes = "GIF89a";
const inlineImage = { cid, name: "logo.png", base64: "QQ==" };
const customHeaders = [{ name: "X-AI-Assisted", value: "yes" }];
const composeArgs = { to: "recipient@example.test", subject: "Subject", messageId: hdrId, folderPath: "folder" };

// Searched test/ for snippet/extraction helpers and compose-format harnesses:
// reuse compose-signature/direct-send-outcome's local marker+VM pattern; no
// shared harness integrates the real resolver, body builders and both senders.
function snippet(name) {
  const start = source.indexOf(`// BEGIN ${name}`);
  const end = source.indexOf(`// END ${name}`, start);
  assert.ok(start >= 0 && end > start, `Missing production marker: ${name}`);
  return source.slice(start, end);
}

function loadComposeFormat(composeHtml, options = {}) {
  const attachmentFixture = makeDirectSendAttachments({
    fileSizes: options.fileSizes, fileContents: { [imagePath]: imageBytes }, recheckedFileType: options.recheckedFileType,
  });
  const calls = { sends: [], draftSends: [], reviews: [], sizePlans: [], draftSaves: 0 };
  const identity = { key: "sender", email: "sender@example.test", composeHtml, htmlSigText: signature, ...options.identity };
  const folder = { server: {}, getUriForMsg: () => "message-uri" };
  const hdr = {
    messageId: hdrId, author: "Author <author@example.test>",
    subject: "Original subject", recipients: "sender@example.test", date: 0,
  };
  function recordDraft(args, embedded, onCopy = () => args[12].onStopCopy(0)) {
    calls.draftSends.push({
      body: args[9], mimeType: args[8], mode: args[6], msgToReplace: args[7], embedded,
      headers: args[3].headers,
    });
    onCopy();
    return Promise.resolve();
  }
  const sandbox = {
    ...clearOriginalRawFixture,
    NSMSGKEY_NONE: 0xffffffff,
    Ci: {
      nsIPrefBranch: prefTypes,
      nsIMsgCompType: types, nsIMsgCompFormat: formats,
      nsIMsgCompDeliverMode: { Now: 0, SaveAsDraft: 4 }, nsITimer: { TYPE_ONE_SHOT: 0 },
    },
    ChromeUtils: {
      generateQI: () => () => {},
      importESModule: uri => uri.endsWith("/MessageSend.sys.mjs") ? {
        MessageSend: class {
          _gatherEmbeddedAttachments() { assert.fail("production must replace the hook"); }
          notifyListenerOnStopCopy(status) { this.nativeCopyStatus = status; }
          get messageKey() { return 2; }
          createAndSendMessage(...args) {
            const embedded = options.ignoreEmbeddedHook ? undefined : this._gatherEmbeddedAttachments();
            return recordDraft(args, embedded, () => {
              this.notifyListenerOnStopCopy(0);
              assert.equal(this.nativeCopyStatus, 0, "native copy handling still runs");
            });
          }
        },
      } : ({ MsgHdrToMimeMessage: (msg, _listener, callback) => callback(msg, { contentType: "text/plain", body: "Original <text>\nSecond line" }) }),
    },
    Components: { isSuccessCode: status => status === 0 },
    Services: { prefs: makeDirectSendPrefs(), uuid: { generateUUID: require('node:crypto').randomUUID } },
    MailServices: { headerParser: composeHeaderParser, accounts: { accounts: [{ key: "account", identities: [identity] }] } },
    Cc: {
      "@mozilla.org/timer;1": { createInstance: () => ({ initWithCallback() {}, cancel() {} }) },
      "@mozilla.org/messengercompose/composeparams;1": { createInstance: () => ({}) },
      "@mozilla.org/messengercompose/composefields;1": { createInstance: () => ({ headers: {}, setHeader(name, value) { this.headers[name] = value; }, addAttachment() {} }) },
      "@mozilla.org/messengercompose/compose;1": { createInstance() {
        // Reuse #253's fake native compose. As in the verification probe,
        // initialize chooses MIME solely from the received format + identity,
        // never by inspecting body markup or the caller's isHtml argument.
        return {
          initialize(params, win, editor) {
            assert.equal(win, null);
            assert.equal(editor, null);
            const useHtml = params.format === formats.HTML ||
              (params.format === formats.Default && params.identity.composeHtml) ||
              (params.format === formats.OppositeOfDefault && !params.identity.composeHtml);
            this.sent = { body: params.composeFields.body, mimeType: useHtml ? "text/html" : "text/plain", format: params.format, headers: params.composeFields.headers };
          },
          addMsgSendListener(listener) { this.listener = listener; },
          removeMsgSendListener(listener) { if (this.listener === listener) this.listener = null; },
          RegisterStateListener() {},
          UnregisterStateListener() {},
          sendMsg(mode, sender, accountKey) {
            assert.equal(mode, 0);
            assert.equal(sender, identity);
            assert.equal(accountKey, "account");
            calls.sends.push(this.sent);
            this.listener.onStopSending("sent@example.test", 0);
            return Promise.resolve();
          },
        };
      } },
      "@mozilla.org/messengercompose/send;1": { createInstance: () => ({
        createAndSendMessage: (...args) => recordDraft(args),
      }) },
      "@mozilla.org/messengercompose;1": { getService: () => ({
        OpenComposeWindowWithParams(_parent, params) {
          calls.reviews.push({ format: params.format, body: params.composeFields.body, headers: params.composeFields.headers });
        },
      }) },
    },
    setComposeIdentity(params) { params.identity = identity; },
    isSkipReviewBlocked: () => false,
    isToolEnabled: () => true,
    materializeAttachmentDescs: attachmentFixture.materialize,
    filePathsToAttachDescs: attachmentFixture.convert,
    descsToMsgAttachments: attachmentFixture.toNative,
    readInlineImageFile: attachmentFixture.readInlineImageFile,
    btoa,
    findMessage: () => ({ msgHdr: hdr, folder }),
    PREF_ALLOW_ENCRYPTED_MESSAGES: "encrypted",
    isPrivacyOptInEnabled: () => false,
    getDirectQuoteContent: () => ({ body: "Original <text>\nSecond line" }),
    getReplyAllCcRecipients: () => "",
    rawMessageHasForwardableParts: () => false,
    async openComposeWindowWithCustomizations(params, _uri, _type, _identity, intro, isHtml, _to, _cc, _bcc, _descs, {
      afterInsert, customHeaders: headers, bodyFragment, checkWarning,
    }) {
      let inserted = false;
      const quoteSelector = 'blockquote[type="cite"]';
      const doc = { querySelector(selector) {
        if (options.selectors?.includes(selector)) return {};
        return inserted && selector === quoteSelector && intro.includes('<blockquote type="cite">') ? {} : null;
      } };
      const win = { getBrowser: () => ({ contentDocument: doc }) };
      const warning = checkWarning?.(win);
      calls.reviews.push({ format: params.format, body: bodyFragment ?? sandbox.formatBodyFragmentHtml(intro, isHtml), headers });
      inserted = true;
      if (afterInsert) return afterInsert(win);
      return warning ? { success: true, warning } : { success: true };
    },
    saveComposeWindowAsDraft() {
      calls.draftSaves++;
      return Promise.resolve({ success: true });
    },
  };
  if (options.convertSignatureHtml) {
    sandbox.Cc["@mozilla.org/parserutils;1"] = { getService: () => ({ convertToPlainText: options.convertSignatureHtml }) };
    sandbox.Ci.nsIDocumentEncoder = { OutputFormatted: 1, OutputLFLineBreak: 2 };
  }
  const escapeStart = source.indexOf("function escapeHtml(s) {");
  const escapeEnd = source.indexOf("// BEGIN MESSAGE TEXT CONVERSION", escapeStart);
  assert.ok(escapeStart >= 0 && escapeEnd > escapeStart, "escapeHtml boundaries missing");
  vm.createContext(sandbox);
  vm.runInContext([
    snippet("OUTBOUND INLINE IMAGE HELPERS"), snippet("OUTBOUND ATTACHMENT LIMITS"),
    snippet("INLINE IMAGE CONTENT HELPERS"), snippet("MIME CONTENT TYPE HELPER"),
    snippet("BOUNDED REFRESH HELPERS"), snippet("MESSAGE ID LOOKUP HELPERS"),
    source.slice(escapeStart, escapeEnd),
    snippet("MESSAGE TEXT CONVERSION"), snippet("COMPOSE HTML FRAGMENT"),
    snippet("COMPOSE SIGNATURE HELPERS"), snippet("COMPOSE FORMAT HELPER"),
    snippet("DIRECT SEND ENCRYPTION GUARD"), snippet("DIRECT SEND ORIGINAL GUARD"),
    snippet("DIRECT SEND HELPER"), snippet("COMPOSE SEND HELPER"),
    snippet("OUTBOUND MAIL TOOLS"), snippet("TOOL DISPATCH"),
  ].join("\n"), sandbox);
  const assess = sandbox.assessComposeSize;
  sandbox.assessComposeSize = plan => {
    calls.sizePlans.push(plan);
    return assess(plan);
  };
  return { api: sandbox, calls, identity, attachmentCalls: attachmentFixture.calls };
}

describe("direct compose format matrix (24 cases)", () => {
  for (const composeHtml of [true, false]) {
    for (const isHtml of [undefined, null, true, false]) {
      for (const [tool, compType] of tools) {
        it(`${tool}: identity.composeHtml=${composeHtml}, isHtml=${isHtml}`, async () => {
          const { api, calls, identity } = loadComposeFormat(composeHtml);
          const expectedHtml = typeof isHtml === "boolean" ? isHtml : composeHtml;
          const resolved = api.resolveComposeFormat(identity, isHtml, compType);
          assert.equal(resolved.useHtml, expectedHtml);
          if (isHtml === null || isHtml === undefined) {
            // This is part of the matrix contract, even though the direct
            // sender fixes MIME to the already-resolved body mode. Reverting
            // null handling must still fail instead of masking review bugs.
            assert.equal(resolved.format, formats.Default, "null and omitted both use the identity default");
          }

          const result = await api.dispatchTool(tool, {
            to: "recipient@example.test", subject: "Subject", body, isHtml,
            messageId: hdrId, folderPath: "folder", skipReview: true,
          });
          assert.equal(result.success, true, result.error);
          assert.equal(calls.sends.length, 1);
          assert.equal(calls.draftSends.length, 0);
          assert.equal(calls.reviews.length, 0);
          const sent = calls.sends[0];
          assert.equal(sent.mimeType, expectedHtml ? "text/html" : "text/plain");
          assert.equal(/^<html>/.test(sent.body), expectedHtml, "body envelope must match the outgoing MIME type");
          assert.equal(sent.format, expectedHtml ? formats.HTML : formats.PlainText, "windowless initialization uses the resolved body mode");
          if (expectedHtml) {
            assert.ok(sent.body.includes(isHtml === true ? "<b>there</b>" : "&lt;b&gt;there&lt;/b&gt;"));
          } else {
            assert.ok(sent.body.startsWith(body));
          }
          assert.equal(sent.body.includes("Sender signature"), tool !== "forwardMessage", "forward signatures are off by default");
        });
      }
    }
  }
});

describe("review compose formats", () => {
  for (const composeHtml of [true, false]) {
    for (const isHtml of [undefined, null, true, false]) {
      for (const [tool, compType] of tools) {
        it(`${tool}: identity.composeHtml=${composeHtml}, isHtml=${isHtml}`, async () => {
          const { api, calls } = loadComposeFormat(composeHtml);
          const result = await api.dispatchTool(tool, {
            to: "recipient@example.test", subject: "Subject", body, isHtml,
            messageId: hdrId, folderPath: "folder",
          });
          assert.equal(result.success, true, result.error);
          assert.equal(calls.sends.length, 0);
          assert.equal(calls.draftSends.length, 0);
          assert.equal(calls.reviews.length, 1);
          let expectedFormat = formats.Default;
          if (typeof isHtml === "boolean") {
            expectedFormat = compType === types.ForwardInline
              ? (isHtml === composeHtml ? formats.Default : formats.OppositeOfDefault)
              : (isHtml ? formats.HTML : formats.PlainText);
          }
          const review = calls.reviews[0];
          assert.equal(review.format, expectedFormat);
          if (tool === "sendMail") {
            const expectedHtml = typeof isHtml === "boolean" ? isHtml : composeHtml;
            assert.equal(/^<html>/.test(review.body), expectedHtml);
            assert.ok(!review.body.includes("Sender signature"), "Thunderbird remains responsible for review signatures");
          }
          if (isHtml === null) {
            await api.dispatchTool(tool, {
              to: "recipient@example.test", subject: "Subject", body,
              messageId: hdrId, folderPath: "folder",
            });
            assert.deepEqual(calls.reviews[0], calls.reviews[1], "null matches omitted format and caller-body insertion");
          }
        });
      }
    }
  }
});

describe("draft compose null equivalence", () => {
  for (const composeHtml of [true, false]) {
    it(`saveDraft uses the same body and MIME for null/omitted, identity.composeHtml=${composeHtml}`, async () => {
      const { api, calls } = loadComposeFormat(composeHtml);
      for (const isHtml of [undefined, null]) {
        const result = await api.dispatchTool("saveDraft", {
          to: "recipient@example.test", subject: "Subject", body, isHtml,
        });
        assert.equal(result.success, true, result.error);
      }
      assert.equal(calls.draftSends.length, 2);
      assert.deepEqual(calls.draftSends[0], calls.draftSends[1]);
      assert.equal(calls.draftSends[0].mimeType, composeHtml ? "text/html" : "text/plain");
      assert.equal(/^<html>/.test(calls.draftSends[0].body), composeHtml);
      assert.equal(calls.draftSends[0].mode, 4);
      assert.equal(calls.sends.length, 0);
      assert.equal(calls.reviews.length, 0);
    });

    it(`reply saveAsDraft uses the same native format for null/omitted, identity.composeHtml=${composeHtml}`, async () => {
      const { api, calls } = loadComposeFormat(composeHtml);
      for (const isHtml of [undefined, null]) {
        const result = await api.dispatchTool("replyToMessage", {
          messageId: hdrId, folderPath: "folder", body, isHtml, saveAsDraft: true,
        });
        assert.equal(result.success, true, result.error);
        assert.equal(result.message, "Reply saved as draft");
      }
      assert.equal(calls.reviews.length, 2);
      assert.equal(calls.reviews[0].format, formats.Default);
      assert.deepEqual(calls.reviews[0], calls.reviews[1]);
      assert.equal(calls.draftSaves, 2);
      assert.equal(calls.sends.length, 0);
      assert.equal(calls.draftSends.length, 0);
    });
  }
});


describe("direct reply and forward signatures", () => {
  for (const [tool, marker, setting] of [
    ["replyToMessage", " wrote:", "sigOnReply"],
    ["forwardMessage", "-------- Forwarded Message --------", "sigOnForward"],
  ]) {
    for (const isHtml of [false, true]) {
      it(`${tool} honors explicit and identity signature settings (isHtml=${isHtml})`, async () => {
        for (const [includeSignature, configured, expected] of [
          [true, false, true], [false, true, false], [undefined, true, true], [undefined, false, false],
          [undefined, undefined, tool === "replyToMessage"],
        ]) {
          const { api, calls } = loadComposeFormat(isHtml, { identity: { [setting]: configured, replyOnTop: 1, sigBottom: true } });
          const result = await api.dispatchTool(tool, { ...composeArgs, body, isHtml, skipReview: true, includeSignature });
          assert.equal(result.success, true, result.error);
          const sent = calls.sends[0].body;
          assert.equal(sent.includes(signature), expected);
          if (expected) assert.ok(sent.indexOf(marker) < sent.indexOf("-- "));
          assert.equal(calls.sizePlans.length, 2);
          assert.ok(calls.sizePlans.every(plan => plan.body === sent));
        }
      });

      it(`${tool} puts a separator-free signature above the quote (isHtml=${isHtml})`, async () => {
        const { api, calls } = loadComposeFormat(isHtml, {
          identity: { [setting]: true, replyOnTop: 1, sigBottom: false, htmlSigText: `-- \n${signature}` },
        });
        for (const intro of ["", body]) {
          const result = await api.dispatchTool(tool, { ...composeArgs, body: intro, isHtml, skipReview: true });
          assert.equal(result.success, true, result.error);
          const sent = calls.sends.at(-1).body;
          assert.ok(sent.indexOf(signature) < sent.indexOf(marker));
          assert.doesNotMatch(sent, /-- (?:<br>|\n)|<br><br><br>|^\n|<body><br>/);
        }
      });
    }
  }

  it("normalizes line breaks before an above-quote HTML signature", async () => {
    const { api, calls } = loadComposeFormat(true, {
      identity: { sigOnForward: true, replyOnTop: 1, sigBottom: false },
    });
    const result = await api.dispatchTool("forwardMessage", { ...composeArgs, body: `${body}<br><br>`, isHtml: true, skipReview: true });
    assert.equal(result.success, true, result.error);
    assert.doesNotMatch(calls.sends[0].body, /<br><br><br>/);
    assert.match(calls.sends[0].body, /<br><div class="moz-signature">/);
  });

  for (const delimiter of ["--&#32;", "--&nbsp;", "--&#xA0;", "<b>--</b>&nbsp;"]) {
    it(`removes the rendered ${delimiter} delimiter above a quote`, async () => {
      const convertSignatureHtml = (html, flags) => {
        const rendered = flags & 1 ? html.replace(/<b>([^<>]+)<\/b>/gi, "*$1*") : html;
        return rendered.replace(/<br>/gi, "\n").replace(/<[^>]*>/g, "").replace(/&#32;|&nbsp;|&#xA0;/gi, " ");
      };
      const { api, calls } = loadComposeFormat(true, {
        identity: { replyOnTop: 1, sigBottom: false, htmlSigText: `${delimiter}<br><b>${signature}</b>`, htmlSigFormat: true },
        convertSignatureHtml,
      });
      const result = await api.dispatchTool("replyToMessage", { ...composeArgs, body, isHtml: true, skipReview: true });
      assert.equal(result.success, true, result.error);
      const html = calls.sends[0].body;
      assert.doesNotMatch(html, /--/);
      assert.ok(html.indexOf(signature) < html.indexOf(" wrote:"));
      if (!delimiter.includes("<b>")) assert.ok(html.includes(`<b>${signature}</b>`));
    });
  }

  it("puts the signature at the end when the identity replies below the quote", async () => {
    const { api, calls } = loadComposeFormat(false, { identity: { replyOnTop: 0, sigBottom: false } });
    const result = await api.dispatchTool("replyToMessage", { ...composeArgs, body, skipReview: true });
    assert.equal(result.success, true, result.error);
    assert.ok(calls.sends[0].body.endsWith(`-- \n${signature}`));
  });

  it("defaults an unreadable forward signature preference to false", async () => {
    const { api, calls, identity } = loadComposeFormat(false);
    Object.defineProperty(identity, "sigOnForward", { get() { throw Error("unavailable"); } });
    const result = await api.dispatchTool("forwardMessage", { ...composeArgs, body, skipReview: true });
    assert.equal(result.success, true, result.error);
    assert.ok(!calls.sends[0].body.includes(signature));
  });

  it("leaves native review and saveAsDraft signatures to Thunderbird", async () => {
    const { api, calls } = loadComposeFormat(true, {
      identity: { sigOnReply: true, sigOnForward: true },
    });
    for (const [tool, saveAsDraft] of [["replyToMessage", false], ["replyToMessage", true], ["forwardMessage", false]]) {
      const result = await api.dispatchTool(tool, { ...composeArgs, body, isHtml: true, includeSignature: true, saveAsDraft });
      assert.equal(result.success, true, result.error);
    }
    assert.equal(calls.reviews.length, 3);
    assert.equal(calls.draftSaves, 1);
    assert.ok(calls.reviews.every(review => !review.body.includes(signature)));
  });

  it("warns only when a reply attribution lacks the original quote", async () => {
    for (const quoted of [false, true]) {
      const selectors = ["div.moz-cite-prefix", ...(quoted ? ['blockquote[type="cite"]'] : [])];
      const { api } = loadComposeFormat(true, { selectors });
      const result = await api.dispatchTool("replyToMessage", {
        ...composeArgs, body: '<blockquote type="cite">Caller-provided citation</blockquote>', isHtml: true,
      });
      assert.equal(result.success, true, result.error);
      if (quoted) assert.equal(result.warning, undefined);
      else assert.match(result.warning, /omitted the original message quote.*before sending/);
    }
  });
});

describe("outbound custom headers", () => {
  it("sets valid headers on direct and review compose and on a draft", async () => {
    const { api, calls } = loadComposeFormat(false);
    for (const skipReview of [false, true]) {
      for (const [tool] of tools) {
        const result = await api.dispatchTool(tool, { ...composeArgs, body, headers: customHeaders, skipReview });
        assert.equal(result.success, true, result.error);
      }
    }
    assert.ok(calls.sends.every(send => send.headers[customHeaders[0].name] === customHeaders[0].value));
    assert.equal(calls.reviews[0].headers[customHeaders[0].name], customHeaders[0].value);
    for (const review of calls.reviews.slice(1)) assert.equal(review.headers[0].name, customHeaders[0].name);
    assert.ok(calls.sizePlans.every(plan => plan.headers.includes("X-AI-Assisted: yes")));
    const draft = await api.dispatchTool("saveDraft", { ...composeArgs, body, headers: customHeaders });
    assert.equal(draft.success, true, draft.error);
    assert.equal(calls.draftSends[0].headers[customHeaders[0].name], customHeaders[0].value);
  });

  it("reports invalid custom headers as read-only preflight blockers", async () => {
    const { api, calls } = loadComposeFormat(false);
    const reserved = ["X-Mozilla-Status", "X-Send-Later", "X-Send-Later-At", "X-Send-LaterAt",
      "X-Enigmail-Draft-Status", "X-EnigmailDraftStatus", "x-openpgp-test", "x-openpgpDraft",
      "X-Identity-Key", "X-Account-Key", "X-Draft-Info"];
    const cases = reserved.map(name => ({ headers: [{ name, value: "yes" }], error: /reserved/ }));
    cases.push(
      { headers: [{ name: "Subject", value: "x" }], error: /start with X-/ },
      { headers: [{ ...customHeaders[0], value: "value\r\nBcc: other@example.test" }], error: /printable ASCII/ },
      { headers: [{ ...customHeaders[0], value: "ń" }], error: /printable ASCII/ },
      { headers: [{ ...customHeaders[0], value: "x".repeat(998) }], error: /998-character/ },
      { headers: [...customHeaders, { name: "x-ai-assisted", value: "no" }], error: /more than once/ },
      { headers: Array.from({ length: 11 }, (_, i) => ({ name: `X-Test-${i}`, value: "yes" })), error: /at most 10/ },
    );
    for (const { headers, error } of cases) {
      const result = await api.dispatchTool("dryRunCompose", { ...composeArgs, body, headers });
      assert.equal(result.wouldSucceed, false);
      assert.match(result.blockers[0], error);
    }
    assert.equal(calls.reviews.length + calls.sends.length + calls.draftSends.length, 0);
  });
});

describe("outbound inline images", () => {
  it("opens a new HTML review with data URLs, and dry run accounts for the decoded part without writing", async () => {
    const { api, calls, attachmentCalls } = loadComposeFormat(false);
    const args = { ...composeArgs, body: cidHtml, isHtml: true, inlineImages: [{ ...inlineImage, name: "logo'()*.png" }] };
    const dryRun = await api.dispatchTool("dryRunCompose", args);
    assert.equal(dryRun.wouldSucceed, true, dryRun.blockers[0]);
    assert.deepEqual({ ...dryRun.attachments[0] }, { name: args.inlineImages[0].name, size: 1, contentType: "image/png" });
    assert.equal(calls.sizePlans[0].attachments[0].cid, cid);
    assertNoAttachmentEffects(attachmentCalls);
    const result = await api.dispatchTool("sendMail", args);
    assert.equal(result.success, true, result.error);
    assert.match(calls.reviews[0].body, /data:image\/png;filename=logo%27%28%29%2A\.png;base64,QQ==/);
  });

  it("keeps image URLs in reply review and saveAsDraft above the 2 MiB formatting limit", async () => {
    const { api, calls } = loadComposeFormat(true);
    for (const saveAsDraft of [false, true]) {
      const result = await api.dispatchTool("replyToMessage", {
        ...composeArgs, body: `<p>${"a".repeat(2 * MIB)}</p>${cidHtml}`,
        inlineImages: [inlineImage], isHtml: true, saveAsDraft,
      });
      assert.equal(result.success, true, result.error);
    }
    assert.ok(calls.reviews.every(review => review.body.endsWith('<img src="data:image/png;filename=logo.png;base64,QQ==">')));
    assert.equal(calls.draftSaves, 1);
    assert.equal(calls.draftSends.length, 0, "native reply drafts must never use the windowless sender");
  });

  for (const [label, source] of [
    ["path", { path: imagePath }], ["base64", { base64: Buffer.from(imageBytes).toString("base64") }],
  ]) {
    it(`stages a ${label} inline image under a neutral filename while preserving MIME metadata`, async () => {
      const { api, calls, attachmentCalls } = loadComposeFormat(true);
      const image = { cid, name: shortcutName, contentType: imageType, ...source };
      const result = await api.dispatchTool("saveDraft", { ...composeArgs, body: cidHtml, isHtml: true, inlineImages: [image] });
      assert.equal(result.success, true, result.error);
      const saved = calls.draftSends[0];
      assert.match(saved.body, /cid:Logo@example\.test/);
      assert.equal(saved.msgToReplace, null);
      const [staged] = attachmentCalls.tempCreates;
      assert.match(staged, /\/\d+_\d+\.bin$/);
      assert.equal(Buffer.from(attachmentCalls.tempFiles.get(staged)).toString(), imageBytes);
      assert.deepEqual({ ...saved.embedded.embeddedAttachments[0] }, {
        url: "file://" + staged, name: image.name, contentType: image.contentType, contentId: cid, size: imageBytes.length,
      });
      assert.deepEqual(attachmentCalls.imageReads, source.path ? [imagePath] : []);
      assert.equal(attachmentCalls.imageStreamCloses, source.path ? 1 : 0);
    });
  }

  it("reads path inline images into the review body without staging a file", async () => {
    const { api, calls, attachmentCalls } = loadComposeFormat(true);
    const result = await api.dispatchTool("sendMail", {
      ...composeArgs, body: cidHtml, isHtml: true,
      inlineImages: [{ cid, path: imagePath, name: shortcutName, contentType: imageType }],
    });
    assert.equal(result.success, true, result.error);
    assert.ok(calls.reviews[0].body.includes(`data:${imageType};filename=${shortcutName};base64,${btoa(imageBytes)}`));
    assert.deepEqual(attachmentCalls.imageReads, [imagePath]);
    assert.equal(attachmentCalls.imageStreamCloses, 1);
    assert.equal(attachmentCalls.tempCreates.length, 0);
  });

  for (const tool of ["saveDraft", "sendMail"]) {
    it(`${tool} rejects a path image that changes type or size after inspection`, async () => {
      for (const [options, expected, reads] of [
        [{ recheckedFileType: "symlink" }, /regular non-symlink file/, []],
        [{ recheckedFileType: "directory" }, /regular non-symlink file/, []],
        [{ fileSizes: { [imagePath]: imageBytes.length + 1 } }, /image size changed/, [imagePath]],
        [{ fileSizes: { [imagePath]: imageBytes.length - 1 } }, /message too large/, [imagePath]],
      ]) {
        const { api, calls, attachmentCalls } = loadComposeFormat(true, options);
        const result = await api.dispatchTool(tool, {
          ...composeArgs, body: cidHtml, isHtml: true, inlineImages: [{ cid, path: imagePath, contentType: imageType }],
        });
        assert.match(result.error, expected);
        assert.deepEqual(attachmentCalls.imageReads, reads);
        assert.equal(attachmentCalls.imageStreamCloses, 1);
        assert.equal(attachmentCalls.tempCreates.length + calls.reviews.length + calls.draftSends.length, 0);
      }
    });
  }

  it("refuses success when Thunderbird never invokes the draft image hook", async () => {
    const { api } = loadComposeFormat(true, { ignoreEmbeddedHook: true });
    const result = await api.dispatchTool("saveDraft", { ...composeArgs, body: cidHtml, isHtml: true, inlineImages: [inlineImage] });
    assert.match(result.error, /did not collect inlineImages/);
    assert.equal(result.saveOutcome, "uncertain");
  });

  it("refuses invalid plans, case mismatches, and direct sends before attachment materialization", async () => {
    const { api, calls, attachmentCalls } = loadComposeFormat(true);
    const args = { ...composeArgs, body: cidHtml, isHtml: true, inlineImages: [inlineImage] };
    for (const [tool, overrides, error] of [
      ["sendMail", { skipReview: true }, /skipReview: true/],
      ["replyToMessage", { skipReview: true }, /skipReview: true/],
      ["dryRunCompose", { inlineImages: "[]" }, /must be an array/],
      ["saveDraft", { isHtml: undefined }, /isHtml: true/],
      ["sendMail", { body: cidHtml.toLowerCase() }, /must be referenced/],
      ["replyToMessage", { body: `<!-- ${cidHtml} -->` }, /must be referenced/],
      ["sendMail", { inlineImages: [inlineImage, inlineImage] }, /Duplicate/],
      ["sendMail", { inlineImages: [{ ...inlineImage, contentType: "text/plain" }] }, /image\/\*/],
      ["sendMail", { attachments: Array(20).fill({ name: "a.txt", base64: "QQ==" }) }, /20-part/],
    ]) {
      const result = await api.dispatchTool(tool, { ...args, ...overrides });
      assert.match(result.error ?? result.blockers?.[0], error);
    }
    assertNoAttachmentEffects(attachmentCalls);
    assert.equal(calls.reviews.length + calls.sends.length + calls.draftSends.length, 0);
  });

  it("shares the decoded attachment budget before reading or writing inline image data", async () => {
    const attachment = "/fixture/Documents/large.txt";
    const { api, attachmentCalls } = loadComposeFormat(true, {
      fileSizes: { [imagePath]: 11 * MIB, [attachment]: 40 * MIB },
    });
    const result = await api.dispatchTool("sendMail", {
      ...composeArgs, body: cidHtml, isHtml: true, attachments: [attachment],
      inlineImages: [{ cid, path: imagePath, contentType: "image/png" }],
    });
    assert.match(result.error, /50MB aggregate attachment limit/);
    assert.equal(attachmentCalls.openStreams + attachmentCalls.tempCreates.length + attachmentCalls.nativeCreates, 0);
  });

  it("refuses repeated references that would amplify reviewed HTML past the shared budget", async () => {
    const { api, calls, attachmentCalls } = loadComposeFormat(true);
    const oversized = { ...inlineImage, base64: "AAAA".repeat(256 * 1024) };
    const args = { ...composeArgs, body: cidHtml.repeat(70), isHtml: true, inlineImages: [oversized] };
    for (const tool of ["sendMail", "replyToMessage", "dryRunCompose"]) {
      const result = await api.dispatchTool(tool, args);
      assert.match(result.error ?? result.blockers?.[0], /50 MiB base64-equivalent budget/);
    }
    assertNoAttachmentEffects(attachmentCalls);
    assert.equal(calls.reviews.length, 0);
  });
});
