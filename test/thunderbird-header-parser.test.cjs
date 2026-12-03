"use strict";

const { it } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

it("loads the Thunderbird header parser from vendored modules with CRLF line endings", t => {
  const vendorDir = path.join(__dirname, "vendor", "thunderbird") + path.sep;
  const readFileSync = fs.readFileSync;
  t.mock.method(fs, "readFileSync", (file, ...args) => {
    const source = readFileSync(file, ...args);
    return typeof file === "string" && file.startsWith(vendorDir) ? source.replace(/\r?\n/g, "\r\n") : source;
  });

  const { loadThunderbirdHeaderParser } = require("./helpers/thunderbird-header-parser.cjs");
  const { headerParser } = loadThunderbirdHeaderParser();
  const [mailbox] = headerParser.parseEncodedHeaderW("Alice <alice@example.test>");
  assert.equal(mailbox.email, "alice@example.test");
});
