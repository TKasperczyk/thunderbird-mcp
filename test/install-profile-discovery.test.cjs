"use strict";

const { describe, it, beforeEach, afterEach } = require("node:test");
const assert = require("node:assert/strict");
const { spawnSync } = require("node:child_process");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");

const installer = path.resolve(__dirname, "../scripts/install.sh");
const printProfile = "--print-profile";
const dryRun = "--dry-run";
const legacyRoot = ".thunderbird";
const modernRoot = path.join(".config", "thunderbird");

describe("Installer profile discovery", { skip: process.platform !== "linux" }, () => {
  let root;
  let home;
  let scriptsDir;
  let script;
  let savedProfile;
  let snapRoot;

  beforeEach(() => {
    root = fs.mkdtempSync(path.join(os.tmpdir(), "tbmcp-install-"));
    home = path.join(root, "home");
    scriptsDir = path.join(root, "scripts");
    script = path.join(scriptsDir, "install.sh");
    savedProfile = path.join(scriptsDir, "default-profile");
    snapRoot = path.join(home, "snap", "thunderbird");
    fs.mkdirSync(scriptsDir);
    fs.copyFileSync(installer, script);
  });

  afterEach(() => fs.rmSync(root, { recursive: true, force: true }));

  function makeProfile(configDir, name = "test.default") {
    const profile = path.join(configDir, name);
    fs.mkdirSync(profile, { recursive: true });
    fs.writeFileSync(path.join(profile, "prefs.js"), "// fixture\n");
    return profile;
  }

  function writeProfilesIni(configDir, ...profiles) {
    const entries = profiles.map((profile, index) =>
      `[Profile${index}]\nIsRelative=1\nPath=${path.basename(profile)}\n`);
    fs.writeFileSync(path.join(configDir, "profiles.ini"), entries.join("\n"));
  }

  function runInstaller(mode = printProfile, choice) {
    const env = { ...process.env, HOME: home };
    const options = { cwd: root, env, encoding: "utf8", timeout: 5000 };
    if (choice === undefined) return spawnSync("bash", [script, mode], options);

    // The prompt requires a TTY on stdin. Capture stdout separately from the terminal transcript.
    const output = path.join(root, "installer.stdout");
    const command = 'bash "$INSTALLER_SCRIPT" "$INSTALLER_MODE" > "$INSTALLER_STDOUT"';
    const result = spawnSync("script", ["-qec", command, "/dev/null"], {
      ...options,
      env: { ...env, INSTALLER_SCRIPT: script, INSTALLER_MODE: mode, INSTALLER_STDOUT: output },
      input: `${choice}\n`,
    });
    assert.ifError(result.error);
    return { status: result.status, stdout: fs.readFileSync(output, "utf8"), stderr: result.stdout + result.stderr };
  }

  function assertProfilePrinted(result, profile) {
    assert.equal(result.status, 0, result.stderr);
    assert.equal(result.stdout, `${profile}\n`);
  }

  for (const withIni of [true, false]) {
    it(`deduplicates Snap current and numeric aliases ${withIni ? "from profiles.ini" : "during fallback scanning"}`, () => {
      const revision = path.join(snapRoot, "1312");
      const config = path.join(revision, modernRoot);
      const profile = makeProfile(config);
      if (withIni) writeProfilesIni(config, profile);
      const current = path.join(snapRoot, "current");
      fs.symlinkSync(revision, current);
      assertProfilePrinted(runInstaller(), path.join(current, modernRoot, path.basename(profile)));
    });
  }

  it("orders numeric Snap revisions newest first and ignores nonnumeric revisions", () => {
    const older = makeProfile(path.join(snapRoot, "9", modernRoot));
    const newest = makeProfile(path.join(snapRoot, "100", modernRoot));
    makeProfile(path.join(snapRoot, "500-dev", modernRoot));
    const result = runInstaller(printProfile, 1);
    assertProfilePrinted(result, newest);
    assert.ok(result.stderr.includes(older), result.stderr);
    assert.doesNotMatch(result.stderr, /500-dev/);
  });

  it("applies profiles.ini precedence per root and deduplicates the combined profiles", () => {
    const olderConfig = path.join(snapRoot, "9", modernRoot);
    const listed = makeProfile(olderConfig, "listed.default");
    const unlisted = makeProfile(olderConfig, "unlisted.default");
    writeProfilesIni(olderConfig, listed);
    const latestRevision = path.join(snapRoot, "100");
    const latestProfile = makeProfile(path.join(latestRevision, modernRoot));
    const current = path.join(snapRoot, "current");
    fs.symlinkSync(latestRevision, current);

    const result = runInstaller(printProfile, 1);
    assertProfilePrinted(result, path.join(current, modernRoot, path.basename(latestProfile)));
    assert.match(result.stderr, /Found 2 Thunderbird profiles/);
    assert.ok(result.stderr.includes(listed), result.stderr);
    assert.ok(!result.stderr.includes(unlisted), result.stderr);
  });

  it("falls back within a root whose profiles.ini has no usable profiles", () => {
    const config = path.join(home, legacyRoot);
    const profile = makeProfile(config);
    writeProfilesIni(config, path.join(config, "missing.default"));
    assertProfilePrinted(runInstaller(), profile);
  });

  for (const [configRoot, profileName] of [
    [legacyRoot, "preferred.default"],
    [path.join("snap", "thunderbird", "current", modernRoot), "custom.profile"],
  ]) {
    it(`scans fallback profiles in symlinked ${configRoot}`, () => {
      const target = path.join(root, "profile data");
      makeProfile(target, profileName);
      const alias = path.join(home, configRoot);
      fs.mkdirSync(path.dirname(alias), { recursive: true });
      fs.symlinkSync(target, alias);
      assertProfilePrinted(runInstaller(), path.join(alias, profileName));
    });
  }

  it("rejects an unknown argument before building or discovering profiles", () => {
    const typo = "--dryrun";
    fs.writeFileSync(path.join(scriptsDir, "build.sh"), "#!/bin/bash\nexit 99\n", { mode: 0o700 });

    const result = runInstaller(typo);
    assert.equal(result.status, 2);
    assert.equal(result.stdout, "");
    assert.equal(result.stderr, `Error: Unrecognized argument: ${typo}\n`);
  });

  for (const [label, configRoot] of [
    ["traditional", legacyRoot],
    ["legacy Snap common", path.join("snap", "thunderbird", "common", legacyRoot)],
    ["modern Snap common", path.join("snap", "thunderbird", "common", modernRoot)],
  ]) {
    it(`detects a ${label} profile`, () => {
      const config = path.join(home, configRoot);
      const profile = makeProfile(config);
      writeProfilesIni(config, profile);
      assertProfilePrinted(runInstaller(), profile);
    });
  }

  // Match every application ID accepted by the bridge.
  for (const appId of [
    "org.mozilla.Thunderbird", "org.mozilla.thunderbird", "org.mozilla.thunderbird_esr",
    "net.thunderbird.Thunderbird", "eu.betterbird.Betterbird",
  ]) {
    for (const configRoot of [legacyRoot, modernRoot]) {
      it(`detects ${appId} profiles under ${configRoot}`, () => {
        const config = path.join(home, ".var", "app", appId, configRoot);
        const profile = makeProfile(config);
        writeProfilesIni(config, profile);
        assertProfilePrinted(runInstaller(), profile);
      });
    }
  }

  for (const mode of [dryRun, "-n", printProfile]) {
    it(`${mode} keeps an interactive selection read-only`, () => {
      const config = path.join(home, legacyRoot);
      const first = makeProfile(config, "first.default");
      const selected = makeProfile(config, "second.default");
      writeProfilesIni(config, first, selected);

      const result = runInstaller(mode, 2);
      assert.equal(result.status, 0, result.stderr);
      assert.equal(result.stdout, mode === printProfile ? `${selected}\n` : `Dry run: would install to profile: ${selected}\n`);
      assert.match(result.stderr, /Select profile to install into/);
      assert.deepEqual(fs.readdirSync(scriptsDir), [path.basename(script)]);
      assert.deepEqual(fs.readdirSync(selected), ["prefs.js"]);
      assert.equal(fs.existsSync(path.join(root, "dist")), false);
    });
  }

  it("uses a saved selection even if it is a duplicate of the current Snap alias", () => {
    const revision = path.join(snapRoot, "1312");
    const saved = makeProfile(path.join(revision, modernRoot));
    fs.symlinkSync(revision, path.join(snapRoot, "current"));
    makeProfile(path.join(home, legacyRoot));
    fs.writeFileSync(savedProfile, `${saved}\n`);
    assertProfilePrinted(runInstaller(), saved);
  });

  it("fails in non-interactive mode when multiple distinct profiles exist", () => {
    const config = path.join(home, legacyRoot);
    makeProfile(config, "first.default");
    makeProfile(config, "second.default");
    const result = runInstaller();
    assert.equal(result.status, 1);
    assert.equal(result.stdout, "");
    assert.match(result.stderr, /Found multiple Thunderbird profiles and cannot prompt/);
  });

  it("reports no profiles when the Snap current symlink is broken", () => {
    fs.mkdirSync(snapRoot, { recursive: true });
    fs.symlinkSync(path.join(snapRoot, "missing"), path.join(snapRoot, "current"));
    const result = runInstaller();
    assert.equal(result.status, 1);
    assert.equal(result.stdout, "");
    assert.match(result.stderr, /No Thunderbird profile found for Linux/);
  });
});
