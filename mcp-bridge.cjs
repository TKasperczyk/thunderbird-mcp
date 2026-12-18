#!/usr/bin/env node
/**
 * MCP Bridge for Thunderbird
 *
 * Converts stdio MCP protocol to HTTP requests for the Thunderbird MCP extension.
 * The extension exposes an HTTP endpoint on localhost:8765.
 */

const http = require('http');
const net = require('net');
const fs = require('fs');
const path = require('path');
const os = require('os');

const LOOPBACK_HOST = '127.0.0.1';
const HOST_ENV = 'THUNDERBIRD_MCP_HOST';
const CONNECTION_FILE_ENV = 'THUNDERBIRD_MCP_CONNECTION_FILE';
const INLINE_ONLY_ENV = 'THUNDERBIRD_MCP_INLINE_ATTACHMENTS_ONLY';
const SAVE_ROOT_ENV = 'THUNDERBIRD_MCP_SAVE_ROOT';
const LEGACY_SAVE_ENV = 'THUNDERBIRD_MCP_SAVE_MESSAGE';
const CONNECTION_RETRY_DELAY_MS = 1000;
const CONNECTION_MAX_RETRIES = 5;
const CONNECTION_CACHE_TTL_MS = 5000; // 5 seconds

const DEFAULT_PROC_ROOT = '/proc';
const DEFAULT_DARWIN_FOLDERS_ROOT = '/var/folders';
const THUNDERBIRD_MCP_SUBDIR = 'thunderbird-mcp';
const SNAP_TMP_SUBDIR = ['Downloads', 'thunderbird.tmp'];
const CONNECTION_FILE_BASENAME = 'connection.json';
const MAX_CONNECTION_FILE_BYTES = 4096;
// Known upstream (including legacy and ESR), Fedora, and Betterbird IDs.
// Keep exact case: Flatpak application IDs are case-sensitive.
const FLATPAK_APP_IDS = new Set([
  'org.mozilla.Thunderbird',
  'org.mozilla.thunderbird',
  'org.mozilla.thunderbird_esr',
  'net.thunderbird.Thunderbird',
  'eu.betterbird.Betterbird',
]);
const AUTH_TOKEN_PATTERN = /^[0-9a-f]{64}$/;
// Executable basenames a discovered connection file's owning process may have.
const THUNDERBIRD_EXECUTABLE_NAMES = new Set(['thunderbird', 'thunderbird-bin', 'betterbird', 'betterbird-bin']);

// MCP protocol versions the bridge knows how to speak. Per lifecycle spec the
// server MUST respond with the requested version if it supports it, otherwise
// with the latest version it supports. The bridge is a transparent JSON-RPC
// relay -- behavior never changes by version -- so it accepts every published
// version, but it does NOT echo unknown future versions back as if it knew them.
const SUPPORTED_PROTOCOL_VERSIONS = new Set([
  '2024-10-07',
  '2024-11-05',
  '2025-03-26',
  '2025-06-18',
  '2025-11-25',
]);
const LATEST_PROTOCOL_VERSION = '2025-11-25';
const BRIDGE_VERSION = (() => {
  try {
    return require('./package.json').version || '0.0.0';
  } catch {
    return '0.0.0';
  }
})();
const SERVER_INFO = Object.freeze({
  name: 'thunderbird-mcp',
  version: BRIDGE_VERSION,
});

const DEBUG = !!process.env.THUNDERBIRD_MCP_DEBUG;

function debugLog(message) {
  if (DEBUG) {
    process.stderr.write('[thunderbird-mcp] ' + message + '\n');
  }
}

function isValidAuthToken(token) {
  return typeof token === 'string' && AUTH_TOKEN_PATTERN.test(token);
}

function normalizeThunderbirdHost(value) {
  const host = value?.trim();
  if (!host) return undefined;
  const bracketed = host.startsWith('[') && host.endsWith(']');
  const bareHost = bracketed ? host.slice(1, -1) : host;
  const ipVersion = net.isIP(bareHost);
  // Keep the Host-header spelling in sync with HOST_REGEX in extension/httpd.sys.mjs.
  // Require a dialable IP literal in addition to the parser's lexical checks.
  if (ipVersion === 6 && /^[a-f0-9:]+$/i.test(bareHost)) return bareHost;
  if (!bracketed && (ipVersion === 4 ||
      /^(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)*[a-z](?:[a-z0-9-]*[a-z0-9])?\.?$/i.test(host))) return host;
  throw new Error(`Invalid ${HOST_ENV}: expected a hostname or IPv4 or IPv6 address without a port or zone ID`);
}

function readBridgeConnectionConfig(env = process.env) {
  const host = normalizeThunderbirdHost(env[HOST_ENV]);
  const connectionFile = env[CONNECTION_FILE_ENV];
  requirePinnedConnectionFile(host, connectionFile);
  return { host, connectionFile };
}

function readEnvFlag(env, name, warn) {
  const value = env[name];
  if (value === '1' || value === 'true') return true;
  if (value) warn(`Ignoring invalid ${name}; use 1 or true to enable it.`);
  return false;
}

function readBridgeConfig(env = process.env, warn = console.error) {
  const connection = readBridgeConnectionConfig(env);
  const inlineOnly = readEnvFlag(env, INLINE_ONLY_ENV, warn);
  const saveRoot = readSaveRoot(env);
  if (!saveRoot && env[LEGACY_SAVE_ENV]) {
    warn(`${LEGACY_SAVE_ENV} has no effect; set ${SAVE_ROOT_ENV} to enable saveMessage.`);
  }
  const pdfPython = env.THUNDERBIRD_MCP_PDF_PYTHON?.trim();
  if (pdfPython && !path.isAbsolute(pdfPython)) throw new Error('PDF Python must be an absolute path');
  return { ...connection, inlineOnly, saveRoot, pdfPython };
}

let cachedConnectionInfo = null;
let cachedConnectionFile;
let connectionCacheExpiry = 0;
let lastDiscoveryAttempts = [];
// Full set of valid connection candidates from the last discovery, in priority
// order. forwardToThunderbird advances through this list when a candidate's
// HTTP endpoint refuses or returns 403, so a stale connection file can't
// permanently mask a live one further down the list.
let cachedCandidateList = [];
let cachedCandidateIndex = 0;

function normalizeFsError(err) {
  if (!err) {
    return 'unknown error';
  }
  if (err.code === 'ENOENT') {
    return 'file not found';
  }
  if (err.code === 'EACCES' || err.code === 'EPERM') {
    return 'permission denied';
  }
  return err.message || String(err);
}

// The native resolver also expands Windows short (8.3) names to long names.
function realpathNative(fsImpl, filePath) {
  const realpath = fsImpl.realpathSync;
  return (typeof realpath.native === 'function' ? realpath.native : realpath)(filePath);
}

function getCurrentUid(processImpl = process) {
  return typeof processImpl.getuid === 'function' ? processImpl.getuid() : null;
}

function createDiscoveryContext(options = {}) {
  const fsImpl = options.fsImpl || fs;
  const pathImpl = options.pathImpl || path;
  const osImpl = options.osImpl || os;
  const processImpl = options.processImpl || process;
  const env = options.env || processImpl.env || {};
  const uid = Object.prototype.hasOwnProperty.call(options, 'uid')
    ? options.uid
    : getCurrentUid(processImpl);

  return {
    fsImpl,
    pathImpl,
    osImpl,
    processImpl,
    env,
    uid,
    platform: options.platform || processImpl.platform,
    homeDir: Object.prototype.hasOwnProperty.call(options, 'homeDir')
      ? options.homeDir
      : osImpl.homedir(),
    procRoot: options.procRoot || DEFAULT_PROC_ROOT,
    darwinFoldersRoot: options.darwinFoldersRoot || DEFAULT_DARWIN_FOLDERS_ROOT,
    runtimeDir: Object.prototype.hasOwnProperty.call(options, 'runtimeDir')
      ? options.runtimeDir
      : getRuntimeDir({ env, pathImpl, uid }),
  };
}

function getRuntimeDir({ env, pathImpl, uid }) {
  if (env.XDG_RUNTIME_DIR) {
    return env.XDG_RUNTIME_DIR;
  }
  if (uid !== null && uid !== undefined) {
    return pathImpl.join('/run/user', String(uid));
  }
  return null;
}

function getDefaultConnectionFile(context) {
  return context.pathImpl.join(
    context.osImpl.tmpdir(),
    THUNDERBIRD_MCP_SUBDIR,
    CONNECTION_FILE_BASENAME
  );
}

function makeAttempt(label, filePath, reason) {
  return { label, path: filePath, reason };
}

function makeCandidate(label, filePath, mtimeMs = Number.NEGATIVE_INFINITY) {
  return { label, path: filePath, mtimeMs };
}

function addUniqueCandidate(candidates, seenPaths, candidate) {
  if (!candidate.path || seenPaths.has(candidate.path)) {
    return;
  }
  seenPaths.add(candidate.path);
  candidates.push(candidate);
}

function sortCandidatesByMtime(candidates) {
  // When a sandbox scan yields multiple connection files, try the newest file
  // first so selection is deterministic without silently ignoring other paths.
  return candidates.sort((a, b) => {
    if (a.mtimeMs !== b.mtimeMs) {
      return b.mtimeMs - a.mtimeMs;
    }
    return a.path.localeCompare(b.path);
  });
}

function buildScanGroup(label, pattern, candidates, noMatchReason) {
  const notes = [];
  if (candidates.length === 0) {
    notes.push(makeAttempt(label, pattern, noMatchReason));
    return { notes, candidates };
  }
  if (candidates.length > 1) {
    notes.push(makeAttempt(label, pattern, `multiple matches found, trying newest first (${candidates.length} files)`));
  }
  return { notes, candidates: sortCandidatesByMtime(candidates) };
}

function findMacOsConnectionCandidates(context) {
  const { fsImpl, pathImpl, darwinFoldersRoot } = context;
  const pattern = pathImpl.join(
    darwinFoldersRoot,
    '*',
    '*',
    'T',
    THUNDERBIRD_MCP_SUBDIR,
    CONNECTION_FILE_BASENAME
  );

  let firstLevel;
  try {
    firstLevel = fsImpl.readdirSync(darwinFoldersRoot, { withFileTypes: true });
  } catch (err) {
    return {
      notes: [makeAttempt('macOS temp scan', pattern, normalizeFsError(err))],
      candidates: [],
    };
  }

  const candidates = [];
  const seenPaths = new Set();

  for (const firstDir of firstLevel) {
    if (!firstDir.isDirectory()) {
      continue;
    }

    let secondLevel;
    const firstPath = pathImpl.join(darwinFoldersRoot, firstDir.name);
    try {
      secondLevel = fsImpl.readdirSync(firstPath, { withFileTypes: true });
    } catch {
      continue;
    }

    for (const secondDir of secondLevel) {
      if (!secondDir.isDirectory()) {
        continue;
      }

      const candidatePath = pathImpl.join(
        firstPath,
        secondDir.name,
        'T',
        THUNDERBIRD_MCP_SUBDIR,
        CONNECTION_FILE_BASENAME
      );

      try {
        const stat = fsImpl.statSync(candidatePath);
        // Scan metadata only; the opened descriptor decides trust below.
        addUniqueCandidate(candidates, seenPaths, makeCandidate('macOS temp scan', candidatePath, stat.mtimeMs));
      } catch (err) {
        if (err.code !== 'ENOENT' && err.code !== 'ENOTDIR') {
          continue;
        }
      }
    }
  }

  return buildScanGroup('macOS temp scan', pattern, candidates, 'no matching files');
}

function findSnapConnectionCandidates(context) {
  const { fsImpl, pathImpl, homeDir, procRoot } = context;
  const snapDir = homeDir ? pathImpl.join(homeDir, 'snap', 'thunderbird') : null;
  const pattern = pathImpl.join(procRoot, '<pid>', 'environ');

  if (!snapDir) {
    return {
      notes: [makeAttempt('Snap detection', pattern, 'home directory unavailable')],
      candidates: [],
    };
  }

  try {
    fsImpl.accessSync(snapDir, fs.constants.F_OK);
  } catch {
    return {
      notes: [makeAttempt('Snap detection', pattern, 'snap install not detected')],
      candidates: [],
    };
  }

  const candidates = [];
  const seenPaths = new Set();

  try {
    const procDirs = fsImpl.readdirSync(procRoot).filter((entry) => /^\d+$/.test(entry));
    for (const pid of procDirs) {
      try {
        const cmdline = fsImpl.readFileSync(pathImpl.join(procRoot, pid, 'cmdline'), 'utf8');
        // Match argv[0] basename precisely -- not any occurrence of 'thunderbird'
        // in argv. A text editor opened on 'thunderbird.txt' would have the
        // substring in argv[1], and we do NOT want to read its TMPDIR.
        const argv0 = cmdline.split('\0')[0] || '';
        const argv0Basename = pathImpl.basename(argv0);
        if (!/^(thunderbird|betterbird)(-.+)?$/.test(argv0Basename)) {
          continue;
        }

        // argv[0] and TMPDIR are process-controlled; require the actual Snap executable.
        const executable = fsImpl.realpathSync(pathImpl.join(procRoot, pid, 'exe'));
        if (!executable.startsWith('/snap/thunderbird/')) continue;

        const environ = fsImpl.readFileSync(pathImpl.join(procRoot, pid, 'environ'), 'utf8');
        const tmpEntry = environ.split('\0').find((entry) => entry.startsWith('TMPDIR='));
        if (!tmpEntry) {
          continue;
        }

        const tmpDir = tmpEntry.slice('TMPDIR='.length);
        const candidatePath = pathImpl.join(tmpDir, THUNDERBIRD_MCP_SUBDIR, CONNECTION_FILE_BASENAME);
        let mtimeMs = Number.NEGATIVE_INFINITY;
        try {
          mtimeMs = fsImpl.statSync(candidatePath).mtimeMs;
        } catch {
          // Missing file is handled later when the candidate is read.
        }
        addUniqueCandidate(
          candidates,
          seenPaths,
          makeCandidate(`Snap TMPDIR from /proc/${pid}/environ`, candidatePath, mtimeMs)
        );
      } catch {
        // Processes can disappear or deny access while we scan /proc.
      }
    }
  } catch (err) {
    return {
      notes: [makeAttempt('Snap detection', pattern, normalizeFsError(err))],
      candidates: [],
    };
  }

  // Match the official snap tmpdir helper as a best-effort fallback when /proc
  // cannot tell us the runtime TMPDIR.
  const fallbackPath = pathImpl.join(
    homeDir,
    ...SNAP_TMP_SUBDIR,
    THUNDERBIRD_MCP_SUBDIR,
    CONNECTION_FILE_BASENAME
  );
  let fallbackMtime = Number.NEGATIVE_INFINITY;
  try {
    fallbackMtime = fsImpl.statSync(fallbackPath).mtimeMs;
  } catch {
    // Missing file is handled later when the candidate is read.
  }
  addUniqueCandidate(
    candidates,
    seenPaths,
    makeCandidate('Snap Downloads fallback', fallbackPath, fallbackMtime)
  );

  return buildScanGroup('Snap detection', pattern, candidates, 'no thunderbird TMPDIR candidates found');
}

// Shared layout definitions for discovery and attachment export recognition.
function getFlatpakScanRoots(context) {
  const { pathImpl, runtimeDir, homeDir } = context;
  return [
    {
      base: runtimeDir,
      label: '$XDG_RUNTIME_DIR',
      appRoot: pathImpl.join(runtimeDir || '$XDG_RUNTIME_DIR', 'app'),
      tmpSuffix: [],
    },
    {
      base: homeDir,
      label: '$HOME',
      appRoot: pathImpl.join(homeDir || '$HOME', '.var', 'app'),
      tmpSuffix: ['cache', 'tmp'],
    },
  ];
}

function findFlatpakConnectionCandidates(context) {
  const { fsImpl, pathImpl } = context;
  const roots = getFlatpakScanRoots(context);

  const notes = [];
  const candidates = [];
  const seenPaths = new Set();

  for (const root of roots) {
    const pattern = pathImpl.join(
      root.appRoot,
      '*',
      ...root.tmpSuffix,
      THUNDERBIRD_MCP_SUBDIR,
      CONNECTION_FILE_BASENAME
    );

    if (!root.base) {
      notes.push(makeAttempt('Flatpak scan', pattern, `${root.label} unavailable`));
      continue;
    }

    let appEntries;
    try {
      appEntries = fsImpl.readdirSync(root.appRoot, { withFileTypes: true });
    } catch (err) {
      notes.push(makeAttempt('Flatpak scan', pattern, normalizeFsError(err)));
      continue;
    }

    let found = 0;
    for (const appEntry of appEntries) {
      // Skip symlinked aliases (e.g. org.mozilla.Thunderbird -> net.thunderbird.Thunderbird)
      if (!appEntry.isDirectory()) {
        continue;
      }
      if (!FLATPAK_APP_IDS.has(appEntry.name)) {
        notes.push(makeAttempt('Flatpak scan', pathImpl.join(root.appRoot, appEntry.name), 'application ID not allowed'));
        continue;
      }

      const candidatePath = pathImpl.join(
        root.appRoot,
        appEntry.name,
        ...root.tmpSuffix,
        THUNDERBIRD_MCP_SUBDIR,
        CONNECTION_FILE_BASENAME
      );

      try {
        const stat = fsImpl.statSync(candidatePath);
        // Scan metadata only; the opened descriptor decides trust below.
        addUniqueCandidate(candidates, seenPaths, makeCandidate('Flatpak scan', candidatePath, stat.mtimeMs));
        found++;
      } catch {
        // ENOENT/ENOTDIR are expected for non-Thunderbird apps; skip anything else too.
      }
    }

    if (found === 0) {
      notes.push(makeAttempt('Flatpak scan', pattern, 'no matching files'));
    }
  }

  return { notes, candidates: sortCandidatesByMtime(candidates) };
}

function buildCandidateGroups(options = {}) {
  const context = createDiscoveryContext(options);
  const groups = [];

  const connectionFile = Object.hasOwn(options, 'connectionFile')
    ? options.connectionFile : context.env[CONNECTION_FILE_ENV];
  if (connectionFile) {
    groups.push({
      notes: [],
      candidates: [
        makeCandidate(CONNECTION_FILE_ENV, connectionFile)
      ],
      stopOnFailure: true,
      context,
    });
    return groups;
  }

  // Discovered files must be confined and, outside Flatpak's own PID
  // namespace, belong to a live Thunderbird process.
  const discovered = { stopOnFailure: false, discovered: true, checkProcess: true, context };
  groups.push({
    notes: [],
    candidates: [makeCandidate('native tmp', getDefaultConnectionFile(context))],
    ...discovered,
  });

  if (context.platform === 'darwin') {
    groups.push({ ...findMacOsConnectionCandidates(context), ...discovered });
  }

  if (context.platform === 'linux') {
    groups.push({ ...findSnapConnectionCandidates(context), ...discovered });
    groups.push({ ...findFlatpakConnectionCandidates(context), ...discovered, checkProcess: false });
  }

  return groups;
}

// Component-wise, case-insensitive containment for Windows paths.
function isWindowsPathWithin(rootPath, filePath, pathImpl) {
  const split = value => pathImpl.resolve(value).replace(/\\/g, '/').toLowerCase().split('/').filter(Boolean);
  const rootParts = split(rootPath);
  const parts = split(filePath);
  return parts.length > rootParts.length && rootParts.every((part, index) => part === parts[index]);
}

// Windows has no owner/mode bits to check, so a discovered connection file
// must resolve inside the current user's own temp directory.
function resolveConfinedWindowsConnectionFile(filePath, context) {
  const { fsImpl, osImpl, pathImpl } = context;
  const tempRoot = realpathNative(fsImpl, osImpl.tmpdir());
  const realPath = realpathNative(fsImpl, filePath);
  if (!isWindowsPathWithin(tempRoot, realPath, pathImpl)) {
    throw new Error('connection file is outside the current user\'s temp directory');
  }
  return realPath;
}

function validateConnectionDirectory(filePath, context) {
  const { fsImpl, pathImpl, uid } = context;
  const stat = fsImpl.lstatSync(pathImpl.dirname(filePath));
  if (!stat.isDirectory()) throw new Error('connection directory is not a real directory');
  if (!Number.isInteger(uid) || stat.uid !== uid) {
    throw new Error('connection directory is not owned by the current user');
  }
  if ((stat.mode & 0o077) !== 0) {
    throw new Error('connection directory permissions must be owner-only (0700)');
  }
}

function isThunderbirdExecutable(executable, pathImpl) {
  // A running binary replaced by a package update is reported as "(deleted)".
  return THUNDERBIRD_EXECUTABLE_NAMES.has(pathImpl.basename(executable.replace(/ \(deleted\)$/, '')));
}

// A sandbox with its own PID namespace (e.g. Firejail) records Thunderbird's
// namespace-local pid. Accept it only when one of the current user's
// Thunderbird processes is namespaced and has that pid in its own namespace.
function hasNamespacedThunderbirdProcess(pid, context) {
  const { fsImpl, pathImpl, procRoot, uid } = context;
  if (!Number.isInteger(uid)) return false;
  let entries;
  try {
    entries = fsImpl.readdirSync(procRoot).filter(entry => /^\d+$/.test(entry));
  } catch {
    return false;
  }
  for (const entry of entries) {
    try {
      const status = fsImpl.readFileSync(pathImpl.join(procRoot, entry, 'status'), 'utf8');
      const uids = /^Uid:\s+(.+)$/m.exec(status)?.[1].trim().split(/\s+/) || [];
      if (!uids.length || uids.some(value => Number(value) !== uid)) continue;
      const nsPids = /^NSpid:\s+(.+)$/m.exec(status)?.[1].trim().split(/\s+/) || [];
      if (nsPids.length < 2 || nsPids[nsPids.length - 1] !== String(pid)) continue;
      if (isThunderbirdExecutable(fsImpl.readlinkSync(pathImpl.join(procRoot, entry, 'exe')), pathImpl)) return true;
    } catch {
      // Processes can exit or deny access while /proc is scanned.
    }
  }
  return false;
}

// Refuse connection files left behind by an exited Thunderbird or written for
// a process that is not the current user's Thunderbird.
function validateConnectionProcess(data, context) {
  const pid = data.pid;
  if (!Number.isSafeInteger(pid) || pid <= 0) {
    throw new Error('connection file has no valid Thunderbird process id');
  }
  try {
    validateHostConnectionProcess(pid, context);
  } catch (err) {
    if (context.platform !== 'linux' || !hasNamespacedThunderbirdProcess(pid, context)) throw err;
  }
}

function validateHostConnectionProcess(pid, context) {
  const { fsImpl, pathImpl, processImpl, procRoot, platform, uid } = context;
  try {
    processImpl.kill(pid, 0);
  } catch (err) {
    throw new Error(err?.code === 'EPERM'
      ? 'connection file process belongs to another user'
      : 'connection file process is not running', { cause: err });
  }
  if (platform !== 'linux') return;
  const procDir = pathImpl.join(procRoot, String(pid));
  let procStat;
  try {
    procStat = fsImpl.statSync(procDir);
  } catch {
    return; // Process details are unavailable; the liveness check above still applies.
  }
  if (procStat.uid !== uid) throw new Error('connection file process belongs to another user');
  let executable;
  try {
    executable = fsImpl.readlinkSync(pathImpl.join(procDir, 'exe'));
  } catch {
    throw new Error('connection file process executable cannot be verified');
  }
  if (!isThunderbirdExecutable(executable, pathImpl)) {
    throw new Error('connection file process is not Thunderbird');
  }
}

function tryReadConnectionCandidate(candidate, context, { discovered = false, checkProcess = false } = {}) {
  const { fsImpl, platform, uid } = context;
  const confineWindows = discovered && platform === 'win32';
  let fd;
  try {
    if (confineWindows) resolveConfinedWindowsConnectionFile(candidate.path, context);
    else if (discovered) validateConnectionDirectory(candidate.path, context);
    const constants = fsImpl.constants || fs.constants;
    if (platform !== 'win32' && (!constants.O_NOFOLLOW || !constants.O_NONBLOCK)) {
      throw new Error('secure connection file open flags unavailable');
    }
    // Read only from this descriptor. NONBLOCK lets fstat reject a FIFO
    // without waiting for a writer to connect.
    const flags = constants.O_RDONLY | (constants.O_NOFOLLOW || 0) | (constants.O_NONBLOCK || 0);
    fd = fsImpl.openSync(candidate.path, flags);
    const stat = fsImpl.fstatSync(fd);
    if (!stat.isFile()) throw new Error('connection file is not a regular file');
    if (platform !== 'win32') {
      if (!Number.isInteger(uid) || stat.uid !== uid) {
        throw new Error('connection file is not owned by the current user');
      }
      if ((stat.mode & 0o077) !== 0) {
        throw new Error('connection file permissions must be owner-only (0600)');
      }
    }
    if (!Number.isSafeInteger(stat.size) || stat.size < 0 || stat.size > MAX_CONNECTION_FILE_BYTES) {
      throw new Error(`connection file exceeds ${MAX_CONNECTION_FILE_BYTES} bytes or has an invalid size`);
    }
    if (confineWindows) {
      // The opened file must still be the confined one, not a redirected path.
      const realPath = resolveConfinedWindowsConnectionFile(candidate.path, context);
      let identityStat = fsImpl.statSync(realPath);
      const pathIno = identityStat.ino;
      if (identityStat.dev === 0) {
        // Node 24.0 on Windows can omit the volume serial from path stats.
        const identityFd = fsImpl.openSync(realPath, flags);
        try {
          identityStat = fsImpl.fstatSync(identityFd);
        } finally {
          fsImpl.closeSync(identityFd);
        }
      }
      if (identityStat.dev === 0 || pathIno !== stat.ino || !sameFile(identityStat, stat)) {
        throw new Error('connection file changed while being opened');
      }
    }
    // Bound the read as well as fstat: the file may grow after it was checked.
    const buffer = Buffer.alloc(MAX_CONNECTION_FILE_BYTES + 1);
    let length = 0;
    while (length < buffer.length) {
      const count = fsImpl.readSync(fd, buffer, length, buffer.length - length, null);
      if (count === 0) break;
      length += count;
    }
    if (length > MAX_CONNECTION_FILE_BYTES) {
      throw new Error(`connection file exceeds ${MAX_CONNECTION_FILE_BYTES} bytes`);
    }
    let data;
    try {
      data = JSON.parse(buffer.toString('utf8', 0, length));
    } catch {
      throw new Error('malformed JSON in connection file');
    }
    if (!data || !data.port || !data.token) {
      throw new Error('Invalid connection file: missing port or token');
    }
    if (!Number.isInteger(data.port) || data.port < 1 || data.port > 65535) {
      throw new Error('Invalid connection file: port must be an integer between 1 and 65535');
    }
    if (!isValidAuthToken(data.token)) {
      throw new Error('Invalid connection file: token must be 64 lowercase hex characters');
    }
    if (checkProcess) validateConnectionProcess(data, context);
    return {
      ok: true,
      data,
      attempt: makeAttempt(candidate.label, candidate.path, 'ok')
    };
  } catch (err) {
    return {
      ok: false,
      attempt: makeAttempt(candidate.label, candidate.path, normalizeFsError(err))
    };
  } finally {
    if (fd !== undefined) fsImpl.closeSync(fd);
  }
}

function discoverConnectionInfo(options = {}) {
  const groups = buildCandidateGroups(options);
  const attempts = [];
  const candidates = [];

  for (const group of groups) {
    attempts.push(...group.notes);

    for (const candidate of group.candidates) {
      const result = tryReadConnectionCandidate(candidate, group.context, group);
      attempts.push(result.attempt);
      if (result.ok) {
        candidates.push({ data: result.data, path: candidate.path });
        if (group.stopOnFailure) {
          // Hard pin (e.g. THUNDERBIRD_MCP_CONNECTION_FILE): user explicitly named
          // this candidate; honor it and don't fall through to autodiscovery.
          return { candidates, attempts };
        }
      } else if (group.stopOnFailure) {
        // Pinned path failed; do not fall through to autodiscovery candidates.
        return { candidates, attempts };
      }
    }
  }

  return { candidates, attempts };
}

// Max raw bytes for an attachment read from a path before base64 encoding.
// Encoded size grows ~33%, so 18 MB raw → ~24 MB base64, staying under the
// extension's 25 MB MAX_BASE64_SIZE limit.
const MAX_ATTACHMENT_BYTES = 18 * 1024 * 1024;
// Keep these message-wide limits in sync with extension/mcp_server/api.js.
const MAX_TOTAL_ATTACHMENT_BYTES = 50 * 1024 * 1024;
const MAX_ATTACHMENTS_PER_MESSAGE = 20;

// BEGIN BRIDGE ATTACHMENT POLICY
// File paths that an MCP caller must never be allowed to attach to outbound
// mail. Keep the pattern list and helper behavior identical to the extension so
// neither transport can bypass the LLM-confused-deputy defense.
// Keep in sync with extension/mcp_server/api.js isSensitiveFilePath.
const SENSITIVE_ATTACHMENT_PATTERNS = [
  // Network/device namespaces must be rejected before any filesystem access.
  /^\/\//,
  // macOS user Library remains denied even when used as a temp directory.
  /^\/users\/[^/]+\/library(\/|$)/,
  /\/thunderbird-mcp\/(?:[^/]+\/)?connection\.json$/,
  // Credential names also occur outside the usual profile directories.
  /(^|\/)id_[^/]+$/,
  /(^|\/)private[-_ ]?keys?(\.[^/]+)?$/,
  /\.(keychain|keychain-db)$/,
  /(^|\/)(web data|local state|signons\.sqlite|cert[89]\.db|pkcs11\.txt|secmod\.db|prefs\.js|profiles\.ini)$/,
  // SSH / PGP / cloud / kube / docker credentials
  /\/\.ssh(\/|$)/,
  /\/\.gnupg(\/|$)/,
  /\/\.aws(\/|$)/,
  /\/\.azure(\/|$)/,
  /\/\.config\/gcloud(\/|$)/,
  /\/\.kube(\/|$)/,
  /\/\.docker(\/|$)/,
  /\/\.netrc$/,
  /\/\.npmrc$/,
  /\/\.pypirc$/,
  // Common key / secret file extensions anywhere on disk
  /\/id_(rsa|dsa|ecdsa|ed25519)(\.pub)?$/,
  /\.pem$/,
  /\.pfx$/,
  /\.p12$/,
  /\.kdbx$/,
  /\.key$/,
  /\.asc$/,
  /\.gpg$/,
  /\.(ppk|ovpn|jks|keystore|p8|kdb)$/,
  /(^|\/)wallet\.dat$/,
  /\/snap\/chromium\/common\/chromium(\/|$)/,
  // Linux / macOS system directories
  /^\/etc\//,
  /^\/proc\//,
  /^\/sys\//,
  /^\/root\//,
  /^\/var\/log\//,
  /^\/var\/lib\/sudo\//,
  // macOS keychain locations
  /\/library\/keychains\//,
  // Windows system directories
  /^[a-z]:\/windows\//,
  /^[a-z]:\/programdata\/microsoft\/(crypto|protect)\//,
  /\/appdata\/(local|roaming)\/microsoft\/(credentials|crypto|protect|vault)(\/|$)/,
  // Browser credential stores (Firefox / Chrome / Edge)
  /\/(logins\.json|key3\.db|key4\.db|cookies(\.sqlite)?|login data)$/,
  // Thunderbird's own profile (contains the user's entire mail store + prefs).
  // Linux profile directories and profiles.ini live directly under
  // ~/.thunderbird (or ~/.icedove), while macOS and Windows use the platform
  // application-data directories below. Block each profile root in full.
  /\/\.(?:thunderbird|icedove)(\/|$)/,
  /\/library\/thunderbird(\/|$)/,
  /\/appdata\/roaming\/thunderbird(\/|$)/,
];

function getAttachmentExportPathInfo(attachmentPath, exportRoots = [], windows = false) {
  // Backslashes are literal filename characters on POSIX, not separators.
  const nativePath = windows ? attachmentPath.replace(/\\/g, '/') : attachmentPath;
  if (nativePath.startsWith('//') || nativePath.split('/').some(part => part === '.' || part === '..')) return null;
  // getMessage exports exactly one sanitized message-id directory and one file.
  // The sibling "attachments" directory is outbound inline staging, not exports.
  const match = /^(.*\/thunderbird-mcp)\/([a-zA-Z0-9_]+)\/([^/]+)$/.exec(nativePath);
  if (!match || match[2].toLowerCase() === 'attachments' ||
      match[3].startsWith('.') || match[3].toLowerCase() === 'connection.json') return null;
  const roots = typeof exportRoots === 'function' ? exportRoots() : exportRoots;
  const root = roots.find(candidate => {
    const nativeRoot = (windows ? candidate.replace(/\\/g, '/') : candidate).replace(/\/$/, '');
    return windows ? nativeRoot.toLowerCase() === match[1].toLowerCase() : nativeRoot === match[1];
  });
  return root ? { root, parts: [match[2], match[3]] } : null;
}

// Windows opens a device for these names in any directory and with any extension.
const WINDOWS_RESERVED_NAME = /^(?:con|prn|aux|nul|com[0-9\u00b9\u00b2\u00b3]|lpt[0-9\u00b9\u00b2\u00b3]|conin\$|conout\$)$/;
// Windows short (8.3) aliases can name a protected location without its long name:
// a base of at most 8 characters ending in ~digits, and an extension of at most 3.
const WINDOWS_SHORT_NAME = /^(?=[^.]{1,8}(?:\.|$))[^.~]+~[0-9]+(?:\.[^.]{0,3})?$/;

function isWindowsReservedName(part) {
  return WINDOWS_RESERVED_NAME.test(part.split('.')[0].replace(/[ .]+$/, ''));
}

// Number of leading components that are the trusted temp directory, which
// Windows may report in short form. Export roots are <temp>/thunderbird-mcp.
function getWindowsTempPrefixLength(parts, exportRoots) {
  const roots = typeof exportRoots === 'function' ? exportRoots() : exportRoots;
  let prefixLength = 0;
  for (const root of roots) {
    const rootParts = root.replace(/\\/g, '/').toLowerCase().replace(/\/+$/, '').split('/');
    if (rootParts.pop() !== 'thunderbird-mcp') continue;
    if (rootParts.length > prefixLength && rootParts.length <= parts.length &&
        rootParts.every((part, index) => part === parts[index])) prefixLength = rootParts.length;
  }
  return prefixLength;
}

// Keep every usable root independently; an unsupported entry cannot remove
// another root's protection. Older peers retain the static policy; runtime
// profile protection needs both upgraded.
function normalizeAttachmentProfileRoots(profileRoots, windows = false) {
  const roots = typeof profileRoots === 'function' ? profileRoots() : profileRoots;
  if (!Array.isArray(roots)) return [];
  const normalized = [];
  for (const root of roots) {
    if (typeof root !== 'string' || root.includes('\0')) continue;
    const nativeRoot = windows ? root.replace(/\\/g, '/').toLowerCase() : root;
    if ((windows ? !/^[a-z]:\//.test(nativeRoot) : !nativeRoot.startsWith('/')) ||
        nativeRoot.startsWith('//') || nativeRoot.split('/').some(part => part === '.' || part === '..')) continue;
    normalized.push(nativeRoot.replace(/\/+/g, '/').replace(/\/$/, '') + '/');
  }
  return [...new Set(normalized)];
}

function isSensitiveFilePath(attachmentPath, { windows = false, exportRoots = [], profileRoots = [], profileCaseInsensitive = windows } = {}) {
  if (typeof attachmentPath !== 'string' || !attachmentPath) return false;
  const normalized = attachmentPath.replace(/\\/g, '/').toLowerCase();
  const parts = normalized.split('/');
  if (windows && (normalized.replace(/^[a-z]:/, '').includes(':') ||
      parts.some(part => /[. ]$/.test(part) || isWindowsReservedName(part)))) return true;
  // Traversal must never gain the export-directory exemption.
  if (parts.some(part => part === '.' || part === '..')) return true;
  if (SENSITIVE_ATTACHMENT_PATTERNS.some(re => re.test(normalized))) return true;
  const nativePath = windows ? normalized : attachmentPath;
  const profilePath = profileCaseInsensitive ? nativePath.toLowerCase() : nativePath;
  if (normalizeAttachmentProfileRoots(profileRoots, windows).some(root => {
    const prefix = profileCaseInsensitive ? root.toLowerCase() : root;
    return profilePath === prefix.slice(0, -1) || profilePath.startsWith(prefix);
  })) return true;
  // Refuse short names outside the trusted temp prefix. Roots are resolved only
  // after the network-namespace patterns above have passed.
  if (windows && parts.some(part => WINDOWS_SHORT_NAME.test(part))) {
    const tempPrefixLength = getWindowsTempPrefixLength(parts, exportRoots);
    if (parts.some((part, index) => index >= tempPrefixLength && WINDOWS_SHORT_NAME.test(part))) return true;
  }
  // Only inherited dot-directory/AppData restrictions may be waived for exports.
  if (/(^|\/)(\.[^/]*|appdata)(\/|$)/.test(normalized)) {
    return !getAttachmentExportPathInfo(attachmentPath, exportRoots, windows);
  }
  return false;
}

// Resolve local paths on the host for Thunderbird installations that cannot
// access the same paths (e.g. Snap and Flatpak).
const ATTACHMENT_TOOL_FIELDS = new Map([
  ...['sendMail', 'saveDraft', 'replyToMessage', 'dryRunCompose'].map(name => [name, ['attachments', 'inlineImages']]),
  ['forwardMessage', ['attachments']],
  ['updateDraft', ['addAttachments']],
]);
// END BRIDGE ATTACHMENT POLICY

// Minimal MIME map covering common attachment types (documents, images,
// archives, A/V). Falls back to application/octet-stream which Thunderbird
// handles fine.
const MIME_BY_EXT = {
  pdf: 'application/pdf',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  heic: 'image/heic',
  txt: 'text/plain',
  csv: 'text/csv',
  html: 'text/html',
  htm: 'text/html',
  md: 'text/markdown',
  json: 'application/json',
  xml: 'application/xml',
  yml: 'application/yaml',
  yaml: 'application/yaml',
  zip: 'application/zip',
  tar: 'application/x-tar',
  gz: 'application/gzip',
  '7z': 'application/x-7z-compressed',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  odt: 'application/vnd.oasis.opendocument.text',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  odp: 'application/vnd.oasis.opendocument.presentation',
  ics: 'text/calendar',
  eml: 'message/rfc822',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  ogg: 'audio/ogg',
  m4a: 'audio/mp4',
  mp4: 'video/mp4',
  webm: 'video/webm',
  mov: 'video/quicktime'
};

function guessContentType(filePath) {
  const ext = path.extname(filePath).toLowerCase().replace(/^\./, '');
  return MIME_BY_EXT[ext] || 'application/octet-stream';
}

function attachmentError(action, filePath, error) {
  if (error?.code === 'ENOENT') {
    return new Error(`Attachment not found: ${filePath}`, { cause: error });
  }
  if (error?.code === 'EACCES' || error?.code === 'EPERM') {
    return new Error(`Attachment unreadable (permission denied): ${filePath}`, { cause: error });
  }
  return new Error(`Attachment ${action} failed (${error?.code || 'unknown'}): ${filePath}`, { cause: error });
}

function validateAttachmentStat(filePath, stat, maxBytes) {
  if (stat.isSymbolicLink()) {
    throw new Error(`Attachment path is a symlink and is not allowed: ${filePath}`);
  }
  if (!stat.isFile()) {
    throw new Error(`Attachment is not a regular file: ${filePath}`);
  }
  if (!Number.isSafeInteger(stat.nlink) || stat.nlink > 1) {
    throw new Error(`Attachment has multiple hard links and is not allowed: ${filePath}`);
  }
  if (!Number.isSafeInteger(stat.size) || stat.size < 0) {
    throw new Error(`Attachment has an invalid file size: ${filePath}`);
  }
  if (stat.size > maxBytes) {
    throw new Error(
      `Attachment too large: ${filePath} is ${stat.size} bytes ` +
      `(limit ${maxBytes} bytes / ${maxBytes / 1024 / 1024} MB raw)`
    );
  }
}

// Recognize only Thunderbird temp roots, never a root supplied in tool arguments.
function getAttachmentExportRoots(context) {
  const { pathImpl, homeDir, platform } = context;
  const roots = [pathImpl.dirname(getDefaultConnectionFile(context))];
  if (platform === 'linux') {
    if (homeDir) roots.push(pathImpl.join(homeDir, ...SNAP_TMP_SUBDIR, THUNDERBIRD_MCP_SUBDIR));
    for (const root of getFlatpakScanRoots(context)) {
      if (!root.base) continue;
      for (const appId of FLATPAK_APP_IDS) {
        roots.push(pathImpl.join(root.appRoot, appId, ...root.tmpSuffix, THUNDERBIRD_MCP_SUBDIR));
      }
    }
  }
  // Resolve only the trusted temp root. A redirect below it (including the
  // thunderbird-mcp directory itself) must not become a trusted export root.
  const canonicalRoots = roots.flatMap(root => {
    try {
      return [pathImpl.join(realpathNative(context.fsImpl, pathImpl.dirname(root)), THUNDERBIRD_MCP_SUBDIR)];
    } catch {
      return []; // An unavailable temp layout cannot provide an exemption.
    }
  });
  return [...new Set([...roots, ...canonicalRoots])];
}

function createAttachmentContext(options) {
  const context = createDiscoveryContext(options);
  let exportRoots;
  context.maxAttachmentBytes = options.maxAttachmentBytes ?? MAX_ATTACHMENT_BYTES;
  context.attachmentPolicy = {
    windows: context.platform === 'win32',
    // Conservatively cover case-insensitive macOS volumes.
    profileCaseInsensitive: ['win32', 'darwin'].includes(context.platform),
    profileRoots: options.profileRoots,
    // Resolve trusted roots only after lexical network/credential checks pass.
    exportRoots: () => (exportRoots ||= getAttachmentExportRoots(context)),
  };
  return context;
}

async function inspectAttachmentPath(filePath, context) {
  const { fsImpl, pathImpl, attachmentPolicy } = context;
  // Check both the supplied path and its lexical normalization before any
  // filesystem access. The latter catches paths such as /tmp/../etc/passwd.
  if (isSensitiveFilePath(filePath, attachmentPolicy) || isSensitiveFilePath(pathImpl.resolve(filePath), attachmentPolicy)) {
    throw new Error(`Sensitive attachment path blocked: ${filePath}`);
  }

  let stat;
  try {
    // lstat is deliberate: stat would follow the final symlink before policy
    // could reject it.
    stat = await fsImpl.promises.lstat(filePath);
  } catch (e) {
    throw attachmentError('lstat', filePath, e);
  }
  validateAttachmentStat(filePath, stat, context.maxAttachmentBytes);
  let realPath;
  try {
    realPath = realpathNative(fsImpl, filePath);
  } catch (e) {
    throw attachmentError('realpath', filePath, e);
  }
  if (isSensitiveFilePath(realPath, attachmentPolicy)) {
    throw new Error(`Sensitive attachment path blocked: ${filePath}`);
  }
  const exportInfo = getAttachmentExportPathInfo(filePath, attachmentPolicy.exportRoots, attachmentPolicy.windows);
  const resolvedExportInfo = getAttachmentExportPathInfo(realPath, attachmentPolicy.exportRoots, attachmentPolicy.windows);
  if (exportInfo || resolvedExportInfo) {
    let expectedPath = pathImpl.resolve(filePath);
    if (exportInfo) {
      const canonicalTempRoot = realpathNative(fsImpl, pathImpl.dirname(exportInfo.root));
      expectedPath = pathImpl.join(canonicalTempRoot, THUNDERBIRD_MCP_SUBDIR, ...exportInfo.parts);
    }
    if (pathImpl.relative(expectedPath, realPath) !== '') {
      throw new Error(`Attachment export path is redirected: ${filePath}`);
    }
  }
  return { filePath, realPath, stat, isExport: !!(exportInfo || resolvedExportInfo) };
}

function sameFile(left, right) {
  return left.dev === right.dev && left.ino !== 0 && left.ino === right.ino;
}

async function openAttachment({ filePath, realPath }, { fsImpl }) {
  const constants = fsImpl.constants || fs.constants;
  try {
    return await fsImpl.promises.open(realPath, constants.O_RDONLY | (constants.O_NOFOLLOW || 0) | (constants.O_NONBLOCK || 0));
  } catch (e) {
    if (e?.code === 'ELOOP') {
      throw new Error(`Attachment path is a symlink and is not allowed: ${filePath}`, { cause: e });
    }
    throw attachmentError('open', filePath, e);
  }
}

async function statAttachmentHandle(handle, filePath, context) {
  let stat;
  try {
    stat = await handle.stat();
  } catch (e) {
    throw attachmentError('fstat', filePath, e);
  }
  validateAttachmentStat(filePath, stat, context.maxAttachmentBytes);
  return stat;
}

async function statAttachmentForIdentity(fileInfo, context) {
  const { filePath, stat } = fileInfo;
  if (context.platform !== 'win32' || stat.dev !== 0) return stat;

  // Capture the volume serial during preflight so the later read can verify
  // both parts of the identity even when both path stats omit the serial.
  const handle = await openAttachment(fileInfo, context);
  try {
    const identityStat = await statAttachmentHandle(handle, filePath, context);
    if (identityStat.dev === 0 || stat.ino === 0 || stat.ino !== identityStat.ino || stat.size !== identityStat.size) {
      throw new Error(`Attachment changed after validation: ${filePath}`);
    }
    return identityStat;
  } finally {
    await handle.close();
  }
}

async function readFileHandleExactly(handle, filePath, size) {
  const buffer = Buffer.allocUnsafe(size);
  let offset = 0;
  while (offset < size) {
    const { bytesRead } = await handle.read(buffer, offset, size - offset, offset);
    if (bytesRead === 0) {
      throw new Error(`Attachment changed while being read: ${filePath}`);
    }
    offset += bytesRead;
  }

  // Do not let a file that grew after fstat trigger an unbounded read.
  const extra = Buffer.allocUnsafe(1);
  const { bytesRead } = await handle.read(extra, 0, 1, size);
  if (bytesRead !== 0) {
    throw new Error(`Attachment changed while being read: ${filePath}`);
  }

  return buffer;
}

// Read a preflighted file path off the host filesystem and convert it to the
// inline { name, contentType, base64 } shape the extension supports. Opening
// with O_NOFOLLOW where available and comparing the opened file to the lstat
// snapshot prevents a path swap from redirecting the read to a symlink/other
// inode between policy validation and I/O.
async function readVerifiedAttachment(fileInfo, context) {
  const { fsImpl, pathImpl, platform, procRoot, attachmentPolicy } = context;
  const { filePath, stat: preflightStat, identityStat } = fileInfo;
  const freshInfo = await inspectAttachmentPath(filePath, context);
  if (fileInfo.realPath !== freshInfo.realPath || !sameFile(preflightStat, freshInfo.stat) || preflightStat.size !== freshInfo.stat.size) {
    throw new Error(`Attachment changed after validation: ${filePath}`);
  }

  const handle = await openAttachment(freshInfo, context);
  try {
    const openedStat = await statAttachmentHandle(handle, filePath, context);
    if (!sameFile(identityStat, openedStat) || freshInfo.stat.size !== openedStat.size) {
      throw new Error(`Attachment changed after validation: ${filePath}`);
    }
    if (platform === 'linux') {
      let openedPath;
      try {
        openedPath = fsImpl.readlinkSync(pathImpl.join(procRoot, 'self', 'fd', String(handle.fd)));
      } catch (e) {
        throw attachmentError('resolve opened file', filePath, e);
      }
      if (!pathImpl.isAbsolute(openedPath) || openedPath.endsWith(' (deleted)') ||
          isSensitiveFilePath(openedPath, attachmentPolicy)) {
        throw new Error(`Sensitive or unresolved opened attachment path blocked: ${filePath}`);
      }
      if ((freshInfo.isExport ||
           getAttachmentExportPathInfo(openedPath, attachmentPolicy.exportRoots, attachmentPolicy.windows)) &&
          pathImpl.relative(freshInfo.realPath, openedPath) !== '') {
        throw new Error(`Attachment export path is redirected: ${filePath}`);
      }
    }
    return await readFileHandleExactly(handle, filePath, openedStat.size);
  } finally {
    await handle.close();
  }
}

// Inspect all supplied fields before reading any payloads, then use the same
// verified path reader for regular attachments and inline images.
async function inlineAttachmentPaths(args, options = {}) {
  const { fields = [options.field || 'attachments'], inlineOnly = false } = options;
  const parts = [];
  const resolvedFields = new Map();
  for (const field of fields) {
    const entries = args?.[field];
    if (entries === undefined || (entries === null && field !== 'inlineImages')) continue;
    if (!Array.isArray(entries)) {
      throw new Error(`${field} must be an array, not a JSON-encoded string or another value`);
    }
    const count = parts.length + entries.length;
    if (count > MAX_ATTACHMENTS_PER_MESSAGE) {
      throw new Error(`Attachment count ${count} exceeds the ${MAX_ATTACHMENTS_PER_MESSAGE} attachment limit`);
    }
    const resolved = [...entries];
    resolvedFields.set(field, resolved);
    entries.forEach((entry, index) => {
      const isImage = field === 'inlineImages';
      let filePath;
      if (inlineOnly && (isImage
        ? entry && Object.hasOwn(entry, 'path')
        : typeof entry === 'string')) {
        throw new Error(`${field} requires inline base64 because ${INLINE_ONLY_ENV} is enabled; file paths are refused`);
      }
      if (isImage) {
        if (!entry || typeof entry !== 'object' || Array.isArray(entry)) {
          throw new Error('inlineImages entries must be objects with cid and either path or base64');
        }
        if (Object.hasOwn(entry, 'path')) {
          if (typeof entry.path !== 'string' || !entry.path || Object.hasOwn(entry, 'base64') || Object.hasOwn(entry, 'content')) {
            throw new Error('inlineImages entries must supply exactly one path or base64 value');
          }
          filePath = entry.path;
        }
      } else if (typeof entry === 'string') {
        filePath = entry;
      }
      parts.push({ resolved, index, entry, isImage, filePath });
    });
  }
  if (!parts.length || inlineOnly) return;

  const context = createAttachmentContext(options);

  const refused = [];
  let totalAttachmentBytes = 0;
  for (const part of parts) {
    const { entry, filePath, isImage } = part;
    try {
      let size = 0;
      if (filePath !== undefined) {
        const fileInfo = await inspectAttachmentPath(filePath, context);
        const identityStat = await statAttachmentForIdentity(fileInfo, context);
        part.fileInfo = { ...fileInfo, identityStat };
        size = fileInfo.stat.size;
      } else {
        const base64 = entry?.base64 || (!isImage && entry?.content);
        if (typeof base64 === 'string') size = Buffer.byteLength(base64, 'base64');
      }
      if (size > MAX_TOTAL_ATTACHMENT_BYTES - totalAttachmentBytes) {
        const label = filePath ?? entry?.name ?? entry?.cid ?? 'inline part';
        throw new Error(
          `Attachment aggregate too large at ${label}: exceeds the ` +
          `${MAX_TOTAL_ATTACHMENT_BYTES / 1024 / 1024} MB aggregate attachment limit`
        );
      }
      totalAttachmentBytes += size;
    } catch (error) {
      refused.push(error.message);
    }
  }
  if (refused.length) throw new Error(`Attachments refused: ${refused.join('; ')}`);

  for (const { resolved, index, entry, isImage, fileInfo } of parts) {
    if (!fileInfo) continue;
    const bytes = await readVerifiedAttachment(fileInfo, context);
    const inline = {
      name: path.basename(fileInfo.filePath),
      contentType: guessContentType(fileInfo.filePath),
      base64: bytes.toString('base64'),
    };
    if (isImage) {
      const { name, contentType } = inline;
      const imageType = entry.contentType ?? (contentType.startsWith('image/') ? contentType : undefined);
      inline.cid = entry.cid;
      inline.name = entry.name ?? name;
      if (imageType === undefined) delete inline.contentType;
      else inline.contentType = imageType;
    }
    resolved[index] = inline;
  }
  for (const [field, entries] of resolvedFields) args[field] = entries;
}

const SAVE_MESSAGE_TOOL = {
  name: 'saveMessage',
  description: 'Save a message as an .eml and optionally export loose attachments into the configured directory on the bridge machine.',
  inputSchema: {
    type: 'object',
    properties: {
      messageId: { type: 'string', description: 'Message ID from searchMessages or getRecentMessages.' },
      folderPath: { type: 'string', description: 'Folder URI containing the message.' },
      destDir: { type: 'string', description: 'Absolute local destination inside THUNDERBIRD_MCP_SAVE_ROOT. Created if needed.' },
      saveEml: { type: 'boolean', description: 'Save the raw message as an .eml (default true).' },
      saveAttachments: { type: 'boolean', description: 'Save loose attachments from Thunderbird’s shared export directory (default false).' },
      emlFilename: { type: 'string', description: 'Override the filename derived from the subject or message ID.' },
      overwrite: { type: 'boolean', description: 'Replace existing files (default false).' },
    },
    required: ['messageId', 'folderPath', 'destDir'],
  },
};

function inlineOnlySchema(field, schema) {
  const items = schema?.items;
  const branches = items?.oneOf;
  if (schema?.type !== 'array' || !Array.isArray(branches) || branches.length !== 2) return schema;
  if (field === 'inlineImages') {
    if (items.type !== 'object' || items.additionalProperties !== false ||
        items.required?.length !== 1 || items.required[0] !== 'cid' ||
        !items.properties?.cid || !items.properties?.base64 || !items.properties?.path ||
        !['path', 'base64'].every(key => branches.some(branch =>
          branch?.type === 'object' && branch.required?.length === 1 && branch.required[0] === key &&
          Object.keys(branch).length === 2))) return schema;
    const { path: _path, ...properties } = items.properties;
    const { oneOf: _oneOf, ...image } = items;
    return { ...schema, items: { ...image, properties, required: ['cid', 'base64'] } };
  }
  const inline = branches.find(branch => branch?.type === 'object' && branch.properties?.base64);
  if (!inline || Object.keys(items).length !== 1 || !branches.some(branch => branch?.type === 'string')) return schema;
  const description = field === 'addAttachments'
    ? 'Inline base64 attachments replace existing attachments with the same name.'
    : 'Supply attachments as inline objects containing base64 file bytes.';
  return { ...schema, description, items: inline };
}

const PDF_TOOL = {
  name: 'exportMessagePdf',
  description: 'Save a text PDF on the bridge machine. Attachments are listed but not embedded unless requested.',
  inputSchema: {
    type: 'object', additionalProperties: false,
    properties: {
      ...Object.fromEntries(SAVE_MESSAGE_TOOL.inputSchema.required.map(key => [key, SAVE_MESSAGE_TOOL.inputSchema.properties[key]])),
      headers: { type: 'string', enum: ['default', 'full'], description: 'Full adds all headers with DKIM/ARC signature values omitted.' },
      embedAttachments: { type: 'boolean', description: 'Include original files inside the PDF (default false). Treat them as untrusted.' },
    },
    required: SAVE_MESSAGE_TOOL.inputSchema.required,
  },
};

function renderPdf(python, source, headers, embed) {
  const bytes = Buffer.from(source, 'latin1');
  if (bytes.length > MAX_TOTAL_ATTACHMENT_BYTES) throw new Error('Message exceeds PDF input limit');
  const packageDir = path.dirname(fs.realpathSync(path.join(__dirname, 'package.json')));
  const args = ['-I', path.join(packageDir, 'scripts', 'message_pdf.py'), headers];
  if (embed) args.push('--embed');
  return new Promise((resolve, reject) => {
    const child = require('node:child_process').execFile(python, args, {
      encoding: 'buffer', maxBuffer: MAX_TOTAL_ATTACHMENT_BYTES, timeout: 30000, windowsHide: true,
    }, (error, stdout) => {
      if (error || stdout.subarray(0, 5).toString() !== '%PDF-') reject(new Error('PDF rendering failed'));
      else resolve(stdout);
    });
    child.stdin.on('error', () => reject(new Error('PDF renderer input failed')));
    child.stdin.end(bytes);
  });
}

function postprocessToolList(response, { inlineOnly, saveRoot, pdfPython }) {
  const tools = response?.result?.tools;
  if (!Array.isArray(tools)) return response;
  const advertiseSave = saveRoot && tools.some(tool => tool?.name === 'getMessage') &&
    !tools.some(tool => tool?.name === SAVE_MESSAGE_TOOL.name);
  if (!inlineOnly && !advertiseSave) return response;
  const listed = inlineOnly ? tools.map(tool => {
    const fields = ATTACHMENT_TOOL_FIELDS.get(tool?.name);
    const properties = tool?.inputSchema?.properties;
    if (!fields || !properties) return tool;
    let updated;
    for (const field of fields) {
      const schema = inlineOnlySchema(field, properties[field]);
      if (schema !== properties[field]) {
        updated ??= { ...properties };
        updated[field] = schema;
      }
    }
    return updated ? { ...tool, inputSchema: { ...tool.inputSchema, properties: updated } } : tool;
  }) : [...tools];
  if (advertiseSave) listed.push(SAVE_MESSAGE_TOOL);
  if (advertiseSave && pdfPython && !tools.some(tool => tool?.name === PDF_TOOL.name)) listed.push(PDF_TOOL);
  return { ...response, result: { ...response.result, tools: listed } };
}

const SAVE_DIR_MODE = 0o700;
const SAVE_FILE_MODE = 0o600;
const EML_EXTENSION = '.eml';
const SAVE_PATH_PROBE = 'message.eml';
// Protect project instruction files even inside an accidentally broad save root.
const PROJECT_INSTRUCTION_FILE = /(?:^|\/)(?:agents|claude|gemini)\.md(?:\/|$)/i;
const NETWORK_PATH_PREFIX = /^[/\\]{2}/;

function isSensitiveSavePath(target, policy) {
  return isSensitiveFilePath(target, policy) || PROJECT_INSTRUCTION_FILE.test(target.replace(/\\/g, '/'));
}

function assertSafeSaveDirectory(dir, pathImpl, policy) {
  if (isSensitiveSavePath(dir, policy) || isSensitiveSavePath(pathImpl.join(dir, SAVE_PATH_PROBE), policy)) {
    throw new Error(`Sensitive save directory blocked: ${dir}`);
  }
}

function isAbsoluteLocalSavePath(value, pathImpl) {
  return !NETWORK_PATH_PREFIX.test(value) && !value.includes('\0') &&
    (pathImpl.sep === '\\' ? /^[a-z]:[/\\]/i.test(value) : pathImpl.isAbsolute(value));
}

function readSaveRoot(env, pathImpl = path) {
  const root = env[SAVE_ROOT_ENV]?.trim();
  if (!root) return undefined;
  const windows = pathImpl.sep === '\\';
  if (!isAbsoluteLocalSavePath(root, pathImpl)) {
    throw new Error(`${SAVE_ROOT_ENV} must be an absolute local path without a UNC or device prefix`);
  }
  try {
    assertSafeSaveDirectory(root, pathImpl, { windows });
  } catch (error) {
    throw new Error(`Invalid ${SAVE_ROOT_ENV}: ${error.message}`, { cause: error });
  }
  return pathImpl.resolve(root);
}

function isSavePathWithin(root, target, pathImpl) {
  const relative = pathImpl.relative(root, target);
  return !pathImpl.isAbsolute(relative) && relative !== '..' && !relative.startsWith(`..${pathImpl.sep}`);
}

function isCanonicalSavePathWithin(root, target, pathImpl) {
  if (pathImpl.sep !== '\\') return isSavePathWithin(root, target, pathImpl);
  // win32.relative() folds all component casing, even in directories where
  // Windows treats differently cased names as distinct.
  const parts = value => pathImpl.normalize(value).replace(/^[a-z]:/i, drive => drive.toUpperCase())
    .split(pathImpl.sep).filter(Boolean);
  const rootParts = parts(root);
  const targetParts = parts(target);
  return rootParts.every((part, index) => part === targetParts[index]);
}

function checkSaveDestination(destDir, saveRoot, pathImpl, policy) {
  if (typeof destDir !== 'string' || destDir !== destDir.trim() || !isAbsoluteLocalSavePath(destDir, pathImpl)) {
    throw new Error('destDir must be a trimmed absolute local path without a UNC or device prefix');
  }
  const destination = pathImpl.resolve(destDir);
  if (!isSavePathWithin(saveRoot, destination, pathImpl)) throw new Error(`destDir is outside ${SAVE_ROOT_ENV}`);
  assertSafeSaveDirectory(destDir, pathImpl, policy);
  assertSafeSaveDirectory(destination, pathImpl, policy);
  return destination;
}

function resolveSaveDestination(saveRoot, destination, { fsImpl, pathImpl }, policy) {
  const root = realpathNative(fsImpl, saveRoot);
  assertSafeSaveDirectory(root, pathImpl, policy);
  if (!fsImpl.statSync(root).isDirectory()) throw new Error(`${SAVE_ROOT_ENV} must be a directory`);
  const missing = [];
  let ancestor = destination;
  for (;;) {
    let resolved;
    try {
      resolved = realpathNative(fsImpl, ancestor);
    } catch (error) {
      const parent = pathImpl.dirname(ancestor);
      if (error.code !== 'ENOENT' || ancestor === parent || !isSavePathWithin(saveRoot, parent, pathImpl)) throw error;
      missing.unshift(pathImpl.basename(ancestor));
      ancestor = parent;
      continue;
    }
    if (!isCanonicalSavePathWithin(root, resolved, pathImpl)) throw new Error(`destDir resolves outside ${SAVE_ROOT_ENV}`);
    if (!fsImpl.statSync(resolved).isDirectory()) throw new Error(`destDir ancestor is not a directory: ${ancestor}`);
    const destDir = pathImpl.join(resolved, ...missing);
    assertSafeSaveDirectory(resolved, pathImpl, policy);
    assertSafeSaveDirectory(destDir, pathImpl, policy);
    return { root, destDir };
  }
}

function sanitizeSaveFilename(name, fallback) {
  // eslint-disable-next-line no-control-regex
  const sanitized = name.replace(/[/\\\x00-\x1f\x7f<>:"|?*]/g, ' ')
    .replace(/\s+/g, ' ').replace(/^[. ]+|[. ]+$/g, '').normalize('NFC');
  const filename = sanitized || fallback;
  return isWindowsReservedName(filename.toLowerCase()) ? `_${filename}` : filename;
}

function truncateFilenamePart(value, budget) {
  let part = '';
  for (const char of value) {
    budget -= Buffer.byteLength(char);
    if (budget < 0) break;
    part += char;
  }
  return part.replace(/[. ]+$/, '');
}

function capSaveFilename(stem, extension, suffix) {
  // Keep the extension and leave room for a collision suffix within NAME_MAX.
  const budget = 255 - Buffer.byteLength(suffix);
  const firstChar = String.fromCodePoint(stem.codePointAt(0));
  const ext = truncateFilenamePart(extension, budget - Buffer.byteLength(firstChar));
  return truncateFilenamePart(stem, budget - Buffer.byteLength(ext)) + suffix + ext;
}

function checkRawSourceComplete(rawSource) {
  if (/[\u0100-\uffff]/.test(rawSource)) throw new Error('getMessage returned rawSource outside Latin-1');
  const split = /\r?\n\r?\n/.exec(rawSource);
  if (!split) throw new Error('Message source is incomplete: missing end of headers');
  const headers = rawSource.slice(0, split.index).replace(/\r?\n[ \t]+/g, ' ');
  const contentType = /^content-type:[ \t]*([^\r\n]*)/im.exec(headers)?.[1] ?? '';
  const body = rawSource.slice(split.index + split[0].length);
  if (!/^\s*multipart\//i.test(contentType)) return 'unverifiable';
  const boundary = /;\s*boundary\s*=\s*(?:"([^"]+)"|([^;\s]+))/i.exec(contentType);
  if (!boundary) throw new Error('Message source is incomplete: missing multipart boundary parameter');
  const escaped = (boundary[1] ?? boundary[2]).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const delimiters = new RegExp(`(?:^|\\n)--${escaped}(--)?[ \\t]*(?=\\r?\\n|$)`, 'g');
  let opened = false;
  let closed = false;
  for (const match of body.matchAll(delimiters)) {
    if (closed || (match[1] && !opened)) {
      throw new Error('Message source is incomplete: misplaced closing MIME boundary');
    }
    if (match[1]) closed = true;
    else opened = true;
  }
  if (!closed) throw new Error('Message source is incomplete: missing closing MIME boundary');
  return 'verified';
}

async function fetchSaveMessage(fetchMessage, id, args) {
  const response = await fetchMessage({
    jsonrpc: '2.0', id, method: 'tools/call',
    params: { name: 'getMessage', arguments: args },
  });
  if (response?.error) throw new Error(response.error.message);
  const text = response?.result?.content?.find(item => item.type === 'text')?.text;
  const data = typeof text === 'string' ? JSON.parse(text) : null;
  if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('Unexpected getMessage response');
  if (data.error) throw new Error(data.error);
  if (data.encryptedContentWithheld) throw new Error('Encrypted message content was withheld by Thunderbird');
  if (args.rawSource && (typeof data.rawSource !== 'string' || !data.rawSource.length)) {
    throw new Error('getMessage returned no rawSource');
  }
  return data;
}

function publishSaveFile(staged, destDir, name, { fsImpl, pathImpl, policy, usedNames, overwrite, isEml }) {
  const ext = pathImpl.extname(name);
  const stem = name.slice(0, name.length - ext.length);
  for (let index = 1; ; index++) {
    const filename = capSaveFilename(stem, ext, index === 1 ? '' : ` (${index})`);
    const key = filename.toLowerCase().normalize('NFC');
    if (usedNames.has(key)) continue;
    const output = pathImpl.join(destDir, filename);
    if (isSensitiveSavePath(output, policy)) throw new Error(`Sensitive save filename blocked: ${filename}`);
    try {
      fsImpl.copyFileSync(staged, output, fs.constants.COPYFILE_EXCL);
    } catch (error) {
      if (error.code !== 'EEXIST') throw error;
      if (overwrite) {
        if (usedNames.size) {
          // Filesystems can equate spellings beyond Unicode lowercase and
          // NFC. An identity match also rules out overwriting via an alias.
          const existing = fsImpl.lstatSync(output);
          if (!existing.ino || Array.from(usedNames.values()).some(file =>
            sameFile(existing, fsImpl.lstatSync(file)))) continue;
        }
        // The private staged file is complete. Rename replaces the directory
        // entry without following a symlink or truncating its target.
        fsImpl.renameSync(staged, output);
      } else if (isEml) {
        throw new Error(`File already exists: ${output} (set overwrite:true to replace it)`, { cause: error });
      } else {
        continue;
      }
    }
    usedNames.set(key, output);
    return output;
  }
}

async function saveMessageToDisk({ args = {}, fetchMessage, saveRoot, pdf, ...options }) {
  if (pdf) {
    if (!pdf.python) throw new Error('PDF export is disabled');
    if (!['default', 'full'].includes(pdf.headers) || typeof pdf.embed !== 'boolean') throw new Error('Invalid PDF options');
    if (Object.keys(args).some(key => !Object.hasOwn(PDF_TOOL.inputSchema.properties, key))) throw new Error('Unexpected PDF argument');
  }
  if (!saveRoot) throw new Error(`saveMessage is disabled. Set ${SAVE_ROOT_ENV} to enable it.`);
  const { messageId, folderPath, destDir: requestedDir } = args;
  for (const [field, value] of Object.entries({ messageId, folderPath })) {
    if (typeof value !== 'string' || !value.trim()) throw new Error(`saveMessage requires a non-empty ${field} string`);
  }
  for (const [field, type] of Object.entries({ saveEml: 'boolean', saveAttachments: 'boolean', overwrite: 'boolean', emlFilename: 'string' })) {
    if (args[field] != null && typeof args[field] !== type) throw new Error(`${field} must be a ${type}`);
  }
  const { pathImpl = path } = options;
  const lexicalPolicy = { windows: pathImpl.sep === '\\' };
  const root = readSaveRoot({ [SAVE_ROOT_ENV]: saveRoot }, pathImpl);
  const destination = checkSaveDestination(requestedDir, root, pathImpl, lexicalPolicy);
  const writeEml = !pdf && args.saveEml !== false;
  const writeAttachments = args.saveAttachments === true;
  if (!pdf && !writeEml && !writeAttachments) throw new Error('Enable saveEml or saveAttachments to save the message');

  const context = createAttachmentContext({ ...options, maxAttachmentBytes: MAX_TOTAL_ATTACHMENT_BYTES });
  const { fsImpl } = context;
  const initial = resolveSaveDestination(root, destination, context, lexicalPolicy);
  const lookup = { messageId, folderPath };
  // Validate source even on attachment-only calls. Both reads must pass before
  // creating anything in destDir.
  const source = await fetchSaveMessage(fetchMessage, 'saveMessage-source', { ...lookup, rawSource: true });
  const emlCompleteness = checkRawSourceComplete(source.rawSource);
  const exported = writeAttachments
    ? await fetchSaveMessage(fetchMessage, 'saveMessage-attachments', { ...lookup, saveAttachments: true })
    : null;
  if (exported?.bodyNote) throw new Error(`Thunderbird could not extract attachments: ${exported.bodyNote}`);
  const policy = { ...context.attachmentPolicy, exportRoots: [] };
  const { destDir } = initial;
  const checkDestination = () => {
    const current = resolveSaveDestination(root, destination, context, policy);
    if (current.root !== initial.root || current.destDir !== destDir) throw new Error('Save directory changed during saveMessage');
  };
  checkDestination();

  const result = { destDir, emlPath: null, attachments: [], skippedAttachments: [] };
  const usedNames = new Map();
  const writeOptions = { fsImpl, pathImpl, policy, usedNames, overwrite: args.overwrite === true };
  let staging;
  let writeError;
  let outputIndex = 0;
  function writeOutput(name, bytes, isEml) {
    checkDestination();
    if (!staging) {
      fsImpl.mkdirSync(destDir, { recursive: true, mode: SAVE_DIR_MODE });
      checkDestination();
      staging = fsImpl.mkdtempSync(pathImpl.join(destDir, '.tbmcp-save-'));
    }
    const staged = pathImpl.join(staging, String(outputIndex++));
    fsImpl.writeFileSync(staged, bytes, { flag: 'wx', mode: SAVE_FILE_MODE });
    return publishSaveFile(staged, destDir, name, { ...writeOptions, isEml });
  }

  try {
    if (pdf) {
      const bytes = await renderPdf(pdf.python, source.rawSource, pdf.headers, pdf.embed);
      const name = sanitizeSaveFilename(source.subject || messageId, 'message');
      return { pdfPath: writeOutput(`${name}.pdf`, bytes, true), size: bytes.length };
    }
    if (writeEml) {
      let filename = sanitizeSaveFilename(
        [args.emlFilename, source.subject, messageId].find(value => typeof value === 'string' && value.trim()),
        'message',
      );
      if (!filename.toLowerCase().endsWith(EML_EXTENSION)) filename += EML_EXTENSION;
      const bytes = Buffer.from(source.rawSource, 'latin1');
      result.emlPath = writeOutput(filename, bytes, true);
      const readBack = fsImpl.readFileSync(result.emlPath, { flag: fs.constants.O_RDONLY | (fs.constants.O_NOFOLLOW || 0) });
      if (!readBack.equals(bytes)) throw new Error('Saved .eml did not match the source bytes');
      result.emlCompleteness = emlCompleteness;
    }
    for (const attachment of exported?.attachments ?? []) {
      const { name, filePath, error } = attachment ?? {};
      try {
        if (error) throw new Error(error);
        const { attachmentPolicy } = context;
        if (typeof filePath !== 'string' || !getAttachmentExportPathInfo(filePath, attachmentPolicy.exportRoots, policy.windows)) {
          throw new Error(filePath ? 'Attachment is outside Thunderbird export roots' : 'Thunderbird did not export a file');
        }
        const info = await inspectAttachmentPath(filePath, context);
        const identityStat = await statAttachmentForIdentity(info, context);
        // Copy from a private file containing the bytes read from the verified
        // descriptor, so copyFile never reopens an untrusted export path.
        const bytes = await readVerifiedAttachment({ ...info, identityStat }, context);
        result.attachments.push(writeOutput(sanitizeSaveFilename(name || pathImpl.basename(filePath), 'attachment'), bytes, false));
      } catch (error) {
        result.skippedAttachments.push({ name: name ?? null, reason: error.message });
      }
    }
  } catch (error) {
    writeError = error;
  } finally {
    if (staging) {
      try {
        fsImpl.rmSync(staging, { recursive: true });
      } catch (error) {
        writeError = writeError
          ? new Error(`${writeError.message}. Could not clean up staging files: ${error.message}`, { cause: writeError })
          : error;
      }
    }
  }
  if (writeError && !usedNames.size) throw writeError;
  if (writeError) result.error = writeError.message;
  if (!usedNames.size && result.skippedAttachments.length) result.error = 'No files were saved';
  result.partial = usedNames.size > 0 && Boolean(writeError || result.skippedAttachments.length);
  return result;
}

/**
 * Read connection info (port + auth token) written by the Thunderbird extension.
 * Returns { port, token } or null if no valid candidate exists.
 * Caches the full candidate list for a short TTL so forwardToThunderbird can
 * advance past a stale winner on connection failure without re-running discovery.
 */
function readConnectionInfo(options = {}) {
  const connectionFile = Object.hasOwn(options, 'connectionFile')
    ? options.connectionFile : (options.env ?? process.env)[CONNECTION_FILE_ENV];
  if (cachedConnectionInfo && connectionFile === cachedConnectionFile && Date.now() < connectionCacheExpiry) {
    return cachedConnectionInfo;
  }

  const result = discoverConnectionInfo({ ...options, connectionFile });
  cachedConnectionInfo = null;
  cachedConnectionFile = connectionFile;
  lastDiscoveryAttempts = result.attempts;
  cachedCandidateList = result.candidates;
  cachedCandidateIndex = 0;

  if (!cachedCandidateList.length) {
    return null;
  }

  cachedConnectionInfo = cachedCandidateList[0].data;
  connectionCacheExpiry = Date.now() + CONNECTION_CACHE_TTL_MS;
  return cachedConnectionInfo;
}

/**
 * Advance to the next cached connection candidate after the current one fails
 * to reach Thunderbird. Returns the new candidate's data, or null when the
 * cached list is exhausted (caller should rediscover from scratch).
 */
function advanceToNextCandidate() {
  if (!cachedCandidateList.length) {
    return null;
  }
  cachedCandidateIndex += 1;
  if (cachedCandidateIndex >= cachedCandidateList.length) {
    return null;
  }
  cachedConnectionInfo = cachedCandidateList[cachedCandidateIndex].data;
  connectionCacheExpiry = Date.now() + CONNECTION_CACHE_TTL_MS;
  return cachedConnectionInfo;
}

function clearConnectionCache() {
  cachedConnectionInfo = null;
  cachedConnectionFile = undefined;
  connectionCacheExpiry = 0;
  cachedCandidateList = [];
  cachedCandidateIndex = 0;
}

function formatDiscoveryAttempts(attempts = lastDiscoveryAttempts) {
  if (!attempts.length) {
    return 'no candidates generated';
  }

  return attempts
    .map((attempt) => `${attempt.label} (${attempt.path}): ${attempt.reason}`)
    .join('; ');
}

const ADDON_DISABLED_HINT = 'The add-on may be disabled in Thunderbird; see README: https://github.com/TKasperczyk/thunderbird-mcp#release-channel-and-experiment-api-add-ons';

function buildConnectionDiscoveryErrorMessage() {
  return (
    'Connection discovery failed. ' +
    'Tried: ' + formatDiscoveryAttempts() + '. ' +
    'Is Thunderbird running with the MCP extension? ' +
    'The extension must be started first to create the connection file. ' +
    'If Thunderbird runs in a sandbox, set THUNDERBIRD_MCP_CONNECTION_FILE to its connection.json path.\n' +
    ADDON_DISABLED_HINT
  );
}

function sanitizeJson(data) {
  // Remove control chars except \n, \r, \t. The character class is
  // intentional -- some clients emit stray control bytes and we
  // sanitize them out before JSON.parse() chokes on them.
  // eslint-disable-next-line no-control-regex
  let sanitized = data.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/g, '');
  // Escape raw newlines/carriage returns/tabs that aren't already escaped.
  // Match an even number of backslashes (including zero) before the control
  // char so we don't double-escape already-escaped sequences like \n, but
  // do escape after literal backslash pairs like \\\n (escaped-backslash + raw newline).
  sanitized = sanitized.replace(/((?:^|[^\\])(?:\\\\)*)\r/gm, '$1\\r');
  sanitized = sanitized.replace(/((?:^|[^\\])(?:\\\\)*)\n/gm, '$1\\n');
  sanitized = sanitized.replace(/((?:^|[^\\])(?:\\\\)*)\t/gm, '$1\\t');
  return sanitized;
}

async function handleMessage(line, config = {}, forward = forwardToThunderbird) {
  const message = JSON.parse(line);
  const hasId = Object.prototype.hasOwnProperty.call(message, 'id');
  const isNotification =
    !hasId ||
    (typeof message.method === 'string' && message.method.startsWith('notifications/'));

  if (isNotification) {
    return null;
  }

  // Handle MCP lifecycle methods locally so the bridge can complete
  // handshake even when Thunderbird isn't running yet.
  switch (message.method) {
    case 'initialize': {
      const requested = message.params?.protocolVersion;
      if (typeof requested !== 'string') {
        return {
          jsonrpc: '2.0',
          id: message.id,
          error: {
            code: -32602,
            message: 'Invalid params: protocolVersion must be a string',
          },
        };
      }
      const negotiated = SUPPORTED_PROTOCOL_VERSIONS.has(requested)
        ? requested
        : LATEST_PROTOCOL_VERSION;
      return {
        jsonrpc: '2.0',
        id: message.id,
        result: {
          protocolVersion: negotiated,
          capabilities: { tools: {} },
          serverInfo: SERVER_INFO,
        },
      };
    }
    case 'ping':
      return { jsonrpc: '2.0', id: message.id, result: {} };
    case 'resources/list':
      return { jsonrpc: '2.0', id: message.id, result: { resources: [] } };
    case 'prompts/list':
      return { jsonrpc: '2.0', id: message.id, result: { prompts: [] } };
  }

  if (message.method === 'tools/call' && [SAVE_MESSAGE_TOOL.name, PDF_TOOL.name].includes(message.params?.name)) {
    try {
      const args = message.params.arguments ?? {};
      const saved = await saveMessageToDisk({
        args,
        pdf: message.params.name === PDF_TOOL.name ? {
          python: config.pdfPython, headers: args.headers ?? 'default', embed: args.embedAttachments ?? false,
        } : null,
        saveRoot: config.saveRoot,
        fetchMessage: request => forward(request, config),
        profileRoots: () => cachedCandidateList.map(candidate => candidate.data.profileRoots).flat().filter(Boolean),
      });
      return { jsonrpc: '2.0', id: message.id, result: { content: [{ type: 'text', text: JSON.stringify(saved) }] } };
    } catch (error) {
      return { jsonrpc: '2.0', id: message.id, error: { code: -32000, message: error.message } };
    }
  }
  const response = await forward(message, config);
  return message.method === 'tools/list' ? postprocessToolList(response, config) : response;
}

// BEGIN BRIDGE HTTP REQUEST HELPERS
// The global agent can pick up environment proxies. Keep bearer-token
// requests on the direct connection selected by bridge configuration.
const DIRECT_HTTP_AGENT = new http.Agent({ proxyEnv: {} });
// Same limit as the extension's API and HTTP parser.
const MAX_REQUEST_BYTES = 32 * 1024 * 1024;
const REQUEST_TIMEOUT = 30000;
const MAIL_OPERATION_TIMEOUT = 150000;
// Whole message reads (including batches) have a 120 s extension deadline.
const MESSAGE_READ_TIMEOUT = MAIL_OPERATION_TIMEOUT;

function getThunderbirdRequestPolicy(message) {
  let checkFolders = null;
  let timeoutMs = REQUEST_TIMEOUT;
  if (message?.method === 'tools/call') {
    const name = message.params?.name;
    const args = message.params?.arguments;
    if (name === 'getMessage' || name === 'getMessages' || name === 'displayMessage') {
      timeoutMs = MESSAGE_READ_TIMEOUT;
    }
    // Match coerceToolArgs in the extension: only the exact string "true"
    // becomes true before validation and dispatch.
    const saveAsDraft = args?.saveAsDraft === true || args?.saveAsDraft === 'true';
    const skipReview = args?.skipReview === true || args?.skipReview === 'true';
    if (name === 'saveDraft' || name === 'updateDraft' || (name === 'replyToMessage' && saveAsDraft)) {
      checkFolders = 'Drafts';
    } else if (['sendMail', 'replyToMessage', 'forwardMessage'].includes(name) && skipReview) {
      checkFolders = 'the Sent folder and the Outbox';
    }
  }
  if (checkFolders) timeoutMs = MAIL_OPERATION_TIMEOUT;
  return { timeoutMs, checkFolders };
}

function tryRequest(host, postData, port, token, policy) {
  return new Promise((resolve, reject) => {
    let connected = false;
    let requestStarted = false;
    let settled = false;
    const settle = (error, response) => {
      if (settled) return;
      settled = true;
      if (error) reject(error);
      else resolve(response);
    };
    const connectionFailed = (error) => {
      // Writes are queued before connecting. A refused connection cannot have
      // dispatched the operation, but a lost connected socket may have done so
      // even when the entire request has not finished flushing yet.
      if (policy.checkFolders && connected && requestStarted) {
        error = new Error(
          `${error.message}. The outcome is unknown. Check ${policy.checkFolders} in Thunderbird before retrying.`,
          { cause: error }
        );
      }
      settle(error);
    };
    const headers = {
      'Content-Type': 'application/json',
      'Content-Length': Buffer.byteLength(postData)
    };
    if (token) {
      headers['Authorization'] = `Bearer ${token}`;
    }
    const req = http.request({
      agent: DIRECT_HTTP_AGENT,
      hostname: host ?? LOOPBACK_HOST,
      port,
      path: '/',
      method: 'POST',
      headers
    }, (res) => {
      connected = true;
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('error', connectionFailed);
      res.on('aborted', () => connectionFailed(new Error('Response from Thunderbird was interrupted')));
      res.on('close', () => {
        if (!res.complete) connectionFailed(new Error('Response from Thunderbird closed before completion'));
      });
      res.on('end', () => {
        if (host && res.statusCode === 400) {
          settle(new Error(`Thunderbird rejected the request (HTTP 400). Check ${HOST_ENV} and the server's "Listen on all interfaces" setting.`));
          return;
        }
        if (res.statusCode === 403) {
          const err = new Error('Authentication failed (403). Token may be stale.');
          err.statusCode = 403;
          settle(err);
          return;
        }
        const data = Buffer.concat(chunks).toString('utf8');
        try {
          settle(null, JSON.parse(data));
        } catch {
          try {
            settle(null, JSON.parse(sanitizeJson(data)));
          } catch {
            settle(new Error(`The reply on port ${port} came from something that is not Thunderbird MCP (invalid JSON).`));
          }
        }
      });
    });

    req.on('socket', (socket) => {
      if (socket.connecting) socket.once('connect', () => { connected = true; });
      else connected = true;
    });
    req.on('error', connectionFailed);
    req.on('close', () => connectionFailed(new Error('Connection to Thunderbird closed before a complete response')));

    req.setTimeout(policy.timeoutMs, () => {
      connectionFailed(new Error(`Request to Thunderbird timed out after ${policy.timeoutMs / 1000} seconds`));
      req.destroy();
    });

    requestStarted = true;
    req.write(postData);
    req.end();
  });
}

function isRetryableConnectionError(err) {
  return err
    && (err.statusCode === 403
      || err.code === 'ECONNREFUSED'
      || err.code === 'EADDRNOTAVAIL'
      || err.code === 'EAFNOSUPPORT');
}

function isJsonRpcResponse(response, requestId) {
  if (!response || typeof response !== 'object' || Array.isArray(response)
    || response.jsonrpc !== '2.0'
    || !Object.prototype.hasOwnProperty.call(response, 'id')
    || response.id !== requestId
    || !(response.id === null || typeof response.id === 'string' || Number.isFinite(response.id))) {
    return false;
  }
  const hasResult = Object.prototype.hasOwnProperty.call(response, 'result');
  const hasError = Object.prototype.hasOwnProperty.call(response, 'error');
  if (hasResult === hasError) return false;
  if (hasError) {
    return response.error !== null && typeof response.error === 'object'
      && !Array.isArray(response.error)
      && Number.isInteger(response.error.code)
      && typeof response.error.message === 'string';
  }
  return true;
}

// END BRIDGE HTTP REQUEST HELPERS

function compactToolResultJsonText(response) {
  const content = response?.result?.content;
  if (!Array.isArray(content)) {
    return response;
  }

  let changed = false;
  const compactedContent = content.map((item) => {
    if (item?.type !== 'text' || typeof item.text !== 'string') {
      return item;
    }
    try {
      const compactedText = JSON.stringify(JSON.parse(item.text));
      if (compactedText === item.text) {
        return item;
      }
      changed = true;
      return { ...item, text: compactedText };
    } catch {
      // Non-JSON text content is already the compact representation.
      return item;
    }
  });

  if (!changed) {
    return response;
  }
  return { ...response, result: { ...response.result, content: compactedContent } };
}

// BEGIN BRIDGE FORWARDING
function requirePinnedConnectionFile(host, connectionFile) {
  if (host && !connectionFile?.trim()) {
    throw new Error(`${HOST_ENV} requires a pinned ${CONNECTION_FILE_ENV}`);
  }
}

function isLoopbackHost(host) {
  if (net.isIPv4(host)) return host.startsWith('127.');
  if (net.isIPv6(host)) return new URL(`http://[${host}]`).hostname === '[::1]';
  return /^localhost\.?$/i.test(host);
}

async function forwardToThunderbird(message, { host, connectionFile, inlineOnly } = {}) {
  requirePinnedConnectionFile(host, connectionFile);
  const policy = getThunderbirdRequestPolicy(message);
  const discoveryOptions = { connectionFile };
  const attachmentFields = message.method === 'tools/call'
    ? ATTACHMENT_TOOL_FIELDS.get(message.params?.name)?.filter(field => Object.hasOwn(message.params.arguments ?? {}, field))
    : undefined;
  if (inlineOnly && attachmentFields?.length) {
    try {
      await inlineAttachmentPaths(message.params.arguments, { fields: attachmentFields, inlineOnly });
    } catch (error) {
      return { jsonrpc: '2.0', id: message.id, error: { code: -32602, message: error.message } };
    }
  }

  // Read connection info (port + auth token) from the file written by the extension.
  // Fail-closed: if no connection file exists, retry a few times (Thunderbird may
  // still be starting), then fail with an error. Never forward requests without
  // authentication.
  let connInfo = readConnectionInfo(discoveryOptions);
  if (!connInfo) {
    for (let attempt = 0; attempt < CONNECTION_MAX_RETRIES; attempt++) {
      await new Promise((resolve) => setTimeout(resolve, CONNECTION_RETRY_DELAY_MS));
      connInfo = readConnectionInfo(discoveryOptions);
      if (connInfo) {
        break;
      }
    }
    if (!connInfo) {
      throw new Error(buildConnectionDiscoveryErrorMessage());
    }
  }

  // Walk through the cached candidate list on retryable failures so a stale
  // connection.json can't permanently mask a live one further down the list.
  // After the cached list is exhausted, rediscover once before giving up.
  let rediscoveryAttempted = false;

  while (connInfo) {
    let requestMessage = message;
    if (!inlineOnly && attachmentFields?.length) {
      try {
        // Only discovery-verified metadata supplies roots, never tool arguments.
        // Include all verified candidates so failover does not read another
        // running profile before trying its connection.
        const profileRoots = [connInfo, ...cachedCandidateList.map(candidate => candidate.data)]
          .flatMap(candidate => normalizeAttachmentProfileRoots(candidate.profileRoots, process.platform === 'win32'));
        const args = { ...message.params.arguments };
        // Keep the original paths for revalidation if discovery changes on retry.
        await inlineAttachmentPaths(args, { profileRoots, fields: attachmentFields });
        requestMessage = { ...message, params: { ...message.params, arguments: args } };
      } catch (e) {
        return { jsonrpc: '2.0', id: message.id, error: { code: -32602, message: e.message } };
      }
    }
    const postData = JSON.stringify(requestMessage);
    if (Buffer.byteLength(postData, 'utf8') > MAX_REQUEST_BYTES) {
      return {
        jsonrpc: '2.0', id: message.id,
        error: { code: -32602, message: 'Thunderbird request exceeds the 32 MiB JSON limit. Reduce the body or attachments and inline images (about 24 MiB raw combined, before JSON overhead).' },
      };
    }
    try {
      const response = await tryRequest(host, postData, connInfo.port, connInfo.token, policy);
      if (!isJsonRpcResponse(response, message.id)) {
        throw new Error(`The reply on port ${connInfo.port} came from something that is not Thunderbird MCP (invalid JSON-RPC response).`);
      }
      return response;
    } catch (err) {
      if (!isRetryableConnectionError(err)) {
        if (host && ['ENOTFOUND', 'EAI_AGAIN'].includes(err.code)) {
          throw new Error(`DNS lookup failed for ${HOST_ENV} (${host}): ${err.message}`, { cause: err });
        }
        throw err;
      }

      const hint = host && err.code === 'ECONNREFUSED' && !isLoopbackHost(host)
        ? '\nEnable "Listen on all interfaces" in Thunderbird MCP Options for remote connections.'
        : '\n' + ADDON_DISABLED_HINT;
      const next = advanceToNextCandidate();
      if (next) {
        connInfo = next;
        continue;
      }

      if (!rediscoveryAttempted) {
        rediscoveryAttempted = true;
        clearConnectionCache();
        connInfo = readConnectionInfo(discoveryOptions);
        if (connInfo) continue;
      }

      const showHint = !connInfo || err.code === 'ECONNREFUSED';
      throw new Error(`Connection failed: ${err.message}. Is Thunderbird running with the MCP extension?${showHint ? hint : ''}`, { cause: err });
    }
  }
}
// END BRIDGE FORWARDING

function startBridge() {
  const config = readBridgeConfig();
  let pendingRequests = 0;
  let stdinClosed = false;

  debugLog(`startup version=${BRIDGE_VERSION} pid=${process.pid} platform=${process.platform}`);

  function checkExit() {
    if (stdinClosed && pendingRequests === 0) {
      debugLog('shutdown stdin-closed and no pending requests, exiting 0');
      process.exit(0);
    }
  }

  function writeOutput(data) {
    return new Promise((resolve) => {
      if (process.stdout.write(data)) {
        resolve();
      } else {
        process.stdout.once('drain', resolve);
      }
    });
  }

  function dispatch(line) {
    if (!line.trim()) {
      return;
    }

    let messageId = null;
    let messageMethod = null;
    try {
      const parsed = JSON.parse(line);
      messageId = parsed.id ?? null;
      messageMethod = parsed.method ?? null;
    } catch {
      // Leave as null when request cannot be parsed
    }

    debugLog(`recv method=${messageMethod} id=${messageId}`);

    pendingRequests++;
    handleMessage(line, config)
      .then(async (response) => {
        if (response !== null) {
          await writeOutput(JSON.stringify(compactToolResultJsonText(response)) + '\n');
          debugLog(`send id=${messageId} method=${messageMethod}`);
        }
      })
      .catch(async (err) => {
        debugLog(`error id=${messageId} method=${messageMethod} message=${err.message}`);
        await writeOutput(JSON.stringify({
          jsonrpc: '2.0',
          id: messageId,
          error: { code: -32700, message: `Bridge error: ${err.message}` }
        }) + '\n');
      })
      .finally(() => {
        pendingRequests--;
        checkExit();
      });
  }

  // Manual newline-delimited JSON parsing on raw stdin. The previous
  // readline-based implementation lost the initialize response under
  // Claude Desktop's Electron-spawned Node on Windows -- writes from
  // promise callbacks never made it back through the pipe. Reading raw
  // 'data' events with explicit utf8 encoding matches what the official
  // @modelcontextprotocol/sdk stdio transport does and works reliably.
  process.stdin.setEncoding('utf8');
  let buffer = '';
  process.stdin.on('data', (chunk) => {
    buffer += chunk;
    let idx;
    while ((idx = buffer.indexOf('\n')) !== -1) {
      const line = buffer.slice(0, idx).replace(/\r$/, '');
      buffer = buffer.slice(idx + 1);
      dispatch(line);
    }
  });
  process.stdin.on('end', () => {
    if (buffer.length > 0) {
      const tail = buffer.replace(/\r$/, '');
      buffer = '';
      dispatch(tail);
    }
    stdinClosed = true;
    checkExit();
  });

  process.on('SIGINT', () => process.exit(0));
  process.on('SIGTERM', () => process.exit(0));
}

// BEGIN BRIDGE STARTUP
// Desktop clients may load this program with require() from a Node bootstrap,
// so require.main does not reliably identify a CLI invocation. Test/library
// consumers must opt out explicitly before requiring the module.
if (process.env.THUNDERBIRD_MCP_NO_AUTOSTART !== '1') {
  startBridge();
}
// END BRIDGE STARTUP

module.exports = {
  advanceToNextCandidate,
  buildCandidateGroups,
  buildConnectionDiscoveryErrorMessage,
  clearConnectionCache,
  createDiscoveryContext,
  discoverConnectionInfo,
  findFlatpakConnectionCandidates,
  findMacOsConnectionCandidates,
  findSnapConnectionCandidates,
  formatDiscoveryAttempts,
  handleMessage,
  normalizeThunderbirdHost,
  postprocessToolList,
  readBridgeConfig,
  readBridgeConnectionConfig,
  saveMessageToDisk,
  compactToolResultJsonText,
  inlineAttachmentPaths,
  isSensitiveFilePath,
  isValidAuthToken,
  readConnectionInfo,
  startBridge,
  ATTACHMENT_TOOL_FIELDS,
  attachmentLimits: {
    MAX_ATTACHMENT_BYTES,
    MAX_TOTAL_ATTACHMENT_BYTES,
    MAX_ATTACHMENTS_PER_MESSAGE,
  },
};
