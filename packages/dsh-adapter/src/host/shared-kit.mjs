import { EventEmitter } from 'node:events';
import { readFileSync } from 'node:fs';
import { stat } from 'node:fs/promises';
import { basename, dirname, isAbsolute, join } from 'node:path';
import { verifySaved } from '../../../kit-host/src/saved-package.mjs';
import { PROTOCOL } from '../../../kit-host/src/frames.mjs';
import { hashFile } from './fetch/downloader.mjs';

const selftestError = message => Object.assign(new Error(message), { code: 'kit-selftest' });

/** The packaged desktop starts Resources/agent/host.mjs with its own managed plugin registry.
 * Embedded or development hosts can identify themselves in the same trusted constructor argument as kitProcess. */
export function isShimoOfficeHost(hostId, entry = process.argv[1], executable = process.execPath) {
  if (hostId !== undefined) return hostId === 'shimo-office';
  if (!entry || !isAbsolute(entry) || basename(entry) !== 'host.mjs') return false;
  const agent = dirname(entry);
  const resources = dirname(agent);
  if (basename(agent) !== 'agent' || basename(resources).toLowerCase() !== 'resources') return false;
  const executableDir = dirname(executable);
  const app = dirname(resources);
  if (![app, join(app, 'MacOS'), join(agent, 'bin')].includes(executableDir)) return false;
  try {
    const registry = JSON.parse(readFileSync(join(agent, 'managed-plugins.json'), 'utf8'));
    return registry.schema === 1 && registry.plugins.some(plugin => plugin.groupId === 'shimo-managed-officesdk');
  } catch { return false; }
}

// The desktop's unpacked editor root has no release version in catalog.json.
// Its suite packages identify the installed editor independently of the Kit PID.
export function hostEditorVersions(root, version) {
  if (!root) return undefined;
  if (version !== undefined) return { version };
  const versions = {};
  for (const [suite, dir, name] of [['writer', 'writer', '@shimo/sdk-writer'], ['presentation', 'ppt', '@shimo/sdk-ppt']]) {
    try {
      const pkg = JSON.parse(readFileSync(join(root, dir, 'package.json'), 'utf8'));
      if (pkg.name === name) versions[suite] = pkg.version;
    } catch { /* A stripped or unreadable package supplies no version evidence. */ }
  }
  return versions;
}

/** Borrow the host's live channel. Its Kit process, work root and update lifecycle belong to the host. */
export class SharedKit extends EventEmitter {
  #checked = new WeakMap();
  #canClose = new WeakSet();
  #closed = false;
  #down = event => this.emit('down', event);

  constructor(hostKit, { manifest, platform, ensureEditor }) {
    super();
    this.hostKit = hostKit;
    this.manifest = manifest;
    this.platform = platform;
    this.ensureEditor = ensureEditor;
    hostKit?.on?.('down', this.#down);
  }

  // A desktop proxy typically exposes only the channel, not KitProcess's
  // local save checker. Verify the Office package before giving up ownership.
  get verifySaved() {
    return this.hostKit?.verifySaved?.bind(this.hostKit) ?? (this.#canClose.has(this.client) ? verifySaved : undefined);
  }
  get generation() { return this.hostKit?.generation; }
  get client() { return this.hostKit?.client; }
  get pid() { return this.hostKit?.pid; }

  async ready() {
    if (this.#closed) throw new Error('The plugin has detached from the host Kit.');
    if (!this.hostKit) throw selftestError('宿主尚未提供编辑引擎。The host has not provided its Kit process.');
    if (!this.manifest?.officeKit?.version) throw selftestError('The plugin Kit manifest is missing or invalid.');
    const client = await this.hostKit.ready();
    let checked = this.#checked.get(client);
    if (!checked) {
      checked = this.check(client).catch(error => { this.#checked.delete(client); throw error; });
      this.#checked.set(client, checked);
    }
    await checked;
    if (this.#closed || client.broken || (this.client !== undefined && this.client !== client)) {
      throw selftestError('The host Kit disconnected during startup.');
    }
    return client;
  }

  async check(client) {
    const frame = await client.ready();
    if (frame.ready !== true || frame.protocolVersion !== PROTOCOL || frame.protocolVersion !== this.manifest.officeKit.protocol) {
      throw selftestError('The host Kit protocol is incompatible with this plugin.');
    }
    // Older protocol-5 builds omit kitVersion. Only a known mismatch can waive the pinned file list.
    const knownVersion = typeof frame.kitVersion === 'string' && /^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.+-]+)?$/.test(frame.kitVersion);
    if (!knownVersion || frame.kitVersion === this.manifest.officeKit.version) {
      const binary = this.hostKit.executablePath ?? this.hostKit.binary;
      const files = this.manifest.kit?.[this.platform]?.files;
      if (typeof binary !== 'string' || !isAbsolute(binary) || !files || !Object.keys(files).length) {
        throw selftestError('Cannot verify the host Kit installation against the plugin manifest.');
      }
      for (const [name, pin] of Object.entries(files)) {
        const file = join(dirname(binary), name);
        const algorithm = pin.sha512 ? 'sha512' : 'sha256';
        try {
          const info = await stat(file);
          if (info.isFile() && (!pin.executable || process.platform === 'win32' || (info.mode & 0o111)) &&
              await hashFile(file, algorithm) === pin[algorithm]) continue;
        } catch (error) {
          throw selftestError('Cannot read the host Kit dependency ' + name + ': ' + error.message);
        }
        throw selftestError('The host Kit dependency does not match the plugin manifest: ' + name);
      }
    }
    await this.ensureEditor?.();
    if (Array.isArray(frame.capabilities) && frame.capabilities.includes('documentClose')) this.#canClose.add(client);
  }

  // KitDocuments calls stop on disposal. A borrowed channel only detaches its own subscriptions.
  stop() {
    this.#closed = true;
    this.hostKit?.off?.('down', this.#down);
    this.removeAllListeners();
  }
}
