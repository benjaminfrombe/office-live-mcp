// `office-live-mcp setup` — one command, per platform:
//
//   macOS:  sideload the add-in manifests into each installed Office app's
//           WEF directory (HTTP or HTTPS depending on daemon.env), then print
//           ready-to-paste MCP client config.
//   Windows: copy dist/ + addin/ to a fixed install dir, register that folder
//           as a trusted add-in catalog (HKCU registry, no admin needed), and
//           print the MCP config plus the one step no installer can do:
//           restart Office → Home → Add-ins → SHARED FOLDER → Add.
//
// Everything the setup does is idempotent: running it twice is safe.

import { execFileSync, spawnSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { homedir, hostname } from 'node:os'
import { dirname, resolve } from 'node:path'
import { createInterface } from 'node:readline/promises'
import { fileURLToPath } from 'node:url'
import selfsigned from 'selfsigned'
import { substituteManifestPort } from './manifest.ts'

const SCRIPT_DIR = typeof __dirname !== 'undefined' ? __dirname : dirname(fileURLToPath(import.meta.url))
const PROJECT_ROOT = resolve(SCRIPT_DIR, '..')
const CATALOG_GUID = '{7E3F2A11-93C4-4B5D-8E6F-1A2B3C4D5E6F}'
const REG_KEY = `HKCU\\Software\\Microsoft\\Office\\16.0\\Wef\\TrustedCatalogs\\${CATALOG_GUID}`
const CERT_PATH = () => process.env.BRIDGE_CERT_PATH || resolve(PROJECT_ROOT, 'certs', 'localhost.pem')
const CERT_KEY_PATH = () => process.env.BRIDGE_KEY_PATH || resolve(PROJECT_ROOT, 'certs', 'localhost-key.pem')
const HTTPS_CATALOG_URL = 'https://localhost:8791'

// ---------------------------------------------------------------------------
// Pure helpers (unit-tested)
// ---------------------------------------------------------------------------

export interface MacAppDef {
  manifest: string
  container: string
  label: string
}

export const MAC_APPS: Record<'powerpoint' | 'word' | 'excel', MacAppDef> = {
  powerpoint: { manifest: 'manifest.xml', container: 'com.microsoft.Powerpoint', label: 'PowerPoint' },
  word: { manifest: 'manifest.word.xml', container: 'com.microsoft.Word', label: 'Word' },
  excel: { manifest: 'manifest.excel.xml', container: 'com.microsoft.Excel', label: 'Excel' },
}

/** The manifest file variant for the transport the daemon will use. */
export function manifestNameFor(manifest: string, tls: boolean): string {
  return tls ? manifest.replace('.xml', '-https.xml') : manifest
}

export type ManifestSyncAction = 'ok' | 'installed' | 'updated' | 'skipped' | 'missing-template' | 'error'

export interface ManifestSyncResult {
  app: string
  action: ManifestSyncAction
  detail?: string
}

/**
 * Ensure every installed Office app's WEF manifest matches what the daemon
 * actually serves right now (transport + port). Content-based: an app is
 * rewritten only when the installed manifest differs from the expected
 * content, so drift from older ports/transports is repaired on the next
 * daemon start without needless writes or TCC prompts. Idempotent.
 */
export function syncMacManifests(
  tls: boolean,
  port: number,
  dirs: { homeDir?: string; addinDir?: string } = {},
): ManifestSyncResult[] {
  const home = dirs.homeDir ?? homedir()
  const addin = dirs.addinDir ?? resolve(PROJECT_ROOT, 'addin')
  const defaultPort = tls ? 8791 : 8790
  const results: ManifestSyncResult[] = []

  for (const app of Object.values(MAC_APPS)) {
    const containerDir = resolve(home, `Library/Containers/${app.container}`)
    if (!existsSync(containerDir)) {
      results.push({ app: app.label, action: 'skipped' })
      continue
    }
    const manifest = manifestNameFor(app.manifest, tls)
    const src = resolve(addin, manifest)
    if (!existsSync(src)) {
      results.push({ app: app.label, action: 'missing-template', detail: manifest })
      continue
    }
    const wefDir = resolve(containerDir, 'Data/Documents/wef')
    const dest = resolve(wefDir, 'manifest.xml')
    const expected = substituteManifestPort(readFileSync(src, 'utf8'), defaultPort, port)

    let current: string | undefined
    try {
      current = readFileSync(dest, 'utf8')
    } catch {
      // No manifest installed yet (or unreadable) — install it below.
    }
    if (current === expected) {
      results.push({ app: app.label, action: 'ok' })
      continue
    }

    try {
      mkdirSync(wefDir, { recursive: true })
      writeFileSync(dest, expected)
      results.push({ app: app.label, action: current === undefined ? 'installed' : 'updated' })
    } catch (err: unknown) {
      const code = (err as { code?: string }).code
      const hint =
        code === 'EPERM' || code === 'EACCES'
          ? 'blocked by macOS privacy protection (TCC) — grant Full Disk Access or run `npm run sideload`'
          : err instanceof Error
            ? err.message
            : String(err)
      results.push({ app: app.label, action: 'error', detail: hint })
    }
  }

  return results
}

/**
 * Decide the UNC catalog path for the add-in folder on Windows. Candidates in
 * priority order; the first one that exists (checked by the caller) wins.
 * Exported for tests.
 */
export function catalogUncCandidates(installDir: string, packageRoot: string): string[] {
  const candidates: string[] = []
  // 1. Explicit override.
  if (process.env.OLM_CATALOG_UNC) candidates.push(process.env.OLM_CATALOG_UNC)
  // 2. Running straight from the Parallels host share — the addin folder is
  //    already reachable as a UNC path, no share needed.
  if (packageRoot.startsWith('\\\\Mac\\Home\\')) candidates.push(`${packageRoot}\\addin`)
  // 3. A dedicated local share (created by setup when elevation is available).
  candidates.push(`\\\\${hostname()}\\OfficeLiveMCP`)
  // 4. The default admin share — exists on Windows Pro for admin users.
  const drive = installDir.charAt(0)
  if (installDir.startsWith('C:\\Users\\')) {
    candidates.push(`\\\\localhost\\${drive}$\\${installDir.slice(3)}\\addin`)
  }
  return candidates
}

/** True when the path is a usable UNC path (Office only trusts network paths). */
export function isUncPath(path: string): boolean {
  return /^\\\\[^\\]+\\.+/.test(path)
}

/** reg.exe commands that register the catalog (idempotent: /f overwrites). */
export function registryCommands(uncPath: string): [string, string[]][] {
  return [
    ['reg', ['add', REG_KEY, '/v', 'Id', '/t', 'REG_SZ', '/d', CATALOG_GUID, '/f']],
    ['reg', ['add', REG_KEY, '/v', 'Url', '/t', 'REG_SZ', '/d', uncPath, '/f']],
    ['reg', ['add', REG_KEY, '/v', 'Flags', '/t', 'REG_DWORD', '/d', '1', '/f']],
  ]
}

/** Ready-to-paste MCP client config for the given server entry. */
export function mcpConfigSnippet(entryCommand: string): string {
  const command = JSON.stringify(entryCommand)
  return ['{', `  "mcpServers": {`, `    "office-live-mcp": { "command": ${command} }`, '  }', '}'].join('\n')
}

/**
 * Per-harness add instructions, with the real entry path filled in and
 * platform-aware config locations. Returned as lines for testability.
 * nodePath must be an absolute node executable (Windows users often have no
 * node on PATH, and a .cjs entry is not directly executable there).
 */
export function harnessInstructions(entryCommand: string, platform: NodeJS.Platform, nodePath: string): string[] {
  const isMac = platform === 'darwin'
  const lines: string[] = []

  lines.push('Done. Two steps left:')
  lines.push('')
  lines.push('  STEP 1 - Add the MCP server to your AI harness (Claude, OpenCode, Codex,')
  lines.push('           ChatGPT, ...). Copy-paste examples for every harness:')
  lines.push('           https://github.com/benjaminfrombe/office-live-mcp#connect-your-harness')
  lines.push(`             Server path : ${entryCommand}`)
  lines.push(`             Run with    : ${nodePath}  (node)`)
  lines.push('')
  const officeStep = isMac
    ? [
        '  STEP 2 - Restart your Office apps, open a document, and click the add-in button',
        '           in the Home ribbon ("Office Live MCP").',
      ]
    : [
        '  STEP 2 - Close and reopen PowerPoint / Word / Excel, then:',
        '           Home -> Add-ins -> Advanced... -> SHARED FOLDER tab -> "Office Live MCP" -> Add',
      ]
  lines.push(...officeStep)
  return lines
}

// ---------------------------------------------------------------------------
// macOS setup
// ---------------------------------------------------------------------------

function daemonTlsEnabled(): boolean {
  try {
    const envFile = resolve(homedir(), '.office-live-mcp', 'daemon.env')
    return /^BRIDGE_TLS=1\b/m.test(readFileSync(envFile, 'utf8'))
  } catch {
    return false
  }
}

/** Copy-paste commands printed when mkcert is not installed. */
export const MAC_TLS_HINT_COMMANDS = [
  'brew install mkcert && mkcert -install',
  'mkcert -cert-file certs/localhost.pem -key-file certs/localhost-key.pem localhost 127.0.0.1 ::1',
  'office-live-mcp setup   # picks up TLS: HTTPS manifests + daemon on :8791',
]

/**
 * Decide how macOS setup should handle TLS. TLS stays optional on macOS
 * (WKWebView only needs it for the ribbon icon), but when mkcert is on the
 * PATH we can flip it on automatically instead of telling the user how.
 */
export function planMacTls(input: {
  daemonTls: boolean
  mkcertAvailable: boolean
  certExists: boolean
}): { action: 'skip' } | { action: 'enable' } | { action: 'hint'; commands: string[] } {
  if (input.daemonTls) return { action: 'skip' }
  if (input.mkcertAvailable) return { action: 'enable' }
  return { action: 'hint', commands: MAC_TLS_HINT_COMMANDS }
}

/** mkcert on the PATH? (checked via PATH lookup, no shell) */
function mkcertAvailable(): boolean {
  const dirs = (process.env.PATH ?? '').split(':')
  return dirs.some((dir) => {
    if (!dir) return false
    try {
      return existsSync(resolve(dir, 'mkcert'))
    } catch {
      return false
    }
  })
}

function setupMac(): void {
  const plan = planMacTls({
    daemonTls: daemonTlsEnabled(),
    mkcertAvailable: mkcertAvailable(),
    certExists: existsSync(CERT_PATH()) && existsSync(CERT_KEY_PATH()),
  })
  let tls = plan.action === 'skip'
  if (plan.action === 'enable') {
    // mkcert -install is a no-op (no prompt) when its CA is already trusted;
    // if it fails (password cancelled), fall through to the hint instead of
    // half-enabling TLS.
    const install = spawnSync('mkcert', ['-install'], { stdio: 'pipe' })
    const cert =
      install.status === 0
        ? spawnSync(
            'mkcert',
            ['-cert-file', CERT_PATH(), '-key-file', CERT_KEY_PATH(), 'localhost', '127.0.0.1', '::1'],
            { stdio: 'pipe' },
          )
        : null
    if (cert && cert.status === 0) {
      writeDaemonTlsEnv()
      tls = true
      console.log('[setup] mkcert certificate installed — the bridge will run over HTTPS (https://localhost:8791).')
    } else {
      console.log('[setup] mkcert found, but the trust step did not complete (password cancelled?).')
      console.log('[setup] Run these commands manually to enable the ribbon icon over HTTPS:')
      for (const command of MAC_TLS_HINT_COMMANDS) console.log(`  ${command}`)
    }
  } else if (plan.action === 'hint') {
    console.log(
      '[setup] Optional: for the real ribbon icon, serve the bridge over HTTPS. Install mkcert and rerun setup:',
    )
    for (const command of plan.commands) console.log(`  ${command}`)
  }

  const defaultPort = tls ? 8791 : 8790
  const port = Number(process.env.BRIDGE_PORT) || defaultPort
  let installed = 0
  let found = 0

  for (const [key, app] of Object.entries(MAC_APPS)) {
    const containerDir = resolve(homedir(), `Library/Containers/${app.container}`)
    if (!existsSync(containerDir)) {
      console.log(`[setup] ${app.label}: not installed, skipped`)
      continue
    }
    found++
    const manifest = manifestNameFor(app.manifest, tls)
    const src = resolve(PROJECT_ROOT, 'addin', manifest)
    if (!existsSync(src)) {
      console.log(`[setup] ${app.label}: manifest ${manifest} missing in package, skipped`)
      continue
    }
    const wefDir = resolve(containerDir, 'Data/Documents/wef')
    const template = readFileSync(src, 'utf8')
    try {
      mkdirSync(wefDir, { recursive: true })
      writeFileSync(resolve(wefDir, 'manifest.xml'), substituteManifestPort(template, defaultPort, port))
    } catch (err: unknown) {
      const code = (err as { code?: string }).code
      if (code === 'EPERM' || code === 'EACCES') {
        console.log(
          `[setup] ${app.label}: blocked by macOS privacy protection (TCC). ` +
            'Grant your terminal Full Disk Access (System Settings → Privacy & Security) and rerun setup, ' +
            `or run: node --experimental-strip-types scripts/sideload.ts --app ${key}`,
        )
        continue
      }
      throw err
    }
    console.log(`[setup] ${app.label}: add-in manifest installed (${tls ? 'HTTPS' : 'HTTP'}, port ${port})`)
    installed++
  }

  if (found === 0) {
    console.log('[setup] No Office apps found — nothing to sideload.')
  } else if (installed === 0) {
    console.log('[setup] No manifests were installed — see the messages above.')
  } else {
    console.log('[setup] Restart your Office apps, open a document, and click the add-in button in the Home ribbon.')
  }
}

// ---------------------------------------------------------------------------
// Windows setup
// ---------------------------------------------------------------------------

/** Generate a localhost TLS cert (selfsigned, valid 10 years) if absent. */
export async function ensureLocalhostCert(): Promise<boolean> {
  if (existsSync(CERT_PATH()) && existsSync(CERT_KEY_PATH())) {
    return true
  }
  try {
    const pems = await selfsigned.generate([{ name: 'commonName', value: 'localhost' }], {
      notAfterDate: new Date(Date.now() + 3650 * 24 * 3600 * 1000),
      keySize: 2048,
      algorithm: 'sha256',
      extensions: [
        {
          name: 'subjectAltName',
          altNames: [
            { type: 2, value: 'localhost' }, // DNS
            { type: 2, value: hostname().toLowerCase() }, // machine name — Office may
            // refuse loopback as a SharePoint-style catalog site
            { type: 7, ip: '127.0.0.1' }, // IP
            { type: 7, ip: '::1' },
          ],
        },
      ],
    })
    mkdirSync(dirname(CERT_PATH()), { recursive: true })
    writeFileSync(CERT_PATH(), pems.cert)
    writeFileSync(CERT_KEY_PATH(), pems.private)
    console.log(`[setup] Generated localhost TLS certificate: ${CERT_PATH()}`)
    return true
  } catch (err: unknown) {
    console.error(`[setup] Certificate generation failed: ${err instanceof Error ? err.message : String(err)}`)
    return false
  }
}

/** Merge BRIDGE_TLS=1 into existing daemon.env content (pure). */
export function mergeDaemonTls(content: string): string {
  if (/^BRIDGE_TLS=1\b/m.test(content)) return content
  const lines = content.split('\n').filter((l) => l.trim() && !/^BRIDGE_TLS=/.test(l))
  lines.push('BRIDGE_TLS=1')
  return `${lines.join('\n')}\n`
}

/** Merge BRIDGE_TLS=1 into the daemon env file. */
export function writeDaemonTlsEnv(): void {
  const envFile = resolve(homedir(), '.office-live-mcp', 'daemon.env')
  let content = ''
  try {
    content = readFileSync(envFile, 'utf8')
  } catch {
    // no file yet
  }
  const merged = mergeDaemonTls(content)
  if (merged !== content) {
    mkdirSync(dirname(envFile), { recursive: true })
    writeFileSync(envFile, merged)
  }
  console.log(`[setup] Daemon env: ${envFile} (BRIDGE_TLS=1 — bridge serves https://localhost:8791)`)
}

/**
 * Primary Windows route, no share involved: the bridge itself acts as an
 * HTTPS add-in catalog (SharePoint catalog emulation). Office enumerates
 * https://localhost:8791 and lists the add-in under MY ORGANIZATION.
 * Returns false when a step fails so the caller can fall back to UNC.
 */
async function setupWindowsHttpsCatalog(): Promise<boolean> {
  if (!(await ensureLocalhostCert())) return false

  // Trust the cert in the Windows Root store. Try the current-user store
  // first (no elevation; Windows shows a one-time confirmation dialog). If
  // that fails (e.g. running as SYSTEM, or the user cancelled), try the
  // local-machine store, which works silently from elevated contexts.
  if (!trustCertWindows(CERT_PATH())) {
    console.error(
      '[setup] Could not trust the certificate in the Windows Root store (certutil failed or was cancelled).',
    )
    return false
  }
  console.log('[setup] Certificate trusted in the Windows Root store')

  writeDaemonTlsEnv()

  for (const [cmd, args] of registryCommands(HTTPS_CATALOG_URL)) {
    try {
      execFileSync(cmd, args, { stdio: 'pipe' })
    } catch (err: unknown) {
      console.error(`[setup] Failed to write registry key: ${err instanceof Error ? err.message : String(err)}`)
      return false
    }
  }
  console.log(`[setup] Trusted add-in catalog registered: ${HTTPS_CATALOG_URL} (registry, current user only)`)
  return true
}

/**
 * Trust the certificate in the Windows Root store. Try the current-user store
 * first (no elevation; Windows shows a one-time confirmation dialog). If
 * that fails (e.g. running as SYSTEM, or the user cancelled), try the
 * local-machine store, which works silently from elevated contexts.
 */
function trustCertWindows(certPath: string): boolean {
  const userStore = spawnSync('certutil', ['-user', '-addstore', 'Root', certPath], { stdio: 'pipe' })
  if (userStore.status === 0) return true
  const machineStore = spawnSync('certutil', ['-addstore', 'Root', certPath], { stdio: 'pipe' })
  return machineStore.status === 0
}

/**
 * Optional Windows add-on for the real ribbon icon: generate a localhost +
 * hostname TLS certificate, trust it, and run the daemon bridge over HTTPS.
 * Office on Windows refuses to render manifest icons over plain HTTP even
 * with correct headers; over HTTPS (with a trusted cert) the real icon
 * shows. Requires OLM_ICON_HTTPS=1 because the certutil trust step pops a
 * one-time Windows confirmation dialog the user must accept.
 */
async function enableWindowsIconHttps(): Promise<void> {
  if (!(await ensureLocalhostCert())) {
    console.error('[setup] Certificate generation failed — staying on plain HTTP (generic ribbon icon).')
    return
  }
  if (!trustCertWindows(CERT_PATH())) {
    console.error('[setup] Could not trust the certificate (dialog cancelled?) — staying on plain HTTP.')
    return
  }
  writeDaemonTlsEnv()
  console.log('[setup] Icon HTTPS enabled: TLS bridge on https://localhost:8791, certificate trusted.')
}

/** Fallback Windows route: shared folder catalog (UNC path, as Office documents). */
function setupWindowsUncCatalog(): void {
  const installDir = process.env.OLM_INSTALL_DIR || resolve(homedir(), 'AppData', 'Local', 'office-live-mcp')

  // 1. Copy dist + addin into the install dir.
  for (const folder of ['dist', 'addin']) {
    const src = resolve(PROJECT_ROOT, folder)
    if (!existsSync(src)) {
      console.error(`[setup] Package incomplete: ${src} is missing.`)
      process.exit(1)
    }
    cpSync(src, resolve(installDir, folder), { recursive: true })
  }
  // Prune the manifest variants that do not match the daemon transport, so
  // the catalog lists exactly one add-in per Office app. The catalog
  // experiment files (manifest.vm-*.xml) are never listed.
  const tls = daemonTlsEnabled()
  for (const file of readdirSync(resolve(installDir, 'addin'))) {
    if (!file.endsWith('.xml')) continue
    const isHttpsVariant = file.includes('-https')
    const isVmExperiment = file.includes('.vm-')
    if (isVmExperiment || (tls && !isHttpsVariant) || (!tls && isHttpsVariant)) {
      rmSync(resolve(installDir, 'addin', file))
    }
  }
  console.log(`[setup] Installed files to ${installDir} (manifests: ${tls ? 'HTTPS' : 'HTTP'})`)

  // 2. Determine a reachable UNC path for the addin catalog.
  const candidates = catalogUncCandidates(installDir, PROJECT_ROOT)
  let unc: string | undefined
  for (const candidate of candidates) {
    if (!isUncPath(candidate)) {
      console.error(`[setup] Ignoring candidate "${candidate}" — not a valid UNC path (expected \\\\host\\share).`)
      continue
    }
    if (existsSync(candidate)) {
      unc = candidate
      break
    }
  }
  if (!unc) {
    // Try to create the dedicated share. Needs elevation; failures fall
    // through to the admin-share candidate, which needs no elevation but
    // only exists for admin users on Pro/Enterprise.
    const addinDir = resolve(installDir, 'addin')
    const result = spawnSync('net', ['share', `OfficeLiveMCP=${addinDir}`, '/GRANT:Everyone:READ'], {
      stdio: 'pipe',
    })
    if (result.status === 0 && existsSync(`\\\\${hostname()}\\OfficeLiveMCP`)) {
      unc = `\\\\${hostname()}\\OfficeLiveMCP`
    }
  }
  if (!unc) {
    const adminShare = candidates.find((c) => c.startsWith('\\\\localhost\\'))
    if (adminShare && existsSync(adminShare)) {
      unc = adminShare
    }
  }
  if (!unc) {
    console.error(
      [
        '[setup] Could not find a UNC path for the add-in catalog (Office only trusts network paths).',
        '  Tried:',
        ...candidates.map((c) => `    - ${c}`),
        '  Fixes, pick one:',
        '    - Parallels: run setup from the host share (\\\\Mac\\Home\\...) or set OLM_CATALOG_UNC',
        '    - Native Windows: run setup from an elevated terminal so it can create the share,',
        '      or set OLM_CATALOG_UNC to an existing share that exposes the addin folder.',
      ].join('\n'),
    )
    process.exit(1)
  }
  console.log(`[setup] Add-in catalog: ${unc}`)

  // 3. Register the catalog (HKCU — no elevation needed).
  for (const [cmd, args] of registryCommands(unc)) {
    try {
      execFileSync(cmd, args, { stdio: 'pipe' })
    } catch (err: unknown) {
      console.error(`[setup] Failed to write registry key: ${err instanceof Error ? err.message : String(err)}`)
      process.exit(1)
    }
  }
  console.log('[setup] Trusted add-in catalog registered (registry, current user only)')
}

async function setupWindows(): Promise<void> {
  // Default: shared-folder route via a UNC path. On admin machines the
  // built-in admin share (\\localhost\C$) satisfies Office's UNC requirement
  // with zero user setup. The HTTPS SharePoint-catalog route (OLM_HTTPS_CATALOG=1)
  // is legacy: Microsoft fully retired SharePoint add-in catalogs on
  // April 2, 2026, and Office builds after that ignore the enumeration
  // results — verified live against Office 16.0.20527.
  if (process.env.OLM_HTTPS_CATALOG === '1') {
    console.log(
      '[setup] Warning: the HTTPS SharePoint-catalog route is legacy — Office builds after April 2026 ignore it.',
    )
    if (await setupWindowsHttpsCatalog()) return
    console.log('[setup] Falling back to the shared-folder (UNC) route.')
    setupWindowsUncCatalog()
    return
  }
  // Ask whether the user wants the real ribbon icon (HTTPS bridge + trusted
  // certificate). OLM_ICON_HTTPS=1 forces yes (automation), =0 forces no;
  // interactively we ask with No as the default so scripted installs are
  // unaffected.
  if (await iconHttpsRequested()) {
    console.log('[setup] Icon HTTPS requested — Windows may show a certificate trust dialog: choose Yes.')
    await enableWindowsIconHttps()
  }
  setupWindowsUncCatalog()
}

/** Decide whether to enable the HTTPS icon flow (prompt / env override). */
async function iconHttpsRequested(): Promise<boolean> {
  const override = process.env.OLM_ICON_HTTPS
  if (override === '1') return true
  if (override === '0') return false
  if (!process.stdin.isTTY) {
    console.log('[setup] Non-interactive session: skipping the HTTPS icon option (set OLM_ICON_HTTPS=1 to enable it).')
    return false
  }
  const rl = createInterface({ input: process.stdin, output: process.stdout })
  try {
    const answer = await rl.question(
      'Show the real ribbon icon? Serves the bridge over HTTPS with a locally generated certificate\n' +
        '(Windows will show a one-time trust dialog — choose Yes). [y/N] ',
    )
    return /^\s*y(es)?\s*$/i.test(answer)
  } finally {
    rl.close()
  }
}

// ---------------------------------------------------------------------------
// Entry point
// ---------------------------------------------------------------------------

export async function runSetup(): Promise<void> {
  console.log(`office-live-mcp setup (${process.platform})`)
  if (process.platform === 'darwin') {
    setupMac()
  } else if (process.platform === 'win32') {
    await setupWindows()
  } else {
    console.error(`[setup] Unsupported platform: ${process.platform}`)
    process.exit(1)
  }
  await configureOpenCodeMcp()
  const entry = process.argv[1] ?? 'office-live-mcp'
  console.log(['', ...harnessInstructions(entry, process.platform, process.execPath)].join('\n'))
}

/**
 * Register the MCP server in the user's OpenCode config. When a config file
 * exists and parses as plain JSON, setup asks for confirmation (interactive)
 * and merges the office-live-mcp entry. JSONC files with comments are left
 * untouched with a hint — rewriting them would drop the comments. An
 * identical existing entry is reported as already configured.
 */
export async function configureOpenCodeMcp(): Promise<void> {
  const candidates = [
    resolve(homedir(), '.config', 'opencode', 'opencode.jsonc'),
    resolve(homedir(), '.config', 'opencode', 'opencode.json'),
  ]
  const path = candidates.find((p) => existsSync(p))
  const serverPath = resolve(PROJECT_ROOT, 'dist', 'index.cjs')
  const entry = { type: 'local', command: [process.execPath, serverPath], enabled: true }
  if (!path) {
    console.log('[setup] No OpenCode config found — add the mcp entry manually (see README #connect-your-harness).')
    return
  }
  let json: {
    mcp?: Record<string, unknown>
  }
  try {
    json = JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, ''))
  } catch {
    console.log('[setup] OpenCode config is not plain JSON (comments?) — add the mcp entry manually (see README).')
    return
  }
  if (!json.mcp || typeof json.mcp !== 'object') json.mcp = {}
  if (JSON.stringify(json.mcp['office-live-mcp']) === JSON.stringify(entry)) {
    console.log('[setup] OpenCode: office-live-mcp already configured.')
    return
  }
  if (process.stdin.isTTY && process.env.OLM_OPENCODE_AUTOCONFIG !== '1') {
    const rl = createInterface({ input: process.stdin, output: process.stdout })
    let answer: string
    try {
      answer = await rl.question(`Configure office-live-mcp in ${path}? [Y/n] `)
    } finally {
      rl.close()
    }
    if (!/^\s*(y(es)?)?\s*$/i.test(answer)) {
      console.log('[setup] OpenCode config left unchanged — add the mcp entry manually (see README).')
      return
    }
  }
  json.mcp['office-live-mcp'] = entry
  writeFileSync(path, JSON.stringify(json, null, 2) + '\n')
  console.log(`[setup] OpenCode configured: ${path} — restart OpenCode to pick it up.`)
}

// ---------------------------------------------------------------------------
// fix-manifests — user-context repair for drifted Office WEF manifests
// ---------------------------------------------------------------------------

/** Minimal parse of ~/.office-live-mcp/daemon.env (KEY=VALUE lines). */
export function readDaemonEnvSimple(envPath?: string): Record<string, string> {
  const out: Record<string, string> = {}
  try {
    const path = envPath ?? resolve(homedir(), '.office-live-mcp', 'daemon.env')
    for (const line of readFileSync(path, 'utf8').split('\n')) {
      const m = /^([A-Z0-9_]+)=(.*)$/.exec(line.trim())
      if (m) out[m[1]] = m[2]
    }
  } catch {
    // No daemon.env: defaults apply.
  }
  return out
}

/** Names of Office apps currently running (macOS), via pgrep. */
export function runningOfficeApps(runner: (file: string, args: readonly string[]) => Buffer = execFileSync): string[] {
  const running: string[] = []
  for (const app of Object.values(MAC_APPS)) {
    try {
      // Match the app bundle binary path, not any command line containing
      // "Microsoft <App>" (a document path or script arg must not block the fix).
      runner('pgrep', ['-fi', `/MacOS/Microsoft ${app.label}( |$)`])
      running.push(app.label)
    } catch {
      // pgrep exits 1 when no process matches.
    }
  }
  return running
}

/**
 * Repair the installed Office WEF manifests from the user's terminal, which
 * (unlike the launchd-spawned daemon) has Full Disk Access and can actually
 * write into the Office containers. Refuses to run while an Office app is
 * up: Word rewrites the WEF manifest from its cache on quit, so a fix made
 * behind a running app gets reverted. Idempotent.
 */
export async function runFixManifests(opts: { force?: boolean } = {}): Promise<number> {
  console.log(`office-live-mcp fix-manifests (${process.platform})`)
  if (process.platform !== 'darwin') {
    console.log('Manifest sideloading is macOS-only; nothing to fix on this platform.')
    return 0
  }

  const env = readDaemonEnvSimple()
  const tls = env.BRIDGE_TLS === '1'
  const port = Number(env.BRIDGE_PORT) || (tls ? 8791 : 8790)

  const running = runningOfficeApps()
  if (running.length > 0 && !opts.force) {
    console.error(
      `Running Office apps detected: ${running.join(', ')}\n` +
        'Quit them completely (Cmd+Q) first — Word rewrites the manifest from its cache on quit,\n' +
        'so a fix made while an app is running gets reverted. Override with --force.',
    )
    return 1
  }

  const results = syncMacManifests(tls, port)
  let failed = false
  for (const r of results) {
    if (r.action === 'skipped') {
      console.log(`  ${r.app}: not installed (no Office container)`)
    } else if (r.action === 'ok') {
      console.log(`  ${r.app}: already up to date (${tls ? 'HTTPS' : 'HTTP'}, port ${port})`)
    } else if (r.action === 'installed' || r.action === 'updated') {
      console.log(`  ${r.app}: manifest ${r.action} (${tls ? 'HTTPS' : 'HTTP'}, port ${port})`)
    } else {
      failed = true
      const tccHint = /TCC|privacy/i.test(r.detail ?? '')
        ? ' — grant Full Disk Access to your terminal app and retry'
        : ''
      console.error(`  ${r.app}: FAILED — ${r.detail ?? r.action}${tccHint}`)
    }
  }

  const repaired = results.some((r) => r.action === 'installed' || r.action === 'updated')
  if (repaired) {
    console.log(
      [
        '',
        'Recovery notes:',
        '- Start the Office app again; the add-in pane should connect within seconds.',
        "- If the pane still shows the old 'Add-in Error', the webview cached the error page:",
        '  quit the app completely (Cmd+Q) and reopen it once more.',
      ].join('\n'),
    )
  }
  return failed ? 1 : 0
}
