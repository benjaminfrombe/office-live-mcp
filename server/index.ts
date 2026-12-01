import { randomUUID } from 'node:crypto'
import { existsSync, readFile, readFileSync } from 'node:fs'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { createServer as createHttpServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { hostname, networkInterfaces as osNetworkInterfaces } from 'node:os'
import { dirname, extname, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js'
import { isInitializeRequest } from '@modelcontextprotocol/sdk/types.js'
import { WebSocket, WebSocketServer } from 'ws'
import { ConnectionPool, startHeartbeat } from './bridge.ts'
import { currentBridgeToken, issueToken, requestHasValidToken } from './bridge-token.ts'
import { resolveImageFileRequest } from './file-serve.ts'
import { hasLocalHostHeader } from './host-check.ts'
import { substituteManifestPort } from './manifest.ts'
import { checkMacManifestHealth, getManifestHealth, setManifestHealth } from './manifest-drift.ts'
import { handleOpenCodeProxy } from './opencode-proxy.ts'
import { runFixManifests, runSetup, syncMacManifests } from './setup.ts'
import { handleSharePointCatalog, setManifestDir } from './sharepoint-catalog.ts'
import { claimDaemonLock, discoverMcpEndpoint, readDaemonEnvFile, runStdioProxy, stopDaemon } from './stdio-proxy.ts'
import { clearSessionWarnings, registerTools } from './tools.ts'
import { runVersionCheck } from './version-check.ts'

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

const BRIDGE_DEFAULT_HTTP_PORT = 8790
const BRIDGE_DEFAULT_HTTPS_PORT = 8791
const MCP_HTTP_PORT = Number(process.env.MCP_PORT) || 8792
const MAX_HTTP_BODY_BYTES = 16 * 1024 * 1024 // 16 MiB — see README "HTTP body limit" for the sizing rationale
const SCRIPT_DIR = typeof __dirname !== 'undefined' ? __dirname : dirname(fileURLToPath(import.meta.url))
const PROJECT_ROOT = resolve(SCRIPT_DIR, '..')
const BRIDGE_CERT_PATH = process.env.BRIDGE_CERT_PATH || resolve(PROJECT_ROOT, 'certs', 'localhost.pem')
const BRIDGE_KEY_PATH = process.env.BRIDGE_KEY_PATH || resolve(PROJECT_ROOT, 'certs', 'localhost-key.pem')
const ADDIN_STATIC_DIR = resolve(PROJECT_ROOT, 'addin')
setManifestDir(ADDIN_STATIC_DIR)

// Single source of truth for the running version (package.json), reused by the
// MCP server handshake and the update check.
const PKG_VERSION: string = (() => {
  try {
    return JSON.parse(readFileSync(resolve(PROJECT_ROOT, 'package.json'), 'utf8')).version
  } catch {
    return '0.0.0'
  }
})()

// ---------------------------------------------------------------------------
// Flag parsing
// ---------------------------------------------------------------------------

const cliArgs = process.argv.slice(2)
const setupRequested = cliArgs[0] === 'setup'
// Also match when invoked via the `office-live-mcp-fix-manifests` bin alias,
// where argv[0] is empty and argv[1] carries the bin name. Anchored on a path
// separator so a coincidence elsewhere in the path cannot trigger it.
const fixManifestsRequested =
  cliArgs[0] === 'fix-manifests' || /(^|\/)office-live-mcp-fix-manifests$/.test(process.argv[1] ?? '')
const enableStdio = cliArgs.includes('--stdio')
const enableHttp = cliArgs.includes('--http')
const enableBridge = cliArgs.includes('--bridge')
const enableStopDaemon = cliArgs.includes('--stop-daemon')

// Default: --stdio if no flags given
const noFlagsGiven = !enableStdio && !enableHttp && !enableBridge && !setupRequested && !fixManifestsRequested
const stdioActive = (enableStdio || noFlagsGiven) && !enableStopDaemon && !setupRequested && !fixManifestsRequested
// Mutable: the stdio proxy can fall back to in-process mode (bridge + http)
// when the shared daemon cannot start — e.g. inside Claude Desktop's
// sandboxed extension host, which kills detached child processes.
let httpActive = enableHttp && !setupRequested && !fixManifestsRequested
let bridgeActive = enableBridge && !setupRequested && !fixManifestsRequested

// A standalone bridge/daemon start (manual nohup, dev server) must see the
// same environment the stdio wrapper gives its spawned daemon:
// ~/.office-live-mcp/daemon.env pins settings like BRIDGE_TLS=1 for
// HTTPS-sideloaded add-ins. Without this overlay a manually started daemon
// silently skips the TLS listener and the Mac add-in fails with
// "can't load the add-in" — same overlay semantics as spawnDaemon
// (daemon.env wins over the inherited env).
if (bridgeActive && !stdioActive) {
  process.env = { ...process.env, ...readDaemonEnvFile() }
}

// ---------------------------------------------------------------------------
// Stderr redirect: when STDIO transport is active, all console output → stderr
// (stdout is reserved for MCP JSON-RPC messages)
// ---------------------------------------------------------------------------

if (stdioActive) {
  const stderrWrite = (...stderrArgs: Parameters<typeof console.log>) => {
    process.stderr.write(`${stderrArgs.map(String).join(' ')}\n`)
  }
  console.log = stderrWrite
  console.error = stderrWrite
}

// ---------------------------------------------------------------------------
// TTY guard: STDIO transport requires piped stdin
// ---------------------------------------------------------------------------

if (stdioActive && process.stdin.isTTY) {
  console.error(
    `Error: --stdio requires piped stdin (stdout is reserved for MCP JSON-RPC).

Usage:
  Pipe a client:    echo '...' | node server/index.ts
  Claude Desktop:   Configure in claude_desktop_config.json with --stdio --bridge
  HTTP mode:        node server/index.ts --http --bridge
  All transports:   node server/index.ts --stdio --http --bridge

Flags (composable):
  --stdio   STDIO MCP transport (stdin/stdout) — default if no flags given
  --http    HTTP MCP transport on port ${MCP_HTTP_PORT}
  --bridge  HTTP/WS bridge server for PowerPoint add-in connection`,
  )
  process.exit(1)
}

// ---------------------------------------------------------------------------
// Subcommand: setup (install add-in + print client config, then exit)
// ---------------------------------------------------------------------------

if (setupRequested) {
  runSetup()
    .then(() => process.exit(0))
    .catch((err: unknown) => {
      console.error(err instanceof Error ? err.message : String(err))
      process.exit(1)
    })
}

// Subcommand: fix-manifests (user-context repair of drifted WEF manifests)
if (fixManifestsRequested) {
  runFixManifests({ force: cliArgs.includes('--force') })
    .then((code) => process.exit(code))
    .catch((err: unknown) => {
      console.error(err instanceof Error ? err.message : String(err))
      process.exit(1)
    })
}

// ---------------------------------------------------------------------------
// TLS mode (config-driven via BRIDGE_TLS env var)
// ---------------------------------------------------------------------------

const bridgeTls = process.env.BRIDGE_TLS === '1'

if (bridgeActive && bridgeTls && (!existsSync(BRIDGE_CERT_PATH) || !existsSync(BRIDGE_KEY_PATH))) {
  console.error(
    'Error: BRIDGE_TLS=1 but TLS certificate files not found.\n' +
      `  Expected: ${BRIDGE_CERT_PATH} and ${BRIDGE_KEY_PATH}\n` +
      '  Run: npm run setup-certs',
  )
  process.exit(1)
}

const BRIDGE_PORT =
  Number(process.env.BRIDGE_PORT) || (bridgeTls ? BRIDGE_DEFAULT_HTTPS_PORT : BRIDGE_DEFAULT_HTTP_PORT)

// ---------------------------------------------------------------------------
// Auto-sideload add-in manifest
// ---------------------------------------------------------------------------

function autoSideloadManifest(tls: boolean, port: number): void {
  // Keep the add-in manifests of every installed Office app in sync with what
  // this daemon actually serves (transport + port). Content-based: a manifest
  // is rewritten only when it drifted (e.g. a manifest from an older port
  // survived a migration), so the pane can never point at a dead port.
  // Accessing the WEF directories may trigger a macOS TCC prompt; errors are
  // reported per app and never break startup.
  if (process.platform !== 'darwin') return

  for (const result of syncMacManifests(tls, port)) {
    if (result.action === 'installed' || result.action === 'updated') {
      console.error(`[sideload] ${result.app}: manifest ${result.action} (${tls ? 'HTTPS' : 'HTTP'}, port ${port})`)
    } else if (result.action === 'error') {
      console.error(`[sideload] ${result.app}: ${result.detail}`)
    }
  }
}

// Result of the last manifest drift check (reported on /health and via the
// olm_status MCP tool). The auto-repair above can fail silently under TCC,
// leaving the installed manifests pointing at a dead port while /health's
// other fields all look healthy — the twice-observed "Add-in Error" outage.
let lastManifestHealthKey: string | null = null

/** Additive /health payload for the manifest drift state (null until checked). */
function manifestHealthPayload(): Record<string, unknown> | null {
  const health = getManifestHealth()
  if (!health) return null
  return {
    status: health.status,
    staleApps: health.staleApps,
    unreadableApps: health.unreadableApps,
    missingTemplateApps: health.missingTemplateApps,
    unreadableDetails: health.entries
      .filter((e) => e.status === 'unreadable')
      .map((e) => ({ app: e.app, detail: e.detail ?? null })),
    checkedAt: health.checkedAt ?? null,
  }
}

function refreshManifestHealth(tls: boolean, port: number): void {
  if (process.platform !== 'darwin') return
  const summary = checkMacManifestHealth(tls, port)
  setManifestHealth(summary)
  const key = `${summary.status}:${summary.staleApps.join(',')}:${summary.unreadableApps.join(',')}`
  if (key === lastManifestHealthKey) return
  lastManifestHealthKey = key
  if (summary.status === 'ok') {
    console.error('[manifests] ok: all installed Office add-in manifests match the running bridge')
  } else {
    const apps = [...summary.staleApps, ...summary.missingTemplateApps, ...summary.unreadableApps].join(', ')
    console.error(
      `[manifests] ${summary.status}: ${apps} — the taskpane will fail with "can't load the add-in". ` +
        'Fix: quit the Office apps (Cmd+Q) and run `npx office-live-mcp fix-manifests`.',
    )
  }
}

// ---------------------------------------------------------------------------
// Shared state
// ---------------------------------------------------------------------------

const pool = new ConnectionPool()
const mcpHttpTransports = new Map<string, StreamableHTTPServerTransport>()

// ---------------------------------------------------------------------------
// Create an MCP server instance with tools registered
// ---------------------------------------------------------------------------

function createMcpServer(getSessionId: () => string | undefined, getActiveSessionCount: () => number): McpServer {
  const mcpServer = new McpServer(
    {
      name: 'office-live-mcp',
      version: PKG_VERSION,
    },
    {
      instructions: [
        'This server drives LIVE Office documents (Word, Excel, PowerPoint) through an add-in taskpane; the user watches every change happen in real time.',
        "CREATING A COMPLETE NEW DOCUMENT: do NOT build it live, slide by slide — the live tools are for refining existing documents and are too limited for authoring a full deck. Instead: (1) generate the complete file offline (e.g. python-pptx for .pptx, or OOXML directly), (2) deliver it. DEFAULT: if a presentation is already connected (list_presentations), import_presentation_file(path, presentationId) — all slides appear live in the user's open deck in one atomic operation. ONLY call open_document(path) when the user explicitly asks for a separate new document/window — it opens the file as a new document, NOT in the deck they are looking at. After delivering, refine with the live tools while the user watches.",
        'View etiquette: the user wants to SEE edits as they happen. Before starting an edit burst on a slide, bring that slide into view first (PowerPoint: show_slide; Word/Excel: navigate to or select the target content), then make the changes.',
        'Slide edits: prefer the OOXML route (edit_slide_xml, edit_shape_paragraphs, edit_slide_zip, edit_slide_chart) — full fidelity, and the view automatically returns to the edited slide after the reimport. Use execute_officejs only for quick in-place tweaks or APIs the OOXML route cannot reach. ' +
          'BULK EDITS: apply ALL edits first, then verify with at most one screenshot at the end — never alternate screenshot and edit_slide_xml calls; rapid reimport cycles crash PowerPoint for Mac.',
        'When multiple documents are connected, always pass the explicit documentId/workbookId/presentationId from list_documents/list_workbooks/list_presentations.',
        'Tools that need a saved file (get_local_copy, read_deck_text, read_speaker_notes, add_slide) fail on unsaved documents with a GeneralException; save first.',
      ].join('\n'),
    },
  )
  registerTools(mcpServer, pool, getSessionId, getActiveSessionCount)
  return mcpServer
}

// ---------------------------------------------------------------------------
// MIME type map (for bridge static file serving)
// ---------------------------------------------------------------------------

const MIME_TYPES = {
  '.html': 'text/html; charset=UTF-8',
  '.js': 'text/javascript',
  '.css': 'text/css',
  '.json': 'application/json',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.xml': 'application/xml; charset=UTF-8',
} as const

type KnownExt = keyof typeof MIME_TYPES

function getMimeType(filePath: string): string {
  const ext = extname(filePath) as KnownExt
  return MIME_TYPES[ext] ?? 'application/octet-stream'
}

// ---------------------------------------------------------------------------
// MCP HTTP transport helpers
// ---------------------------------------------------------------------------

class RequestBodyTooLargeError extends Error {
  constructor() {
    super('Request body too large')
    this.name = 'RequestBodyTooLargeError'
  }
}

// A response can no longer be written once the underlying socket has been torn
// down (e.g. the client disconnected mid-upload) — writing to it would throw or
// emit an unhandled 'error' event and crash the process.
function respondJson(res: ServerResponse, statusCode: number, payload: unknown): void {
  if (res.headersSent || res.writableEnded || res.socket?.destroyed) return
  res.writeHead(statusCode, { 'Content-Type': 'application/json' })
  res.end(JSON.stringify(payload))
}

function parseJsonBody(req: IncomingMessage): Promise<unknown> {
  const { promise, resolve, reject } = Promise.withResolvers<unknown>()
  const chunks: Buffer[] = []
  let receivedBytes = 0
  let tooLarge = false

  // Bound memory while reading: once the running total crosses the limit,
  // stop pushing further chunks (and drop what's buffered) instead of
  // concatenating an unbounded body before rejecting.
  req.on('data', (chunk: Buffer) => {
    receivedBytes += chunk.length
    if (receivedBytes > MAX_HTTP_BODY_BYTES) {
      tooLarge = true
      chunks.length = 0
      return
    }
    chunks.push(chunk)
  })

  req.once('end', () => {
    if (tooLarge) {
      reject(new RequestBodyTooLargeError())
      return
    }
    try {
      resolve(JSON.parse(Buffer.concat(chunks).toString()))
    } catch {
      reject(new Error('Invalid JSON body'))
    }
  })

  req.once('error', reject)
  // Fires when the client disconnects before 'end' — settle the promise
  // instead of leaving the request (and this call) hanging. A promise only
  // honors its first settle, so this is a no-op if 'end' already resolved.
  req.once('close', () => reject(new Error('Request closed before completion')))

  return promise
}

function createMcpHttpSession(transport: StreamableHTTPServerTransport): McpServer {
  return createMcpServer(
    () => transport.sessionId ?? undefined,
    () => mcpHttpTransports.size,
  )
}

async function handleMcpPost(req: IncomingMessage, res: ServerResponse): Promise<void> {
  try {
    const body = await parseJsonBody(req)
    const sessionId = req.headers['mcp-session-id'] as string | undefined

    if (sessionId && mcpHttpTransports.has(sessionId)) {
      await mcpHttpTransports.get(sessionId)!.handleRequest(req, res, body)
    } else if (!sessionId && isInitializeRequest(body)) {
      const transport = new StreamableHTTPServerTransport({
        sessionIdGenerator: () => randomUUID(),
        enableDnsRebindingProtection: true,
        // The same transport serves both the dedicated MCP HTTP port and
        // MCP-on-the-bridge, so allow both ports (plain + TLS) on both hosts.
        allowedHosts: [
          `127.0.0.1:${MCP_HTTP_PORT}`,
          `localhost:${MCP_HTTP_PORT}`,
          `127.0.0.1:${BRIDGE_PORT}`,
          `localhost:${BRIDGE_PORT}`,
        ],
        onsessioninitialized: (sid) => {
          mcpHttpTransports.set(sid, transport)
          console.error(`MCP HTTP session initialized: ${sid}`)
        },
      })
      transport.onclose = () => {
        const sid = transport.sessionId
        if (sid) {
          mcpHttpTransports.delete(sid)
          clearSessionWarnings(sid)
          console.error(`MCP HTTP session closed: ${sid}`)
        }
      }
      const mcpServer = createMcpHttpSession(transport)
      await mcpServer.connect(transport)
      await transport.handleRequest(req, res, body)
    } else if (sessionId && !isInitializeRequest(body)) {
      // Auto-revive: a daemon restart wipes the in-memory session map, but
      // MCP clients (OpenCode) do not re-initialize on their own — they kept
      // hammering a dead session id until a manual /connect. Revive the
      // session under the CLIENT's id so the next request just works: the
      // transport is marked initialized (exactly what the SDK's initialize
      // path does) and registered in the map.
      const transport = new StreamableHTTPServerTransport({
        sessionIdGenerator: () => sessionId,
        enableDnsRebindingProtection: true,
        allowedHosts: [
          `127.0.0.1:${MCP_HTTP_PORT}`,
          `localhost:${MCP_HTTP_PORT}`,
          `127.0.0.1:${BRIDGE_PORT}`,
          `localhost:${BRIDGE_PORT}`,
        ],
        onsessioninitialized: (sid) => {
          mcpHttpTransports.set(sid, transport)
        },
      })
      transport.onclose = () => {
        const sid = transport.sessionId
        if (sid) {
          mcpHttpTransports.delete(sid)
          clearSessionWarnings(sid)
        }
      }
      const mcpServer = createMcpHttpSession(transport)
      await mcpServer.connect(transport)
      // Replicate the SDK's initialize side effects on the INNER web-standard
      // transport (the outer wrapper's sessionId is a getter-only delegate):
      // sessionId = sessionIdGenerator(); _initialized = true.
      const inner = (
        transport as unknown as { _webStandardTransport: { sessionId: string | undefined; _initialized: boolean } }
      )._webStandardTransport
      inner.sessionId = sessionId
      inner._initialized = true
      mcpHttpTransports.set(sessionId, transport)
      console.error(`MCP HTTP session auto-revived after restart: ${sessionId}`)
      await transport.handleRequest(req, res, body)
    } else {
      res.writeHead(400, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Bad request: no valid session' }, id: null }),
      )
    }
  } catch (err) {
    if (err instanceof RequestBodyTooLargeError) {
      respondJson(res, 413, {
        jsonrpc: '2.0',
        error: { code: -32600, message: `Request body too large (max ${MAX_HTTP_BODY_BYTES} bytes)` },
        id: null,
      })
      return
    }
    console.error('MCP HTTP POST error:', err)
    respondJson(res, 500, { jsonrpc: '2.0', error: { code: -32603, message: 'Internal error' }, id: null })
  }
}

async function handleMcpGet(req: IncomingMessage, res: ServerResponse): Promise<void> {
  const sessionId = req.headers['mcp-session-id'] as string | undefined
  if (!sessionId || !mcpHttpTransports.has(sessionId)) {
    res.writeHead(400, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Invalid or missing session ID' }, id: null }),
    )
    return
  }
  await mcpHttpTransports.get(sessionId)!.handleRequest(req, res)
}

async function handleMcpDelete(req: IncomingMessage, res: ServerResponse): Promise<void> {
  const sessionId = req.headers['mcp-session-id'] as string | undefined
  if (!sessionId || !mcpHttpTransports.has(sessionId)) {
    res.writeHead(400, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Invalid or missing session ID' }, id: null }),
    )
    return
  }
  await mcpHttpTransports.get(sessionId)!.handleRequest(req, res)
}

// ---------------------------------------------------------------------------
// Static file handler (for bridge server)
// ---------------------------------------------------------------------------

function serveStatic(req: IncomingMessage, res: ServerResponse): void {
  // DNS-rebinding guard: the server binds 127.0.0.1, but a rebinding page
  // reaches it with the attacker's hostname in the Host header. Every route
  // below (proxy, /file, static assets, WS upgrade) is for this machine's own
  // clients, so a foreign Host is rejected outright.
  if (!hasLocalHostHeader(req)) {
    res.writeHead(403, { 'Content-Type': 'text/plain' })
    res.end('forbidden host')
    return
  }

  const rawUrl = (req.url ?? '/').split('?')[0]

  // Token gate for the sensitive routes (defense in depth, see bridge-token.ts):
  // /opencode drives the OpenCode proxy with the injected service password and
  // /file serves local images. The taskpane carries the token from its served
  // entry page; everything else is rejected. Static assets, /health, /mcp and
  // the WS upgrade stay open (external MCP clients cannot know the token).
  if ((rawUrl === '/opencode' || rawUrl.startsWith('/opencode/') || rawUrl === '/file') && !requestHasValidToken(req)) {
    res.writeHead(401, { 'Content-Type': 'text/plain' })
    res.end('missing or invalid bridge token')
    return
  }

  // OpenCode reverse proxy — same-origin route for the taskpane chat mode.
  if (handleOpenCodeProxy(req, res, req.url ?? '/')) {
    return
  }

  // Local image files (tool outputs like rendered slide checks) for the
  // taskpane chat: GET /file?path=/abs/image.png — image extensions only.
  if (rawUrl === '/file' && req.method === 'GET') {
    const query = new URL(req.url ?? '/', 'http://localhost').searchParams
    const resolved = resolveImageFileRequest(query.get('path'))
    if (typeof resolved === 'string') {
      res.writeHead(400, { 'Content-Type': 'text/plain' })
      res.end(resolved)
      return
    }
    readFile(resolved.filePath, (err, data) => {
      if (err) {
        res.writeHead(404, { 'Content-Type': 'text/plain' })
        res.end('file not found')
        return
      }
      res.writeHead(200, { 'Content-Type': resolved.mime, 'Cache-Control': 'no-store' })
      res.end(data)
    })
    return
  }

  // SharePoint app-catalog emulation: recent Office builds query trusted URL
  // catalogs via the SharePoint REST API instead of fetching a plain
  // manifest. Handled before static serving so `_api` paths never fall
  // through to the addin directory.
  if (handleSharePointCatalog(req, res, rawUrl)) {
    return
  }

  // /health is polled by the e2e harness via Node fetch (CORS does not apply there).
  // It must NOT carry Access-Control-Allow-Origin / Access-Control-Allow-Private-Network,
  // so a page on a public origin cannot read its body (which leaks the live connection count).
  // `mcp: true` also lets stdio wrappers discover that this bridge serves /mcp
  // (MCP-on-the-bridge) and relay to it instead of spawning a doomed daemon.
  if (rawUrl === '/health' && req.method === 'GET') {
    res.writeHead(200, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({
        status: 'ok',
        connections: pool.size,
        bridge: true,
        mcp: true,
        version: PKG_VERSION,
        pid: process.pid,
        ws: wsSelfTest ? (wsSelfTest.ok ? 'ok' : 'fail') : 'unknown',
        wsCheckedAt: wsSelfTest?.checkedAt ?? null,
        manifests: manifestHealthPayload(),
      }),
    )
    return
  }

  // MCP-on-the-bridge: any process that owns the bridge also serves MCP over
  // HTTP on the same port, so other harness sessions (and harnesses) can
  // relay to it. Same handlers as the dedicated MCP HTTP server.
  if (rawUrl === '/mcp') {
    if (req.method === 'POST') {
      void handleMcpPost(req, res)
    } else if (req.method === 'GET') {
      void handleMcpGet(req, res)
    } else if (req.method === 'DELETE') {
      void handleMcpDelete(req, res)
    } else {
      res.writeHead(405)
      res.end()
    }
    return
  }

  // Permissive CORS + Private Network Access headers are scoped to the public add-in
  // assets (HTML/JS/CSS/icons) and the manifest XML that WAC fetches cross-origin —
  // they are NOT emitted blanket on every route (notably not on /health above).
  // WAC (officeapps.live.com) fetches these from localhost, a public→loopback request.
  // Chrome sends an OPTIONS preflight with Access-Control-Request-Private-Network:true and
  // only proceeds if the response includes Access-Control-Allow-Private-Network:true.
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Access-Control-Allow-Private-Network': 'true',
    })
    res.end()
    return
  }

  const urlPath = rawUrl === '/' ? '/index.html' : rawUrl
  console.error(`[bridge] GET ${rawUrl}`)
  const filePath = resolve(join(ADDIN_STATIC_DIR, urlPath))

  const relToStaticDir = relative(ADDIN_STATIC_DIR, filePath)
  if (relToStaticDir.startsWith('..') || resolve(ADDIN_STATIC_DIR, relToStaticDir) !== filePath) {
    res.writeHead(403, { 'Content-Type': 'text/plain' })
    res.end('403 Forbidden')
    return
  }

  if (!existsSync(filePath)) {
    res.writeHead(404, { 'Content-Type': 'text/plain' })
    res.end('404 Not Found')
    return
  }

  const raw = readFileSync(filePath)
  const mimeType = getMimeType(filePath)
  // For XML manifests served over the bridge, substitute the default port with
  // the actual running port so the taskpane SourceLocation URLs are correct.
  // For the taskpane entry page, inject the bridge token (see bridge-token.ts)
  // so the add-in can gate its /opencode and /file calls.
  let content: string | Buffer = raw
  if (extname(filePath) === '.xml') {
    content = substituteManifestPort(
      raw.toString(),
      bridgeTls ? BRIDGE_DEFAULT_HTTPS_PORT : BRIDGE_DEFAULT_HTTP_PORT,
      BRIDGE_PORT,
    )
  } else if (urlPath === '/index.html' || urlPath.endsWith('/index.html')) {
    const issued = currentBridgeToken() ?? ''
    content = raw
      .toString()
      .replace(
        /<head(\s[^>]*)?>/i,
        (head) => `${head}\n  <script>window.__BRIDGE_TOKEN__=${JSON.stringify(issued)};</script>`,
      )
  }
  const headers: Record<string, string> = {
    'Content-Type': mimeType,
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Private-Network': 'true',
  }
  // Image assets must NOT carry Cache-Control: Office substitutes the generic
  // placeholder icon when the server sends no-cache/no-store directives
  // (https://learn.microsoft.com/en-us/javascript/api/manifest/image —
  // "These directives result in Office automatically substituting a generic
  // or default image"). Verified live: Office fetches the icons but renders
  // the fallback tile on Windows when no-store is present.
  const isAssetImage = relToStaticDir.startsWith(`assets${sep}`)
  if (!isAssetImage) {
    // Taskpane assets change between dev restarts; WKWebView caches
    // aggressively, so stale HTML/JS would silently run old chat code.
    headers['Cache-Control'] = 'no-store'
  }
  res.writeHead(200, headers)
  res.end(content)
}

// ---------------------------------------------------------------------------
// Start: Bridge server (HTTP or HTTPS based on BRIDGE_TLS)
// ---------------------------------------------------------------------------

// Result of the last WS-layer self-test (the /health endpoint reports it; a
// wedged WS layer is the failure mode where HTTP still answers but the add-in
// can no longer connect — observed 2026-11-06, daemon looked healthy while
// every pane got "can't load the add-in").
let wsSelfTest: { ok: boolean; checkedAt: string; error?: string } | null = null

function startBridgeServer(onListening?: () => void): void {
  autoSideloadManifest(bridgeTls, BRIDGE_PORT)
  refreshManifestHealth(bridgeTls, BRIDGE_PORT)

  // The fallback path can start the bridge after module load; re-check the
  // certs there so a missing cert degrades to plain HTTP instead of crashing.
  const useTls = bridgeTls && existsSync(BRIDGE_CERT_PATH) && existsSync(BRIDGE_KEY_PATH)
  const bridgeServer = useTls
    ? createHttpsServer({ cert: readFileSync(BRIDGE_CERT_PATH), key: readFileSync(BRIDGE_KEY_PATH) }, serveStatic)
    : createHttpServer(serveStatic)

  // The add-in's own served page is the only script that ever opens this
  // WebSocket: addin/app.js builds the URL from `window.location`
  // (`${protocol}//${host}`), and both supported hosts navigate straight to
  // this bridge origin — PowerPoint for Mac's webview loads the taskpane
  // from it directly, and PowerPoint Web's taskpane iframe also navigates to
  // it (the WAC host frame at officeapps.live.com never runs this script, it
  // only fetches static assets cross-origin, which is a separate CORS path
  // So the one legitimate Origin is this bridge's own origin at whatever
  // scheme/port it is actually serving. When the bridge binds to all
  // interfaces (BRIDGE_HOST=0.0.0.0, e.g. for an Office VM on the local
  // network), the taskpane can also be served via any of this host's own
  // IPv4 addresses, so those origins are allowed too. A missing or
  // malformed Origin means the client isn't a browser/webview add-in host
  // at all — a real one always sends Origin per RFC 6455 §4.1 — so both
  // are rejected the same way as a foreign origin, before the socket can
  // ever send `ready` and register in the pool. This is an origin policy,
  // not authentication (see README "Security" — MCP auth remains deferred).
  const allowedOrigins = new Set<string>()
  for (const host of ['localhost', '127.0.0.1', hostname()]) {
    allowedOrigins.add(`${useTls ? 'https' : 'http'}://${host.toLowerCase()}:${BRIDGE_PORT}`)
  }
  for (const ifaces of Object.values(osNetworkInterfaces())) {
    for (const iface of ifaces ?? []) {
      if (iface.family === 'IPv4' && !iface.internal) {
        allowedOrigins.add(`${useTls ? 'https' : 'http'}://${iface.address}:${BRIDGE_PORT}`)
      }
    }
  }

  const wss = new WebSocketServer({
    server: bridgeServer,
    verifyClient: (info, callback) => {
      const origin = (info.origin || '').toLowerCase()
      if (origin && allowedOrigins.has(origin)) {
        callback(true)
        return
      }
      console.error(`[bridge] Rejected WebSocket upgrade from origin: ${info.origin || '(missing)'}`)
      callback(false, 403, 'Forbidden')
    },
  })

  // Detect half-open add-in sockets so commands fail fast instead of waiting out their timeout.
  startHeartbeat(wss)

  // Diagnostics (2026-11-06 wedge left no trace in the log): surface
  // WS-server-level errors and failed TLS handshakes explicitly.
  wss.on('error', (err: Error) => {
    console.error(`[${new Date().toISOString()}] WebSocketServer error: ${err.message}`)
  })
  if (useTls) {
    bridgeServer.on('tlsClientError', (err: Error) => {
      console.error(`[${new Date().toISOString()}] TLS handshake error: ${err.message}`)
    })
  }

  wss.on('connection', (ws: WebSocket, req: IncomingMessage) => {
    // The daemon's own self-test loop connects every 30s to prove the WS
    // layer still accepts handshakes; it must not pollute the add-in logs
    // or the connection pool (it never sends `ready`).
    const isSelfTest = (req.url ?? '').includes('selftest=1')
    if (!isSelfTest) console.error(`[${new Date().toISOString()}] Add-in WebSocket connected`)
    ws.on('close', () => {
      if (!isSelfTest) console.error(`[${new Date().toISOString()}] Add-in WebSocket closed`)
    })
    ws.on('error', (err: Error) => {
      console.error(`[${new Date().toISOString()}] Add-in WebSocket error: ${err.message}`)
    })

    ws.on('message', (data: Buffer) => {
      let msg: {
        type?: string
        id?: string
        data?: unknown
        error?: { message?: string }
        documentUrl?: string
        host?: string
      }
      try {
        msg = JSON.parse(data.toString())
      } catch {
        console.error('Invalid JSON from add-in:', data.toString())
        return
      }

      if ((msg.type === 'response' || msg.type === 'error') && msg.id) {
        pool.handleResponse(msg.id, msg.type, msg.data, msg.error?.message)
      }

      if (msg.type === 'ready') {
        const documentUrl = typeof msg.documentUrl === 'string' && msg.documentUrl.length > 0 ? msg.documentUrl : null
        const presentationId = pool.generateId(documentUrl)
        pool.add(presentationId, {
          ws,
          ready: true,
          presentationId,
          filePath: documentUrl,
        })
        console.error(`[${new Date().toISOString()}] Add-in ready (${msg.host ?? 'unknown host'}): ${presentationId}`)
      }
    })

    ws.on('close', () => {
      const disconnectedId = pool.removeBySocket(ws)
      if (disconnectedId) {
        console.error(`[${new Date().toISOString()}] Add-in disconnected: ${disconnectedId}`)
      }
      pool.rejectPendingForSocket(ws)
    })

    ws.on('error', (err: Error) => {
      console.error('Add-in WebSocket error:', err.message)
    })
  })

  const bridgeScheme = useTls ? 'https' : 'http'
  const bridgeWsScheme = useTls ? 'wss' : 'ws'

  bridgeServer.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code !== 'EADDRINUSE') {
      throw err
    }
    console.error(`[bridge] Port ${BRIDGE_PORT} is already in use.`)
    if (!stdioActive) {
      // Daemon/bridge-only mode: the loser must die so the winner keeps
      // serving; the wrapper that spawned us finds the winner via /health.
      console.error('Another bridge instance may be running. Exiting.')
      process.exit(1)
    }
    // We are a stdio session (e.g. Claude Desktop's extension host spawns one
    // process per session) and another office-live-mcp process already owns
    // the bridge — and with it the add-in. Instead of dying, relay this
    // session's MCP traffic to that bridge's /mcp endpoint.
    void discoverMcpEndpoint()
      .then((base) => {
        if (!base) {
          console.error('No office-live-mcp MCP endpoint found on the bridge port. Exiting.')
          process.exit(1)
        }
        console.error(`[bridge] Relaying MCP stdio to the existing bridge at ${base}/mcp`)
        runStdioProxy({
          localVersion: PKG_VERSION,
          ensure: async () => ({ alreadyRunning: true, health: { status: 'ok' }, base }),
        })
          .then(() => process.exit(0))
          .catch((relayErr: unknown) => {
            console.error(`MCP STDIO relay failed: ${relayErr instanceof Error ? relayErr.message : String(relayErr)}`)
            process.exit(1)
          })
      })
      .catch(() => process.exit(1))
  })

  // One random token per bridge run, injected into the served taskpane entry
  // page and required on /opencode and /file (see bridge-token.ts).
  issueToken()

  bridgeServer.listen(BRIDGE_PORT, process.env.BRIDGE_HOST || '127.0.0.1', () => {
    console.error('Bridge server running')
    console.error(`  ${bridgeScheme.toUpperCase()}: ${bridgeScheme}://localhost:${BRIDGE_PORT}`)
    console.error(`  ${bridgeWsScheme.toUpperCase()}:  ${bridgeWsScheme}://localhost:${BRIDGE_PORT}`)
    console.error(`  MCP:  ${bridgeScheme}://localhost:${BRIDGE_PORT}/mcp`)
    // We own the bridge, so we are the daemon: claim daemon.lock ourselves so
    // `--stop-daemon` and discovery stay correct for daemons started outside
    // the wrapper's spawn path. Never clobber a lock held by a live process.
    if (!stdioActive) claimDaemonLock(process.pid)
    onListening?.()

    // WS-layer watchdog (daemon mode only): every 30s, prove the WebSocket
    // server still completes handshakes. /health lying was the 2026-11-06
    // failure: HTTP answered `status: ok` while the WS layer was wedged and
    // every add-in pane failed. Two consecutive failures => exit so the
    // supervisor (launchd KeepAlive) restarts us with a fresh listener.
    if (!stdioActive) {
      const selfTestUrl = `${bridgeWsScheme}://localhost:${BRIDGE_PORT}/?selftest=1`
      let failures = 0
      const runSelfTest = async () => {
        try {
          await new Promise<void>((resolveTest, rejectTest) => {
            const probe = new WebSocket(selfTestUrl, {
              headers: { Origin: `${bridgeScheme}://localhost:${BRIDGE_PORT}` },
              rejectUnauthorized: false,
              handshakeTimeout: 5000,
            })
            probe.on('open', () => probe.close())
            probe.on('close', () => resolveTest())
            probe.on('error', (err: Error) => rejectTest(err))
          })
          failures = 0
          wsSelfTest = { ok: true, checkedAt: new Date().toISOString() }
          // Re-check manifest drift on the same cadence: the auto-repair can
          // keep failing (TCC), and Word can rewrite the manifest on quit.
          refreshManifestHealth(bridgeTls, BRIDGE_PORT)
        } catch (err) {
          failures++
          wsSelfTest = {
            ok: false,
            checkedAt: new Date().toISOString(),
            error: err instanceof Error ? err.message : String(err),
          }
          console.error(`[${new Date().toISOString()}] WS self-test FAILED (${failures}/2): ${wsSelfTest.error}`)
          if (failures >= 2) {
            console.error(`[${new Date().toISOString()}] WS layer wedged — exiting for supervisor restart`)
            process.exit(1)
          }
        }
      }
      setTimeout(() => void runSelfTest(), 5000)
      setInterval(() => void runSelfTest(), 30_000)
    }
  })
}

// ---------------------------------------------------------------------------
// Start: HTTP MCP transport (on MCP_HTTP_PORT)
// ---------------------------------------------------------------------------

function startMcpHttpServer(): void {
  function handleMcpHttpRequest(req: IncomingMessage, res: ServerResponse): void {
    // DNS-rebinding guard, same as the bridge: /mcp is already protected by
    // the SDK transport, but /health and /shutdown are not.
    if (!hasLocalHostHeader(req)) {
      res.writeHead(403, { 'Content-Type': 'text/plain' })
      res.end('forbidden host')
      return
    }

    const url = (req.url ?? '/').split('?')[0]

    if (url === '/health' && req.method === 'GET') {
      res.writeHead(200, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({
          status: 'ok',
          version: PKG_VERSION,
          pid: process.pid,
          connections: pool.size,
          sessions: mcpHttpTransports.size,
          bridge: bridgeActive,
          manifests: manifestHealthPayload(),
        }),
      )
      return
    }

    // Localhost-only administrative shutdown, used by `--stop-daemon`. The
    // server binds 127.0.0.1 exclusively, so no remote party can reach this.
    if (url === '/shutdown' && req.method === 'POST') {
      res.writeHead(200, { 'Content-Type': 'application/json' })
      res.end(JSON.stringify({ status: 'shutting down' }))
      console.error('Shutdown requested via POST /shutdown')
      setTimeout(() => process.exit(0), 100)
      return
    }

    if (url === '/mcp') {
      if (req.method === 'POST') {
        handleMcpPost(req, res)
      } else if (req.method === 'GET') {
        handleMcpGet(req, res)
      } else if (req.method === 'DELETE') {
        handleMcpDelete(req, res)
      } else {
        res.writeHead(405)
        res.end()
      }
      return
    }

    res.writeHead(404, { 'Content-Type': 'text/plain' })
    res.end('MCP endpoint is at /mcp')
  }

  const mcpHttpServer = createHttpServer(handleMcpHttpRequest)
  mcpHttpServer.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EADDRINUSE') {
      console.error(`Error: Port ${MCP_HTTP_PORT} is already in use. Another instance may be running.`)
      process.exit(1)
    }
    throw err
  })
  mcpHttpServer.listen(MCP_HTTP_PORT, '127.0.0.1', () => {
    console.error(`  MCP HTTP: http://localhost:${MCP_HTTP_PORT}/mcp`)
  })
}

// Start the transport servers per the CLI flags. (The stdio paths start the
// bridge themselves so they can wire the on-listening callback and the
// EADDRINUSE relay; the stdio proxy can also start them later via its
// in-process fallback.)
if (bridgeActive && !stdioActive) startBridgeServer()
if (httpActive) startMcpHttpServer()

// ---------------------------------------------------------------------------
// Start: STDIO MCP transport
//
// Two modes:
//  - `--stdio` (default): ensure a detached shared daemon (--http --bridge)
//    and proxy stdio JSON-RPC to its HTTP MCP endpoint. Multiple harnesses
//    share one daemon, which also serves the Office add-in. When the daemon
//    cannot start (Claude Desktop's sandboxed extension host kills detached
//    spawns), the wrapper falls back to in-process bridge mode — and when
//    even that hits EADDRINUSE (another session already owns the bridge),
//    it relays MCP to that bridge's /mcp endpoint.
//  - `--stdio --bridge`: in-process from the start; same EADDRINUSE relay
//    when a sibling session already owns the bridge. This is what the
//    Claude Desktop extension uses, which spawns one process per session.
// ---------------------------------------------------------------------------

function connectInProcessStdio(logLine: string): void {
  const stdioTransport = new StdioServerTransport()
  const stdioMcpServer = createMcpServer(
    () => 'stdio',
    () => 1,
  )
  stdioMcpServer.connect(stdioTransport).then(() => {
    console.error(logLine)
  })
}

if (enableStopDaemon) {
  stopDaemon().then((wasRunning) => {
    if (wasRunning) {
      console.error('office-live-mcp daemon stopped')
      process.exit(0)
    }
    console.error('No office-live-mcp daemon appears to be running')
    process.exit(1)
  })
} else if (stdioActive && !bridgeActive) {
  runStdioProxy({ localVersion: PKG_VERSION })
    .then(() => process.exit(0))
    .catch((err: unknown) => {
      // The shared daemon could not be started or reached. In sandboxed
      // hosts (Claude Desktop's extension runtime kills detached spawns) the
      // right move is in-process mode: this process becomes the bridge.
      console.error(
        `[stdio-proxy] Shared daemon unavailable (${err instanceof Error ? err.message : String(err)}). ` +
          'Falling back to in-process bridge mode.',
      )
      httpActive = true
      bridgeActive = true
      try {
        startMcpHttpServer()
        // MCP over stdio connects only once the bridge actually listens; on
        // EADDRINUSE the bridge's error handler relays to the existing owner.
        startBridgeServer(() => connectInProcessStdio('MCP STDIO transport running (in-process bridge fallback)'))
      } catch (startErr: unknown) {
        console.error(`MCP STDIO fallback failed: ${startErr instanceof Error ? startErr.message : String(startErr)}`)
        process.exit(1)
      }
    })
} else if (stdioActive) {
  try {
    startBridgeServer(() =>
      connectInProcessStdio('MCP STDIO transport running (legacy in-process mode, --bridge active)'),
    )
  } catch (startErr: unknown) {
    console.error(`MCP STDIO startup failed: ${startErr instanceof Error ? startErr.message : String(startErr)}`)
    process.exit(1)
  }
}

// ---------------------------------------------------------------------------
// Version check (non-blocking, fire-and-forget)
// ---------------------------------------------------------------------------

if (stdioActive && !bridgeActive && !enableStopDaemon) {
  // Proxy mode: the daemon owns the update check; the wrapper stays silent.
} else if (setupRequested || fixManifestsRequested) {
  // setup is a one-shot command; no update check or server summary.
} else {
  runVersionCheck(PKG_VERSION)
}

// ---------------------------------------------------------------------------
// Startup summary
// ---------------------------------------------------------------------------

const activeInterfaces = [
  stdioActive && 'STDIO',
  httpActive && `HTTP(:${MCP_HTTP_PORT})`,
  bridgeActive && `Bridge(:${BRIDGE_PORT})`,
]
  .filter(Boolean)
  .join(' + ')

if (enableStopDaemon || setupRequested || fixManifestsRequested) {
  // One-shot commands; no server summary applies.
} else if (stdioActive && !bridgeActive) {
  console.error('office-live-mcp started [STDIO proxy → shared daemon]')
} else {
  console.error(`office-live-mcp started [${activeInterfaces}]`)
  if (!bridgeActive) {
    console.error('  Note: Bridge not active. Tools requiring the add-in will return errors.')
  }
}
