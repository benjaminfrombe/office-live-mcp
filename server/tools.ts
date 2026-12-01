import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import type { ConnectionPool } from './bridge.ts'
import { getManifestHealth } from './manifest-drift.ts'
import { withTool } from './tool-helpers.ts'
import { registerChartTools } from './tools/charts.ts'
import { registerDocumentTools } from './tools/documents.ts'
import { registerExcelTools } from './tools/excel.ts'
import { registerExecTools } from './tools/exec.ts'
import { registerGeometryTools } from './tools/geometry.ts'
import { registerInspectTools } from './tools/inspect.ts'
import { registerMediaTools } from './tools/media.ts'
import { registerNotesTools } from './tools/notes.ts'
import { registerSlideTools } from './tools/slides.ts'
import { registerTextTools } from './tools/text.ts'
import { registerWordTools } from './tools/word.ts'
import { registerXmlTools } from './tools/xml.ts'

export type { FormatShapeSpec } from './tools/shared.ts'
// Re-exports for external importers (server/index.ts, tools.test.ts) and the
// grouped tool modules. The actual definitions live in ./tools/shared.ts.
export {
  buildFormatShapeOps,
  buildInsertOptions,
  clearSessionWarnings,
  getConcurrentWarning,
  globToRegExp,
  localCopyCache,
  parseSlideRange,
  themeCache,
} from './tools/shared.ts'

// ---------------------------------------------------------------------------
// Tool registration — thin aggregator over the grouped modules in ./tools/.
// ---------------------------------------------------------------------------

export function registerTools(
  server: McpServer,
  pool: ConnectionPool,
  getSessionId: () => string | undefined,
  getActiveSessionCount: () => number,
): void {
  registerInspectTools(server, pool, getSessionId, getActiveSessionCount)
  registerDocumentTools(server, pool, getSessionId, getActiveSessionCount)
  registerGeometryTools(server, pool, getSessionId, getActiveSessionCount)
  registerSlideTools(server, pool, getSessionId, getActiveSessionCount)
  registerTextTools(server, pool, getSessionId, getActiveSessionCount)
  registerXmlTools(server, pool, getSessionId, getActiveSessionCount)
  registerNotesTools(server, pool, getSessionId, getActiveSessionCount)
  registerChartTools(server, pool, getSessionId, getActiveSessionCount)
  registerMediaTools(server, pool, getSessionId, getActiveSessionCount)
  registerExecTools(server, pool, getSessionId, getActiveSessionCount)
  registerWordTools(server, pool, getSessionId, getActiveSessionCount)
  registerExcelTools(server, pool, getSessionId, getActiveSessionCount)
  registerStatusTool(server, pool, getSessionId, getActiveSessionCount)
}

/**
 * Server-side status tool. This is the signal channel that still works when
 * the taskpane itself cannot load (stale WEF manifest => "can't load the
 * add-in"): the agent calls it, sees the drift, and can tell the user the
 * exact fix instead of misdiagnosing it as a network problem.
 */
function registerStatusTool(
  server: McpServer,
  pool: ConnectionPool,
  getSessionId: () => string | undefined,
  getActiveSessionCount: () => number,
): void {
  server.tool(
    'olm_status',
    'Server-side status: connected documents, MCP sessions, and macOS add-in manifest health. If manifest health is stale or unreadable, the taskpane fails with "can\'t load the add-in" (looks like a network error but is not); follow the included fix instructions before blaming connectivity.',
    withTool(async () => {
      const health = getManifestHealth()
      const documents = []
      for (const [id, conn] of pool.entries()) {
        documents.push({ id, filePath: conn.filePath, ready: conn.ready })
      }
      const fixHint =
        health && health.status !== 'ok'
          ? {
              problem: `Installed Office add-in manifests are ${health.status} (${[...health.staleApps, ...health.missingTemplateApps, ...health.unreadableApps].join(', ')}); the taskpane cannot load.`,
              fix:
                health.status === 'unreadable'
                  ? 'The manifests could not be READ: this usually means the daemon process lacks Full Disk Access (macOS TCC), not that the manifests are wrong. Grant Full Disk Access to the terminal/launchd node binary, or run the drift check from a terminal that has it. If the manifests are actually stale: quit all Office apps (Cmd+Q), then run: npx office-live-mcp fix-manifests.'
                  : 'Quit all Office apps completely (Cmd+Q), then run: npx office-live-mcp fix-manifests. After the fix, fully quit and reopen the app once more (the webview may have cached the error page).',
            }
          : undefined
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(
              {
                sessionId: getSessionId() ?? null,
                activeSessions: getActiveSessionCount(),
                documents,
                manifestHealth: health
                  ? {
                      status: health.status,
                      staleApps: health.staleApps,
                      unreadableApps: health.unreadableApps,
                      checkedAt: health.checkedAt ?? null,
                    }
                  : 'unknown (non-macOS or not yet checked)',
                ...(fixHint ? { fix: fixHint } : {}),
              },
              null,
              2,
            ),
          },
        ],
      }
    }),
  )
}
