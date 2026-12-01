// Manifest drift detection (read-only).
//
// The daemon's auto-repair (syncMacManifests at every start) rewrites the
// installed Office WEF manifests when they drift, but that write can fail
// silently when the daemon runs without Full Disk Access (TCC) — the exact
// outage seen twice (2026-11-25, 2026-12-01): /health said ok while every
// pane got "Add-in Error" because the manifest still pointed at a dead port.
//
// This module is the detection half: compare each installed WEF manifest
// against the content the daemon would serve (transport + full SourceLocation
// URL) and expose the result on /health and via the `olm_status` MCP tool.
//
// TCC reality (observed 2026-12-01): a detached daemon (spawned by a stdio
// wrapper or launchd, PPID 1) gets EPERM on BOTH read and write of the Office
// containers — TCC attributes it to launchd, which lacks Full Disk Access.
// Short-lived child processes of an FDA terminal keep the terminal's
// attribution and read fine, which is why `fix-manifests` works from the
// user's terminal while the daemon it diagnosed cannot even see the files.
// An unreadable manifest is therefore reported as its own status with the
// errno in the detail, never guessed.

import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { substituteManifestPort } from './manifest.ts'
import { MAC_APPS, manifestNameFor } from './setup.ts'

// Same resolution pattern as setup.ts: __dirname exists in the esbuild CJS
// bundle (dist/index.cjs), import.meta.url in the ESM source. Resolving the
// addin dir relative to this file keeps the check correct for the repo, the
// global npm install and the bundle alike.
const SCRIPT_DIR = typeof __dirname !== 'undefined' ? __dirname : dirname(fileURLToPath(import.meta.url))

export type ManifestHealthStatus = 'ok' | 'stale' | 'unreadable' | 'skipped' | 'missing-template'

export interface ManifestHealthEntry {
  app: string
  status: ManifestHealthStatus
  detail?: string
}

export interface ManifestHealthSummary {
  status: 'ok' | 'stale' | 'unreadable'
  staleApps: string[]
  unreadableApps: string[]
  missingTemplateApps: string[]
  entries: ManifestHealthEntry[]
  checkedAt?: string
}

/**
 * Compare every installed Office app's WEF manifest against the content the
 * daemon would serve right now (template + transport + port). Read-only:
 * unlike syncMacManifests this never writes, so it cannot be blocked by TCC
 * and is safe to run from the periodic self-test.
 */
export function checkMacManifestHealth(
  tls: boolean,
  port: number,
  dirs: { homeDir?: string; addinDir?: string } = {},
): ManifestHealthSummary {
  const home = dirs.homeDir ?? homedir()
  const addin = dirs.addinDir ?? resolve(SCRIPT_DIR, '..', 'addin')
  const defaultPort = tls ? 8791 : 8790
  const entries: ManifestHealthEntry[] = []

  for (const app of Object.values(MAC_APPS)) {
    const containerDir = resolve(home, `Library/Containers/${app.container}`)
    if (!existsSync(containerDir)) {
      entries.push({ app: app.label, status: 'skipped' })
      continue
    }
    const manifest = manifestNameFor(app.manifest, tls)
    const src = resolve(addin, manifest)
    let expected: string
    try {
      expected = substituteManifestPort(readFileSync(src, 'utf8'), defaultPort, port)
    } catch {
      // Template missing or unreadable (race, permissions) — a broken install,
      // not manifest drift; reported separately from stale.
      entries.push({ app: app.label, status: 'missing-template', detail: manifest })
      continue
    }
    const dest = resolve(containerDir, 'Data/Documents/wef/manifest.xml')

    let current: string
    try {
      current = readFileSync(dest, 'utf8')
    } catch (err: unknown) {
      const code = (err as { code?: string }).code ?? 'unknown'
      entries.push({ app: app.label, status: 'unreadable', detail: `read ${dest}: ${code}` })
      continue
    }
    entries.push(current === expected ? { app: app.label, status: 'ok' } : { app: app.label, status: 'stale' })
  }

  const staleApps = entries.filter((e) => e.status === 'stale').map((e) => e.app)
  const unreadableApps = entries.filter((e) => e.status === 'unreadable').map((e) => e.app)
  const missingTemplateApps = entries.filter((e) => e.status === 'missing-template').map((e) => e.app)
  const status =
    unreadableApps.length > 0
      ? 'unreadable'
      : staleApps.length > 0
        ? 'stale'
        : missingTemplateApps.length > 0
          ? 'stale'
          : 'ok'
  return { status, staleApps, unreadableApps, missingTemplateApps, entries }
}

// ---------------------------------------------------------------------------
// Shared state, updated by the daemon and read by the `olm_status` MCP tool
// ---------------------------------------------------------------------------

let manifestHealth: ManifestHealthSummary | null = null

export function getManifestHealth(): ManifestHealthSummary | null {
  return manifestHealth
}

export function setManifestHealth(summary: ManifestHealthSummary): void {
  manifestHealth = { ...summary, checkedAt: new Date().toISOString() }
}
