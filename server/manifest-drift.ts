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
// Read access is not TCC-gated for these container subpaths in practice, but
// an unreadable manifest is reported as its own status rather than guessed.

import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { resolve } from 'node:path'
import { substituteManifestPort } from './manifest.ts'
import { MAC_APPS, manifestNameFor } from './setup.ts'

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
  const addin = dirs.addinDir ?? resolve(import.meta.dirname ?? '.', '..', 'addin')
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
    if (!existsSync(src)) {
      entries.push({ app: app.label, status: 'missing-template', detail: manifest })
      continue
    }
    const expected = substituteManifestPort(readFileSync(src, 'utf8'), defaultPort, port)
    const dest = resolve(containerDir, 'Data/Documents/wef/manifest.xml')

    let current: string
    try {
      current = readFileSync(dest, 'utf8')
    } catch {
      entries.push({ app: app.label, status: 'unreadable' })
      continue
    }
    entries.push(current === expected ? { app: app.label, status: 'ok' } : { app: app.label, status: 'stale' })
  }

  const staleApps = entries.filter((e) => e.status === 'stale' || e.status === 'missing-template').map((e) => e.app)
  const unreadableApps = entries.filter((e) => e.status === 'unreadable').map((e) => e.app)
  const status = unreadableApps.length > 0 ? 'unreadable' : staleApps.length > 0 ? 'stale' : 'ok'
  return { status, staleApps, unreadableApps, entries }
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
