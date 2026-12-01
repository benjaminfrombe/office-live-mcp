#!/usr/bin/env node
// Advisory postinstall drift check (macOS only).
//
// `npm update` without a fresh `setup` can leave the installed Office WEF
// manifests pointing at an old port/scheme while the daemon serves a new one.
// The daemon's auto-repair fixes that when it can write (Full Disk Access),
// but under TCC it fails silently. This script only WARNS — it never writes
// and never fails the install. Fix command: npx office-live-mcp fix-manifests
// (quit the Office apps first). Skipped in CI and on non-macOS.
'use strict'

const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')

function main() {
  try {
    if (process.env.CI || process.platform !== 'darwin') return
    const home = os.homedir()
    const daemonEnv = {}
    try {
      for (const line of fs.readFileSync(path.join(home, '.office-live-mcp', 'daemon.env'), 'utf8').split('\n')) {
        const m = /^([A-Z0-9_]+)=(.*)$/.exec(line.trim())
        if (m) daemonEnv[m[1]] = m[2]
      }
    } catch {
      return // no daemon installed yet — nothing to check
    }
    const tls = daemonEnv.BRIDGE_TLS === '1'
    const port = Number(daemonEnv.BRIDGE_PORT) || (tls ? 8791 : 8790)
    const expectedOrigin = `${tls ? 'https' : 'http'}://localhost:${port}`

    const apps = [
      ['PowerPoint', 'com.microsoft.Powerpoint'],
      ['Word', 'com.microsoft.Word'],
      ['Excel', 'com.microsoft.Excel'],
    ]
    const stale = []
    for (const [label, container] of apps) {
      let manifest
      try {
        manifest = fs.readFileSync(
          path.join(home, 'Library/Containers', container, 'Data/Documents/wef/manifest.xml'),
          'utf8',
        )
      } catch {
        continue // not installed, or unreadable — the daemon reports that
      }
      const urls = [...manifest.matchAll(/DefaultValue="(https?:\/\/[^"]+)"/g)].map((m) => m[1])
      if (urls.length > 0 && urls.every((u) => !u.startsWith(expectedOrigin))) stale.push(label)
    }
    if (stale.length > 0) {
      console.warn(
        `\n[office-live-mcp] WARNING: the Office add-in manifests for ${stale.join(', ')} ` +
          `do not point at ${expectedOrigin}. The taskpane will fail with "can't load the add-in".\n` +
          '  Fix: quit all Office apps (Cmd+Q), then run: npx office-live-mcp fix-manifests\n',
      )
    }
  } catch {
    // Advisory only: never break the install.
  }
}

main()
