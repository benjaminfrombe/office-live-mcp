// Global vitest setup: isolate HOME for the entire test run.
//
// Defense in depth for the 2026-11/12 "Add-in Error" outages: any test that
// spawns a bridge (or otherwise touches os.homedir()) must never reach the
// developer's real Office WEF manifests under ~/Library/Containers. The
// per-spawn HOME isolation in spawnBridge (server/index.test.ts) stays as the
// explicit second belt; this makes the whole run safe even when a future test
// spawns a bridge without it. os.homedir() follows HOME on POSIX, so tests
// that legitimately need the REAL home (e.g. the WEF fingerprint assertion)
// read process.env.OLM_REAL_HOME instead.
import { mkdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { resolve } from 'node:path'

if (!process.env.OLM_REAL_HOME) {
  process.env.OLM_REAL_HOME = process.env.HOME ?? process.env.USERPROFILE ?? ''
  const fakeHome = resolve(tmpdir(), `olm-vitest-home-${process.pid}`)
  mkdirSync(fakeHome, { recursive: true })
  process.env.HOME = fakeHome
  if (process.platform === 'win32') process.env.USERPROFILE = fakeHome
}
