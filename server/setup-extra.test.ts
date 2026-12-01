import { chmodSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { readDaemonEnvSimple, runningOfficeApps, syncMacManifests } from './setup.ts'

let dir: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'olm-setup-'))
})

afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

describe('readDaemonEnvSimple', () => {
  it('parses KEY=VALUE lines and ignores missing files', () => {
    writeFileSync(join(dir, 'daemon.env'), 'BRIDGE_TLS=1\nBRIDGE_PORT=8791\n# comment\nBADLINE\n\n')
    expect(readDaemonEnvSimple(join(dir, 'daemon.env'))).toEqual({ BRIDGE_TLS: '1', BRIDGE_PORT: '8791' })
    expect(readDaemonEnvSimple(join(dir, 'missing.env'))).toEqual({})
  })
})

describe('runningOfficeApps', () => {
  it('matches only the app bundle binary path', () => {
    const seen: Array<{ file: string; args: readonly string[] }> = []
    const runner = (file: string, args: readonly string[]) => {
      seen.push({ file, args })
      // Exit 0 for PowerPoint (running), throw for the others (not running).
      if (String(args[1]).includes('PowerPoint')) return Buffer.from('123\n')
      throw new Error('no match')
    }
    expect(runningOfficeApps(runner)).toEqual(['PowerPoint'])
    expect(seen.every((s) => String(s.args[1]).startsWith('/MacOS/Microsoft '))).toBe(true)
  })
})

describe('syncMacManifests', () => {
  it('reports error with a TCC hint when the write is blocked', () => {
    const addin = mkdtempSync(join(tmpdir(), 'olm-addin-'))
    const home = mkdtempSync(join(tmpdir(), 'olm-home-'))
    for (const name of ['manifest-https.xml', 'manifest.word-https.xml', 'manifest.excel-https.xml']) {
      writeFileSync(join(addin, name), '<OfficeApp/>')
    }
    for (const container of ['com.microsoft.Powerpoint', 'com.microsoft.Word', 'com.microsoft.Excel']) {
      const wef = join(home, 'Library/Containers', container, 'Data/Documents/wef')
      mkdirSync(wef, { recursive: true })
      // Read-only directory => EACCES on write, the same shape a TCC block gives.
      chmodSync(wef, 0o555)
    }
    const results = syncMacManifests(true, 8791, { homeDir: home, addinDir: addin })
    expect(results.every((r) => r.action === 'error')).toBe(true)
    expect(results[0].detail).toContain('TCC')
  })
})
