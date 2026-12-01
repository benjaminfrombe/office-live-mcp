import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { checkMacManifestHealth, setManifestHealth } from './manifest-drift.ts'

const TEMPLATE = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.0">
  <Id>00000000-0000-0000-0000-000000000000</Id>
  <SourceLocation DefaultValue="https://localhost:8791/taskpane.html"/>
</OfficeApp>
`

let home: string
let addin: string

beforeEach(() => {
  home = mkdtempSync(join(tmpdir(), 'olm-drift-'))
  addin = mkdtempSync(join(tmpdir(), 'olm-addin-'))
  for (const name of ['manifest-https.xml', 'manifest.word-https.xml', 'manifest.excel-https.xml']) {
    writeFileSync(join(addin, name), TEMPLATE)
  }
})

afterEach(() => {
  rmSync(home, { recursive: true, force: true })
  rmSync(addin, { recursive: true, force: true })
})

function wefPath(container: string): string {
  return join(home, 'Library/Containers', container, 'Data/Documents/wef')
}

describe('checkMacManifestHealth', () => {
  it('reports ok when every installed manifest matches the expected content', () => {
    for (const container of ['com.microsoft.Powerpoint', 'com.microsoft.Word', 'com.microsoft.Excel']) {
      mkdirSync(wefPath(container), { recursive: true })
      writeFileSync(join(wefPath(container), 'manifest.xml'), TEMPLATE)
    }
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: addin })
    expect(summary.status).toBe('ok')
    expect(summary.staleApps).toEqual([])
    expect(summary.unreadableApps).toEqual([])
  })

  it('reports stale when an installed manifest points at an old port', () => {
    mkdirSync(wefPath('com.microsoft.Powerpoint'), { recursive: true })
    writeFileSync(join(wefPath('com.microsoft.Powerpoint'), 'manifest.xml'), TEMPLATE.replaceAll('8791', '63136'))
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: addin })
    expect(summary.status).toBe('stale')
    expect(summary.staleApps).toEqual(['PowerPoint'])
  })

  it('reports unreadable when the installed manifest cannot be read', () => {
    mkdirSync(join(wefPath('com.microsoft.Excel'), 'manifest.xml'), { recursive: true })
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: addin })
    expect(summary.status).toBe('unreadable')
    expect(summary.unreadableApps).toEqual(['Excel'])
  })

  it('reports missing templates separately from stale drift', () => {
    for (const container of ['com.microsoft.Powerpoint', 'com.microsoft.Word', 'com.microsoft.Excel']) {
      mkdirSync(wefPath(container), { recursive: true })
    }
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: join(home, 'no-such-addin') })
    expect(summary.missingTemplateApps.length).toBe(3)
    expect(summary.staleApps).toEqual([])
    expect(summary.status).toBe('stale')
  })

  it('skips apps without an Office container and reports missing templates', () => {
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: addin })
    expect(summary.status).toBe('ok')
    expect(summary.entries.every((e) => e.status === 'skipped')).toBe(true)
  })

  it('compares the full SourceLocation URL, not just the port', () => {
    mkdirSync(wefPath('com.microsoft.Word'), { recursive: true })
    // Same port, wrong scheme: must count as stale.
    writeFileSync(join(wefPath('com.microsoft.Word'), 'manifest.xml'), TEMPLATE.replaceAll('https://', 'http://'))
    const summary = checkMacManifestHealth(true, 8791, { homeDir: home, addinDir: addin })
    expect(summary.status).toBe('stale')
    expect(summary.staleApps).toEqual(['Word'])
  })
})

describe('setManifestHealth', () => {
  it('stores the summary with a checkedAt timestamp', async () => {
    const { getManifestHealth } = await import('./manifest-drift.ts')
    setManifestHealth({
      status: 'stale',
      staleApps: ['Word'],
      unreadableApps: [],
      missingTemplateApps: [],
      entries: [],
    })
    const stored = getManifestHealth()
    expect(stored?.status).toBe('stale')
    expect(stored?.checkedAt).toBeTruthy()
  })
})
