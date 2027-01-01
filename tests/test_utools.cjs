// Run with Node: node tests/test_utools.cjs
const assert = require('assert')
const fs = require('fs')
const os = require('os')
const path = require('path')
const { card, presentResult } = require('../utools_solidworks.cjs')

const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'sw-card-'))
const image = path.join(directory, 'board.png')
fs.writeFileSync(image, 'test')
const base = {
  status: 'success', strict: true, batch: true, title: 'Camera V1.2',
  snapshot: { geometry_source: 'visible_body_extreme_points', read_errors: [] },
  missing_views: [], combined_image: image,
  dimensions_mm: { X: 22.7230002, Y: 20.7150027, Z: 10.2747333 },
  mass_g: 0.965816, volume_mm3: 965.816433,
  mass_properties: { status: 'ok', api: 'IMassProperty2', scope: 'visible_bodies',
    include_hidden: false, mass_g: 0.965816, volume_mm3: 965.816433 },
}

;(async () => {
  try {
    const text = card(base)
    assert(text.includes('22.723000 x 20.715003 x 10.274733 mm'))
    assert(text.includes('预估质量: 0.965816 g'))
    assert(text.includes('边界体积: 965.816433 mm³'))

    const zero = card({ ...base, mass_g: 0, volume_mm3: 0,
      mass_properties: { ...base.mass_properties, mass_g: 0, volume_mm3: 0 } })
    assert(zero.includes('预估质量: 0 g'))
    assert(zero.includes('边界体积: 0 mm³'))

    for (const mass of [
      { ...base.mass_properties, status: 'unavailable', mass_g: null, volume_mm3: null },
      { ...base.mass_properties, scope: 'document_default' },
    ]) {
      const unknown = card({ ...base, mass_properties: mass })
      assert(unknown.includes('预估质量: 未确认'))
      assert(unknown.includes('边界体积: 未确认'))
    }

    assert.throws(() => card({ ...base, missing_views: ['Front'] }), /严格测量或九宫格不完整/)
    assert.throws(() => card({ ...base, combined_image: path.join(directory, 'missing.png') }),
      /严格测量或九宫格不完整/)

    // Normal path: open the finished picture with the system's default viewer.
    const calls = []
    const opened = await presentResult({
      shellOpenPath: async p => { calls.push(['open', p]); return '' },
      shellShowItemInFolder: p => { calls.push(['folder', p]); return true },
    }, image)
    assert.deepStrictEqual(opened, { mode: 'image', detail: '' })
    assert.deepStrictEqual(calls, [['open', image]])

    // Older uTools without shellOpenPath keeps the previous folder behavior.
    const legacyCalls = []
    const legacy = await presentResult({
      shellShowItemInFolder: p => { legacyCalls.push(p) },
    }, image)
    assert.strictEqual(legacy.mode, 'folder')
    assert.deepStrictEqual(legacyCalls, [image])

    // A viewer/open failure falls back to revealing the existing file.
    const fallback = await presentResult({
      shellOpenPath: async () => 'no associated application',
      shellShowItemInFolder: async () => true,
    }, image)
    assert.deepStrictEqual(fallback,
      { mode: 'folder', detail: 'no associated application' })

    const copiedOnly = await presentResult({
      shellOpenPath: async () => { throw new Error('open failed') },
      shellShowItemInFolder: () => false,
    }, image)
    assert.deepStrictEqual(copiedOnly, { mode: 'copied', detail: 'open failed' })
    console.log('uTools card and direct-open tests passed')
  } finally {
    fs.rmSync(directory, { recursive: true, force: true })
  }
})().catch(error => { console.error(error); process.exitCode = 1; })
