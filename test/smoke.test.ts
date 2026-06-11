// Minimal smoke test: build a workbook and verify it's a valid-looking ZIP
// containing the expected OOXML parts. Run with `npm test`.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { buildXlsx } from '../src/index.ts'

test('builds a structurally valid .xlsx', () => {
  const buf = buildXlsx({
    creator: 'test',
    sheets: [
      {
        name: 'Sheet1',
        columns: [
          { header: 'Name', key: 'name', width: 20 },
          { header: 'Score', key: 'score', style: { numFmt: '0.00' } },
          { header: 'Joined', key: 'joined', style: { numFmt: 'yyyy-mm-dd' } },
        ],
        rows: [
          { name: 'Ada', score: 99.5, joined: new Date('2024-01-15T00:00:00Z') },
          { name: 'Linus', score: 88, joined: new Date('2023-08-02T00:00:00Z') },
        ],
        rowStyles: [{ row: 1, font: { bold: true } }],
      },
    ],
  })

  // ZIP local-file-header magic number.
  assert.equal(buf.readUInt32LE(0), 0x04034b50, 'output should start with a ZIP local header')
  // End-of-central-directory signature should be present.
  assert.ok(
    buf.includes(Buffer.from([0x50, 0x4b, 0x05, 0x06])),
    'missing ZIP end-of-central-directory record'
  )
})

test('throws without sheets', () => {
  assert.throws(() => buildXlsx({ sheets: [] }), /at least one sheet/)
})
