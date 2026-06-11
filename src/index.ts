/**
 * Zero-dependency XLSX (OOXML SpreadsheetML) writer.
 *
 * Replaces the small subset of exceljs the app actually used: multiple sheets,
 * per-column header/width/number-format, string/number/Date cells, and per-row
 * font styling (bold header). A .xlsx file is just a ZIP of XML parts; ZIP and
 * DEFLATE are produced with Node's built-in `zlib` — no external packages.
 *
 * Dates are converted to Excel serial numbers using UTC components, so output is
 * timezone-independent (avoids the off-by-one local-tz drift exceljs has by default).
 */
import zlib from 'node:zlib'

// --- public types ---------------------------------------------------------

export interface ColumnStyle {
  /** Excel number-format code, e.g. "0.00", "yyyy-mm-dd", "#,##0". */
  numFmt?: string
}

export interface Column {
  /** Header cell text shown in row 1. */
  header: string
  /** Key used to look up this column's value in each row object. */
  key: string
  /** Column width in Excel character units (default 10). */
  width?: number
  style?: ColumnStyle
}

export interface RowFont {
  bold?: boolean
  size?: number
}

export interface RowStyle {
  /** 1-based row index. Row 1 is the header row. */
  row: number
  font?: RowFont
}

export type CellValue = string | number | boolean | Date | null | undefined

export interface Sheet {
  name: string
  columns: Column[]
  /** Each row is an object keyed by column `key`. */
  rows: Array<Record<string, CellValue>>
  /** Optional per-row font overrides (1-based; row 1 = header). */
  rowStyles?: RowStyle[]
}

export interface BuildXlsxOptions {
  /** Document author metadata (default "zero-dep-xlsx"). */
  creator?: string
  /** Creation timestamp metadata (default: now). */
  created?: Date
  sheets: Sheet[]
}

// --- internals ------------------------------------------------------------

const SPREADSHEETML_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const EXCEL_EPOCH = Date.UTC(1899, 11, 30) // 1899-12-30; accounts for Excel's 1900 leap-year bug

// --- XML escaping ---------------------------------------------------------

// strip XML-illegal control chars
// eslint-disable-next-line no-control-regex
const stripCtrl = (s: string): string => s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')

function escapeText(s: unknown): string {
  return stripCtrl(String(s)).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function escapeAttr(s: unknown): string {
  return escapeText(s).replace(/"/g, '&quot;')
}

// --- helpers --------------------------------------------------------------

function colLetter(index: number): string {
  let n = index + 1
  let s = ''
  while (n > 0) {
    const m = (n - 1) % 26
    s = String.fromCharCode(65 + m) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

function dateToSerial(d: Date): number {
  return (d.getTime() - EXCEL_EPOCH) / 86400000
}

// --- style registry (dedupes fonts / number formats / cell formats) -------

interface CellXf {
  fontId: number
  numFmtId: number
}

class StyleRegistry {
  numFmts = new Map<string, number>() // formatCode -> numFmtId (custom ids start at 164)
  fonts: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>'] // index 0 = default
  fontKeys = new Map<string, number>()
  cellXfs: CellXf[] = [{ fontId: 0, numFmtId: 0 }] // index 0 = default
  xfKeys = new Map<string, number>([['0:0', 0]])

  numFmtId(code?: string): number {
    if (!code) return 0
    const existing = this.numFmts.get(code)
    if (existing !== undefined) return existing
    const id = 164 + this.numFmts.size
    this.numFmts.set(code, id)
    return id
  }

  fontId(font?: RowFont): number {
    if (!font) return 0
    const size = font.size || 11
    const key = `${font.bold ? 1 : 0}:${size}`
    const existing = this.fontKeys.get(key)
    if (existing !== undefined) return existing
    const parts: string[] = []
    if (font.bold) parts.push('<b/>')
    parts.push(`<sz val="${size}"/>`, '<name val="Calibri"/>')
    const idx = this.fonts.length
    this.fonts.push(`<font>${parts.join('')}</font>`)
    this.fontKeys.set(key, idx)
    return idx
  }

  xfId(fontId: number, numFmtId: number): number {
    const key = `${fontId}:${numFmtId}`
    const existing = this.xfKeys.get(key)
    if (existing !== undefined) return existing
    const idx = this.cellXfs.length
    this.cellXfs.push({ fontId, numFmtId })
    this.xfKeys.set(key, idx)
    return idx
  }

  toXml(): string {
    const numFmtsXml = this.numFmts.size
      ? `<numFmts count="${this.numFmts.size}">${[...this.numFmts]
          .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`)
          .join('')}</numFmts>`
      : ''
    const fontsXml = `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>`
    const fillsXml =
      '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill></fills>'
    const bordersXml =
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    const cellStyleXfsXml =
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    const cellXfsXml = `<cellXfs count="${this.cellXfs.length}">${this.cellXfs
      .map(
        (xf) =>
          `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="0" borderId="0" xfId="0"` +
          `${xf.numFmtId ? ' applyNumberFormat="1"' : ''}${xf.fontId ? ' applyFont="1"' : ''}/>`
      )
      .join('')}</cellXfs>`
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      `<styleSheet xmlns="${SPREADSHEETML_NS}">` +
      numFmtsXml +
      fontsXml +
      fillsXml +
      bordersXml +
      cellStyleXfsXml +
      cellXfsXml +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>'
    )
  }
}

// --- cell + sheet rendering ----------------------------------------------

function cellXml(ref: string, xf: number, value: CellValue): string {
  const s = xf ? ` s="${xf}"` : ''
  if (value === null || value === undefined || value === '') {
    return `<c r="${ref}"${s}/>`
  }
  if (value instanceof Date) {
    return Number.isNaN(value.getTime())
      ? `<c r="${ref}"${s}/>`
      : `<c r="${ref}"${s}><v>${dateToSerial(value)}</v></c>`
  }
  if (typeof value === 'number') {
    return Number.isFinite(value)
      ? `<c r="${ref}"${s}><v>${value}</v></c>`
      : `<c r="${ref}"${s} t="inlineStr"><is><t>${escapeText(value)}</t></is></c>`
  }
  if (typeof value === 'boolean') {
    return `<c r="${ref}"${s} t="b"><v>${value ? 1 : 0}</v></c>`
  }
  return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${escapeText(value)}</t></is></c>`
}

function buildSheetXml(sheet: Sheet, styles: StyleRegistry): string {
  const cols = sheet.columns || []
  const colsXml = cols.length
    ? `<cols>${cols
        .map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width || 10}" customWidth="1"/>`)
        .join('')}</cols>`
    : ''

  const colNumFmtIds = cols.map((c) => styles.numFmtId(c.style?.numFmt))
  const rowStyleFonts = new Map<number, RowFont | undefined>(
    (sheet.rowStyles || []).map((s) => [s.row, s.font])
  )

  const rowsXml: string[] = []

  // Header row (row 1) built from column headers.
  const headerFontId = styles.fontId(rowStyleFonts.get(1))
  const headerXf = styles.xfId(headerFontId, 0)
  const headerCells = cols
    .map((c, ci) => cellXml(`${colLetter(ci)}1`, headerXf, c.header ?? ''))
    .join('')
  rowsXml.push(`<row r="1">${headerCells}</row>`)

  // Data rows start at row 2.
  ;(sheet.rows || []).forEach((rowObj, ri) => {
    const r = ri + 2
    const fontId = styles.fontId(rowStyleFonts.get(r))
    const cells = cols
      .map((c, ci) => cellXml(`${colLetter(ci)}${r}`, styles.xfId(fontId, colNumFmtIds[ci]), rowObj[c.key]))
      .join('')
    rowsXml.push(`<row r="${r}">${cells}</row>`)
  })

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<worksheet xmlns="${SPREADSHEETML_NS}">` +
    colsXml +
    `<sheetData>${rowsXml.join('')}</sheetData>` +
    '</worksheet>'
  )
}

// --- package parts --------------------------------------------------------

function contentTypesXml(sheetCount: number): string {
  const overrides = ['<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>']
  for (let i = 1; i <= sheetCount; i++) {
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
  }
  overrides.push(
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
  )
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides.join('') +
    '</Types>'
  )
}

function rootRelsXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '</Relationships>'
  )
}

function workbookXml(sheets: Sheet[]): string {
  const sheetTags = sheets
    .map((s, i) => `<sheet name="${escapeAttr(s.name || `Sheet${i + 1}`)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<workbook xmlns="${SPREADSHEETML_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets>${sheetTags}</sheets>` +
    '</workbook>'
  )
}

function workbookRelsXml(sheetCount: number): string {
  const rels: string[] = []
  for (let i = 1; i <= sheetCount; i++) {
    rels.push(
      `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i}.xml"/>`
    )
  }
  rels.push(
    `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  )
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    rels.join('') +
    '</Relationships>'
  )
}

function corePropsXml(creator: string, created: Date): string {
  const iso = (created instanceof Date && !Number.isNaN(created.getTime()) ? created : new Date()).toISOString()
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:creator>${escapeText(creator)}</dc:creator>` +
    `<cp:lastModifiedBy>${escapeText(creator)}</cp:lastModifiedBy>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${iso}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${iso}</dcterms:modified>` +
    '</cp:coreProperties>'
  )
}

// --- ZIP (store + DEFLATE via zlib) ---------------------------------------

let CRC_TABLE: Int32Array | undefined
function buildCrcTable(): Int32Array {
  const table = new Int32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c
  }
  return table
}

function crc32(buf: Buffer): number {
  const table = (CRC_TABLE ??= buildCrcTable())
  let crc = -1
  for (let i = 0; i < buf.length; i++) crc = (crc >>> 8) ^ table[(crc ^ buf[i]) & 0xff]
  return (crc ^ -1) >>> 0
}

interface ZipEntry {
  name: string
  data: Buffer
}

function zip(files: ZipEntry[]): Buffer {
  const localParts: Buffer[] = []
  const centralParts: Buffer[] = []
  let offset = 0

  for (const f of files) {
    const nameBuf = Buffer.from(f.name, 'utf8')
    const data = f.data
    const crc = crc32(data)
    const compressed = zlib.deflateRawSync(data)
    const method = 8 // DEFLATE

    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4) // version needed
    local.writeUInt16LE(0, 6) // flags
    local.writeUInt16LE(method, 8)
    local.writeUInt16LE(0, 10) // mod time
    local.writeUInt16LE(0, 12) // mod date
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(compressed.length, 18)
    local.writeUInt32LE(data.length, 22)
    local.writeUInt16LE(nameBuf.length, 26)
    local.writeUInt16LE(0, 28) // extra length
    localParts.push(local, nameBuf, compressed)

    const central = Buffer.alloc(46)
    central.writeUInt32LE(0x02014b50, 0)
    central.writeUInt16LE(20, 4) // version made by
    central.writeUInt16LE(20, 6) // version needed
    central.writeUInt16LE(0, 8) // flags
    central.writeUInt16LE(method, 10)
    central.writeUInt16LE(0, 12) // mod time
    central.writeUInt16LE(0, 14) // mod date
    central.writeUInt32LE(crc, 16)
    central.writeUInt32LE(compressed.length, 20)
    central.writeUInt32LE(data.length, 24)
    central.writeUInt16LE(nameBuf.length, 28)
    central.writeUInt16LE(0, 30) // extra length
    central.writeUInt16LE(0, 32) // comment length
    central.writeUInt16LE(0, 34) // disk number
    central.writeUInt16LE(0, 36) // internal attrs
    central.writeUInt32LE(0, 38) // external attrs
    central.writeUInt32LE(offset, 42)
    centralParts.push(central, nameBuf)

    offset += local.length + nameBuf.length + compressed.length
  }

  const centralBuf = Buffer.concat(centralParts)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(0, 4) // disk number
  end.writeUInt16LE(0, 6) // central dir start disk
  end.writeUInt16LE(files.length, 8)
  end.writeUInt16LE(files.length, 10)
  end.writeUInt32LE(centralBuf.length, 12)
  end.writeUInt32LE(offset, 16)
  end.writeUInt16LE(0, 20) // comment length

  return Buffer.concat([...localParts, centralBuf, end])
}

// --- public API -----------------------------------------------------------

/** Build a .xlsx workbook and return its bytes as a Buffer. */
export function buildXlsx({ creator = 'zero-dep-xlsx', created = new Date(), sheets = [] }: BuildXlsxOptions): Buffer {
  if (!Array.isArray(sheets) || sheets.length === 0) {
    throw new Error('buildXlsx requires at least one sheet')
  }

  const styles = new StyleRegistry()
  // Render sheets first so the style registry is fully populated before styles.xml.
  const sheetXmls = sheets.map((sheet) => buildSheetXml(sheet, styles))

  const parts = [
    { name: '[Content_Types].xml', data: contentTypesXml(sheets.length) },
    { name: '_rels/.rels', data: rootRelsXml() },
    { name: 'docProps/core.xml', data: corePropsXml(creator, created) },
    { name: 'xl/workbook.xml', data: workbookXml(sheets) },
    { name: 'xl/_rels/workbook.xml.rels', data: workbookRelsXml(sheets.length) },
    { name: 'xl/styles.xml', data: styles.toXml() }
  ]
  sheetXmls.forEach((xml, i) => parts.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: xml }))

  return zip(parts.map((p) => ({ name: p.name, data: Buffer.from(p.data, 'utf8') })))
}

export default { buildXlsx }
