// Test fixture builders: minimal ZIP/PPTX and OLE/PPT byte streams.
import zlib from 'node:zlib'

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1)
    table[n] = c >>> 0
  }
  return table
})()

export function crc32(buf) {
  let c = 0xffffffff
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

/** entries: [{ name, data: Buffer|string, store?: boolean }] */
export function buildZip(entries) {
  const locals = []
  const centrals = []
  let offset = 0
  for (const entry of entries) {
    const name = Buffer.from(entry.name, 'utf8')
    const data = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data, 'utf8')
    const crc = crc32(data)
    const method = entry.store ? 0 : 8
    const body = method === 0 ? data : zlib.deflateRawSync(data)
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0x0800, 6) // UTF-8 names
    local.writeUInt16LE(method, 8)
    local.writeUInt16LE(0, 10)
    local.writeUInt16LE(0, 12)
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(body.length, 18)
    local.writeUInt32LE(data.length, 22)
    local.writeUInt16LE(name.length, 26)
    local.writeUInt16LE(0, 28)
    locals.push(local, name, body)

    const central = Buffer.alloc(46)
    central.writeUInt32LE(0x02014b50, 0)
    central.writeUInt16LE(0x031e, 4)
    central.writeUInt16LE(20, 6)
    central.writeUInt16LE(0x0800, 8)
    central.writeUInt16LE(method, 10)
    central.writeUInt16LE(0, 12)
    central.writeUInt16LE(0, 14)
    central.writeUInt32LE(crc, 16)
    central.writeUInt32LE(body.length, 20)
    central.writeUInt32LE(data.length, 24)
    central.writeUInt16LE(name.length, 28)
    central.writeUInt16LE(0, 30)
    central.writeUInt16LE(0, 32)
    central.writeUInt16LE(0, 34)
    central.writeUInt16LE(0, 36)
    central.writeUInt32LE(0, 38)
    central.writeUInt32LE(offset, 42)
    centrals.push(central, name)
    offset += local.length + name.length + body.length
  }
  const centralBuf = Buffer.concat(centrals)
  const eocd = Buffer.alloc(22)
  eocd.writeUInt32LE(0x06054b50, 0)
  eocd.writeUInt16LE(0, 4)
  eocd.writeUInt16LE(0, 6)
  eocd.writeUInt16LE(entries.length, 8)
  eocd.writeUInt16LE(entries.length, 10)
  eocd.writeUInt32LE(centralBuf.length, 12)
  eocd.writeUInt32LE(offset, 16)
  eocd.writeUInt16LE(0, 20)
  return Buffer.concat([...locals, centralBuf, eocd])
}

function slideXml(paragraphs) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    + '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
    + '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Test"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>'
    + '<p:txBody><a:bodyPr/><a:lstStyle/>'
    + paragraphs.map(text => `<a:p><a:r><a:rPr lang="zh-CN"/><a:t>${text}</a:t></a:r></a:p>`).join('')
    + '</p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
}

export function buildPptx(overrides = {}) {
  const entries = overrides.entries || [
    { name: '[Content_Types].xml', data: '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>', store: true },
    {
      name: 'ppt/presentation.xml',
      store: true,
      data: '<?xml version="1.0" encoding="UTF-8"?>'
        + '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + '<p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId1"/></p:sldIdLst></p:presentation>',
    },
    {
      name: 'ppt/_rels/presentation.xml.rels',
      data: '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
        + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
        + '</Relationships>',
    },
    { name: 'ppt/slides/slide1.xml', data: slideXml(['第一页：集合与映射', '集合 &amp; 映射 &#x4E2D;', '集合中的元素具有互异性']) },
    { name: 'ppt/slides/slide2.xml', data: slideXml(['第二页：极限', 'lim_{x→0} sin(x)/x = 1', '数列极限 &lt; 函数极限']) },
    {
      name: 'ppt/slides/_rels/slide1.xml.rels',
      data: '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>'
        + '</Relationships>',
    },
    { name: 'ppt/notesSlides/notesSlide1.xml', data: slideXml(['备注：重点掌握互异性。', '考试常考集合的表示法。']) },
    // A slide not referenced by presentation.xml must not be included.
    { name: 'ppt/slides/slide99.xml', data: slideXml(['无关幻灯片，不应出现']) },
  ]
  return buildZip(entries)
}

export function buildImageOnlyPptx() {
  return buildZip([
    { name: 'ppt/slides/slide1.xml', data: '<p:sld xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree><p:pic/></p:spTree></p:cSld></p:sld>' },
  ])
}

// ---------------------------------------------------------------------------
// Legacy PPT fixture: a valid OLE container holding a "PowerPoint Document"
// stream with Document/Slide containers and text atoms.
// ---------------------------------------------------------------------------

function pptRecord(ver, type, payload) {
  const header = Buffer.alloc(8)
  header.writeUInt16LE(ver & 0x0f, 0)
  header.writeUInt16LE(type, 2)
  header.writeUInt32LE(payload.length, 4)
  return Buffer.concat([header, payload])
}

function buildPptStream() {
  const firstSlide = pptRecord(0x0f, 0x03ee, Buffer.concat([
    pptRecord(0x00, 0x0fa0, Buffer.from('第一页 算法复杂度', 'utf16le')),
    // GBK bytes for "中文", then ASCII.
    pptRecord(0x00, 0x0fa8, Buffer.concat([Buffer.from([0xd6, 0xd0, 0xce, 0xc4]), Buffer.from(' Time O(n)', 'ascii')])),
  ]))
  const secondSlide = pptRecord(0x0f, 0x03ee, pptRecord(0x00, 0x0fa0, Buffer.from('第二页 递推关系', 'utf16le')))
  const children = Buffer.concat([firstSlide, secondSlide])
  // Pad the stream to at least the 4096-byte mini-stream cutoff so it lives in regular sectors.
  const target = Math.max(4096, Math.ceil((8 + children.length + 8) / 512) * 512)
  const padLen = target - 8 - children.length - 8
  const pad = pptRecord(0x00, 0x0000, Buffer.alloc(padLen))
  return pptRecord(0x0f, 0x03e8, Buffer.concat([children, pad]))
}

function directoryEntry(name, type, startSector, size, child = 0xffffffff) {
  const entry = Buffer.alloc(128)
  const nameBuf = Buffer.from(name + '\u0000', 'utf16le')
  nameBuf.copy(entry, 0)
  entry.writeUInt16LE(nameBuf.length, 0x40)
  entry[0x42] = type
  entry[0x43] = 1 // black
  entry.writeUInt32LE(0xffffffff, 0x44)
  entry.writeUInt32LE(0xffffffff, 0x48)
  entry.writeUInt32LE(child, 0x4c)
  entry.writeUInt32LE(startSector, 0x74)
  entry.writeUInt32LE(size >>> 0, 0x78)
  entry.writeUInt32LE(Math.floor(size / 0x100000000), 0x7c)
  return entry
}

/** Build an OLE Compound File with one regular (>= 4096 byte) "PowerPoint Document" stream. */
export function buildPpt() {
  const stream = buildPptStream()
  if (stream.length < 4096 || stream.length % 512 !== 0) throw new Error('fixture stream must be sector aligned and >= 4096')
  const streamSectors = stream.length / 512
  const totalSectors = 2 + streamSectors
  const fileSectors = 1 + totalSectors // sector 0 = FAT, 1 = directory, 2.. = stream
  const out = Buffer.alloc(512 + fileSectors * 512)
  // Header
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(out, 0)
  out.writeUInt16LE(0x003e, 0x18)
  out.writeUInt16LE(3, 0x1a)
  out.writeUInt16LE(0xfffe, 0x1c)
  out.writeUInt16LE(9, 0x1e)
  out.writeUInt16LE(6, 0x20)
  out.writeUInt32LE(0, 0x28)
  out.writeUInt32LE(1, 0x2c)
  out.writeUInt32LE(1, 0x30)
  out.writeUInt32LE(0, 0x34)
  out.writeUInt32LE(4096, 0x38)
  out.writeUInt32LE(0xfffffffe, 0x3c)
  out.writeUInt32LE(0, 0x40)
  out.writeUInt32LE(0xfffffffe, 0x44)
  out.writeUInt32LE(0, 0x48)
  for (let i = 0; i < 109; i++) out.writeUInt32LE(i === 0 ? 0 : 0xffffffff, 0x4c + i * 4)

  // FAT sector at (0+1)*512 = 512
  const fatOff = 512
  for (let i = 0; i < 128; i++) out.writeUInt32LE(0xffffffff, fatOff + i * 4)
  out.writeUInt32LE(0xfffffffd, fatOff + 0 * 4) // sector 0: FATSECT
  out.writeUInt32LE(0xfffffffe, fatOff + 1 * 4) // sector 1: directory end
  for (let i = 0; i < streamSectors; i++) {
    const sector = 2 + i
    out.writeUInt32LE(i === streamSectors - 1 ? 0xfffffffe : sector + 1, fatOff + sector * 4)
  }

  // Directory sector at (1+1)*512 = 1024
  const dirOff = 1024
  directoryEntry('Root Entry', 5, 0xfffffffe, 0, 1).copy(out, dirOff)
  directoryEntry('PowerPoint Document', 2, 2, stream.length).copy(out, dirOff + 128)

  // Stream sectors start at (2+1)*512 = 1536
  stream.copy(out, 1536)
  return out
}

// Synthetic plain-text / Markdown fixtures (no real user content); GBK bytes are "复习资料：集合与映射".
export function utf8Bom(text) { return Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(text, 'utf8')]) }
export function utf16Bom(text, be = false) {
  const body = Buffer.from(text, 'utf16le'); if (be) body.swap16()
  return Buffer.concat([Buffer.from(be ? [0xfe, 0xff] : [0xff, 0xfe]), body])
}
export const gbkText = Buffer.from('b8b4cfb0d7cac1cfa3babcafbacfd3ebd3b3c9e4', 'hex')
export const invalidTextBytes = Buffer.from([0xff, 0xff, 0xc4])

// Synthetic DOCX fixtures: OOXML ZIP with [Content_Types].xml + word/document.xml (no real user content).
export const DOCX_TYPES = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
const docxWrap = body => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body + '</w:body></w:document>'
const DOCX_BODY = '<w:p><w:r><w:t>第一章 集合与映射</w:t></w:r></w:p>'
  + '<w:p><w:r><w:t>集合 &amp; 映射 &#x4E2D;</w:t><w:tab/><w:t>第二段</w:t><w:br/><w:t>换行后</w:t></w:r></w:p>'
  + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>概念</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>说明</w:t></w:r></w:p></w:tc></w:tr>'
  + '<w:tr><w:tc><w:p><w:r><w:t>互异性</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>元素互不相同 &lt; 关键</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
  + '<w:p><w:r><w:t>表格之后：极限</w:t></w:r></w:p>'
export function buildDocx(body = DOCX_BODY, types = DOCX_TYPES, extra = []) { return buildZip([{ name: '[Content_Types].xml', data: types, store: true }, { name: 'word/document.xml', data: docxWrap(body) }, ...extra]) }
export function buildEmptyDocx() { return buildDocx('<w:p><w:r><w:t>   </w:t></w:r></w:p>') }
export function buildImageOnlyDocx() { return buildDocx('<w:p><w:r><w:drawing><wp:inline/></w:drawing></w:r></w:p>') }
export function buildBrokenDocx() { return buildZip([{ name: '[Content_Types].xml', data: DOCX_TYPES, store: true }, { name: 'word/document.xml', data: '<w:document><w:body><w:p><w:t>损坏' }]) }
export function buildMissingPartDocx() { return buildZip([{ name: '[Content_Types].xml', data: DOCX_TYPES, store: true }, { name: 'word/styles.xml', data: '<w:styles/>' }]) }
export function buildHugeEntryDocx() { const zip = buildDocx(); const cd = zip.readUInt32LE(zip.length - 22 + 16); zip.writeUInt32LE(0x7fffffff, cd + 24); return zip }
export function buildManyEntryDocx(n = 2001) { const entries = [{ name: '[Content_Types].xml', data: DOCX_TYPES }, { name: 'word/document.xml', data: docxWrap(DOCX_BODY) }]; for (let i = 0; i < n; i++) entries.push({ name: 'word/media/x' + i + '.bin', data: 'x' }); return buildZip(entries) }
