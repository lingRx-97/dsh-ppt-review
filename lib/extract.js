// Local, dependency-free text extraction for PowerPoint presentations.
// PPTX is read as an OPC/ZIP package; legacy PPT is read from its OLE
// "PowerPoint Document" record stream. Nothing in this module touches the
// network or the filesystem.
import zlib from 'node:zlib'
import path from 'node:path'

const MAX_ENTRY_BYTES = 64 * 1024 * 1024
const MAX_TOTAL_ZIP_BYTES = 192 * 1024 * 1024
const MAX_ZIP_ENTRIES = 2000
const MAX_EXTRACTED_CHARS = 5_000_000
const CFB_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

class ExtractionError extends Error {
  constructor(message) {
    super(message)
    this.name = 'ExtractionError'
  }
}

function fail(message) {
  throw new ExtractionError(message)
}

// ---------------------------------------------------------------------------
// Small ZIP reader (central directory + stored/deflated entries)
// ---------------------------------------------------------------------------

function readZip(buf) {
  if (buf.length < 22) fail('PPTX 压缩结构不完整。')
  let eocd = -1
  const stop = Math.max(0, buf.length - 22 - 0xffff)
  for (let i = buf.length - 22; i >= stop; i--) {
    if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) {
      eocd = i
      break
    }
  }
  if (eocd < 0) fail('PPTX 压缩结构损坏（找不到目录）。')
  if (buf.readUInt16LE(eocd + 4) !== 0 || buf.readUInt16LE(eocd + 6) !== 0) {
    fail('不支持分卷的 PPTX 文件。')
  }
  const count = buf.readUInt16LE(eocd + 10)
  if (count > MAX_ZIP_ENTRIES) fail('压缩包内文件条目过多，无法解析。')
  const cdSize = buf.readUInt32LE(eocd + 12)
  const cdOffset = buf.readUInt32LE(eocd + 16)
  if (count === 0xffff || cdOffset === 0xffffffff || cdSize === 0xffffffff) {
    fail('不支持 ZIP64 格式的超大 PPTX 文件。')
  }
  if (cdOffset + cdSize > buf.length) fail('PPTX 目录超出文件范围（文件可能被截断）。')

  const entries = new Map()
  let p = cdOffset
  for (let i = 0; i < count; i++) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== 0x02014b50) fail('PPTX 压缩目录项损坏。')
    const flags = buf.readUInt16LE(p + 8)
    const method = buf.readUInt16LE(p + 10)
    const compressedSize = buf.readUInt32LE(p + 20)
    const uncompressedSize = buf.readUInt32LE(p + 24)
    const nameLen = buf.readUInt16LE(p + 28)
    const extraLen = buf.readUInt16LE(p + 30)
    const commentLen = buf.readUInt16LE(p + 32)
    const localOffset = buf.readUInt32LE(p + 42)
    if (p + 46 + nameLen + extraLen + commentLen > buf.length) fail('PPTX 目录项越界。')
    const name = buf.subarray(p + 46, p + 46 + nameLen).toString('utf8').replace(/\\/g, '/')
    entries.set(name, { flags, method, compressedSize, uncompressedSize, localOffset })
    p += 46 + nameLen + extraLen + commentLen
  }

  let readBytes = 0
  return {
    names: [...entries.keys()],
    has(name) { return entries.has(name) },
    read(name) {
      const entry = entries.get(name)
      if (entry === undefined) return null
      if ((entry.flags & 1) !== 0) fail('PPTX 已加密，无法抽取文字。')
      if (entry.uncompressedSize > MAX_ENTRY_BYTES) fail('PPTX 内单个部件过大，无法解析。')
      const local = entry.localOffset
      if (local + 30 > buf.length || buf.readUInt32LE(local) !== 0x04034b50) fail('PPTX 压缩数据头损坏。')
      const nameLen = buf.readUInt16LE(local + 26)
      const extraLen = buf.readUInt16LE(local + 28)
      const start = local + 30 + nameLen + extraLen
      const end = start + entry.compressedSize
      if (end > buf.length) fail('PPTX 压缩数据越界（文件可能被截断）。')
      const raw = buf.subarray(start, end)
      let out
      if (entry.method === 0) {
        out = Buffer.from(raw)
      } else if (entry.method === 8) {
        try {
          out = zlib.inflateRawSync(raw, { maxOutputLength: MAX_ENTRY_BYTES })
        } catch {
          fail('PPTX 内容解压失败或解压后过大（文件可能损坏）。')
        }
      } else {
        fail('PPTX 使用了不支持的压缩方式。')
      }
      if (out.length > MAX_ENTRY_BYTES) fail('PPTX 内单个部件过大，无法解析。')
      readBytes += out.length
      if (readBytes > MAX_TOTAL_ZIP_BYTES) fail('PPTX 解压后的内容过大，无法解析。')
      return out
    },
  }
}

// ---------------------------------------------------------------------------
// PPTX drawing XML
// ---------------------------------------------------------------------------

const XML_ENTITIES = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }

function decodeXmlEntities(value) {
  return value.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, entity) => {
    if (entity[0] === '#') {
      const codePoint = entity[1] === 'x' || entity[1] === 'X'
        ? Number.parseInt(entity.slice(2), 16)
        : Number.parseInt(entity.slice(1), 10)
      if (Number.isFinite(codePoint) && codePoint >= 0 && codePoint <= 0x10ffff) {
        try { return String.fromCodePoint(codePoint) } catch { return whole }
      }
      return whole
    }
    return Object.prototype.hasOwnProperty.call(XML_ENTITIES, entity) ? XML_ENTITIES[entity] : whole
  })
}

function tidyDrawingText(text) {
  return text
    .replace(/\r\n?/g, '\n')
    .replace(/\u000b/g, '\n')
    .split('\n')
    .map(line => line.replace(/[ \t\u00a0]+$/g, '').replace(/^[ \t\u00a0]+/g, ''))
    .join('\n')
    .trim()
}

/** Extract visible paragraph text from one DrawingML part, preserving paragraph order. */
export function drawingText(xml) {
  const paragraphs = []
  const paraRe = /<a:p(?=[\s>])[^>]*>([\s\S]*?)<\/a:p>/g
  let match
  while ((match = paraRe.exec(xml)) !== null) {
    let line = ''
    const tokenRe = /<a:t(?=[\s>])[^>]*>([\s\S]*?)<\/a:t>|<a:br(?=[\s/>])[^>]*\/>/g
    let token
    while ((token = tokenRe.exec(match[1])) !== null) {
      if (token[0].startsWith('<a:br')) line += '\n'
      else line += decodeXmlEntities(token[1])
    }
    line = tidyDrawingText(line)
    if (line !== '') paragraphs.push(line)
  }
  if (paragraphs.length === 0) {
    // Some producers place runs outside a paragraph; still recover their text.
    const loose = []
    const tRe = /<a:t(?=[\s>])[^>]*>([\s\S]*?)<\/a:t>/g
    let m
    while ((m = tRe.exec(xml)) !== null) {
      const value = tidyDrawingText(decodeXmlEntities(m[1]))
      if (value !== '') loose.push(value)
    }
    paragraphs.push(...loose)
  }
  return paragraphs.join('\n')
}

function readRels(xml) {
  if (typeof xml !== 'string') return []
  const out = []
  const tagRe = /<Relationship\b[^>]*>/g
  let match
  while ((match = tagRe.exec(xml)) !== null) {
    const tag = match[0]
    const id = /\bId="([^"]*)"/.exec(tag)
    const type = /\bType="([^"]*)"/.exec(tag)
    const target = /\bTarget="([^"]*)"/.exec(tag)
    if (id && target) {
      out.push({
        id: decodeXmlEntities(id[1]),
        type: type ? decodeXmlEntities(type[1]) : '',
        target: decodeXmlEntities(target[1]),
      })
    }
  }
  return out
}

function resolvePart(baseDir, target) {
  const normalizedTarget = target.replace(/\\/g, '/')
  if (normalizedTarget.startsWith('/')) return path.posix.normalize(normalizedTarget.slice(1))
  return path.posix.normalize(path.posix.join(baseDir, normalizedTarget))
}

function extractPptx(buf) {
  const zip = readZip(buf)
  const warnings = []

  // Resolve slide order from the presentation relationships; fall back to names.
  const order = []
  try {
    const pres = zip.read('ppt/presentation.xml')?.toString('utf8') ?? ''
    const rels = readRels(zip.read('ppt/_rels/presentation.xml.rels')?.toString('utf8') ?? '')
    const relMap = new Map(rels.map(rel => [rel.id, rel.target]))
    const list = /<p:sldIdLst(?=[\s>])[^>]*>([\s\S]*?)<\/p:sldIdLst>/.exec(pres)
    if (list) {
      const idRe = /<p:sldId\b[^>]*\/?>/g
      let entry
      while ((entry = idRe.exec(list[1])) !== null) {
        const rid = /\br:id="([^"]*)"/.exec(entry[0])
        if (!rid) continue
        const target = relMap.get(decodeXmlEntities(rid[1]))
        if (target === undefined) continue
        const part = resolvePart('ppt', target)
        if (zip.has(part) && !order.includes(part)) order.push(part)
      }
    }
  } catch {
    // fall through to natural ordering
  }
  if (order.length === 0) {
    const named = zip.names
      .map(name => ({ name, match: /^ppt\/slides\/slide(\d+)\.xml$/.exec(name) }))
      .filter(item => item.match !== null)
      .sort((a, b) => Number(a.match[1]) - Number(b.match[1]))
    order.push(...named.map(item => item.name))
  }
  if (order.length === 0) fail('没有在 PPTX 中找到幻灯片内容。')

  const sections = []
  let emptySlides = 0
  let contentChars = 0
  let extractedSlideCount = 0
  for (let index = 0; index < order.length; index++) {
    const part = order[index]
    const xml = zip.read(part)?.toString('utf8') ?? ''
    const slideText = drawingText(xml)
    // Speaker notes are optional; locate them through this slide's relationships.
    let notesText = ''
    try {
      const base = path.posix.basename(part).replace(/\.xml$/i, '')
      const relsXml = zip.read(`ppt/slides/_rels/${base}.xml.rels`)?.toString('utf8')
      const notesRel = readRels(relsXml).find(rel => /\/notesSlide$/.test(rel.type))
        ?? readRels(relsXml).find(rel => /notesSlide/i.test(rel.target))
      if (notesRel) {
        const notesPart = resolvePart('ppt/slides', notesRel.target)
        const notesXml = zip.read(notesPart)?.toString('utf8')
        if (notesXml) notesText = drawingText(notesXml)
      }
    } catch {
      // Notes are optional; never fail the whole deck because of them.
    }
    extractedSlideCount++
    if (slideText.trim() === '' && notesText.trim() === '') emptySlides++
    contentChars += slideText.replace(/\s/g, '').length + notesText.replace(/\s/g, '').length
    const lines = [`【第 ${index + 1} 页】`]
    if (slideText !== '') lines.push(slideText)
    if (notesText !== '') lines.push(`〔备注〕\n${notesText}`)
    sections.push(lines.join('\n'))
  }
  if (contentChars === 0) {
    fail('没有从这份 PPTX 中提取到可读文字（可能是纯图片、扫描版或加密课件）。')
  }
  if (emptySlides > 0) warnings.push(`有 ${emptySlides} 页未提取到文字（可能只有图片或图表）。`)
  let text = sections.join('\n\n')
  if (text.length > MAX_EXTRACTED_CHARS) {
    text = text.slice(0, MAX_EXTRACTED_CHARS)
    warnings.push('课件文字超过 500 万字符，已截断存储。')
  }
  return { text, slideCount: extractedSlideCount, method: 'pptx', warnings }
}

// ---------------------------------------------------------------------------
// Legacy binary PPT: OLE Compound File + PowerPoint record stream text atoms
// ---------------------------------------------------------------------------

function readCfbStreams(buf, wanted) {
  if (buf.length < 512) fail('不是有效的旧版 PPT 文件。')
  if (!buf.subarray(0, 8).equals(CFB_SIGNATURE)) fail('不是有效的旧版 PPT（OLE）文件。')
  const sectorShift = buf.readUInt16LE(0x1e)
  const miniSectorShift = buf.readUInt16LE(0x20)
  if (sectorShift < 9 || sectorShift > 16 || miniSectorShift < 1 || miniSectorShift > sectorShift) {
    fail('旧版 PPT 的存储结构参数无效。')
  }
  const sectorSize = 2 ** sectorShift
  const miniSectorSize = 2 ** miniSectorShift
  const numFatSectors = buf.readUInt32LE(0x2c)
  const firstDirSector = buf.readUInt32LE(0x30)
  const miniCutoff = buf.readUInt32LE(0x38)
  const firstMiniFatSector = buf.readUInt32LE(0x3c)
  const numMiniFatSectors = buf.readUInt32LE(0x40)
  const firstDifatSector = buf.readUInt32LE(0x44)
  const numDifatSectors = buf.readUInt32LE(0x48)
  const END = 0xfffffffa

  // Collect FAT sector locations from the 109 inline DIFAT entries and extensions.
  const fatSectors = []
  for (let i = 0; i < 109; i++) {
    const value = buf.readUInt32LE(0x4c + i * 4)
    if (value < END) fatSectors.push(value)
  }
  const perSector = Math.floor(sectorSize / 4)
  let difatSector = firstDifatSector
  let difatGuard = 0
  while (difatSector < END && difatGuard <= Math.max(numDifatSectors, 0) + 1) {
    const off = (difatSector + 1) * sectorSize
    if (off + sectorSize > buf.length) break
    for (let i = 0; i < perSector - 1; i++) {
      const value = buf.readUInt32LE(off + i * 4)
      if (value < END) fatSectors.push(value)
    }
    difatSector = buf.readUInt32LE(off + sectorSize - 4)
    difatGuard++
  }

  const fat = []
  const fatCount = numFatSectors > 0 ? Math.min(numFatSectors, fatSectors.length) : fatSectors.length
  for (let s = 0; s < fatCount; s++) {
    const off = (fatSectors[s] + 1) * sectorSize
    if (off + sectorSize > buf.length) continue
    for (let i = 0; i < perSector; i++) fat.push(buf.readUInt32LE(off + i * 4))
  }
  if (fat.length === 0) fail('旧版 PPT 的文件分配表损坏。')

  const maxSectors = Math.floor(buf.length / sectorSize) + 2
  const readChain = (start, table, unitSize) => {
    const parts = []
    const seen = new Set()
    let current = start
    while (current < END && current < maxSectors && !seen.has(current)) {
      seen.add(current)
      const off = (current + 1) * unitSize
      if (off + unitSize > buf.length) break
      parts.push(buf.subarray(off, off + unitSize))
      const next = table[current]
      if (next === undefined) break
      current = next
    }
    return Buffer.concat(parts)
  }

  const dirBytes = readChain(firstDirSector, fat, sectorSize)
  const entries = []
  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const type = dirBytes[off + 0x42]
    if (type === 0) continue
    const nameLen = dirBytes.readUInt16LE(off + 0x40)
    const name = nameLen >= 2
      ? dirBytes.subarray(off, off + Math.min(nameLen - 2, 62)).toString('utf16le')
      : ''
    const start = dirBytes.readUInt32LE(off + 0x74)
    const sizeLo = dirBytes.readUInt32LE(off + 0x78)
    const sizeHi = dirBytes.readUInt32LE(off + 0x7c)
    const size = sizeHi > 0 ? Number((BigInt(sizeHi) << 32n) + BigInt(sizeLo)) : sizeLo
    entries.push({ name, type, start, size })
  }
  const root = entries.find(entry => entry.type === 5)

  let miniFat = null
  let miniStream = null
  const loadMini = () => {
    if (miniFat !== null) return
    miniFat = []
    const miniFatBytes = readChain(firstMiniFatSector, fat, sectorSize)
    for (let i = 0; i + 4 <= miniFatBytes.length; i += 4) miniFat.push(miniFatBytes.readUInt32LE(i))
    miniStream = root !== undefined && root.start < END
      ? readChain(root.start, fat, sectorSize).subarray(0, root.size)
      : Buffer.alloc(0)
  }

  const streams = new Map()
  for (const entry of entries) {
    if (entry.type !== 2) continue
    const key = entry.name.toLowerCase()
    if (!wanted(key)) continue
    let data
    if (entry.size < miniCutoff) {
      loadMini()
      const parts = []
      const seen = new Set()
      let current = entry.start
      while (current < END && !seen.has(current)) {
        seen.add(current)
        const off = current * miniSectorSize
        if (off + miniSectorSize > miniStream.length) break
        parts.push(miniStream.subarray(off, off + miniSectorSize))
        const next = miniFat[current]
        if (next === undefined) break
        current = next
      }
      data = Buffer.concat(parts)
    } else {
      data = readChain(entry.start, fat, sectorSize)
    }
    streams.set(key, data.subarray(0, Math.min(entry.size, data.length)))
  }
  return streams
}

let textBytesDecoder = null
function decodeLegacyBytes(payload) {
  if (textBytesDecoder === null) {
    try { textBytesDecoder = new TextDecoder('gbk') } catch {
      try { textBytesDecoder = new TextDecoder('windows-1252') } catch { textBytesDecoder = { decode: b => Buffer.from(b).toString('latin1') } }
    }
  }
  return textBytesDecoder.decode(payload)
}

function cleanPptText(value) {
  return value
    .replace(/\r\n?/g, '\n')
    .replace(/\u000b/g, '\n')
    .replace(/[\u0000-\u0008\u000c\u000e-\u001f]/g, '')
    .split('\n')
    .map(line => line.replace(/[ \t\u00a0]+$/g, '').replace(/^[ \t\u00a0]+/g, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

/** Read text from the PowerPoint Document stream. Returns { text, slideCount }. */
export function parsePptRecordStream(stream) {
  const TEXT_CHARS_ATOM = 0x0fa0
  const TEXT_BYTES_ATOM = 0x0fa8
  const SLIDE_CONTAINER = 0x03ee
  const pieces = []
  let slideContainers = 0
  let atomChars = 0
  let records = 0

  const visit = (start, end, depth) => {
    if (depth > 32) return
    let p = start
    while (p + 8 <= end) {
      const verInst = stream.readUInt16LE(p)
      const recVer = verInst & 0x0f
      const recType = stream.readUInt16LE(p + 2)
      const recLen = stream.readUInt32LE(p + 4)
      const dataStart = p + 8
      const dataEnd = dataStart + recLen
      if (dataEnd > end) break
      records++
      if (recVer === 0x0f) {
        if (recType === SLIDE_CONTAINER) slideContainers++
        visit(dataStart, dataEnd, depth + 1)
      } else if (recType === TEXT_CHARS_ATOM) {
        const text = cleanPptText(stream.subarray(dataStart, dataEnd).toString('utf16le'))
        if (text !== '') {
          atomChars += text.length
          pieces.push(text)
        }
      } else if (recType === TEXT_BYTES_ATOM) {
        const text = cleanPptText(decodeLegacyBytes(stream.subarray(dataStart, dataEnd)))
        if (text !== '') {
          atomChars += text.length
          pieces.push(text)
        }
      }
      if (atomChars > MAX_EXTRACTED_CHARS) break
      p = dataEnd
    }
  }
  visit(0, stream.length, 0)

  // Collapse consecutive identical lines while preserving every real paragraph.
  const lines = []
  for (const piece of pieces) {
    for (const rawLine of piece.split('\n')) {
      const line = rawLine.trim()
      if (line === '') continue
      if (lines.length > 0 && lines[lines.length - 1] === line) continue
      lines.push(line)
    }
  }
  return { text: lines.join('\n'), slideCount: slideContainers > 0 ? slideContainers : null, recordCount: records }
}

function extractPpt(buf) {
  const streams = readCfbStreams(buf, key => key === 'powerpoint document')
  const stream = streams.get('powerpoint document')
  if (stream === undefined || stream.length === 0) {
    fail('这份旧版 PPT 中没有找到 PowerPoint 文档数据（可能已加密或不是演示文稿）。')
  }
  const parsed = parsePptRecordStream(stream)
  if (parsed.text.replace(/\s/g, '').length === 0) {
    fail('没有从这份旧版 PPT 中提取到可读文字（可能是纯图片、扫描版或加密课件）。')
  }
  const warnings = ['旧版 .ppt 通过读取文字记录抽取，页序与表格布局可能不完整。']
  return {
    text: parsed.text.slice(0, MAX_EXTRACTED_CHARS),
    slideCount: parsed.slideCount,
    method: 'ppt',
    warnings,
  }
}

/** Detect PPTX (ZIP) or legacy PPT (OLE) by content and extract local text. */
export function extractPresentation(buf) {
  if (!Buffer.isBuffer(buf) || buf.length === 0) fail('课件内容为空。')
  if (buf.length >= 2 && buf[0] === 0x50 && buf[1] === 0x4b) return extractPptx(buf)
  if (buf.length >= 8 && buf.subarray(0, 8).equals(CFB_SIGNATURE)) return extractPpt(buf)
  fail('无法识别的课件格式：请上传有效的 .ppt 或 .pptx 文件（不是改了后缀的其他文件）。')
}

// Plain text / Markdown: decode UTF-8, UTF-16 (BOM) or GBK/GB18030; reject garbage.
function decodeStrict(bytes, encoding) { return new TextDecoder(encoding, { fatal: true }).decode(bytes) }

function decodeMaterialText(buf) {
  const bom8 = buf.subarray(0, 3).equals(Buffer.from([0xef, 0xbb, 0xbf])), le = buf[0] === 0xff && buf[1] === 0xfe, be = buf[0] === 0xfe && buf[1] === 0xff
  let text = null
  try { text = bom8 ? decodeStrict(buf.subarray(3), 'utf-8') : le ? decodeStrict(buf.subarray(2), 'utf-16le') : be ? decodeStrict(buf.subarray(2), 'utf-16be') : null } catch { fail('文本文件编码无法识别（UTF-8 / UTF-16 解码失败）。') }
  if (text === null) { try { text = decodeStrict(buf, 'utf-8') } catch { try { text = decodeStrict(buf, 'gb18030') } catch { fail('文本文件编码无法识别（不是有效的 UTF-8 / UTF-16 / GBK/GB18030 文本）。') } } }
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(text)) fail('文件内容看起来不是纯文本（可能是改了后缀的二进制文件）。')
  const normalized = text.replace(/\r\n?/g, '\n').trim()
  if (normalized === '') fail('文件内容为空或只有空白字符，没有可复习的文字。')
  return normalized
}

/** Decode a plain-text or Markdown material; no slideCount because it has no pages. */
export function extractText(buf, method) {
  let text = decodeMaterialText(buf)
  const warnings = []
  if (text.length > MAX_EXTRACTED_CHARS) { text = text.slice(0, MAX_EXTRACTED_CHARS); warnings.push('资料文字超过 500 万字符，已截断存储。') }
  return { text, slideCount: null, method, warnings }
}

// DOCX (OOXML): real ZIP package with [Content_Types].xml + word/document.xml; reject OLE, encrypted, spoofed and broken XML.
function validXml(xml) {
  if (typeof xml !== 'string') return null
  const s = xml.replace(/^\uFEFF/, '').trim()
  if (s === '') return null
  const stack = []
  let root = null
  let last = 0
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|<!DOCTYPE[^>]*>|<\/[A-Za-z_][\w:.-]*\s*>|<[A-Za-z_][\w:.-]*(?:\s+[A-Za-z_][\w:.-]*\s*=\s*(?:"[^"<]*"|'[^'<]*'))*\s*\/?>|[^<]+/g
  let m
  while ((m = re.exec(s)) !== null) {
    if (m.index !== last) return null
    last = re.lastIndex
    const tok = m[0]
    if (tok.startsWith('</')) {
      if (stack.pop() !== tok.slice(2, -1).trim()) return null
    } else if (tok.startsWith('<') && !tok.startsWith('<!') && !tok.startsWith('<?')) {
      const name = /^<([A-Za-z_][\w:.-]*)/.exec(tok)[1]
      if (stack.length === 0 && root !== null) return null
      root = root ?? name
      if (!tok.endsWith('/>')) stack.push(name)
    }
  }
  return last === s.length && stack.length === 0 ? root : null
}

function docxText(xml) {
  const out = []
  const stack = []
  let para = null
  const flushPara = () => {
    if (para === null) return
    const line = tidyDrawingText(para)
    para = null
    if (line === '') return
    if (stack.length > 0) stack[stack.length - 1].items.push(line)
    else out.push(line)
  }
  const close = () => {
    const frame = stack.pop()
    if (!frame) return
    const parent = stack[stack.length - 1]
    if (frame.kind === 'tbl' && frame.items.length > 0) {
      if (parent) parent.items.push(...frame.items)
      else out.push(...(out.length > 0 && out[out.length - 1] !== '' ? [''] : []), ...frame.items, '')
    } else if (frame.kind === 'tr') {
      if (frame.items.some(value => value !== '')) parent?.items.push(frame.items.join(' | '))
    } else if (frame.kind === 'tc') {
      parent?.items.push(frame.items.join(' ').trim())
    }
  }
  const re = /<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>|<w:(tab|br|cr)(?=[\s/>])[^>]*\/>|<(\/?)(?:w:)?(p|tbl|tr|tc)(?=[\s/>])[^>]*>/g
  let m
  while ((m = re.exec(xml)) !== null) {
    if (m[1] !== undefined) {
      if (para === null) para = ''
      para += decodeXmlEntities(m[1])
    } else if (m[2] !== undefined) {
      if (para === null) para = ''
      para += m[2] === 'tab' ? '\t' : '\n'
    } else if (m[4] === 'p') {
      if (m[3] === '/') flushPara()
      else if (para === null) para = ''
    } else if (m[4] === 'tbl' || m[4] === 'tr' || m[4] === 'tc') {
      if (m[3] === '/') close()
      else stack.push({ kind: m[4], items: [] })
    }
  }
  flushPara()
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim()
}

function extractDocx(buf) {
  if (!Buffer.isBuffer(buf) || buf.length === 0) fail('资料内容为空。')
  if (buf.length >= 8 && buf.subarray(0, 8).equals(CFB_SIGNATURE)) fail('这是旧版 .doc 或加密的 Office 文档（OLE 容器），不是有效的 .docx 文件；请另存为未加密的 .docx 后再上传。')
  if (!(buf.length >= 4 && buf[0] === 0x50 && buf[1] === 0x4b)) fail('不是有效的 .docx 文件（不是 ZIP/OOXML 结构，可能只是改了后缀）。')
  let text
  try {
    const zip = readZip(buf)
    if (!zip.has('[Content_Types].xml') || !zip.has('word/document.xml')) fail('这不是有效的 .docx 文件（缺少 [Content_Types].xml 或 word/document.xml）。')
    const typesXml = zip.read('[Content_Types].xml')?.toString('utf8') ?? ''
    const docXml = zip.read('word/document.xml')?.toString('utf8') ?? ''
    const typesRoot = validXml(typesXml), docRoot = validXml(docXml)
    if (!typesRoot || !docRoot) fail('DOCX 内部 XML 损坏或格式不正确，无法解析。')
    if (!/^(?:[A-Za-z_][\w.-]*:)?document$/.test(docRoot)) fail('这不是有效的 Word 文档（缺少正文根节点）。')
    const mainType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
    const overrides = new Map((typesXml.match(/<(?:[A-Za-z_][\w.-]*:)?Override\b[^>]*>/g) || []).map(tag => [/\bPartName="([^"]*)"/.exec(tag)?.[1]?.toLowerCase(), (/\bContentType="([^"]*)"/.exec(tag)?.[1] || '').toLowerCase()]))
    if (zip.names.some(name => name.toLowerCase() === 'word/vbaproject.bin') || [...overrides.values()].some(type => type.includes('macroenabled')) || overrides.get('/word/document.xml') !== mainType) fail('这不是有效的 .docx 文档（主文档类型不是 Word 文档，或为启用宏的 .docm）。')
    text = docxText(docXml)
  } catch (error) {
    if (error instanceof ExtractionError && error.message.includes('PPTX')) fail(error.message.replace(/PPTX/g, 'DOCX'))
    throw error
  }
  if (text.replace(/\s/g, '').length === 0) fail('没有从这份 DOCX 中提取到可读文字（可能是空文档或纯图片）。')
  const warnings = []
  if (text.length > MAX_EXTRACTED_CHARS) { text = text.slice(0, MAX_EXTRACTED_CHARS); warnings.push('资料文字超过 500 万字符，已截断存储。') }
  return { text, slideCount: null, method: 'docx', warnings }
}

export { ExtractionError, extractDocx }
