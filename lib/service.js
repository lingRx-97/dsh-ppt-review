// Review-assistant business logic: local courseware library, extraction cache,
// persisted study notes/chats, and calls to the configured DSH model.
import { createHash, randomUUID } from 'node:crypto'
import fsSync from 'node:fs'
import fs from 'node:fs/promises'
import os from 'node:os'
import path from 'node:path'
import { extractPresentation, extractText, extractDocx, ExtractionError } from './extract.js'
import { formatForName, isSupportedName, unsupportedTypeMessage } from './formats.js'
import { buildAnalysisMessages, buildCombinedAnalysisMessages, buildFollowupMessages } from './prompts.js'

export const DEFAULT_STORE_DIR = path.join(os.homedir(), 'DSH-PPT-Review')
export const ROUTE_PREFIX = '/api/ppt-review-assistant'
const SETTINGS_VERSION = 1
const DEFAULT_SETTINGS_FILE = path.join(os.homedir(), '.dsh-ppt-review', 'settings.json')

/** Priority: saved UI setting > config.storeDir > per-user default. */
export function resolveStoreDir(config, saved) {
  const persisted = typeof saved === 'string' ? saved.trim() : ''
  if (persisted !== '' && !persisted.includes('\0') && path.isAbsolute(persisted)) return persisted
  const configured = config && typeof config.storeDir === 'string' ? config.storeDir.trim() : ''
  return configured !== '' ? configured : DEFAULT_STORE_DIR
}
const META_DIR = '.review-assistant'
const STATE_VERSION = 1
const MAX_UPLOAD_BYTES = 200 * 1024 * 1024
const MAX_QUESTION_CHARS = 4000
const MAX_CHAT_MESSAGES = 400
const AI_TIMEOUT_MS = 240_000
const BATCH_AI_TIMEOUT_MS = 480_000
const MAX_BATCH_FILES = 20
const DEFAULT_DECK_BUDGET = 36000
const ID_PATTERN = /^[a-f0-9]{24}$/
const NAME_COLLATOR = new Intl.Collator('zh-CN', { numeric: true, sensitivity: 'base' })

export class ReviewError extends Error {
  constructor(code, message, status = 400) {
    super(message)
    this.name = 'ReviewError'
    this.code = code
    this.status = status
  }
}

function idForName(name) {
  return createHash('sha256').update(name.toLowerCase(), 'utf8').digest('hex').slice(0, 24)
}

/** Stable id for a selected set of decks, independent of tick order. */
export function batchIdForIds(ids) {
  const sorted = Array.from(new Set(Array.isArray(ids) ? ids : [])).sort()
  return 'batch-' + createHash('sha256').update(sorted.join(','), 'utf8').digest('hex').slice(0, 18)
}

function sanitizeUploadName(raw) {
  if (typeof raw !== 'string') throw new ReviewError('BAD_NAME', '缺少文件名。', 400)
  let name = raw.replace(/\\/g, '/')
  name = name.slice(name.lastIndexOf('/') + 1)
  name = name.replace(/[\u0000-\u001f\u007f]/g, '').replace(/[<>:"|?*]/g, '_').trim()
  name = name.replace(/[. ]+$/g, '')
  if (name === '' || name === '.' || name === '..') throw new ReviewError('BAD_NAME', '文件名无效。', 400)
  if (!isSupportedName(name)) throw new ReviewError('BAD_TYPE', unsupportedTypeMessage(), 415)
  const parsed = path.parse(name)
  if (parsed.name.length > 150) name = `${parsed.name.slice(0, 150)}${parsed.ext}`
  const base = path.parse(name).name.toUpperCase()
  if (/^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$/.test(base)) name = `_${name}`
  return name
}

function looksLikePpt(head) {
  return head.length >= 8
    && head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0
    && head[4] === 0xa1 && head[5] === 0xb1 && head[6] === 0x1a && head[7] === 0xe1
}

function looksLikeZip(head) {
  return head.length >= 4 && head[0] === 0x50 && head[1] === 0x4b
    && (head[2] === 0x03 || head[2] === 0x05 || head[2] === 0x07)
}

function safeErrorMessage(error) {
  const raw = error && typeof error.message === 'string' ? error.message : '未知错误'
  return raw.replace(/\s+/g, ' ').trim().slice(0, 600) || '未知错误'
}

function normalizeRecord(parsed, id, name, stat) {
  return {
    version: STATE_VERSION,
    id,
    name,
    size: stat.size,
    mtimeMs: stat.mtimeMs,
    extraction: parsed && typeof parsed.extraction === 'object' ? parsed.extraction : null,
    analysis: parsed && typeof parsed.analysis === 'object' && parsed.analysis !== null ? parsed.analysis : null,
    chat: parsed && Array.isArray(parsed.chat)
      ? parsed.chat.filter(item => item && (item.role === 'user' || item.role === 'assistant') && typeof item.content === 'string')
      : [],
  }
}

export function createReviewService(options) {
  const llm = options.llm
  const defaultModel = options.agentDefaultModel
  const logger = options.logger
  const settingsFile = path.resolve(options.settingsFile || DEFAULT_SETTINGS_FILE)
  const savedAtStart = readSavedStoreDir()
  let storeDir = path.resolve(resolveStoreDir({ storeDir: options.storeDir }, savedAtStart))
  let storeDirDisplay = storeDir.replace(/\\/g, '/')
  let metaDir = path.join(storeDir, META_DIR)
  // Test seam only: the Host entry never passes these options.
  const maxUploadBytes = Number.isFinite(options.maxUploadBytes) && options.maxUploadBytes > 0
    ? Math.floor(options.maxUploadBytes)
    : MAX_UPLOAD_BYTES
  const batchTimeoutMs = Number.isFinite(options.batchTimeoutMs) && options.batchTimeoutMs > 0
    ? Math.floor(options.batchTimeoutMs)
    : BATCH_AI_TIMEOUT_MS
  // Per-deck state of a Host-side task: 'analyze' | 'ask'. A client unmount
  // must not cancel it; a re-mounted page can see this state and poll /file.
  const busy = new Map()
  let uploadsInProgress = 0
  const contextCache = new Map()
  let activeExtractions = 0
  let activeLists = 0
  let switchGate = null
  async function waitForSwitch() { if (switchGate) await switchGate }

  function readSavedStoreDir() {
    try {
      const parsed = JSON.parse(fsSync.readFileSync(settingsFile, 'utf8'))
      const value = parsed && typeof parsed.storeDir === 'string' ? parsed.storeDir.trim() : ''
      if (value === '' || value.includes('\0') || !path.isAbsolute(value)) return ''
      if (fsSync.existsSync(value) && !fsSync.statSync(value).isDirectory()) return ''
      return value
    } catch {
      return ''
    }
  }

  async function appendBatchLog(entry) {
    try {
      await fs.mkdir(metaDir, { recursive: true })
      await fs.appendFile(path.join(metaDir, 'batch-status.log'), JSON.stringify({ at: new Date().toISOString(), ...entry }) + '\n', 'utf8')
    } catch {
      // Diagnostics must never hide the real result or error.
    }
  }

  async function ensureDirs() {
    try {
      await fs.mkdir(storeDir, { recursive: true })
      await fs.mkdir(metaDir, { recursive: true })
    } catch (error) {
      throw new ReviewError('STORE_UNAVAILABLE', `无法访问本机复习资料文件夹：${storeDirDisplay}（${error.code || error.message}）`, 500)
    }
  }

  function statePath(id) {
    return path.join(metaDir, `${id}.json`)
  }

  async function writeRecord(record) {
    await fs.mkdir(metaDir, { recursive: true })
    const target = statePath(record.id)
    const temp = `${target}.${randomUUID()}.tmp`
    await fs.writeFile(temp, JSON.stringify(record), 'utf8')
    try {
      await fs.rename(temp, target)
    } catch (error) {
      // Windows can refuse to replace an existing open file; retry after unlink.
      try {
        await fs.unlink(target)
        await fs.rename(temp, target)
      } catch {
        await fs.unlink(temp).catch(() => {})
        throw error
      }
    }
  }

  async function readRecord(id, name, stat) {
    try {
      const parsed = JSON.parse(await fs.readFile(statePath(id), 'utf8'))
      if (parsed && parsed.version === STATE_VERSION && parsed.id === id
        && parsed.name === name && parsed.size === stat.size
        && typeof parsed.mtimeMs === 'number' && Math.abs(parsed.mtimeMs - stat.mtimeMs) < 1) {
        return normalizeRecord(parsed, id, name, stat)
      }
    } catch {
      // Missing or corrupt derived state is rebuilt from the original file.
    }
    return normalizeRecord(null, id, name, stat)
  }

  async function listCoursewareEntries() {
    await ensureDirs()
    const dirEntries = await fs.readdir(storeDir, { withFileTypes: true })
    const files = []
    for (const entry of dirEntries) {
      if (!entry.isFile() || entry.name.startsWith('.') || !isSupportedName(entry.name)) continue
      try {
        const stat = await fs.stat(path.join(storeDir, entry.name))
        if (stat.isFile()) files.push({ name: entry.name, stat })
      } catch {
        // A file removed while listing simply disappears from this page.
      }
    }
    return files
  }

  async function findFile(id) {
    if (typeof id !== 'string' || !ID_PATTERN.test(id)) throw new ReviewError('BAD_ID', '资料编号无效。', 400)
    await ensureDirs()
    const dirEntries = await fs.readdir(storeDir, { withFileTypes: true })
    for (const entry of dirEntries) {
      if (!entry.isFile() || entry.name.startsWith('.') || !isSupportedName(entry.name)) continue
      if (idForName(entry.name) !== id) continue
      try {
        const stat = await fs.stat(path.join(storeDir, entry.name))
        if (stat.isFile()) return { id, name: entry.name, absPath: path.join(storeDir, entry.name), stat }
      } catch {
        break
      }
    }
    throw new ReviewError('NOT_FOUND', '这份资料已不在本机复习资料文件夹中（可能已被移动或删除）。', 404)
  }

  function publicExtraction(extraction) {
    if (!extraction) return null
    if (extraction.ok === true) {
      return {
        ok: true,
        slideCount: Number.isInteger(extraction.slideCount) ? extraction.slideCount : null,
        charCount: typeof extraction.charCount === 'number' ? extraction.charCount : String(extraction.text || '').length,
        method: extraction.method || null,
        warnings: Array.isArray(extraction.warnings) ? extraction.warnings : [],
      }
    }
    return { ok: false, error: extraction.error || '未能抽取这份资料的文字内容。' }
  }

  function summaryFrom(record, stat) {
    return {
      id: record.id,
      name: record.name,
      size: stat.size,
      modifiedAt: new Date(stat.mtimeMs).toISOString(),
      extraction: publicExtraction(record.extraction),
      hasAnalysis: Boolean(record.analysis && typeof record.analysis.content === 'string' && record.analysis.content.trim() !== ''),
      analysisAt: record.analysis && record.analysis.generatedAt ? record.analysis.generatedAt : null,
      chatCount: Array.isArray(record.chat) ? record.chat.length : 0,
    }
  }

  function detailFrom(record, stat) {
    return {
      file: summaryFrom(record, stat),
      storeDir: storeDirDisplay,
      analysis: record.analysis && typeof record.analysis.content === 'string'
        ? {
            content: record.analysis.content,
            generatedAt: record.analysis.generatedAt || null,
            model: record.analysis.model || null,
            deckTruncated: Boolean(record.analysis.deckTruncated),
          }
        : null,
      chat: Array.isArray(record.chat) ? record.chat : [],
    }
  }

  async function ensureExtracted(record, absPath, reextract = false) {
    if (!reextract) {
      if (record.extraction && record.extraction.ok === true && typeof record.extraction.text === 'string') return record
      if (record.extraction && record.extraction.ok === false && typeof record.extraction.error === 'string') return record
    }
    let extraction
    try {
      const bytes = await fs.readFile(absPath)
      const format = formatForName(record.name)
      const parsed = format && format.kind === 'text' ? extractText(bytes, format.method) : format && format.kind === 'docx' ? extractDocx(bytes) : extractPresentation(bytes)
      extraction = {
        ok: true,
        text: parsed.text,
        charCount: parsed.text.length,
        slideCount: parsed.slideCount ?? null,
        method: parsed.method || null,
        warnings: Array.isArray(parsed.warnings) ? parsed.warnings : [],
      }
    } catch (error) {
      if (error instanceof ExtractionError) {
        extraction = { ok: false, error: error.message }
      } else {
        const message = safeErrorMessage(error)
        logger?.warn?.(`ppt-review-assistant: could not read ${record.name}: ${message}`)
        // I/O failures are transient (file locked, moved back, retried). Do
        // not cache them as a permanent parse failure; the page's retry then
        // really re-reads the file.
        throw new ReviewError('EXTRACTION_IO', '读取这份资料时失败，请确认原文件仍然存在且可以打开，然后再试。', 500)
      }
    }
    record.extraction = extraction
    try {
      await writeRecord(record)
    } catch (error) {
      logger?.warn?.(`ppt-review-assistant: could not persist extraction state: ${safeErrorMessage(error)}`)
    }
    return record
  }

  async function loadAndExtract(id, options = {}) {
    const located = await findFile(id)
    const record = await readRecord(id, located.name, located.stat)
    await ensureExtracted(record, located.absPath, options.reextract === true)
    return { ...located, record }
  }

  function requireSelection() {
    let selection
    try {
      selection = defaultModel.currentSelection()
    } catch (error) {
      throw new ReviewError('MODEL_NOT_CONFIGURED', `无法读取 DSH 当前默认模型：${safeErrorMessage(error)}`, 503)
    }
    if (!selection || typeof selection.provider !== 'string' || selection.provider === ''
      || typeof selection.model !== 'string' || selection.model === '') {
      throw new ReviewError('MODEL_NOT_CONFIGURED', '没有找到 DSH 当前默认模型，请先在模型设置里选择一个可用模型。', 503)
    }
    return {
      provider: selection.provider,
      model: selection.model,
      ...(selection.reasoningEffort === undefined ? {} : { reasoningEffort: selection.reasoningEffort }),
    }
  }

  async function deckBudgetFor(selection, signal) {
    const key = `${selection.provider}\u0000${selection.model}`
    const cached = contextCache.get(key)
    if (cached && Date.now() - cached.at < 300_000) return cached.budget
    let budget = DEFAULT_DECK_BUDGET
    try {
      if (llm && typeof llm.resolveModelInfo === 'function') {
        const info = await llm.resolveModelInfo(selection.provider, selection.model, signal)
        const contextWindow = info && info.context && info.context.contextWindow
        if (Number.isFinite(contextWindow) && contextWindow >= 8192) {
          // Leave room for the prompt, reasoning, and the answer. Large-context
          // models can take a whole set of chapters in one combined prompt.
          budget = Math.max(8000, Math.min(400000, Math.floor(contextWindow * 0.55)))
        }
      }
    } catch {
      if (signal && signal.aborted) throw new ReviewError('ABORTED', '已取消生成。', 499)
    }
    contextCache.set(key, { budget, at: Date.now() })
    return budget
  }

  async function complete({ selection, system, user, signal, timeoutMs = AI_TIMEOUT_MS }) {
    if (!llm || typeof llm.stream !== 'function') {
      throw new ReviewError('AI_UNAVAILABLE', 'DSH 助手当前不可用（模型服务未就绪）。', 503)
    }
    const controller = new AbortController()
    let timedOut = false
    const timer = setTimeout(() => {
      timedOut = true
      controller.abort(new Error('AI 生成超时'))
    }, timeoutMs)
    const onAbort = () => { controller.abort(signal && signal.reason ? signal.reason : new Error('已取消')) }
    if (signal) {
      if (signal.aborted) onAbort()
      else signal.addEventListener('abort', onAbort, { once: true })
    }
    // Do not trust the provider stream to settle promptly when aborted: race
    // every next() against the abort signal so a hung stream still frees busy.
    const aborted = new Promise((resolve, reject) => {
      const fail = () => reject(controller.signal.reason instanceof Error ? controller.signal.reason : new Error('AI 已中止'))
      if (controller.signal.aborted) fail()
      else controller.signal.addEventListener('abort', fail, { once: true })
    })
    aborted.catch(() => {})
    let iterator = null
    try {
      const request = {
        provider: selection.provider,
        model: selection.model,
        system,
        messages: [{ role: 'user', content: [{ type: 'text', text: user }] }],
        signal: controller.signal,
      }
      if (selection.reasoningEffort !== undefined) request.reasoningEffort = selection.reasoningEffort
      let text = ''
      const textBlocks = []
      let finish = null
      const stream = llm.stream(request)
      iterator = typeof stream[Symbol.asyncIterator] === 'function' ? stream[Symbol.asyncIterator]() : stream[Symbol.iterator]()
      while (true) {
        const step = await Promise.race([iterator.next(), aborted])
        if (step.done) break
        const chunk = step.value
        if (!chunk || typeof chunk !== 'object') continue
        if (chunk.type === 'text-delta' && typeof chunk.text === 'string') {
          text += chunk.text
        } else if (chunk.type === 'block-end' && chunk.block && chunk.block.type === 'text' && typeof chunk.block.text === 'string') {
          const index = Number.isInteger(chunk.index) ? chunk.index : textBlocks.length
          textBlocks[index] = chunk.block.text
        } else if (chunk.type === 'finish') {
          finish = chunk.reason || null
        }
      }
      if (timedOut) throw new ReviewError('AI_TIMEOUT', `AI 生成超时（${Math.max(1, Math.round(timeoutMs / 60000))} 分钟），请稍后重试，或换一份较小的资料。`, 504)
      if (signal && signal.aborted) throw new ReviewError('ABORTED', '已取消生成。', 499)
      if (finish && (finish.kind === 'error' || finish.kind === 'aborted')) {
        if (signal && signal.aborted) throw new ReviewError('ABORTED', '已取消生成。', 499)
        if (timedOut) throw new ReviewError('AI_TIMEOUT', `AI 生成超时（${Math.max(1, Math.round(timeoutMs / 60000))} 分钟），请稍后重试，或换一份较小的资料。`, 504)
        const detail = finish.failure && finish.failure.message ? finish.failure.message : '模型调用失败'
        throw new ReviewError('AI_FAILED', `AI 生成失败：${safeErrorMessage({ message: detail })}`, 502)
      }
      if (text.trim() === '') {
        const fallback = textBlocks.filter(value => typeof value === 'string').join('')
        if (fallback.trim() !== '') text = fallback
      }
      if (text.trim() === '') throw new Error('模型没有返回文本内容')
      let content = text.trim()
      if (finish && finish.kind === 'max-tokens') content += '\n\n（回答达到模型输出上限，内容可能不完整。）'
      return {
        content,
        model: { provider: selection.provider, model: selection.model },
      }
    } catch (error) {
      if (error instanceof ReviewError) throw error
      if (timedOut) throw new ReviewError('AI_TIMEOUT', `AI 生成超时（${Math.max(1, Math.round(timeoutMs / 60000))} 分钟），请稍后重试，或换一份较小的资料。`, 504)
      if (signal && signal.aborted) throw new ReviewError('ABORTED', '已取消生成。', 499)
      throw new ReviewError('AI_FAILED', `AI 生成失败：${safeErrorMessage(error)}`, 502)
    } finally {
      clearTimeout(timer)
      if (signal) signal.removeEventListener('abort', onAbort)
      if (iterator && typeof iterator.return === 'function') {
        try {
          const closing = iterator.return()
          if (closing && typeof closing.catch === 'function') closing.catch(() => {})
        } catch (error) {}
      }
    }
  }

  async function withBusy(id, kind, task) {
    await waitForSwitch()
    if (busy.has(id)) throw new ReviewError('BUSY', '这份资料正在生成中，请稍候再试。', 409)
    busy.set(id, kind)
    try {
      return await task()
    } finally {
      busy.delete(id)
    }
  }

  function batchPath(id) {
    return path.join(metaDir, 'batches', `${id}.json`)
  }

  function normalizeBatchIds(rawIds) {
    if (!Array.isArray(rawIds) || rawIds.length === 0) throw new ReviewError('NO_FILES', '请先勾选至少一份资料。', 400)
    const seen = new Set()
    for (const id of rawIds) {
      if (typeof id !== 'string' || !ID_PATTERN.test(id)) throw new ReviewError('BAD_ID', '资料编号无效。', 400)
      seen.add(id)
    }
    if (seen.size > MAX_BATCH_FILES) throw new ReviewError('TOO_MANY_FILES', `一次最多勾选 ${MAX_BATCH_FILES} 份资料，目前选了 ${seen.size} 份。`, 400)
    return Array.from(seen).sort()
  }

  async function readBatch(id) {
    try {
      const parsed = JSON.parse(await fs.readFile(batchPath(id), 'utf8'))
      if (parsed && parsed.version === 1 && parsed.id === id && Array.isArray(parsed.ids) && typeof parsed.content === 'string') return parsed
    } catch {
      // No saved combined summary for this selection yet.
    }
    return null
  }

  async function writeBatch(record) {
    const target = batchPath(record.id)
    await fs.mkdir(path.dirname(target), { recursive: true })
    const temp = `${target}.${randomUUID()}.tmp`
    await fs.writeFile(temp, JSON.stringify(record), 'utf8')
    try {
      await fs.rename(temp, target)
    } catch (error) {
      try {
        await fs.unlink(target)
        await fs.rename(temp, target)
      } catch {
        await fs.unlink(temp).catch(() => {})
        throw error
      }
    }
  }

  async function switchStoreDir(rawPath) {
    const raw = typeof rawPath === 'string' ? rawPath.trim() : ''
    if (raw === '' || raw.includes('\0') || !path.isAbsolute(raw)) {
      throw new ReviewError('BAD_PATH', '请输入资料目录的绝对路径。', 400)
    }
    if (busy.size > 0 || uploadsInProgress > 0 || activeExtractions > 0 || activeLists > 0 || switchGate) {
      throw new ReviewError('BUSY', '有任务正在进行中，请等待完成后再切换资料目录。', 409)
    }
    let release
    switchGate = new Promise(resolve => { release = resolve })
    let createdDirs = []
    let committed = false
    let target = null
    let probePath = null
    let createdMeta = false
    try {
      target = path.resolve(raw)
      let stat = null
      try {
        stat = await fs.stat(target)
      } catch (error) {
        if (!error || error.code !== 'ENOENT') throw new ReviewError('STORE_UNWRITABLE', `无法访问目标资料目录：${safeErrorMessage(error)}`, 422)
      }
      if (stat) {
        if (!stat.isDirectory()) throw new ReviewError('STORE_NOT_DIRECTORY', '目标路径不是文件夹，无法用作资料目录。', 422)
      } else {
        const missing = []
        let cursor = target
        while (!fsSync.existsSync(cursor)) {
          missing.push(cursor)
          const parent = path.dirname(cursor)
          if (parent === cursor) break
          cursor = parent
        }
        createdDirs = missing
        try {
          await fs.mkdir(target, { recursive: true })
        } catch (error) {
          throw new ReviewError('STORE_UNWRITABLE', `无法创建目标资料目录：${safeErrorMessage(error)}`, 422)
        }
      }
      try {
        probePath = path.join(target, `.dsh-ppt-review-write-${randomUUID()}.tmp`)
        await fs.writeFile(probePath, 'ok', { flag: 'wx' })
        await fs.unlink(probePath)
        probePath = null
        const targetMeta = path.join(target, META_DIR)
        if (!fsSync.existsSync(targetMeta)) createdMeta = true
        await fs.mkdir(targetMeta, { recursive: true })
      } catch (error) {
        throw new ReviewError('STORE_UNWRITABLE', `目标资料目录不可写：${safeErrorMessage(error)}`, 422)
      }
      try {
        await fs.mkdir(path.dirname(settingsFile), { recursive: true })
        const temp = `${settingsFile}.${randomUUID()}.tmp`
        await fs.writeFile(temp, JSON.stringify({ version: SETTINGS_VERSION, storeDir: target }), 'utf8')
        try {
          await fs.rename(temp, settingsFile)
        } catch (error) {
          await fs.unlink(temp).catch(() => {})
          throw error
        }
      } catch (error) {
        throw new ReviewError('SETTINGS_SAVE_FAILED', `保存资料目录设置失败：${safeErrorMessage(error)}`, 500)
      }
      storeDir = target
      storeDirDisplay = target.replace(/\\/g, '/')
      metaDir = path.join(target, META_DIR)
      contextCache.clear()
      committed = true
      return { storeDir: storeDirDisplay }
    } finally {
      if (probePath) await fs.unlink(probePath).catch(() => {})
      if (createdMeta && !committed && target) await fs.rmdir(path.join(target, META_DIR)).catch(() => {})
      if (!committed) for (const dir of createdDirs) await fs.rmdir(dir).catch(() => {})
      switchGate = null
      release()
    }
  }

  return {
    get storeDir() { return storeDirDisplay },
    switchStoreDir,

    async listCourseware() {
      activeLists += 1
      try {
        await waitForSwitch()
        const entries = await listCoursewareEntries()
        const items = []
        for (const entry of entries) {
          const id = idForName(entry.name)
          const record = await readRecord(id, entry.name, entry.stat)
          const summary = summaryFrom(record, entry.stat)
          summary.busy = busy.get(id) || null
          items.push(summary)
        }
        items.sort((a, b) => {
          const byTime = Date.parse(b.modifiedAt) - Date.parse(a.modifiedAt)
          return byTime !== 0 ? byTime : a.name.localeCompare(b.name, 'zh-CN')
        })
        return { files: items, storeDir: storeDirDisplay, uploadsInProgress: uploadsInProgress > 0 }
      } finally {
        activeLists -= 1
      }
    },

    async getCourseware(id, options = {}) {
      await waitForSwitch()
      activeExtractions += 1
      try {
        const loaded = await loadAndExtract(id, options)
        return { ...detailFrom(loaded.record, loaded.stat), busy: busy.get(id) || null }
      } finally {
        activeExtractions -= 1
      }
    },

    async saveUpload(rawName, stream, uploadOptions = {}) {
      await waitForSwitch()
      uploadsInProgress += 1
      try {
      const name = sanitizeUploadName(rawName)
      const format = formatForName(name)
      await ensureDirs()
      const parsedName = path.parse(name)
      let finalName = name
      for (let i = 1; i < 5000; i++) {
        try {
          await fs.access(path.join(storeDir, finalName))
          finalName = `${parsedName.name} (${i})${parsedName.ext}`
        } catch {
          break
        }
      }
      const finalPath = path.join(storeDir, finalName)
      if (path.dirname(finalPath) !== storeDir) throw new ReviewError('BAD_NAME', '文件名无效。', 400)
      const tempPath = path.join(metaDir, `.upload-${randomUUID()}.tmp`)
      const handle = await fs.open(tempPath, 'wx')
      let total = 0
      let head = Buffer.alloc(0)
      try {
        for await (const rawChunk of stream) {
          if (uploadOptions.signal && uploadOptions.signal.aborted) throw new ReviewError('ABORTED', '上传已取消。', 499)
          const chunk = Buffer.isBuffer(rawChunk) ? rawChunk : Buffer.from(rawChunk)
          total += chunk.length
          if (total > maxUploadBytes) {
            throw new ReviewError('TOO_LARGE', `资料超过 ${Math.floor(maxUploadBytes / 1024 / 1024)} MB 上限，未保存。`, 413)
          }
          if (head.length < 8) head = Buffer.concat([head, chunk.subarray(0, 8 - head.length)])
          await handle.write(chunk)
        }
      } catch (error) {
        await handle.close().catch(() => {})
        await fs.unlink(tempPath).catch(() => {})
        throw error
      }
      await handle.close()
      if (format.kind !== 'text' && !looksLikeZip(head) && !looksLikePpt(head)) {
        await fs.unlink(tempPath).catch(() => {})
        throw new ReviewError('BAD_FILE', '文件内容不是有效的 PPT/PPTX/DOCX（只是改了后缀的文件无法保存）。', 415)
      }
      try {
        await fs.rename(tempPath, finalPath)
      } catch (error) {
        // Never overwrite an existing original: choose another unique name.
        await fs.unlink(tempPath).catch(() => {})
        throw new ReviewError('SAVE_FAILED', `保存资料失败：${safeErrorMessage(error)}`, 500)
      }
      const stat = await fs.stat(finalPath)
      const id = idForName(finalName)
      const record = normalizeRecord(null, id, finalName, stat)
      return { file: summaryFrom(record, stat), storeDir: storeDirDisplay }
      } finally {
        uploadsInProgress -= 1
      }
    },

    async analyze(id, signal) {
      return withBusy(id, 'analyze', async () => {
        const loaded = await loadAndExtract(id)
        const extraction = loaded.record.extraction
        if (!extraction || extraction.ok !== true) {
          throw new ReviewError('EXTRACTION_FAILED', (extraction && extraction.error) || '未能抽取这份资料的文字内容。', 422)
        }
        const selection = requireSelection()
        const deckBudget = await deckBudgetFor(selection, signal)
        const messages = buildAnalysisMessages({
          name: loaded.record.name,
          slideCount: extraction.slideCount,
          text: extraction.text,
          deckBudget,
        })
        const result = await complete({ selection, system: messages.system, user: messages.user, signal })
        loaded.record.analysis = {
          content: result.content,
          generatedAt: new Date().toISOString(),
          model: result.model,
          deckTruncated: messages.truncated,
        }
        await writeRecord(loaded.record)
        return detailFrom(loaded.record, loaded.stat)
      })
    },

    async ask(id, question, signal) {
      const text = typeof question === 'string' ? question.trim() : ''
      if (text === '') throw new ReviewError('EMPTY_QUESTION', '请先输入想问的问题。', 400)
      if (text.length > MAX_QUESTION_CHARS) throw new ReviewError('QUESTION_TOO_LONG', `一次追问请控制在 ${MAX_QUESTION_CHARS} 字以内。`, 400)
      return withBusy(id, 'ask', async () => {
        const loaded = await loadAndExtract(id)
        const extraction = loaded.record.extraction
        if (!extraction || extraction.ok !== true) {
          throw new ReviewError('EXTRACTION_FAILED', (extraction && extraction.error) || '未能抽取这份资料的文字内容。', 422)
        }
        const selection = requireSelection()
        const deckBudget = await deckBudgetFor(selection, signal)
        const messages = buildFollowupMessages({
          name: loaded.record.name,
          slideCount: extraction.slideCount,
          text: extraction.text,
          deckBudget,
          analysis: loaded.record.analysis,
          chat: loaded.record.chat,
          question: text,
        })
        const result = await complete({ selection, system: messages.system, user: messages.user, signal })
        loaded.record.chat.push({ role: 'user', content: text, at: new Date().toISOString() })
        loaded.record.chat.push({ role: 'assistant', content: result.content, at: new Date().toISOString(), model: result.model })
        if (loaded.record.chat.length > MAX_CHAT_MESSAGES) {
          loaded.record.chat = loaded.record.chat.slice(-MAX_CHAT_MESSAGES)
        }
        await writeRecord(loaded.record)
        return detailFrom(loaded.record, loaded.stat)
      })
    },

    async summarize(rawIds, signal) {
      const ids = normalizeBatchIds(rawIds)
      const id = batchIdForIds(ids)
      return withBusy(id, 'batch', async () => {
        const startedAt = Date.now()
        await appendBatchLog({ event: 'start', id, count: ids.length })
        let phase = 'prepare'
        let details = {}
        try {
          const decks = []
          for (const fileId of ids) {
            const loaded = await loadAndExtract(fileId)
            const extraction = loaded.record.extraction
            if (!extraction || extraction.ok !== true) {
              throw new ReviewError('EXTRACTION_FAILED', `《${loaded.record.name}》没有可抽取的文字；请先取消勾选它，或回到单份资料点“重新抽取文字”。`, 422)
            }
            decks.push({ id: fileId, name: loaded.record.name, slideCount: extraction.slideCount, text: extraction.text })
          }
          decks.sort((a, b) => NAME_COLLATOR.compare(a.name, b.name))
          if (signal && signal.aborted) throw new ReviewError('ABORTED', '已取消生成。', 499)
          const selection = requireSelection()
          phase = 'context'
          const deckBudget = await deckBudgetFor(selection, signal)
          const messages = buildCombinedAnalysisMessages({ decks, deckBudget })
          details = {
            count: decks.length,
            chars: decks.reduce((sum, deck) => sum + deck.text.length, 0),
            budget: deckBudget,
            truncated: messages.truncated,
          }
          await appendBatchLog({ event: 'prepared', id, ms: Date.now() - startedAt, ...details })
          phase = 'model'
          const result = await complete({ selection, system: messages.system, user: messages.user, signal, timeoutMs: batchTimeoutMs })
          phase = 'write'
          const record = {
            version: 1,
            id,
            ids,
            sources: messages.decks.map((deck, index) => ({ ...deck, id: decks[index].id })),
            content: result.content,
            generatedAt: new Date().toISOString(),
            model: result.model,
            truncated: messages.truncated,
          }
          await writeBatch(record)
          await appendBatchLog({ event: 'done', id, ms: Date.now() - startedAt, ...details })
          return record
        } catch (error) {
          await appendBatchLog({ event: 'error', id, phase, ms: Date.now() - startedAt, code: error && error.code ? error.code : null, message: safeErrorMessage(error), ...details })
          throw error
        }
      })
    },

    async getBatch(rawIds) {
      await waitForSwitch()
      const ids = normalizeBatchIds(rawIds)
      const id = batchIdForIds(ids)
      const saved = await readBatch(id)
      return { id, ids, busy: busy.get(id) || null, batch: saved }
    },
  }
}
