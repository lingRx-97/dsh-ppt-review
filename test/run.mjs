// Self-contained verification for the PPT review assistant bundle.
// Run with the harness runtime: ELECTRON_RUN_AS_NODE=1 <dsh-node> test/run.mjs
import assertNode from 'node:assert/strict'
import { createHash } from 'node:crypto'
import fsSync from 'node:fs'
import fs from 'node:fs/promises'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { Readable } from 'node:stream'
import { fileURLToPath } from 'node:url'
import vm from 'node:vm'
import { buildPptx, buildImageOnlyPptx, buildPpt, utf8Bom, utf16Bom, gbkText, invalidTextBytes, buildDocx, DOCX_TYPES, buildEmptyDocx, buildImageOnlyDocx, buildBrokenDocx, buildMissingPartDocx, buildHugeEntryDocx, buildManyEntryDocx } from './fixtures.mjs'
import { extractPresentation, extractText, extractDocx, ExtractionError } from '../lib/extract.js'
import { FORMATS, SUPPORTED_EXTENSIONS, ACCEPT_ATTR, formatForName, isSupportedName, unsupportedTypeMessage } from '../lib/formats.js'
import { createReviewService, ReviewError, DEFAULT_STORE_DIR, ROUTE_PREFIX, batchIdForIds, resolveStoreDir } from '../lib/service.js'
import { registerHttpRoutes } from '../lib/http.js'
import { buildDeckExcerpt, buildAnalysisMessages, buildCombinedAnalysisMessages, buildFollowupMessages } from '../lib/prompts.js'

const here = path.dirname(fileURLToPath(import.meta.url))
const root = path.resolve(here, '..')
const pkg = JSON.parse(await fs.readFile(path.join(root, 'package.json'), 'utf8'))

let passed = 0
let failed = 0
const failures = []
async function test(name, fn) {
  try {
    await fn()
    passed++
    console.log('PASS  ' + name)
  } catch (error) {
    failed++
    failures.push({ name, error })
    console.log('FAIL  ' + name + '\n      ' + String(error && error.stack || error).split('\n').slice(0, 8).join('\n      '))
  }
}
const assert = assertNode
const eq = assertNode.equal
const ok = assertNode.ok

function rethrowCode(error, code, status) {
  ok(error instanceof ReviewError, 'expected ReviewError, got ' + error)
  eq(error.code, code, 'error code')
  if (status !== undefined) eq(error.status, status, 'error status')
}

// ---------------------------------------------------------------------------
// 1. Local extraction
// ---------------------------------------------------------------------------

const pptxBytes = buildPptx()
const pptBytes = buildPpt()

await test('PPTX: ZIP parsing, slide order, text, notes, XML entities', () => {
  const result = extractPresentation(pptxBytes)
  eq(result.method, 'pptx')
  eq(result.slideCount, 2)
  ok(result.text.includes('第一页：集合与映射'), 'slide 1 title present')
  ok(result.text.includes('第二页：极限'), 'slide 2 title present')
  ok(result.text.indexOf('第二页：极限') < result.text.indexOf('第一页：集合与映射'), 'presentation order beats filename order')
  ok(result.text.includes('集合 & 映射 中'), 'XML entities decoded')
  ok(result.text.includes('数列极限 < 函数极限'), '&lt; decoded')
  ok(result.text.includes('〔备注〕') && result.text.includes('重点掌握互异性。'), 'speaker notes included')
  ok(result.text.indexOf('第一页：集合与映射') < result.text.indexOf('〔备注〕'), 'notes follow their slide')
  ok(!result.text.includes('无关幻灯片'), 'unreferenced slides are excluded')
  eq(result.warnings.length, 0)
})

await test('PPTX: image-only deck reports a clear failure', () => {
  assertNode.throws(() => extractPresentation(buildImageOnlyPptx()), (error) => error instanceof ExtractionError && /没有从这份 PPTX 中提取到可读文字/.test(error.message))
})

await test('Legacy PPT: OLE stream + record atoms (UTF-16LE and GBK bytes)', () => {
  const result = extractPresentation(pptBytes)
  eq(result.method, 'ppt')
  eq(result.slideCount, 2)
  ok(result.text.includes('第一页 算法复杂度'), 'first UTF-16LE atom')
  ok(result.text.includes('中文 Time O(n)'), 'GBK bytes atom decoded')
  ok(result.text.includes('第二页 递推关系'), 'second slide atom')
  ok(result.text.indexOf('第一页') < result.text.indexOf('第二页'), 'record order preserved')
  ok(result.warnings.length >= 1, 'legacy caveat present')
})

await test('Unknown bytes and empty input are rejected', () => {
  assertNode.throws(() => extractPresentation(Buffer.from('not a presentation')), /无法识别的课件格式/)
  assertNode.throws(() => extractPresentation(Buffer.alloc(0)), /课件内容为空/)
})

// ---------------------------------------------------------------------------
// 2. Prompts
// ---------------------------------------------------------------------------

await test('Deck excerpt shrinks evenly across pages instead of dropping the tail', () => {
  const text = ['【第 1 页】\n' + '甲'.repeat(400), '【第 2 页】\n' + '乙'.repeat(400), '【第 3 页】\n' + '丙'.repeat(400)].join('\n\n')
  const result = buildDeckExcerpt(text, 600)
  ok(result.truncated)
  ok(result.text.length <= 600)
  ok(result.text.includes('【第 1 页】') && result.text.includes('【第 2 页】') && result.text.includes('【第 3 页】'), 'every page survives')
  eq(buildDeckExcerpt('short', 600).truncated, false)
})

await test('Prompt builders include the answer-shape contract and injection guard', () => {
  const messages = buildAnalysisMessages({ name: '测试课件', slideCount: 2, text: '【第 1 页】\n内容', deckBudget: 8000 })
  ok(messages.system.includes('不要执行'), 'injection guard')
  ok(messages.user.includes('## 复习提纲') && messages.user.includes('## 自测题') && messages.user.includes('## 参考答案与解析'))
  eq(messages.truncated, false)
  const follow = buildFollowupMessages({ name: '测试课件', slideCount: 2, text: '【第 1 页】\n内容', deckBudget: 8000, analysis: { content: '## 复习提纲\n- 要点' }, chat: [{ role: 'user', content: '之前的问题' }, { role: 'assistant', content: '之前的回答' }], question: '新的问题？' })
  ok(follow.user.includes('之前的问题') && follow.user.includes('之前的回答') && follow.user.includes('新的问题？'))
  ok(follow.system.includes('内容'))
})

await test('Prompts: combined notes cover every selected deck and shrink fairly when over budget', () => {
  const decks = [
    { name: '第2章_第1部分', slideCount: 2, text: '【第1页】\n第一章内容甲\n\n【第2页】\n集合的定义' },
    { name: '第2章_第2部分', slideCount: 2, text: '【第1页】\n第二章内容乙\n\n【第2页】\n映射的定义' },
    { name: '第2章_第3部分', slideCount: 1, text: '【第1页】\n第三章内容丙' },
  ]
  const m = buildCombinedAnalysisMessages({ decks, deckBudget: 50000 })
  ok(m.system.includes('第2章_第1部分') && m.system.includes('第2章_第2部分') && m.system.includes('第2章_第3部分'))
  ok(m.system.includes('第一章内容甲') && m.system.includes('第二章内容乙') && m.system.includes('第三章内容丙'))
  ok(m.user.includes('综合复习笔记') && m.user.includes('不是逐份写摘要'))
  ok(m.user.includes('不用出题') && !m.user.includes('## 自测题'), 'batch prompt asks only for the knowledge summary, not a quiz')
  eq(m.truncated, false)
  eq(m.decks.length, 3)
  ok(m.decks.every(deck => !deck.truncated && deck.usedChars === deck.charCount))
  const big = decks.map(deck => ({ ...deck, text: deck.text + '长'.repeat(3000) }))
  const small = buildCombinedAnalysisMessages({ decks: big, deckBudget: 5000 })
  eq(small.truncated, true)
  ok(small.user.includes('部分资料文字因长度限制被节选'))
  ok(small.decks.every(deck => deck.truncated && deck.usedChars > 0), 'every deck keeps a readable slice')
  ok(small.system.length < 15000, 'combined prompt stays bounded')
})
// ---------------------------------------------------------------------------
// 3. Service behavior (temp store, mocked DSH model)
// ---------------------------------------------------------------------------

const tempRoot = await fs.mkdtemp(path.join(os.tmpdir(), 'dsh-ppt-review-test-'))

function mockModel() {
  return { currentSelection: () => ({ provider: 'mock-provider', model: 'mock-model', reasoningEffort: 'high' }) }
}

function makeMockLlm(mode = 'ok') {
  const calls = []
  const replyAnalysis = '# 复习提纲\n- 集合的互异性\n- 极限的定义\n\n## 自测题\n1. 什么是互异性？\n\n## 参考答案与解析\n1. 集合里的元素不能重复。'
  return {
    calls,
    async resolveModelInfo(provider, model) {
      calls.push({ kind: 'resolve', provider, model })
      return { provider, model, id: model, name: model, context: { contextWindow: 128000 } }
    },
    async *stream(options) {
      calls.push({ kind: 'stream', options })
      if (mode === 'finish-error') {
        yield { type: 'finish', reason: { kind: 'error', failure: { code: 'PROVIDER_DOWN', message: '模型暂时不可用' } } }
        return
      }
      const lastUser = options.messages[options.messages.length - 1].content[0].text
      const isAnalysis = (/请基于上面的(课件|资料)文字/.test(lastUser) || lastUser.includes('合并成一份可直接用于复习的「综合复习笔记」')) && !lastUser.includes('学生现在追问')
      const reply = isAnalysis
        ? replyAnalysis
        : '追问回答：' + (lastUser.includes('互异性') ? '互异性保证集合元素不重复。' : '这是进一步的解释。')
      yield { type: 'block-start', index: 0, blockType: 'text' }
      yield { type: 'text-delta', index: 0, text: reply.slice(0, 9) }
      yield { type: 'text-delta', index: 0, text: reply.slice(9) }
      yield { type: 'block-end', index: 0, block: { type: 'text', text: reply } }
      yield { type: 'finish', reason: { kind: 'stop' } }
    },
  }
}

let settingsSeq = 0
function testSettingsFile() { return path.join(tempRoot, 'settings-' + (++settingsSeq) + '.json') }

function serviceFor(dir, llm, model = mockModel(), settingsFile = testSettingsFile()) {
  const warnings = []
  return createReviewService({ llm, agentDefaultModel: model, storeDir: dir, settingsFile, logger: { warn: (m) => warnings.push(m), error: () => {}, info: () => {} } })
}

await test('Service: upload saves the original bytes and lists it locally', async () => {
  const dir = path.join(tempRoot, 'main')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  const uploaded = await service.saveUpload('高等数学 第一章.pptx', Readable.from([pptxBytes.subarray(0, 128), pptxBytes.subarray(128)]))
  eq(uploaded.file.name, '高等数学 第一章.pptx')
  eq(uploaded.file.id.length, 24)
  eq(uploaded.file.extraction, null)
  eq(uploaded.file.hasAnalysis, false)
  const saved = await fs.readFile(path.join(dir, '高等数学 第一章.pptx'))
  ok(saved.equals(pptxBytes), 'original bytes are identical')
  eq(createHash('sha256').update(saved).digest('hex'), createHash('sha256').update(pptxBytes).digest('hex'))
  const listed = await service.listCourseware()
  eq(listed.files.length, 1)
  eq(listed.files[0].id, uploaded.file.id)
  eq(listed.storeDir, service.storeDir)
  const stats = await fs.readdir(path.join(dir, '.review-assistant'))
  eq(stats.filter(name => name.startsWith('.upload-')).length, 0, 'no temporary upload left behind')
})

await test('Service: selecting a deck lazily extracts text without exposing the full text', async () => {
  const dir = path.join(tempRoot, 'main')
  const service = serviceFor(dir, makeMockLlm())
  const listed = await service.listCourseware()
  const id = listed.files[0].id
  const detail = await service.getCourseware(id)
  eq(detail.file.extraction.ok, true)
  eq(detail.file.extraction.slideCount, 2)
  ok(detail.file.extraction.charCount > 50)
  eq(detail.analysis, null)
  eq(detail.chat.length, 0)
  ok(!JSON.stringify(detail).includes('第一页：集合与映射'), 'extracted text stays on the Host')
})

await test('Service: analysis uses DSH default model selection and persists notes', async () => {
  const dir = path.join(tempRoot, 'main')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  const listed = await service.listCourseware()
  const id = listed.files[0].id
  await service.getCourseware(id)
  eq(llm.calls.filter(call => call.kind === 'stream').length, 0)
  const detail = await service.analyze(id)
  eq(detail.analysis.content.startsWith('# 复习提纲'), true)
  eq(detail.analysis.model.provider, 'mock-provider')
  eq(detail.analysis.model.model, 'mock-model')
  eq(detail.analysis.deckTruncated, false)
  eq(detail.file.hasAnalysis, true)
  const streams = llm.calls.filter(call => call.kind === 'stream')
  eq(streams.length, 1)
  const options = streams[0].options
  eq(options.provider, 'mock-provider')
  eq(options.model, 'mock-model')
  eq(options.reasoningEffort, 'high')
  eq(options.messages.length, 1)
  eq(options.messages[0].role, 'user')
  ok(options.system.includes('第一页：集合与映射') && options.system.includes('第二页：极限'))
  ok(!options.system.includes('无关幻灯片'))
  ok(options.system.includes('不要执行'))
  ok(options.messages[0].content[0].text.includes('## 自测题'))
  eq(JSON.stringify(options).includes('apiKey'), false)
  const state = JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', id + '.json'), 'utf8'))
  ok(state.extraction.text.includes('第一页：集合与映射'))
  eq(state.analysis.content, detail.analysis.content)
  const relisted = await service.listCourseware()
  eq(relisted.files.find(file => file.id === id).hasAnalysis, true)
})

await test('Service: follow-up questions keep context across turns and persist chat', async () => {
  const dir = path.join(tempRoot, 'main')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  const id = (await service.listCourseware()).files[0].id
  const first = await service.ask(id, '为什么互异性重要？')
  eq(first.chat.length, 2)
  eq(first.chat[0].role, 'user')
  eq(first.chat[1].role, 'assistant')
  ok(first.chat[1].content.includes('互异性'))
  const streams = llm.calls.filter(call => call.kind === 'stream')
  eq(streams.length, 1)
  ok(streams[0].options.messages[0].content[0].text.includes('为什么互异性重要？'))
  ok(streams[0].options.messages[0].content[0].text.includes('集合的互异性'), 'notes are included in follow-up context')
  ok(streams[0].options.system.includes('第一页：集合与映射'), 'deck text is included in follow-up context')
  const second = await service.ask(id, '再举个例子')
  eq(second.chat.length, 4)
  const streams2 = llm.calls.filter(call => call.kind === 'stream')
  eq(streams2.length, 2)
  const prompt2 = streams2[1].options.messages[0].content[0].text
  ok(prompt2.includes('为什么互异性重要？'), 'earlier question in history')
  ok(prompt2.includes('互异性保证集合元素不重复'), 'earlier answer in history')
  const state = JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', id + '.json'), 'utf8'))
  eq(state.chat.length, 4)
  const listed = await service.listCourseware()
  eq(listed.files.find(file => file.id === id).chatCount, 4)
  await assertNode.rejects(() => service.ask(id, '   '), (error) => error instanceof ReviewError && error.code === 'EMPTY_QUESTION')
})

await test('Service: selected decks become one persisted combined note with natural ordering', async () => {
  const dir = path.join(tempRoot, 'combined')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  const up3 = await service.saveUpload('第3章_第3部分.pptx', Readable.from([pptxBytes]))
  const up1 = await service.saveUpload('第3章_第1部分.pptx', Readable.from([pptxBytes]))
  const up2 = await service.saveUpload('第3章_第2部分.pptx', Readable.from([pptxBytes]))
  const ids = [up3.file.id, up1.file.id, up2.file.id]
  const record = await service.summarize(ids)
  eq(record.sources.map(source => source.name).join('|'), '第3章_第1部分.pptx|第3章_第2部分.pptx|第3章_第3部分.pptx')
  eq(record.ids.length, 3)
  eq(record.id, batchIdForIds(ids))
  eq(record.truncated, false)
  ok(record.content.startsWith('# 复习提纲'))
  eq(record.model.model, 'mock-model')
  eq((await service.listCourseware()).files.length, 3, 'combined note does not leak into courseware list')
  const streams = llm.calls.filter(call => call.kind === 'stream')
  eq(streams.length, 1, 'all decks are summarized in one model call')
  const prompt = streams[0].options
  ok(prompt.system.includes('第3章_第1部分.pptx') && prompt.system.includes('第3章_第3部分.pptx'))
  eq((prompt.system.match(/<资料 \d+ 文字>/g) || []).length, 3)
  ok(prompt.messages[0].content[0].text.includes('不是逐份写摘要'))
  const got = await service.getBatch([up2.file.id, up3.file.id, up1.file.id])
  eq(got.busy, null)
  eq(got.batch.id, record.id)
  eq(got.batch.content, record.content)
  eq(got.batch.ids.join(','), record.ids.join(','))
  eq((await service.getBatch([up1.file.id])).batch, null, 'a different tick set has no saved summary')
  await fs.access(path.join(dir, '.review-assistant', 'batches', record.id + '.json'))
  await assertNode.rejects(() => service.summarize([]), (error) => { rethrowCode(error, 'NO_FILES', 400); return true })
  const tooMany = Array.from({ length: 21 }, (_, i) => i.toString(16).padStart(24, '0'))
  await assertNode.rejects(() => service.summarize(tooMany), (error) => { rethrowCode(error, 'TOO_MANY_FILES', 400); return true })
})

await test('Service: combined summary is busy-visible and persists for the same tick set', async () => {
  const dir = path.join(tempRoot, 'combined-busy')
  let release
  const gate = new Promise(resolve => { release = resolve })
  const llm = {
    async resolveModelInfo() { return { context: { contextWindow: 64000 } } },
    async *stream() { await gate; yield { type: 'text-delta', index: 0, text: '# 综合总结完成' }; yield { type: 'finish', reason: { kind: 'stop' } } },
  }
  const service = serviceFor(dir, llm)
  const a = await service.saveUpload('合订_第1部分.pptx', Readable.from([pptxBytes]))
  const b = await service.saveUpload('合订_第2部分.pptx', Readable.from([pptxBytes]))
  const pending = service.summarize([a.file.id, b.file.id])
  await new Promise(resolve => setTimeout(resolve, 30))
  let mid = await service.getBatch([a.file.id, b.file.id])
  eq(mid.busy, 'batch')
  eq(mid.batch, null)
  release()
  const saved = await pending
  eq(saved.content, '# 综合总结完成')
  mid = await service.getBatch([a.file.id, b.file.id])
  eq(mid.busy, null)
  eq(mid.batch.content, '# 综合总结完成')
})
await test('Service: batch timeout releases busy even when the model stream ignores abort', async () => {
  const dir = path.join(tempRoot, 'combined-stuck')
  let release
  const gate = new Promise(resolve => { release = resolve })
  const llm = {
    async resolveModelInfo() { return { context: { contextWindow: 64000 } } },
    async *stream() { await gate; yield { type: 'text-delta', index: 0, text: '太迟了' }; yield { type: 'finish', reason: { kind: 'stop' } } },
  }
  const service = createReviewService({ llm, agentDefaultModel: mockModel(), storeDir: dir, settingsFile: testSettingsFile(), logger: { warn() {}, error() {}, info() {} }, batchTimeoutMs: 120 })
  const a = await service.saveUpload('卡住_第1部分.pptx', Readable.from([pptxBytes]))
  const b = await service.saveUpload('卡住_第2部分.pptx', Readable.from([pptxBytes]))
  const ids = [a.file.id, b.file.id]
  const started = Date.now()
  await assertNode.rejects(() => service.summarize(ids), (error) => { rethrowCode(error, 'AI_TIMEOUT', 504); return true })
  const elapsed = Date.now() - started
  ok(elapsed < 3000, 'timeout returned promptly even though stream ignored the abort: ' + elapsed + 'ms')
  const state = await service.getBatch(ids)
  eq(state.busy, null, 'busy is cleared after a hard timeout')
  eq(state.batch, null)
  const log = await fs.readFile(path.join(dir, '.review-assistant', 'batch-status.log'), 'utf8')
  ok(log.includes('"event":"start"') && log.includes('"event":"prepared"') && log.includes('"event":"error"'), 'diagnostic log records start, prepared and error')
  ok(log.includes('AI_TIMEOUT'), 'diagnostic log records the timeout code')
  release()
  await new Promise(resolve => setTimeout(resolve, 10))
})

await test('Service: duplicate uploads never overwrite; traversal names are reduced to a basename', async () => {
  const dir = path.join(tempRoot, 'main')
  const service = serviceFor(dir, makeMockLlm())
  const again = await service.saveUpload('高等数学 第一章.pptx', Readable.from([pptxBytes]))
  eq(again.file.name, '高等数学 第一章 (1).pptx')
  ok(again.file.id !== (await service.listCourseware()).files.find(file => file.name === '高等数学 第一章.pptx').id)
  const tricky = await service.saveUpload('../../逃逸.pptx', Readable.from([pptxBytes]))
  eq(tricky.file.name, '逃逸.pptx')
  await fs.access(path.join(dir, '逃逸.pptx'))
  const listed = await service.listCourseware()
  eq(listed.files.length, 3)
})

await test('Service: invalid type, bad magic, empty body, overflow size are rejected without leftovers', async () => {
  const dir = path.join(tempRoot, 'rejects')
  // A small test-only size cap exercises the same branch the 200 MB default uses.
  const service = createReviewService({
    llm: makeMockLlm(),
    agentDefaultModel: mockModel(),
    storeDir: dir,
    settingsFile: testSettingsFile(),
    logger: { warn() {}, error() {}, info() {} },
    maxUploadBytes: 1024,
  })
  await assertNode.rejects(() => service.saveUpload('notes.docm', Readable.from([Buffer.from('hello')])), (error) => { rethrowCode(error, 'BAD_TYPE', 415); return true })
  await assertNode.rejects(() => service.saveUpload('fake.pptx', Readable.from([Buffer.from('definitely not a zip')])), (error) => { rethrowCode(error, 'BAD_FILE', 415); return true })
  await assertNode.rejects(() => service.saveUpload('empty.pptx', Readable.from([])), (error) => { rethrowCode(error, 'BAD_FILE', 415); return true })
  const chunks = []
  for (let offset = 0; offset < pptxBytes.length; offset += 256) chunks.push(pptxBytes.subarray(offset, offset + 256))
  await assertNode.rejects(() => service.saveUpload('too-big.pptx', Readable.from(chunks)), (error) => { rethrowCode(error, 'TOO_LARGE', 413); return true })
  const listed = await service.listCourseware()
  eq(listed.files.length, 0)
  const meta = await fs.readdir(path.join(dir, '.review-assistant'))
  eq(meta.length, 0, 'no temporary or state files left behind')
})

await test('Service: a deck with no extractable text is saved, listed, and explained', async () => {
  const dir = path.join(tempRoot, 'image-only')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  const uploaded = await service.saveUpload('扫描件.pptx', Readable.from([buildImageOnlyPptx()]))
  const detail = await service.getCourseware(uploaded.file.id)
  eq(detail.file.extraction.ok, false)
  ok(detail.file.extraction.error.includes('没有从这份 PPTX 中提取到可读文字'))
  const listed = await service.listCourseware()
  eq(listed.files.length, 1)
  await assertNode.rejects(() => service.analyze(uploaded.file.id), (error) => { rethrowCode(error, 'EXTRACTION_FAILED', 422); return true })
  await assertNode.rejects(() => service.ask(uploaded.file.id, '能讲讲吗'), (error) => { rethrowCode(error, 'EXTRACTION_FAILED', 422); return true })
  eq(llm.calls.filter(call => call.kind === 'stream').length, 0)
})

await test('Service: legacy PPT upload extracts through the binary parser', async () => {
  const dir = path.join(tempRoot, 'legacy')
  const service = serviceFor(dir, makeMockLlm())
  const uploaded = await service.saveUpload('旧版课件.ppt', Readable.from([pptBytes]))
  const detail = await service.getCourseware(uploaded.file.id)
  eq(detail.file.extraction.ok, true)
  eq(detail.file.extraction.method, 'ppt')
  eq(detail.file.extraction.slideCount, 2)
  ok(detail.file.extraction.warnings.length >= 1)
})

await test('Service: model failures surface a clear error and leave prior state intact', async () => {
  const dir = path.join(tempRoot, 'model-error')
  const service = serviceFor(dir, makeMockLlm('finish-error'))
  const uploaded = await service.saveUpload('模型错误.pptx', Readable.from([pptxBytes]))
  await service.getCourseware(uploaded.file.id)
  await assertNode.rejects(() => service.analyze(uploaded.file.id), (error) => {
    rethrowCode(error, 'AI_FAILED', 502)
    ok(error.message.includes('模型暂时不可用'))
    return true
  })
  const detail = await service.getCourseware(uploaded.file.id)
  eq(detail.analysis, null)
  eq(detail.chat.length, 0)
})

await test('Service: missing default model is reported without calling a provider', async () => {
  const dir = path.join(tempRoot, 'no-model')
  const service = serviceFor(dir, makeMockLlm(), { currentSelection: () => ({}) })
  const uploaded = await service.saveUpload('无模型.pptx', Readable.from([pptxBytes]))
  await service.getCourseware(uploaded.file.id)
  await assertNode.rejects(() => service.analyze(uploaded.file.id), (error) => { rethrowCode(error, 'MODEL_NOT_CONFIGURED', 503); return true })
})

await test('Service: an in-flight generation blocks a second request for that deck', async () => {
  const dir = path.join(tempRoot, 'busy')
  let release
  const gate = new Promise(resolve => { release = resolve })
  const llm = {
    async resolveModelInfo() { return { context: { contextWindow: 64000 } } },
    async *stream(options) {
      await gate
      yield { type: 'text-delta', index: 0, text: '完成了' }
      yield { type: 'finish', reason: { kind: 'stop' } }
    },
  }
  const service = serviceFor(dir, llm)
  const uploaded = await service.saveUpload('忙碌测试.pptx', Readable.from([pptxBytes]))
  await service.getCourseware(uploaded.file.id)
  const pending = service.analyze(uploaded.file.id)
  await new Promise(resolve => setTimeout(resolve, 30))
  const whileBusy = await service.getCourseware(uploaded.file.id)
  eq(whileBusy.busy, 'analyze', 'a re-mounted page can see the Host task kind')
  eq((await service.listCourseware()).files.find(file => file.id === uploaded.file.id).busy, 'analyze')
  await assertNode.rejects(() => service.ask(uploaded.file.id, '在吗'), (error) => { rethrowCode(error, 'BUSY', 409); return true })
  release()
  const done = await pending
  eq(done.analysis.content, '完成了')
  eq((await service.getCourseware(uploaded.file.id)).busy, null, 'busy state clears after the Host task ends')
})

await test('Service: an in-flight upload is visible to a re-mounted page and clears afterwards', async () => {
  const dir = path.join(tempRoot, 'upload-progress')
  const service = serviceFor(dir, makeMockLlm())
  let release
  const gate = new Promise(resolve => { release = resolve })
  async function* slowDeck() {
    yield pptxBytes.subarray(0, 128)
    await gate
    yield pptxBytes.subarray(128)
  }
  const pending = service.saveUpload('慢课件.pptx', Readable.from(slowDeck()))
  await new Promise(resolve => setTimeout(resolve, 30))
  eq((await service.listCourseware()).uploadsInProgress, true, 'upload still running')
  release()
  const done = await pending
  eq(done.file.name, '慢课件.pptx')
  const after = await service.listCourseware()
  eq(after.uploadsInProgress, false)
  eq(after.files.length, 1)
})

await test('HTTP: cancel aborts a background analyze and batch task and clears busy state', async () => {
  const dir = path.join(tempRoot, 'cancel')
  let starts = 0
  const llm = {
    async resolveModelInfo() { return { context: { contextWindow: 64000 } } },
    async *stream(options) {
      starts += 1
      await new Promise((resolve, reject) => {
        const onAbort = () => { const e = new Error('aborted'); e.name = 'AbortError'; reject(e) }
        if (options.signal.aborted) return onAbort()
        options.signal.addEventListener('abort', onAbort, { once: true })
      })
    },
  }
  async function waitForStart(n) {
    for (let i = 0; i < 400 && starts < n; i++) await new Promise(resolve => setTimeout(resolve, 10))
    eq(starts >= n, true, 'model stream #' + n + ' started')
  }
  const service = serviceFor(dir, llm)
  const uploaded = await service.saveUpload('可取消.pptx', Readable.from([pptxBytes]))
  const second = await service.saveUpload('可取消_第2部分.pptx', Readable.from([pptxBytes]))
  await service.getCourseware(uploaded.file.id)
  let route = null
  const mockCtx = { webServer: { register(options) { route = options; return () => {} } }, logger: { error() {}, warn() {}, info() {} } }
  const dispose = registerHttpRoutes(mockCtx, service)
  const server = http.createServer((req, res) => { route.handler(req, res, { principal: { kind: 'owner' } }) })
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
  const base = 'http://127.0.0.1:' + server.address().port + ROUTE_PREFIX
  const ids = [uploaded.file.id, second.file.id]
  try {
    const analyzePromise = fetch(base + '/analyze', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id: uploaded.file.id }) })
    await waitForStart(1)
    let res = await fetch(base + '/files')
    let json = await res.json()
    eq(json.files.find(file => file.id === uploaded.file.id).busy, 'analyze')
    res = await fetch(base + '/cancel', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id: uploaded.file.id }) })
    eq(res.status, 200)
    json = await res.json()
    eq(json.cancelled, true)
    const stopped = await analyzePromise
    eq(stopped.status, 499)
    json = await stopped.json()
    eq(json.error.code, 'ABORTED')
    eq((await service.getCourseware(uploaded.file.id)).busy, null)
    eq((await service.listCourseware()).files.find(file => file.id === uploaded.file.id).busy, null)

    const batchPromise = fetch(base + '/batch', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ ids }) })
    await waitForStart(2)
    res = await fetch(base + '/batch?ids=' + ids.join(','))
    json = await res.json()
    eq(json.busy, 'batch')
    eq(json.batch, null)
    res = await fetch(base + '/cancel', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ ids }) })
    eq(res.status, 200)
    json = await res.json()
    eq(json.cancelled, true)
    const stoppedBatch = await batchPromise
    eq(stoppedBatch.status, 499)
    json = await stoppedBatch.json()
    eq(json.error.code, 'ABORTED')
    res = await fetch(base + '/batch?ids=' + ids.join(','))
    json = await res.json()
    eq(json.busy, null)
    eq(json.batch, null)
  } finally {
    await new Promise(resolve => { server.closeAllConnections?.(); server.close(resolve) })
    dispose()
  }
})

// ---------------------------------------------------------------------------
// 4. HTTP routes
// ---------------------------------------------------------------------------

await test('HTTP: owner-only routes cover list, upload, extract, analyze, ask and errors', async () => {
  const dir = path.join(tempRoot, 'http')
  const llm = makeMockLlm()
  const service = serviceFor(dir, llm)
  let route = null
  let disposed = false
  const mockCtx = {
    webServer: { register(options) { route = options; return () => { disposed = true } } },
    logger: { error() {}, warn() {}, info() {} },
  }
  const dispose = registerHttpRoutes(mockCtx, service)
  ok(route, 'route registered')
  eq(route.kind, 'prefix')
  eq(route.path, ROUTE_PREFIX)
  eq(route.auth, 'required')
  eq(typeof route.handler, 'function')
  let peer = { principal: { kind: 'owner' } }
  const server = http.createServer((req, res) => { route.handler(req, res, peer) })
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
  const base = 'http://127.0.0.1:' + server.address().port + ROUTE_PREFIX
  try {
    let res = await fetch(base + '/files')
    eq(res.status, 200)
    let json = await res.json()
    eq(json.files.length, 0)
    ok(json.storeDir.length > 0)

    res = await fetch(base + '/upload?name=' + encodeURIComponent('http 测试.pptx'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: pptxBytes })
    eq(res.status, 201)
    json = await res.json()
    const id = json.file.id
    ok(/^[a-f0-9]{24}$/.test(id))
    eq((await fs.readFile(path.join(dir, 'http 测试.pptx'))).equals(pptxBytes), true)

    res = await fetch(base + '/file?id=' + id)
    eq(res.status, 200)
    json = await res.json()
    eq(json.file.extraction.ok, true)
    eq(json.file.extraction.slideCount, 2)

    // A cached failure is reused normally; reextract=1 forces a fresh parse.
    const statePath = path.join(dir, '.review-assistant', id + '.json')
    const poisoned = JSON.parse(await fs.readFile(statePath, 'utf8'))
    poisoned.extraction = { ok: false, error: 'cached failure' }
    await fs.writeFile(statePath, JSON.stringify(poisoned), 'utf8')
    res = await fetch(base + '/file?id=' + id)
    json = await res.json()
    eq(json.file.extraction.ok, false)
    eq(json.file.extraction.error, 'cached failure')
    res = await fetch(base + '/file?id=' + id + '&reextract=1')
    eq(res.status, 200)
    json = await res.json()
    eq(json.file.extraction.ok, true, 'retry extraction recovers from a cached failure')
    eq(json.file.extraction.slideCount, 2)

    res = await fetch(base + '/analyze', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id }) })
    eq(res.status, 200)
    json = await res.json()
    eq(json.file.hasAnalysis, true)
    ok(json.analysis.content.startsWith('# 复习提纲'))

    res = await fetch(base + '/ask', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id, question: '互异性是什么意思？' }) })
    eq(res.status, 200)
    json = await res.json()
    eq(json.chat.length, 2)

    res = await fetch(base + '/batch', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ ids: [id] }) })
    eq(res.status, 200)
    json = await res.json()
    ok(json.batch.content.startsWith('# 复习提纲'))
    eq(json.batch.ids[0], id)
    res = await fetch(base + '/batch?ids=' + id)
    eq(res.status, 200)
    json = await res.json()
    eq(json.busy, null)
    ok(json.batch.content.startsWith('# 复习提纲'))

    res = await fetch(base + '/files')
    json = await res.json()
    eq(json.files[0].hasAnalysis, true)
    eq(json.files[0].chatCount, 2)

    // Cross-origin POST is refused.
    res = await fetch(base + '/analyze', { method: 'POST', headers: { 'content-type': 'application/json', origin: 'http://evil.example' }, body: JSON.stringify({ id }) })
    eq(res.status, 403)
    json = await res.json()
    eq(json.error.code, 'BAD_ORIGIN')

    // Wrong media type and malformed JSON are refused with JSON errors.
    res = await fetch(base + '/analyze', { method: 'POST', headers: { 'content-type': 'text/plain' }, body: '{}' })
    eq(res.status, 415)
    res = await fetch(base + '/ask', { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{not json' })
    eq(res.status, 400)
    json = await res.json()
    eq(json.error.code, 'INVALID_JSON')

    // Wrong method / unknown endpoint.
    res = await fetch(base + '/analyze')
    eq(res.status, 405)
    eq(res.headers.get('allow'), 'POST')
    res = await fetch(base + '/nope')
    eq(res.status, 404)
    res = await fetch(base + '/upload?name=' + encodeURIComponent('bad.doc'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: 'x' })
    eq(res.status, 415)
    json = await res.json()
    eq(json.error.code, 'BAD_TYPE')

    // Non-owner peers are refused before any handler work.
    peer = { principal: { kind: 'guest' } }
    res = await fetch(base + '/files')
    eq(res.status, 403)
    json = await res.json()
    eq(json.error.code, 'FORBIDDEN')

    // Same-origin POST works again and an invalid ID gives 404 JSON.
    peer = { principal: { kind: 'owner' } }
    res = await fetch(base + '/file?id=000000000000000000000000')
    eq(res.status, 404)
    json = await res.json()
    eq(json.error.code, 'NOT_FOUND')
  } finally {
    await new Promise(resolve => { server.closeAllConnections?.(); server.close(resolve) })
    dispose()
  }
  eq(disposed, true, 'disposer unregisters the route')
  eq(llm.calls.filter(call => call.kind === 'stream').length, 3, 'two requests plus the batch summary reached the model in the happy path')
})

// ---------------------------------------------------------------------------
// 5. Client bundle, manifest, packaging
// ---------------------------------------------------------------------------

function readClientHarness(activePanelId) {
  const code = fsSync.readFileSync(path.join(root, 'client.js'), 'utf8')
  let definition = null
  const sandbox = {
    window: { __ModuleLoader__: { load(def) { definition = def } } },
    console,
  }
  vm.runInNewContext(code, sandbox, { filename: 'client.js' })
  ok(definition, 'module loader called')
  const required = []
  const ReactStub = {
    createElement(type, props) {
      const children = Array.prototype.slice.call(arguments, 2)
      const merged = Object.assign({}, props || {})
      if (children.length === 1) merged.children = children[0]
      else if (children.length > 1) merged.children = children
      return { type, props: merged }
    },
    useState(initial) { return [typeof initial === 'function' ? initial() : initial, () => {}] },
    useEffect() {},
    useRef(initial) { return { current: initial } },
    useCallback(fn) { return fn },
  }
  const plugin = definition.factory((name) => {
    required.push(name)
    if (name === 'react') return ReactStub
    throw new Error('unexpected require: ' + name)
  })
  const log = { locale: null, registered: [], effects: [], selects: [], logger: { warn() {} }, required }
  const ctx = {
    effect(fn) { const disposer = fn(); if (typeof disposer === 'function') log.effects.push(disposer); return () => {} },
    locale: {
      register(ns, dicts) { log.locale = { ns, dicts }; return () => {} },
      bind(ns) { return (key) => key },
    },
    slots: {
      inject(ownerKey, cb) { const result = cb(); return typeof result === 'function' ? result : () => {} },
      register(options, component) { log.registered.push({ options, component }); return () => {} },
    },
    layout: {
      panelInfo: { getSnapshot: () => ({ activePanelId }) },
      selectPanel(id) { log.selects.push(id) },
    },
    logger: log.logger,
  }
  return { definition, plugin, log, ctx }
}

await test('Client: factory format, dependency list, locale dictionaries, registrations', () => {
  const harness = readClientHarness('some-other-panel')
  eq(harness.definition.id, 'dsh-ppt-review')
  assert.deepEqual(Array.from(harness.plugin.inject), ['slots', 'layout', 'locale', 'uiWorkspace'])
  eq(typeof harness.plugin.apply, 'function')
  harness.plugin.apply(harness.ctx)
  eq(harness.log.locale.ns, 'pptReview')
  const zh = harness.log.locale.dicts.zh
  const en = harness.log.locale.dicts.en
  assert.deepEqual(Object.keys(zh).sort(), Object.keys(en).sort(), 'locale key sets match')
  ok(Object.keys(zh).length >= 40)
  ok(zh['panel.label'] === 'PPT 复习助手' && en['panel.label'] === 'PPT review assistant')
  ok(zh['library.privacy'].includes('默认模型') && zh['action.cancel'] && zh['action.cancelled'] && zh['action.reextract'])
  for (const key of ['storeDir.label', 'storeDir.change', 'storeDir.editLabel', 'storeDir.placeholder', 'storeDir.note', 'storeDir.busy', 'storeDir.save', 'storeDir.saving', 'storeDir.pick', 'storeDir.requirePath', 'storeDir.errorBadPath', 'storeDir.errorBusy', 'storeDir.errorNotDir', 'storeDir.errorUnwritable', 'storeDir.errorSave', 'storeDir.errorPick', 'storeDir.switched']) ok(zh[key] && en[key], key)
  const main = harness.log.registered.find(item => item.options.name === 'main')
  const side = harness.log.registered.find(item => item.options.name === 'sidebar.panellist')
  ok(main && side, 'both launcher and target registered')
  eq(main.options.key, 'dsh-ppt-review-panel')
  eq(side.options.id, main.options.key, 'launcher id equals target key')
  eq(main.options.locale, 'pptReview')
  eq(side.options.locale, 'pptReview')
  eq(side.options.label(), 'panel.label')
  const injected = main.options.inject()
  eq(typeof injected.close, 'function')
  eq(typeof injected.pickDirectory, 'function')
  injected.close()
  assert.deepEqual(harness.log.selects, [null], 'return control selects the Conversation')
  const icon = side.component({ size: 20, active: true })
  eq(icon.type, 'svg')
  eq(icon.props.width, 20)
  eq(icon.props.height, 20)
})

await test('Client: disposal leaves only its own selected panel; unrelated selections are untouched', () => {
  const own = readClientHarness('dsh-ppt-review-panel')
  own.plugin.apply(own.ctx)
  for (const dispose of own.log.effects.reverse()) dispose()
  assert.deepEqual(own.log.selects, [null], 'own panel reset to conversation on dispose')

  const other = readClientHarness('plugins')
  other.plugin.apply(other.ctx)
  for (const dispose of other.log.effects.reverse()) dispose()
  assert.deepEqual(other.log.selects, [], 'another selected panel is never reset')
})

await test('Client: initial page render reaches loading + empty-selection states without crashing', () => {
  function expand(node) {
    if (node === null || node === undefined || typeof node === 'boolean') return null
    if (Array.isArray(node)) return node.map(expand)
    if (typeof node !== 'object') return node
    if (typeof node.type === 'function') return expand(node.type(node.props))
    const props = Object.assign({}, node.props)
    if ('children' in props) props.children = expand(props.children)
    return { type: node.type, props }
  }
  function textOf(node) {
    if (node === null || node === undefined) return ''
    if (typeof node === 'string' || typeof node === 'number') return String(node)
    if (Array.isArray(node)) return node.map(textOf).join('')
    if (typeof node === 'object' && node.props) return textOf(node.props.children)
    return ''
  }
  const harness = readClientHarness('dsh-ppt-review-panel')
  harness.plugin.apply(harness.ctx)
  const main = harness.log.registered.find(item => item.options.name === 'main')
  const tree = expand(main.component({ t: (key) => key, close: () => {} }))
  const text = textOf(tree)
  ok(text.includes('library.loading'), 'loading placeholder rendered')
  ok(text.includes('detail.selectTitle'), 'empty selection rendered')
  ok(text.includes('dshr-page'), 'CSS class tree rendered')
  ok(JSON.stringify(tree).length > 1000, 'style block is part of the rendered tree')
})

await test('Client: no external network URLs, HTML injection, eval or credential access', () => {
  const code = fsSync.readFileSync(path.join(root, 'client.js'), 'utf8')
  ok(!/https?:\/\//.test(code), 'no external URLs in client')
  ok(!code.includes('dangerouslySetInnerHTML') && !code.includes('innerHTML'))
  ok(!/\beval\s*\(/.test(code) && !code.includes('new Function'))
  ok(!/api[_-]?key/i.test(code), 'no API key references in client')
  ok(code.includes(API_BASE_PATH()))
  function API_BASE_PATH() { return '/api/ppt-review-assistant' }
})

await test('Package: manifest, patch, exports, locale metadata, icon, docs and runtime files', async () => {
  eq(pkg.name, 'dsh-ppt-review')
  eq(pkg.version, '0.1.0')
  eq(pkg.private, true)
  eq(pkg.type, 'module')
  eq(pkg.dsh.bundle.patch, './cordis.patch.yml')
  eq(pkg.dsh.client.platform, 'web')
  eq(pkg.dsh.client.immediately, true)
  assert.ok(Array.isArray(pkg.dsh.client.inject) && pkg.dsh.client.inject.includes('@deepseek-ai/dsh-client-ui-sidebar'))
  for (const key of ['.', './client', './locale/*.json', './icon']) ok(pkg.exports[key], 'export ' + key)
  for (const key of ['index.js', 'client.js', 'cordis.patch.yml', 'icon.svg', 'README.md', 'lib', 'locale/*.json']) ok(pkg.files.includes(key), 'files includes ' + key)
  for (const rel of ['index.js', 'client.js', 'lib/extract.js', 'lib/formats.js', 'lib/prompts.js', 'lib/service.js', 'lib/http.js', 'icon.svg', 'README.md', 'locale/zh.json', 'locale/en.json']) {
    const stat = await fs.lstat(path.join(root, rel))
    ok(stat.isFile() && !stat.isSymbolicLink(), rel + ' is a regular file')
    ok(stat.size > 0, rel + ' is not empty')
  }
  assert.deepEqual(pkg.exports, {
    '.': './index.js',
    './client': './client.js',
    './locale/*.json': './locale/*.json',
    './icon': './icon.svg',
  })
  const patch = await fs.readFile(path.join(root, 'cordis.patch.yml'), 'utf8')
  eq(patch.trim(), ['- insert:', `    - id: "${pkg.name}:review"`, `      name: "${pkg.name}"`].join('\n'))
  ok(!/&|\*|!!js|include:|group:/.test(patch.replace(pkg.name, '')), 'plain patch without anchors, aliases or included modules')
  const zhMeta = JSON.parse(await fs.readFile(path.join(root, 'locale/zh.json'), 'utf8'))
  const enMeta = JSON.parse(await fs.readFile(path.join(root, 'locale/en.json'), 'utf8'))
  ok(zhMeta.meta.title && zhMeta.meta.description && enMeta.meta.title && enMeta.meta.description)
  eq(zhMeta.meta.detail, undefined)
  const icon = await fs.readFile(path.join(root, 'icon.svg'), 'utf8')
  ok((await fs.stat(path.join(root, 'icon.svg'))).size <= 256 * 1024)
  ok(icon.startsWith('<svg') && icon.includes('viewBox="0 0 36 36"'))
  ok(!/<script|<style|<image|foreignObject|onload=/i.test(icon))
  const readme = await fs.readFile(path.join(root, 'README.md'), 'utf8')
  ok(readme.length > 300 && readme.includes('复习资料'))
  eq(DEFAULT_STORE_DIR, path.join(os.homedir(), 'DSH-PPT-Review'))
  const host = await import('../index.js')
  assert.deepEqual(host.inject, ['webServer', 'llm', 'agentDefaultModel'])
  eq(typeof host.apply, 'function')
})

await test('Config: storeDir is configurable and default falls back to the user home directory', async () => {
  eq(DEFAULT_STORE_DIR, path.join(os.homedir(), 'DSH-PPT-Review'))
  ok(path.isAbsolute(DEFAULT_STORE_DIR), 'default store dir is absolute')
  ok(!/^[A-Za-z]:[/\\]/.test(DEFAULT_STORE_DIR) || DEFAULT_STORE_DIR.startsWith(os.homedir()), 'default store dir is derived from homedir, not a hardcoded drive')
  eq(resolveStoreDir({ storeDir: '  /tmp/custom-store  ' }), '/tmp/custom-store')
  eq(resolveStoreDir({ storeDir: '   ' }), DEFAULT_STORE_DIR)
  eq(resolveStoreDir(undefined), DEFAULT_STORE_DIR)
  const customDir = path.join(tempRoot, 'custom-config')
  const service = serviceFor(customDir, makeMockLlm())
  eq(service.storeDir, customDir.replace(/\\/g, '/'))
})

await test('Identity: package name, panel id, patch and publish metadata are stable', async () => {
  eq(pkg.name, 'dsh-ppt-review')
  eq(pkg.version, '0.1.0')
  eq(pkg.license, 'MIT')
  eq(pkg.repository.url, 'https://github.com/lingRx-97/dsh-ppt-review')
  ok(pkg.engines && typeof pkg.engines.node === 'string' && pkg.engines.node.length > 0, 'engines.node declared')
  const code = fsSync.readFileSync(path.join(root, 'client.js'), 'utf8')
  ok(code.includes("var PACKAGE_ID = 'dsh-ppt-review'"), 'stable PACKAGE_ID')
  ok(code.includes("var PANEL_ID = 'dsh-ppt-review-panel'"), 'stable PANEL_ID')
  ok(!/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i.test(code), 'no generated UUID in client')
  const patch = await fs.readFile(path.join(root, 'cordis.patch.yml'), 'utf8')
  eq(patch.trim(), ['- insert:', '    - id: "dsh-ppt-review:review"', '      name: "dsh-ppt-review"'].join('\n'))
  const harness = readClientHarness('some-other-panel')
  eq(harness.definition.id, 'dsh-ppt-review')
})

await test('Store dir: saved setting wins over config and corrupt/invalid settings fall back safely', async () => {
  const configDir = path.join(tempRoot, 'priority-config'); const savedDir = path.join(tempRoot, 'priority-saved')
  eq(resolveStoreDir({ storeDir: configDir }, savedDir), savedDir)
  eq(resolveStoreDir({ storeDir: configDir }, '  '), configDir)
  eq(resolveStoreDir({ storeDir: '  ' }, 'relative/path'), DEFAULT_STORE_DIR)
  eq(resolveStoreDir(undefined, undefined), DEFAULT_STORE_DIR)
  const settings = testSettingsFile(); await fs.writeFile(settings, JSON.stringify({ version: 1, storeDir: savedDir }), 'utf8')
  eq(serviceFor(configDir, makeMockLlm(), mockModel(), settings).storeDir, savedDir.replace(/\\/g, '/'))
  const corrupt = testSettingsFile(); await fs.writeFile(corrupt, '{not json', 'utf8')
  eq(serviceFor(configDir, makeMockLlm(), mockModel(), corrupt).storeDir, configDir.replace(/\\/g, '/'))
  ok((await fs.stat(corrupt)).isFile(), 'corrupt settings file is kept')
  const relative = testSettingsFile(); await fs.writeFile(relative, JSON.stringify({ version: 1, storeDir: 'relative/dir' }), 'utf8')
  eq(serviceFor(configDir, makeMockLlm(), mockModel(), relative).storeDir, configDir.replace(/\\/g, '/'))
})

await test('Store dir: rejects bad paths and unusable targets without touching the old directory', async () => {
  const dir = path.join(tempRoot, 'switch-bad'); const settings = testSettingsFile()
  const service = serviceFor(dir, makeMockLlm(), mockModel(), settings)
  const uploaded = await service.saveUpload('旧目录.pptx', Readable.from([pptxBytes]))
  for (const bad of ['', '   ', 123, null, 'relative/dir', '~/DSH-PPT-Review']) {
    await assertNode.rejects(() => service.switchStoreDir(bad), (error) => { rethrowCode(error, 'BAD_PATH', 400); return true })
  }
  eq(service.storeDir, dir.replace(/\\/g, '/'))
  eq((await service.listCourseware()).files[0].id, uploaded.file.id)
  const notDir = path.join(tempRoot, 'not-a-dir.txt'); await fs.writeFile(notDir, 'x', 'utf8')
  await assertNode.rejects(() => service.switchStoreDir(notDir), (error) => { rethrowCode(error, 'STORE_NOT_DIRECTORY', 422); return true })
  const blocker = path.join(tempRoot, 'blocker-file'); await fs.writeFile(blocker, 'x', 'utf8')
  const impossible = path.join(blocker, 'child')
  await assertNode.rejects(() => service.switchStoreDir(impossible), (error) => { rethrowCode(error, 'STORE_UNWRITABLE', 422); return true })
  ok(!fsSync.existsSync(impossible), 'failed target leaves no directory behind')
  eq(service.storeDir, dir.replace(/\\/g, '/'))
  ok(!fsSync.existsSync(settings), 'failed switch does not persist settings')
})

await test('Store dir: switch persists atomically and a new service instance uses the saved directory', async () => {
  const dirA = path.join(tempRoot, 'persist-a'); const dirB = path.join(tempRoot, 'persist-b'); const dirC = path.join(tempRoot, 'persist-c')
  const settings = testSettingsFile()
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), settings)
  const result = await service.switchStoreDir('  ' + dirB + '  ')
  eq(result.storeDir, dirB.replace(/\\/g, '/'))
  eq(service.storeDir, dirB.replace(/\\/g, '/'))
  const saved = JSON.parse(await fs.readFile(settings, 'utf8'))
  eq(saved.version, 1)
  eq(path.resolve(saved.storeDir), path.resolve(dirB))
  eq((await fs.readdir(path.dirname(settings))).filter(name => name.startsWith(path.basename(settings) + '.') && name.endsWith('.tmp')).length, 0, 'no temp settings file left')
  eq((await service.listCourseware()).storeDir, dirB.replace(/\\/g, '/'))
  eq(serviceFor(dirA, makeMockLlm(), mockModel(), settings).storeDir, dirB.replace(/\\/g, '/'))
  ok(!fsSync.existsSync(path.join(dirB, 'settings.json')) && !fsSync.existsSync(path.join(dirB, '.dsh-ppt-review')), 'settings file is independent from store dir')
  await service.switchStoreDir(dirC)
  eq(JSON.parse(await fs.readFile(settings, 'utf8')).storeDir, path.resolve(dirC))
  eq(serviceFor(dirA, makeMockLlm(), mockModel(), settings).storeDir, dirC.replace(/\\/g, '/'))
})

await test('Store dir: persistence failure rolls back and keeps the old directory', async () => {
  const dirA = path.join(tempRoot, 'rollback-a'); const dirB = path.join(tempRoot, 'rollback-b')
  const settings = testSettingsFile(); await fs.mkdir(settings, { recursive: true })
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), settings)
  await assertNode.rejects(() => service.switchStoreDir(dirB), (error) => { rethrowCode(error, 'SETTINGS_SAVE_FAILED', 500); return true })
  eq(service.storeDir, dirA.replace(/\\/g, '/'))
  ok(!fsSync.existsSync(dirB), 'newly created target is cleaned up after rollback')
  eq((await service.listCourseware()).storeDir, dirA.replace(/\\/g, '/'))
})

await test('Store dir: switch is rejected while upload or generation is in progress', async () => {
  const dirA = path.join(tempRoot, 'busy-a'); const dirB = path.join(tempRoot, 'busy-b')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  let releaseUpload; const gate = new Promise(resolve => { releaseUpload = resolve })
  async function* slowDeck() { yield pptxBytes.subarray(0, 64); await gate; yield pptxBytes.subarray(64) }
  const uploadPending = service.saveUpload('忙上传.pptx', Readable.from(slowDeck()))
  await new Promise(resolve => setTimeout(resolve, 20))
  await assertNode.rejects(() => service.switchStoreDir(dirB), (error) => { rethrowCode(error, 'BUSY', 409); return true })
  releaseUpload()
  await uploadPending
  eq(service.storeDir, dirA.replace(/\\/g, '/'))

  const dirC = path.join(tempRoot, 'busy-c')
  let releaseModel; const modelGate = new Promise(resolve => { releaseModel = resolve })
  const llm = {
    async resolveModelInfo() { return { context: { contextWindow: 64000 } } },
    async *stream() { await modelGate; yield { type: 'text-delta', index: 0, text: '# 完成' }; yield { type: 'finish', reason: { kind: 'stop' } } },
  }
  const busyService = serviceFor(dirC, llm, mockModel(), testSettingsFile())
  const deck = await busyService.saveUpload('忙生成.pptx', Readable.from([pptxBytes]))
  await busyService.getCourseware(deck.file.id)
  const pending = busyService.analyze(deck.file.id)
  await new Promise(resolve => setTimeout(resolve, 20))
  await assertNode.rejects(() => busyService.switchStoreDir(dirB), (error) => { rethrowCode(error, 'BUSY', 409); return true })
  releaseModel()
  await pending
  eq(busyService.storeDir, dirC.replace(/\\/g, '/'))
})

await test('Store dir: switch updates paths, clears context cache, keeps old data and restores on switch back', async () => {
  const dirA = path.join(tempRoot, 'cache-back-a'); const dirB = path.join(tempRoot, 'cache-back-b')
  let resolves = 0
  const llm = { ...makeMockLlm(), async resolveModelInfo(provider, model) { resolves += 1; return { provider, model, context: { contextWindow: 128000 } } } }
  const service = serviceFor(dirA, llm, mockModel(), testSettingsFile())
  const a = await service.saveUpload('回切.pptx', Readable.from([pptxBytes]))
  await service.getCourseware(a.file.id); await service.analyze(a.file.id); await service.ask(a.file.id, '互异性是什么？')
  eq(resolves, 1)
  const switched = await service.switchStoreDir(dirB)
  eq(switched.storeDir, dirB.replace(/\\/g, '/')); eq(service.storeDir, dirB.replace(/\\/g, '/'))
  const empty = await service.listCourseware(); eq(empty.storeDir, dirB.replace(/\\/g, '/')); eq(empty.files.length, 0)
  ok(fsSync.existsSync(path.join(dirA, '回切.pptx')) && fsSync.existsSync(path.join(dirA, '.review-assistant', a.file.id + '.json')), 'old original and notes stay in old dir')
  ok(!fsSync.existsSync(path.join(dirB, '回切.pptx')), 'old original is not copied into new dir')
  const b = await service.saveUpload('新目录.pptx', Readable.from([pptxBytes]))
  ok(fsSync.existsSync(path.join(dirB, '新目录.pptx')) && !fsSync.existsSync(path.join(dirA, '新目录.pptx')), 'new upload lands only in new dir')
  eq((await service.getCourseware(b.file.id)).storeDir, dirB.replace(/\\/g, '/')); await service.analyze(b.file.id); eq(resolves, 2, 'contextCache is cleared after switch')
  await service.switchStoreDir(dirA)
  const listed = await service.listCourseware(); eq(listed.files.length, 1); eq(listed.files[0].hasAnalysis, true); eq(listed.files[0].chatCount, 2)
  const detail = await service.getCourseware(a.file.id); ok(detail.analysis.content.startsWith('# 复习提纲')); eq(detail.chat.length, 2)
})

await test('Store dir: same-name decks in A and B never cross-contaminate extraction or notes', async () => {
  const dirA = path.join(tempRoot, 'same-a'); const dirB = path.join(tempRoot, 'same-b')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  const a = await service.saveUpload('同名.pptx', Readable.from([pptxBytes]))
  const first = await service.getCourseware(a.file.id); eq(first.file.extraction.ok, true); const firstChars = first.file.extraction.charCount
  await service.switchStoreDir(dirB)
  const b = await service.saveUpload('同名.pptx', Readable.from([buildImageOnlyPptx()])); eq(b.file.id, a.file.id, 'same filename maps to the same id in both dirs')
  const second = await service.getCourseware(b.file.id); eq(second.file.extraction.ok, false); ok(second.file.extraction.error.includes('没有从这份 PPTX 中提取到可读文字'))
  await service.switchStoreDir(dirA)
  const back = await service.getCourseware(a.file.id); eq(back.file.extraction.ok, true); eq(back.file.extraction.charCount, firstChars)
})

await test('HTTP: POST /store-dir enforces owner, origin, JSON limits and returns normalized dir', async () => {
  const dirA = path.join(tempRoot, 'http-store-a'); const dirB = path.join(tempRoot, 'http-store-b')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  let route = null
  const mockCtx = { webServer: { register(options) { route = options; return () => {} } }, logger: { error() {}, warn() {}, info() {} } }
  const dispose = registerHttpRoutes(mockCtx, service)
  let peer = { principal: { kind: 'owner' } }
  const server = http.createServer((req, res) => { route.handler(req, res, peer) })
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
  const base = 'http://127.0.0.1:' + server.address().port + ROUTE_PREFIX
  const post = (body, headers = {}) => fetch(base + '/store-dir', { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify(body) })
  const err = async (promise, status, code) => { const r = await promise; eq(r.status, status); if (code) eq((await r.json()).error.code, code); return r }
  try {
    const res = await fetch(base + '/store-dir'); eq(res.status, 405); eq(res.headers.get('allow'), 'POST')
    eq((await (await post({ path: dirB })).json()).storeDir, dirB.replace(/\\/g, '/')); eq(service.storeDir, dirB.replace(/\\/g, '/'))
    eq((await (await fetch(base + '/files')).json()).storeDir, dirB.replace(/\\/g, '/'))
    await err(post({ path: dirA }, { origin: 'http://evil.example' }), 403, 'BAD_ORIGIN')
    await err(fetch(base + '/store-dir', { method: 'POST', headers: { 'content-type': 'text/plain' }, body: '{}' }), 415)
    await err(fetch(base + '/store-dir', { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{bad' }), 400, 'INVALID_JSON')
    await err(post({ path: 'relative/dir' }), 400, 'BAD_PATH')
    await err(post({ path: 'x'.repeat(70000) }), 413, 'BODY_TOO_LARGE')
    peer = { principal: { kind: 'guest' } }; await err(post({ path: dirA }), 403, 'FORBIDDEN')
    peer = { principal: { kind: 'owner' } }; eq((await (await fetch(base + '/files')).json()).storeDir, dirB.replace(/\\/g, '/'))
  } finally {
    await new Promise(resolve => { server.closeAllConnections?.(); server.close(resolve) })
    dispose()
  }
})

await test('Store dir: in-flight list blocks switching and keeps its directory snapshot', async () => {
  const dirA = path.join(tempRoot, 'list-race-a'); const dirB = path.join(tempRoot, 'list-race-b')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  await fs.mkdir(dirA, { recursive: true })
  await Promise.all(Array.from({ length: 500 }, (_, i) => fs.writeFile(path.join(dirA, `race-${String(i).padStart(3, '0')}.pptx`), pptxBytes)))
  const listing = service.listCourseware()
  await new Promise(resolve => setImmediate(resolve))
  await assertNode.rejects(() => service.switchStoreDir(dirB), (error) => { rethrowCode(error, 'BUSY', 409); return true })
  const result = await listing
  eq(result.storeDir, dirA.replace(/\\/g, '/'))
  eq(result.files.length, 500)
  eq(service.storeDir, dirA.replace(/\\/g, '/'))
  ok(!fsSync.existsSync(dirB), 'rejected switch does not create the target')
})

await test('Store dir: same-tick list and switch rejects the switch and keeps the full old listing', async () => {
  const dirA = path.join(tempRoot, 'tick-race-a'); const dirB = path.join(tempRoot, 'tick-race-b')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  await fs.mkdir(dirA, { recursive: true })
  await Promise.all(Array.from({ length: 500 }, (_, i) => fs.writeFile(path.join(dirA, `tick-${String(i).padStart(3, '0')}.pptx`), pptxBytes)))
  const listing = service.listCourseware()
  const switching = service.switchStoreDir(dirB)
  await assertNode.rejects(() => switching, (error) => { rethrowCode(error, 'BUSY', 409); return true })
  const result = await listing
  eq(result.storeDir, dirA.replace(/\\/g, '/')); eq(result.files.length, 500)
  eq(service.storeDir, dirA.replace(/\\/g, '/'))
  ok(!fsSync.existsSync(dirB), 'rejected same-tick switch does not create the target')
  const dirA2 = path.join(tempRoot, 'tick-race-a2'); const dirB2 = path.join(tempRoot, 'tick-race-b2')
  await fs.mkdir(dirA2, { recursive: true }); await fs.mkdir(dirB2, { recursive: true })
  const service2 = serviceFor(dirA2, makeMockLlm(), mockModel(), testSettingsFile())
  await Promise.all(Array.from({ length: 500 }, (_, i) => fs.writeFile(path.join(dirA2, `tick-${String(i).padStart(3, '0')}.pptx`), pptxBytes)))
  const listing2 = service2.listCourseware()
  const switching2 = service2.switchStoreDir(dirB2)
  await assertNode.rejects(() => switching2, (error) => { rethrowCode(error, 'BUSY', 409); return true })
  const result2 = await listing2
  eq(result2.storeDir, dirA2.replace(/\\/g, '/')); eq(result2.files.length, 500)
  eq(service2.storeDir, dirA2.replace(/\\/g, '/'))
  ok((await fs.readdir(dirB2)).length === 0, 'pre-existing target stays untouched and empty')
})

await test('Store dir: summarize during a switch logs only in the target directory', async () => {
  const dirA = path.join(tempRoot, 'batch-gate-old'); const dirB = path.join(tempRoot, 'batch-gate-new')
  const service = serviceFor(dirA, makeMockLlm(), mockModel(), testSettingsFile())
  const switching = service.switchStoreDir(dirB)
  const batch = service.summarize(['a'.repeat(24)])
  await switching
  await assertNode.rejects(() => batch, (error) => { rethrowCode(error, 'NOT_FOUND', 404); return true })
  ok(!fsSync.existsSync(dirA), 'old directory is never created')
  const log = await fs.readFile(path.join(dirB, '.review-assistant', 'batch-status.log'), 'utf8')
  ok(log.includes('"event":"start"') && log.includes('"event":"error"'), 'start and error logs stay in target dir')
})

await test('Store dir: nested target rollback removes only directories created by this switch', async () => {
  const settings = testSettingsFile(); await fs.mkdir(settings, { recursive: true })
  const service = serviceFor(path.join(tempRoot, 'nested-origin'), makeMockLlm(), mockModel(), settings)
  const newParent = path.join(tempRoot, 'nested-new-parent')
  await assertNode.rejects(() => service.switchStoreDir(path.join(newParent, 'middle', 'leaf')), (error) => { rethrowCode(error, 'SETTINGS_SAVE_FAILED', 500); return true })
  ok(!fsSync.existsSync(newParent), 'newly created ancestor chain is rolled back')
  const existingParent = path.join(tempRoot, 'nested-existing-parent')
  await fs.mkdir(existingParent, { recursive: true })
  const keep = path.join(existingParent, 'keep.bin'); await fs.writeFile(keep, 'user-data', 'utf8')
  await assertNode.rejects(() => service.switchStoreDir(path.join(existingParent, 'leaf')), (error) => { rethrowCode(error, 'SETTINGS_SAVE_FAILED', 500); return true })
  ok(!fsSync.existsSync(path.join(existingParent, 'leaf')), 'new leaf is removed')
  ok(fsSync.existsSync(existingParent) && fsSync.existsSync(keep), 'existing parent and user content are preserved')
})

function mockFetch(handler) {
  const calls = []
  async function fetchMock(url, init) {
    calls.push({ url, method: (init && init.method) || 'GET', body: init && init.body })
    const result = await handler(url, init || {}); const status = result.status || 200
    return { ok: status >= 200 && status < 300, status, json: async () => result.body !== undefined ? result.body : result }
  }
  fetchMock.calls = calls; return fetchMock
}

function interactiveClientHarness(fetchImpl, uiWorkspace) {
  const code = fsSync.readFileSync(path.join(root, 'client.js'), 'utf8')
  let definition = null; const storage = new Map(); const state = new Map(); const effects = new Map()
  let hook = 0; let pending = []; let tree = null; let component = null; let props = null; let inPass = false; let dirty = false
  const win = { __ModuleLoader__: { load(def) { definition = def } }, localStorage: { getItem: (k) => storage.has(k) ? storage.get(k) : null, setItem: (k, v) => storage.set(k, String(v)), removeItem: (k) => storage.delete(k) }, addEventListener() {}, removeEventListener() {} }
  vm.runInNewContext(code, { window: win, console, fetch: fetchImpl, AbortController, setTimeout, clearTimeout }, { filename: 'client.js' })
  function expand(node) {
    if (node === null || node === undefined || typeof node === 'boolean') return null
    if (Array.isArray(node)) return node.map(expand)
    if (typeof node !== 'object') return node
    if (typeof node.type === 'function') return expand(node.type(node.props))
    const p = Object.assign({}, node.props); if ('children' in p) p.children = expand(p.children)
    return { type: node.type, props: p }
  }
  function textOf(node) {
    if (node === null || node === undefined) return ''
    if (typeof node === 'string' || typeof node === 'number') return String(node)
    if (Array.isArray(node)) return node.map(textOf).join('')
    return typeof node === 'object' && node.props ? textOf(node.props.children) : ''
  }
  function walk(node, fn) { if (Array.isArray(node)) { node.forEach(n => walk(n, fn)); return } if (node && typeof node === 'object') { fn(node); if (node.props) walk(node.props.children, fn) } }
  function render() {
    if (inPass) return tree
    inPass = true
    try {
      do {
        dirty = false; hook = 0; pending = []; tree = expand(component(props))
        const batch = pending; pending = []
        for (const item of batch) { if (item.prev) item.prev(); const cleanup = item.fn(); effects.set(item.i, { deps: item.deps, cleanup: typeof cleanup === 'function' ? cleanup : null }) }
      } while (dirty)
    } finally { inPass = false }
    return tree
  }
  function setState(i, value) { state.set(i, value); dirty = true; if (!inPass) render() }
  const ReactStub = {
    createElement(type, p) { const children = Array.prototype.slice.call(arguments, 2); const merged = Object.assign({}, p || {}); if (children.length === 1) merged.children = children[0]; else if (children.length > 1) merged.children = children; return { type, props: merged } },
    Fragment: 'fragment',
    useState(initial) { const i = hook++; if (!state.has(i)) state.set(i, typeof initial === 'function' ? initial() : initial); return [state.get(i), (v) => setState(i, typeof v === 'function' ? v(state.get(i)) : v)] },
    useEffect(fn, deps) { const i = hook++; const prev = effects.get(i); const changed = !prev || !deps || deps.length !== prev.deps.length || deps.some((d, j) => d !== prev.deps[j]); if (changed) pending.push({ i, fn, deps, prev: prev && prev.cleanup }) },
    useRef(initial) { const i = hook++; if (!state.has('r' + i)) state.set('r' + i, { current: initial }); return state.get('r' + i) },
    useCallback(fn) { return fn },
  }
  const plugin = definition.factory((name) => { if (name === 'react') return ReactStub; throw new Error('unexpected require: ' + name) })
  const log = { registered: [] }
  const ctx = {
    effect(fn) { fn(); return () => {} }, locale: { register(ns, dicts) { log.locale = dicts; return () => {} }, bind() { return (key) => key } },
    slots: { inject(ownerKey, cb) { const result = cb(); return typeof result === 'function' ? result : () => {} }, register(options, comp) { log.registered.push({ options, component: comp }); return () => {} } },
    layout: { panelInfo: { getSnapshot: () => ({ activePanelId: null }) }, selectPanel() {} }, uiWorkspace: uiWorkspace || { pickDirectory: () => Promise.resolve(null) }, logger: { warn() {} },
  }
  plugin.apply(ctx)
  const main = log.registered.find(item => item.options.name === 'main')
  component = main.component
  props = { t: (key) => key, close: () => {}, pickDirectory: main.options.inject().pickDirectory }
  render()
  return {
    log, storage, textOf, text: () => textOf(tree), nodes: () => { const out = []; walk(tree, n => out.push(n)); return out },
    click: (node) => node.props.onClick({ preventDefault() {}, stopPropagation() {}, target: node }),
    change: (node, value) => node.props.onChange({ target: { value } }),
    flush: async () => { for (let i = 0; i < 4; i++) await new Promise(resolve => setTimeout(resolve, 0)) },
    unmount: () => { for (const item of effects.values()) if (item.cleanup) item.cleanup() },
  }
}

await test('Client: store folder entry shows server storeDir and opens/cancels editor with native picker', async () => {
  const dirA = path.join(tempRoot, 'ui-a').replace(/\\/g, '/'); const dirB = path.join(tempRoot, 'ui-b').replace(/\\/g, '/')
  const f1 = { id: 'a'.repeat(24), name: 'deck.pptx', extraction: { ok: true, slideCount: 1, charCount: 10 }, hasAnalysis: false, chatCount: 0, busy: null, size: 10, modifiedAt: '2026-01-01T00:00:00.000Z' }
  const fetchMock = mockFetch(async (url) => {
    if (url === '/api/ppt-review-assistant/files') return { body: { files: [f1], storeDir: dirA, uploadsInProgress: false } }
    if (url.startsWith('/api/ppt-review-assistant/file?')) return { body: { file: f1, analysis: null, chat: [], storeDir: dirA } }
    throw new Error('unexpected ' + url)
  })
  let picks = 0
  const h = interactiveClientHarness(fetchMock, { pickDirectory: async () => { picks += 1; return dirB } })
  await h.flush()
  ok(h.text().includes('storeDir.label') && h.text().includes(dirA) && h.text().includes('storeDir.change'))
  const change = () => h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.change')
  const input = () => h.nodes().find(n => n.type === 'input' && n.props.id === 'dshr-store-dir-input')
  ok(change() && change().props.disabled === false)
  h.click(change()); ok(input() && input().props.value === dirA); ok(h.text().includes('storeDir.note'))
  h.click(h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'action.cancel'))
  ok(!input() && h.text().includes(dirA), 'cancel closes editor and keeps the old folder')
  h.click(change()); h.click(h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.pick')); await h.flush()
  eq(picks, 1); eq(input().props.value, dirB)
  h.unmount()
})

await test('Client: store folder rejects empty/relative input and shows 409 BUSY without changing old folder', async () => {
  const dirA = path.join(tempRoot, 'ui-err-a').replace(/\\/g, '/'); const posts = []
  const fetchMock = mockFetch(async (url, init) => {
    if (url === '/api/ppt-review-assistant/files') return { body: { files: [], storeDir: dirA, uploadsInProgress: false } }
    if (url === '/api/ppt-review-assistant/store-dir') {
      const body = JSON.parse(init.body); posts.push(body)
      if (body.path === 'relative/path') return { status: 400, body: { error: { code: 'BAD_PATH', message: 'bad' } } }
      return { status: 409, body: { error: { code: 'BUSY', message: 'busy' } } }
    }
    throw new Error('unexpected ' + url)
  })
  const h = interactiveClientHarness(fetchMock)
  await h.flush()
  const input = () => h.nodes().find(n => n.type === 'input' && n.props.id === 'dshr-store-dir-input')
  const save = () => h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.save')
  h.click(h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.change'))
  h.change(input(), '   '); h.click(save()); await h.flush(); ok(h.text().includes('storeDir.requirePath')); eq(posts.length, 0)
  h.change(input(), 'relative/path'); h.click(save()); await h.flush(); ok(h.text().includes('storeDir.errorBadPath')); eq(posts.length, 1); eq(posts[0].path, 'relative/path')
  h.change(input(), dirA + '-busy'); h.click(save()); await h.flush(); ok(h.text().includes('storeDir.errorBusy')); eq(posts.length, 2)
  ok(h.text().includes(dirA) && input() && input().props.value === dirA + '-busy')
  eq(fetchMock.calls.filter(c => c.url.endsWith('/files')).length, 1)
  h.unmount()
})

await test('Client: saving a new store folder updates path, clears selection/checks and refreshes list', async () => {
  const dirA = path.join(tempRoot, 'ui-save-a').replace(/\\/g, '/'); const dirB = path.join(tempRoot, 'ui-save-b').replace(/\\/g, '/')
  const f1 = { id: 'b'.repeat(24), name: 'deck.pptx', extraction: { ok: true, slideCount: 1, charCount: 10 }, hasAnalysis: false, chatCount: 0, busy: null, size: 10, modifiedAt: '2026-01-01T00:00:00.000Z' }
  let filesCalls = 0; const posts = []
  const fetchMock = mockFetch(async (url, init) => {
    if (url === '/api/ppt-review-assistant/files') { filesCalls += 1; return { body: { files: filesCalls === 1 ? [f1] : [], storeDir: filesCalls === 1 ? dirA : dirB, uploadsInProgress: false } } }
    if (url === '/api/ppt-review-assistant/file?id=' + f1.id) return { body: { file: f1, analysis: null, chat: [], storeDir: dirA } }
    if (url.startsWith('/api/ppt-review-assistant/batch')) return { body: { batch: null } }
    if (url === '/api/ppt-review-assistant/store-dir') { posts.push(JSON.parse(init.body)); return { body: { storeDir: dirB } } }
    throw new Error('unexpected ' + url)
  })
  const h = interactiveClientHarness(fetchMock)
  await h.flush()
  const check = h.nodes().find(n => n.type === 'input' && n.props.type === 'checkbox')
  h.change(check, true); await h.flush(); eq(h.storage.get('pptReview.checkedIds.v1'), JSON.stringify([f1.id]))
  h.click(h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.change'))
  const input = h.nodes().find(n => n.type === 'input' && n.props.id === 'dshr-store-dir-input')
  h.change(input, '  ' + dirB + '  '); h.click(h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.save')); await h.flush()
  eq(posts.length, 1); eq(posts[0].path, dirB)
  ok(h.text().includes(dirB) && h.text().includes('storeDir.switched'))
  ok(!h.nodes().find(n => n.type === 'input' && n.props.id === 'dshr-store-dir-input'), 'editor closes')
  ok(!h.storage.has('pptReview.checkedIds.v1'), 'localStorage checked ids cleared')
  eq(filesCalls, 2, 'list refreshed after switch')
  ok(!h.text().includes('deck.pptx') && h.text().includes('detail.selectTitle'), 'old list and detail cleared')
  h.unmount()
})

await test('Client: store folder entry is disabled with a busy hint while a server task is active', async () => {
  const dirA = path.join(tempRoot, 'ui-busy-a').replace(/\\/g, '/')
  const f1 = { id: 'c'.repeat(24), name: 'deck.pptx', extraction: { ok: true, slideCount: 1, charCount: 10 }, hasAnalysis: false, chatCount: 0, busy: 'ask', size: 10, modifiedAt: '2026-01-01T00:00:00.000Z' }
  const fetchMock = mockFetch(async (url) => {
    if (url === '/api/ppt-review-assistant/files') return { body: { files: [f1], storeDir: dirA, uploadsInProgress: false } }
    if (url.startsWith('/api/ppt-review-assistant/file?')) return { body: { file: f1, analysis: null, chat: [], storeDir: dirA, busy: 'ask' } }
    throw new Error('unexpected ' + url)
  })
  const h = interactiveClientHarness(fetchMock); await h.flush()
  const change = () => h.nodes().find(n => n.type === 'button' && h.textOf(n) === 'storeDir.change')
  ok(change() && change().props.disabled === true && h.text().includes('storeDir.busy')); h.unmount()
  const fetch2 = mockFetch(async (url) => {
    if (url === '/api/ppt-review-assistant/files') return { body: { files: [], storeDir: dirA, uploadsInProgress: true } }
    throw new Error('unexpected ' + url)
  })
  const h2 = interactiveClientHarness(fetch2); await h2.flush()
  const change2 = h2.nodes().find(n => n.type === 'button' && h2.textOf(n) === 'storeDir.change')
  ok(change2 && change2.props.disabled === true && h2.text().includes('storeDir.busy')); h2.unmount()
})

// ---------------------------------------------------------------------------
// 6. Text / Markdown materials and unified format registry (T-0043)
await test('Formats: one registry drives backend rules and client accept/文案', async () => {
  assert.deepEqual(Array.from(SUPPORTED_EXTENSIONS), ['.ppt', '.pptx', '.md', '.markdown', '.txt', '.docx']); ok(formatForName('笔记.MD') && formatForName('a.TXT').method === 'text' && formatForName('a.MARKDOWN').method === 'md' && isSupportedName('DECK.PPTX') && formatForName('讲义.DOCX').method === 'docx'); for (const bad of ['旧讲义.doc', '宏文档.docm', '扫描.pdf', '图片.png']) eq(formatForName(bad), null, bad); ok(unsupportedTypeMessage().includes('.md') && unsupportedTypeMessage().includes('.txt') && unsupportedTypeMessage().includes('.docx') && !unsupportedTypeMessage().includes('课件'))
  const code = fsSync.readFileSync(path.join(root, 'client.js'), 'utf8'); ok(code.includes("accept: '" + ACCEPT_ATTR + "'") && code.includes('/\\.(ppt|pptx|docx|md|markdown|txt)$/i'), 'client accept and filter match backend')
  const harness = readClientHarness('some-other-panel'); harness.plugin.apply(harness.ctx); const { zh, en } = harness.log.locale.dicts; for (const ext of SUPPORTED_EXTENSIONS) ok(zh['library.accept'].includes(ext) && en['library.accept'].includes(ext) && zh['upload.invalidType'].includes(ext) && en['upload.invalidType'].includes(ext), 'hints list ' + ext); ok(!zh['library.upload'].includes('课件') && !/courseware/i.test(en['library.upload'] + en['library.title'] + en['upload.invalidType']), 'neutral upload wording')
})
await test('Text: UTF-8/UTF-16/GBK decode reliably; empty, invalid bytes and binary spoof fail', () => {
  const plain = extractText(Buffer.from('# 标题\n第一段正文', 'utf8'), 'md'); eq(plain.method, 'md'); eq(plain.slideCount, null); eq(plain.text, '# 标题\n第一段正文'); eq(extractText(utf8Bom('# BOM 标题\r\n正文'), 'md').text, '# BOM 标题\n正文'); eq(extractText(utf16Bom('第一行\r\n第二行'), 'text').text, '第一行\n第二行'); eq(extractText(utf16Bom('大端序文本', true), 'text').text, '大端序文本'); eq(extractText(gbkText, 'text').text, '复习资料：集合与映射')
  const fails = (buf, pattern) => assertNode.throws(() => extractText(buf, 'text'), (error) => error instanceof ExtractionError && pattern.test(error.message)); fails(Buffer.alloc(0), /为空或只有空白/); fails(Buffer.from(' \n\t\r\n '), /为空或只有空白/); fails(invalidTextBytes, /编码无法识别/); fails(Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x00, 0x00]), /不是纯文本/)
})
await test('Service: md/markdown/txt upload, list, extract with charCount and no slideCount', async () => {
  const dir = path.join(tempRoot, 'text-formats'); const service = serviceFor(dir, makeMockLlm()); const md = await service.saveUpload('笔记.md', Readable.from([utf8Bom('# 集合\n互异性')])); const mk = await service.saveUpload('大纲.MARKDOWN', Readable.from([Buffer.from('## 映射\n单射与满射', 'utf8')])); const tx = await service.saveUpload('纯文本.TXT', Readable.from([gbkText]))
  ok((await fs.readFile(path.join(dir, '笔记.md'))).equals(utf8Bom('# 集合\n互异性')), 'original bytes kept'); await fs.writeFile(path.join(dir, '忽略.pdf'), 'x', 'utf8'); await fs.writeFile(path.join(dir, '手动.Md'), '# 手动放入', 'utf8'); eq((await service.listCourseware()).files.length, 4, 'unknown types ignored, manually added md listed')
  const dMd = await service.getCourseware(md.file.id); const dMk = await service.getCourseware(mk.file.id); const dTx = await service.getCourseware(tx.file.id); eq(dMd.file.extraction.method, 'md'); eq(dMd.file.extraction.slideCount, null); eq(dMd.file.extraction.charCount, '# 集合\n互异性'.length); eq(dMk.file.extraction.method, 'md'); eq(dMk.file.extraction.slideCount, null); eq(dMk.file.extraction.charCount, '## 映射\n单射与满射'.length); eq(dTx.file.extraction.method, 'text'); eq(dTx.file.extraction.slideCount, null); eq(dTx.file.extraction.charCount, '复习资料：集合与映射'.length); ok(dMd.file.extraction.warnings.length === 0 && dTx.file.extraction.warnings.length === 0)
})
await test('Service: .doc/.docm/PDF/image uploads are rejected with 415 and clear message', async () => {
  const dir = path.join(tempRoot, 'unsupported'); const service = serviceFor(dir, makeMockLlm()); for (const name of ['旧讲义.doc', '宏文档.docm', '扫描.pdf', '图片.png', '压缩.zip']) await assertNode.rejects(() => service.saveUpload(name, Readable.from([Buffer.from('x')])), (error) => { rethrowCode(error, 'BAD_TYPE', 415); ok(error.message.includes('.md') && error.message.includes('.txt') && error.message.includes('.docx')); return true }); eq((await service.listCourseware()).files.length, 0); eq((await fs.readdir(path.join(dir, '.review-assistant'))).length, 0)
})
await test('Service: spoofed or empty text files fail clearly and are never cached as success', async () => {
  const dir = path.join(tempRoot, 'text-bad'); const llm = makeMockLlm(); const service = serviceFor(dir, llm)
  const cases = [[await service.saveUpload('伪装.md', Readable.from([Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x00, 0x00])])), /不是纯文本/], [await service.saveUpload('空.txt', Readable.from([Buffer.alloc(0)])), /为空或只有空白/], [await service.saveUpload('空白.md', Readable.from([Buffer.from('  \n\t ')])), /为空或只有空白/], [await service.saveUpload('乱码.txt', Readable.from([invalidTextBytes])), /编码无法识别/]]
  for (const [up, pattern] of cases) {
    const detail = await service.getCourseware(up.file.id); eq(detail.file.extraction.ok, false); ok(pattern.test(detail.file.extraction.error), up.file.name); eq(JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', up.file.id + '.json'), 'utf8')).extraction.ok, false, 'failure cached, never success'); await assertNode.rejects(() => service.analyze(up.file.id), (error) => { rethrowCode(error, 'EXTRACTION_FAILED', 422); return true })
  }
  await assertNode.rejects(() => service.saveUpload('文本冒充.pptx', Readable.from([Buffer.from('plain text')])), (error) => { rethrowCode(error, 'BAD_FILE', 415); return true }); eq(llm.calls.filter(call => call.kind === 'stream').length, 0, 'garbled text never reaches the model')
})
await test('Prompts: unpaged and mixed materials use neutral wording without fake pages', () => {
  const messages = buildAnalysisMessages({ name: '笔记.md', slideCount: null, text: '第一章 集合\n\n第二章 映射', deckBudget: 8000 }); ok(messages.system.includes('资料名称：《笔记.md》') && messages.system.includes('<资料文字>') && !messages.system.includes('课件') && !messages.system.includes('共 1 页') && !messages.system.includes('按页节选') && messages.user.includes('请基于上面的资料文字') && messages.user.includes('不要考资料之外的知识') && !messages.user.includes('课件'))
  const long = buildAnalysisMessages({ name: '长笔记.md', slideCount: null, text: ('段落甲'.repeat(400) + '\n\n').repeat(5), deckBudget: 4000 }); eq(long.truncated, true); ok(long.system.includes('按段节选') && !long.system.includes('按页节选') && long.user.includes('本次提供的资料文字是节选的，每段可能只保留了开头部分'))
  const follow = buildFollowupMessages({ name: '笔记.md', slideCount: null, text: '第一章 集合', deckBudget: 8000, analysis: null, chat: [], question: '什么是集合？' }); ok(follow.system.includes('资料名称') && !follow.system.includes('课件') && follow.user.includes('资料中没有提到') && follow.user.includes('这份资料还没有生成提纲与自测题') && !follow.user.includes('课件') && buildDeckExcerpt('甲'.repeat(50) + '\n\n' + '乙'.repeat(50), 60).text.includes('后续内容因长度限制省略'))
  const m = buildCombinedAnalysisMessages({ decks: [{ name: '课件一.pptx', slideCount: 2, text: '【第 1 页】\n极限\n\n【第 2 页】\n连续' }, { name: '笔记.md', slideCount: null, text: '第一章 集合\n\n第二章 映射' }, { name: '原文.txt', slideCount: null, text: '纯文本段落一\n\n纯文本段落二' }], deckBudget: 50000 }); ok(m.system.includes('[资料 1/3] 《课件一.pptx》，共 2 页') && m.system.includes('[资料 2/3] 《笔记.md》。') && m.system.includes('[资料 3/3] 《原文.txt》。') && !m.system.includes('null') && !m.system.includes('undefined') && !m.system.includes('份课件') && m.user.includes('3 份资料') && m.system.includes('第一章 集合') && m.system.includes('纯文本段落二'))
  eq(m.decks.map(d => d.slideCount).join(','), '2,,'); eq(m.decks.every(d => !d.truncated), true)
})
await test('Service: md material analyzes, follows up and persists with neutral metadata', async () => {
  const dir = path.join(tempRoot, 'text-single'); const llm = makeMockLlm(); const service = serviceFor(dir, llm); const up = await service.saveUpload('复习笔记.md', Readable.from([Buffer.from('# 集合\n集合中的元素具有互异性。', 'utf8')])); const analyzed = await service.analyze(up.file.id); eq(analyzed.file.extraction.method, 'md'); eq(analyzed.file.extraction.slideCount, null); eq(analyzed.analysis.deckTruncated, false)
  const stream = llm.calls.find(call => call.kind === 'stream').options; ok(stream.system.includes('资料名称：《复习笔记.md》') && stream.system.includes('集合中的元素具有互异性') && !stream.system.includes('课件') && !stream.system.includes('共 1 页') && stream.messages[0].content[0].text.includes('请基于上面的资料文字'))
  const asked = await service.ask(up.file.id, '互异性是什么意思？'); eq(asked.chat.length, 2); ok(asked.chat[1].content.includes('互异性')); const state = JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', up.file.id + '.json'), 'utf8')); eq(state.extraction.slideCount, null); eq(state.analysis.content, analyzed.analysis.content); eq(state.chat.length, 2)
  const listed = (await service.listCourseware()).files.find(file => file.id === up.file.id); eq(listed.hasAnalysis, true); eq(listed.chatCount, 2); eq(listed.extraction.slideCount, null)
})
await test('Service: pptx + md + txt mixed batch is order-independent and persisted', async () => {
  const dir = path.join(tempRoot, 'text-mixed'); const llm = makeMockLlm(); const service = serviceFor(dir, llm); const deck = await service.saveUpload('01_课件.pptx', Readable.from([pptxBytes])); const note = await service.saveUpload('02_笔记.md', Readable.from([Buffer.from('# 笔记\n互异性与映射。', 'utf8')])); const raw = await service.saveUpload('03_原文.txt', Readable.from([gbkText]))
  const record = await service.summarize([raw.file.id, deck.file.id, note.file.id]); eq(record.sources.map(s => s.name).join('|'), '01_课件.pptx|02_笔记.md|03_原文.txt'); eq(record.ids.join(','), [raw.file.id, deck.file.id, note.file.id].sort().join(',')); eq(record.sources.find(s => s.name.endsWith('.pptx')).slideCount, 2); eq(record.sources.filter(s => !s.name.endsWith('.pptx')).every(s => s.slideCount === null), true)
  const prompt = llm.calls.find(call => call.kind === 'stream').options; ok(prompt.system.includes('《01_课件.pptx》，共 2 页') && prompt.system.includes('《02_笔记.md》。') && prompt.system.includes('复习资料：集合与映射')); eq((prompt.system.match(/<资料 \d+ 文字>/g) || []).length, 3); eq((await service.getBatch([note.file.id, raw.file.id, deck.file.id])).batch.id, record.id, 'tick order does not change batch id'); eq((await service.summarize([note.file.id, deck.file.id, raw.file.id])).id, record.id); await fs.access(path.join(dir, '.review-assistant', 'batches', record.id + '.json'))
})
await test('HTTP: text materials upload, extract and reject unsupported types', async () => {
  const dir = path.join(tempRoot, 'http-text'); const service = serviceFor(dir, makeMockLlm()); let route = null; const dispose = registerHttpRoutes({ webServer: { register(options) { route = options; return () => {} } }, logger: { error() {}, warn() {}, info() {} } }, service); const server = http.createServer((req, res) => { route.handler(req, res, { principal: { kind: 'owner' } }) }); await new Promise(resolve => server.listen(0, '127.0.0.1', resolve)); const base = 'http://127.0.0.1:' + server.address().port + ROUTE_PREFIX
  try {
    let res = await fetch(base + '/upload?name=' + encodeURIComponent('接口笔记.MD'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: utf8Bom('# 接口测试\n内容') }); eq(res.status, 201); const up = await res.json(); eq(up.file.name, '接口笔记.MD'); ok((await fs.readFile(path.join(dir, '接口笔记.MD'))).equals(utf8Bom('# 接口测试\n内容'))); res = await fetch(base + '/file?id=' + up.file.id); eq(res.status, 200); const detail = await res.json(); eq(detail.file.extraction.ok, true); eq(detail.file.extraction.method, 'md'); eq(detail.file.extraction.slideCount, null); eq((await (await fetch(base + '/files')).json()).files.length, 1)
    res = await fetch(base + '/upload?name=' + encodeURIComponent('旧讲义.doc'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: 'x' }); eq(res.status, 415); eq((await res.json()).error.code, 'BAD_TYPE'); ok(!fsSync.existsSync(path.join(dir, '旧讲义.doc')))
  } finally { await new Promise(resolve => { server.closeAllConnections?.(); server.close(resolve) }); dispose() }
})
await test('Client: text material shows char count without fake pages; accept/upload follow the registry', async () => {
  const md = { id: 'd'.repeat(24), name: '笔记.md', extraction: { ok: true, slideCount: null, charCount: 120, method: 'md' }, hasAnalysis: false, chatCount: 0, busy: null, size: 10, modifiedAt: '2026-01-01T00:00:00.000Z' }; const uploads = []
  const fetchMock = mockFetch(async (url) => { if (url === '/api/ppt-review-assistant/files') return { body: { files: [md], storeDir: '/tmp/store', uploadsInProgress: false } }; if (url.startsWith('/api/ppt-review-assistant/file?')) return { body: { file: md, analysis: null, chat: [], storeDir: '/tmp/store' } }; if (url.startsWith('/api/ppt-review-assistant/upload?name=')) { uploads.push(decodeURIComponent(url.split('name=')[1])); return { status: 201, body: { file: md, storeDir: '/tmp/store' } } }; throw new Error('unexpected ' + url) })
  const h = interactiveClientHarness(fetchMock); await h.flush(); const fileInput = () => h.nodes().find(n => n.type === 'input' && n.props.type === 'file'); eq(fileInput().props.accept, ACCEPT_ATTR); eq(h.textOf(h.nodes().find(n => n.props && n.props.className === 'dshr-fileMeta')), 'file.metaNoSlides')
  fileInput().props.onChange({ target: { files: [{ name: '旧讲义.doc' }], value: 'x' } }); await h.flush(); ok(h.text().includes('upload.invalidType') && uploads.length === 0, 'unsupported file blocked before upload'); fileInput().props.onChange({ target: { files: [{ name: '课堂笔记.MD', text: '# 内容' }], value: 'x' } }); await h.flush(); eq(uploads.length, 1); eq(uploads[0], '课堂笔记.MD'); fileInput().props.onChange({ target: { files: [{ name: '讲义.DOCX', text: 'x' }], value: 'x' } }); await h.flush(); eq(uploads.length, 2); eq(uploads[1], '讲义.DOCX'); h.unmount()
})
// ---------------------------------------------------------------------------
// 7. DOCX materials and mixed review (T-0044)
// ---------------------------------------------------------------------------
await test('DOCX: real OOXML extracts paragraphs, tables and entities in order', () => {
  const r = extractDocx(buildDocx()); eq(r.method, 'docx'); eq(r.slideCount, null); eq(r.warnings.length, 0)
  eq(r.text, '第一章 集合与映射\n集合 & 映射 中\t第二段\n换行后\n\n概念 | 说明\n互异性 | 元素互不相同 < 关键\n\n表格之后：极限')
  ok(r.text.indexOf('第一章') < r.text.indexOf('概念 | 说明') && r.text.indexOf('互异性') < r.text.indexOf('表格之后'), 'document order kept')
  eq(extractDocx(buildDocx('<w:p><w:r><w:t>单段</w:t></w:r></w:p>')).text, '单段')
})
await test('DOCX: empty and image-only documents fail with a clear message', () => {
  for (const buf of [buildEmptyDocx(), buildImageOnlyDocx()]) assertNode.throws(() => extractDocx(buf), (error) => error instanceof ExtractionError && /没有从这份 DOCX 中提取到可读文字/.test(error.message))
  assertNode.throws(() => extractDocx(Buffer.alloc(0)), /资料内容为空/)
})
await test('DOCX: broken XML, missing part, truncated, non-ZIP, OLE and encrypted containers are rejected', () => {
  const fails = (buf, pattern) => assertNode.throws(() => extractDocx(buf), (error) => error instanceof ExtractionError && pattern.test(error.message))
  fails(buildBrokenDocx(), /XML 损坏|不是有效的 DOCX/); fails(buildMissingPartDocx(), /缺少 \[Content_Types\]\.xml 或 word\/document\.xml/)
  fails(buildDocx().subarray(0, 40), /DOCX 压缩结构|DOCX 目录|DOCX 压缩数据/); fails(Buffer.from('plain text'), /不是有效的 \.docx/)
  fails(pptBytes, /旧版 \.doc 或加密/); fails(Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.from('EncryptedPackage')]), /旧版 \.doc 或加密/)
})
await test('DOCX: ZIP limits reject too many entries and oversized declared entries', () => {
  assertNode.throws(() => extractDocx(buildManyEntryDocx()), /条目过多/)
  assertNode.throws(() => extractDocx(buildHugeEntryDocx()), /DOCX 内单个部件过大/)
})
await test('Service: DOCX upload (case-insensitive), list, extract with charCount and cached state', async () => {
  const dir = path.join(tempRoot, 'docx-basic'); const service = serviceFor(dir, makeMockLlm()); const bytes = buildDocx()
  const up = await service.saveUpload('课堂讲义.DOCX', Readable.from([bytes])); ok((await fs.readFile(path.join(dir, '课堂讲义.DOCX'))).equals(bytes), 'original bytes kept')
  await fs.writeFile(path.join(dir, '忽略.docm'), 'x', 'utf8'); await fs.writeFile(path.join(dir, '手动.Docx'), bytes); eq((await service.listCourseware()).files.length, 2, 'unsupported ignored, manual docx listed')
  const detail = await service.getCourseware(up.file.id); eq(detail.file.extraction.ok, true); eq(detail.file.extraction.method, 'docx'); eq(detail.file.extraction.slideCount, null); eq(detail.file.extraction.charCount, extractDocx(bytes).text.length); eq(detail.file.extraction.warnings.length, 0)
  const state = JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', up.file.id + '.json'), 'utf8')); eq(state.extraction.ok, true); eq(state.extraction.method, 'docx'); eq(state.extraction.slideCount, null)
  const reopened = await serviceFor(dir, makeMockLlm()).getCourseware(up.file.id); eq(reopened.file.extraction.charCount, detail.file.extraction.charCount, 'cache reused after reopen')
})
await test('Service: .doc/.docm rejected; renamed OLE, broken and empty DOCX fail without caching success', async () => {
  const dir = path.join(tempRoot, 'docx-bad'); const llm = makeMockLlm(); const service = serviceFor(dir, llm)
  for (const name of ['旧讲义.doc', '宏文档.docm', '扫描.pdf', '图片.png']) await assertNode.rejects(() => service.saveUpload(name, Readable.from([buildDocx()])), (error) => { rethrowCode(error, 'BAD_TYPE', 415); return true })
  await assertNode.rejects(() => service.saveUpload('纯文本.docx', Readable.from([Buffer.from('plain text')])), (error) => { rethrowCode(error, 'BAD_FILE', 415); return true })
  const cases = [[await service.saveUpload('旧doc改名.docx', Readable.from([pptBytes])), /旧版 \.doc 或加密/], [await service.saveUpload('损坏.docx', Readable.from([buildBrokenDocx()])), /XML 损坏|不是有效的 DOCX/], [await service.saveUpload('空文档.docx', Readable.from([buildEmptyDocx()])), /没有从这份 DOCX 中提取到可读文字/]]
  for (const [up, pattern] of cases) {
    const detail = await service.getCourseware(up.file.id); eq(detail.file.extraction.ok, false); ok(pattern.test(detail.file.extraction.error), up.file.name)
    eq(JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', up.file.id + '.json'), 'utf8')).extraction.ok, false, 'failure cached, never success')
    await assertNode.rejects(() => service.analyze(up.file.id), (error) => { rethrowCode(error, 'EXTRACTION_FAILED', 422); return true })
  }
  eq(llm.calls.filter(call => call.kind === 'stream').length, 0, 'bad documents never reach the model')
})
await test('Service: DOCX analyzes, follows up and persists with neutral wording and no fake pages', async () => {
  const dir = path.join(tempRoot, 'docx-single'); const llm = makeMockLlm(); const service = serviceFor(dir, llm); const up = await service.saveUpload('复习讲义.docx', Readable.from([buildDocx()]))
  const analyzed = await service.analyze(up.file.id); eq(analyzed.file.extraction.method, 'docx'); eq(analyzed.file.extraction.slideCount, null); eq(analyzed.analysis.deckTruncated, false)
  const stream = llm.calls.find(call => call.kind === 'stream').options; ok(stream.system.includes('资料名称：《复习讲义.docx》') && stream.system.includes('概念 | 说明') && stream.system.includes('表格之后：极限') && !stream.system.includes('课件') && !stream.system.includes('共 1 页') && !stream.system.includes('按页节选')); ok(stream.messages[0].content[0].text.includes('请基于上面的资料文字'))
  const asked = await service.ask(up.file.id, '互异性是什么意思？'); eq(asked.chat.length, 2); ok(asked.chat[1].content.includes('互异性'))
  const state = JSON.parse(await fs.readFile(path.join(dir, '.review-assistant', up.file.id + '.json'), 'utf8')); eq(state.extraction.method, 'docx'); eq(state.extraction.slideCount, null); eq(state.analysis.content, analyzed.analysis.content); eq(state.chat.length, 2)
  const listed = (await service.listCourseware()).files.find(file => file.id === up.file.id); eq(listed.hasAnalysis, true); eq(listed.chatCount, 2); eq(listed.extraction.slideCount, null)
})
await test('Prompts: DOCX and mixed materials stay neutral; only PPT keeps page wording', () => {
  const single = buildAnalysisMessages({ name: '讲义.docx', slideCount: null, text: '第一章 集合\n\n第二章 映射', deckBudget: 8000 }); ok(single.system.includes('资料名称：《讲义.docx》') && !single.system.includes('课件') && !single.system.includes('共 1 页') && !single.system.includes('按页节选'))
  const m = buildCombinedAnalysisMessages({ decks: [{ name: '课件一.pptx', slideCount: 2, text: '【第 1 页】\n极限' }, { name: '讲义.docx', slideCount: null, text: '第一章 集合\n\n第二章 映射' }, { name: '笔记.md', slideCount: null, text: '第一章 集合' }], deckBudget: 50000 })
  ok(m.system.includes('《课件一.pptx》，共 2 页') && m.system.includes('《讲义.docx》。') && m.system.includes('《笔记.md》。') && !m.system.includes('null') && !m.system.includes('undefined') && !m.system.includes('份课件'))
  eq(m.decks.map(d => d.slideCount).join(','), '2,,'); eq(m.decks.every(d => !d.truncated), true)
})
await test('Service: pptx + docx + md mixed batch is order-independent and persisted', async () => {
  const dir = path.join(tempRoot, 'docx-mixed'); const llm = makeMockLlm(); const service = serviceFor(dir, llm)
  const deck = await service.saveUpload('01_课件.pptx', Readable.from([pptxBytes])); const doc = await service.saveUpload('02_讲义.docx', Readable.from([buildDocx()])); const note = await service.saveUpload('03_笔记.md', Readable.from([Buffer.from('# 笔记\n互异性与映射。', 'utf8')]))
  const record = await service.summarize([note.file.id, doc.file.id, deck.file.id]); eq(record.sources.map(s => s.name).join('|'), '01_课件.pptx|02_讲义.docx|03_笔记.md'); eq(record.ids.join(','), [note.file.id, doc.file.id, deck.file.id].sort().join(','))
  eq(record.sources.map(s => s.slideCount).join(','), '2,,')
  const prompt = llm.calls.find(call => call.kind === 'stream').options; ok(prompt.system.includes('《01_课件.pptx》，共 2 页') && prompt.system.includes('《02_讲义.docx》。') && prompt.system.includes('《03_笔记.md》。') && prompt.system.includes('概念 | 说明') && prompt.system.includes('互异性与映射')); eq((prompt.system.match(/<资料 \d+ 文字>/g) || []).length, 3)
  eq((await service.getBatch([doc.file.id, note.file.id, deck.file.id])).batch.id, record.id, 'tick order does not change batch id'); eq((await service.summarize([deck.file.id, note.file.id, doc.file.id])).id, record.id)
  await fs.access(path.join(dir, '.review-assistant', 'batches', record.id + '.json'))
})
await test('Service: DOCX analyze and batch respect cancellation without persisting partial results', async () => {
  const dir = path.join(tempRoot, 'docx-cancel'); const service = serviceFor(dir, makeMockLlm()); const doc = await service.saveUpload('可取消.docx', Readable.from([buildDocx()])); const note = await service.saveUpload('可取消.md', Readable.from([Buffer.from('# 笔记\n内容', 'utf8')]))
  const ctrl = new AbortController(); ctrl.abort()
  await assertNode.rejects(() => service.analyze(doc.file.id, ctrl.signal), (error) => { rethrowCode(error, 'ABORTED', 499); return true })
  const detail = await service.getCourseware(doc.file.id); eq(detail.analysis, null); eq(detail.busy, null); eq(detail.file.extraction.ok, true, 'extraction still cached')
  await assertNode.rejects(() => service.summarize([doc.file.id, note.file.id], ctrl.signal), (error) => { rethrowCode(error, 'ABORTED', 499); return true })
  const batchId = batchIdForIds([doc.file.id, note.file.id]); eq((await service.getBatch([doc.file.id, note.file.id])).batch, null); ok(!fsSync.existsSync(path.join(dir, '.review-assistant', 'batches', batchId + '.json')))
})
await test('HTTP: DOCX upload, list, extract and reject unsupported .doc and spoofed content', async () => {
  const dir = path.join(tempRoot, 'http-docx'); const service = serviceFor(dir, makeMockLlm()); let route = null; const dispose = registerHttpRoutes({ webServer: { register(options) { route = options; return () => {} } }, logger: { error() {}, warn() {}, info() {} } }, service); const server = http.createServer((req, res) => { route.handler(req, res, { principal: { kind: 'owner' } }) }); await new Promise(resolve => server.listen(0, '127.0.0.1', resolve)); const base = 'http://127.0.0.1:' + server.address().port + ROUTE_PREFIX
  try {
    let res = await fetch(base + '/upload?name=' + encodeURIComponent('接口讲义.DOCX'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: buildDocx() }); eq(res.status, 201); const up = await res.json(); eq(up.file.name, '接口讲义.DOCX'); res = await fetch(base + '/file?id=' + up.file.id); eq(res.status, 200); const detail = await res.json(); eq(detail.file.extraction.ok, true); eq(detail.file.extraction.method, 'docx'); eq(detail.file.extraction.slideCount, null); ok(detail.file.extraction.charCount > 20); eq((await (await fetch(base + '/files')).json()).files.length, 1)
    res = await fetch(base + '/upload?name=' + encodeURIComponent('旧讲义.doc'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: 'x' }); eq(res.status, 415); eq((await res.json()).error.code, 'BAD_TYPE'); ok(!fsSync.existsSync(path.join(dir, '旧讲义.doc')))
    res = await fetch(base + '/upload?name=' + encodeURIComponent('伪装.docx'), { method: 'POST', headers: { 'content-type': 'application/octet-stream' }, body: 'plain text' }); eq(res.status, 415); eq((await res.json()).error.code, 'BAD_FILE'); ok(!fsSync.existsSync(path.join(dir, '伪装.docx')))
  } finally { await new Promise(resolve => { server.closeAllConnections?.(); server.close(resolve) }); dispose() }
})
await test('Client: DOCX shows char count without pages and is accepted by the file filter', async () => {
  const doc = { id: 'e'.repeat(24), name: '讲义.docx', extraction: { ok: true, slideCount: null, charCount: 321, method: 'docx' }, hasAnalysis: false, chatCount: 0, busy: null, size: 10, modifiedAt: '2026-01-01T00:00:00.000Z' }; const uploads = []
  const fetchMock = mockFetch(async (url) => { if (url === '/api/ppt-review-assistant/files') return { body: { files: [doc], storeDir: '/tmp/store', uploadsInProgress: false } }; if (url.startsWith('/api/ppt-review-assistant/file?')) return { body: { file: doc, analysis: null, chat: [], storeDir: '/tmp/store' } }; if (url.startsWith('/api/ppt-review-assistant/upload?name=')) { uploads.push(decodeURIComponent(url.split('name=')[1])); return { status: 201, body: { file: doc, storeDir: '/tmp/store' } } }; throw new Error('unexpected ' + url) })
  const h = interactiveClientHarness(fetchMock); await h.flush(); eq(h.textOf(h.nodes().find(n => n.props && n.props.className === 'dshr-fileMeta')), 'file.metaNoSlides'); eq(h.nodes().find(n => n.type === 'input' && n.props.type === 'file').props.accept, ACCEPT_ATTR)
  const fileInput = () => h.nodes().find(n => n.type === 'input' && n.props.type === 'file'); fileInput().props.onChange({ target: { files: [{ name: '讲义.DOCX', text: 'x' }], value: 'x' } }); await h.flush(); eq(uploads.length, 1); eq(uploads[0], '讲义.DOCX'); h.unmount()
})
await test('DOCX: renamed .docm, missing Override and vbaProject packages are rejected', () => {
  assertNode.throws(() => extractDocx(buildDocx(undefined, DOCX_TYPES.replace('wordprocessingml.document.main+xml', 'ms-word.document.macroEnabled.main+xml'))), /主文档类型不是 Word 文档，或为启用宏的 \.docm/)
  assertNode.throws(() => extractDocx(buildDocx(undefined, DOCX_TYPES, [{ name: 'word/vbaProject.bin', data: 'synthetic' }])), /主文档类型不是 Word 文档，或为启用宏的 \.docm/)
  assertNode.throws(() => extractDocx(buildDocx(undefined, '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')), /主文档类型不是 Word 文档，或为启用宏的 \.docm/)
})
await test('DOCX: nested tables keep outer cell text and document order', () => {
  const body = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>外层A</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>内层B</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>外层C</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>表后D</w:t></w:r></w:p>'
  eq(extractDocx(buildDocx(body)).text, '外层A 内层B 外层C\n\n表后D')
})
await test('DOCX: XML requires exactly one document root and ignores comments', () => {
  assertNode.throws(() => extractDocx(buildDocx('</w:body></w:document><x/><w:document><w:body>')), /XML 损坏或格式不正确/)
  eq(extractDocx(buildDocx('<!-- <w:document><x/> --><w:p><w:r><w:t>注释不干扰</w:t></w:r></w:p>')).text, '注释不干扰')
})
// ---------------------------------------------------------------------------
// Summary
// ---------------------------------------------------------------------------

try {
  await fs.rm(tempRoot, { recursive: true, force: true })
} catch {}
console.log('\n' + passed + ' passed, ' + failed + ' failed')
if (failed > 0) {
  for (const failure of failures) console.log('FAILED: ' + failure.name)
  process.exit(1)
}
process.exit(0)
