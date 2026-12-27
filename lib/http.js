// Owner-only HTTP surface for the review assistant. The browser calls these
// same-origin endpoints; the Host keeps all filesystem and model work local.
import { ROUTE_PREFIX, ReviewError, batchIdForIds } from './service.js'

const JSON_BODY_LIMIT = 64 * 1024

function sendJson(res, status, payload) {
  if (res.writableEnded || res.destroyed) return
  const body = Buffer.from(JSON.stringify(payload), 'utf8')
  res.statusCode = status
  res.setHeader('content-type', 'application/json; charset=utf-8')
  res.setHeader('content-length', String(body.length))
  res.setHeader('cache-control', 'no-store')
  res.setHeader('x-content-type-options', 'nosniff')
  res.end(body)
}

function sendError(res, error) {
  if (error instanceof ReviewError) {
    sendJson(res, error.status, { error: { code: error.code, message: error.message } })
    return
  }
  sendJson(res, 500, { error: { code: 'INTERNAL', message: '服务内部出错，请稍后重试。' } })
}

function requireOwner(peer) {
  if (!peer || !peer.principal || peer.principal.kind !== 'owner') {
    throw new ReviewError('FORBIDDEN', '只允许本机所有者访问。', 403)
  }
}

function requireSameOrigin(req) {
  const origin = req.headers.origin
  if (typeof origin !== 'string' || origin === '') return
  let host
  try {
    host = new URL(origin).host
  } catch {
    throw new ReviewError('BAD_ORIGIN', '请求来源无效。', 403)
  }
  if (host !== req.headers.host) throw new ReviewError('BAD_ORIGIN', '不接受跨站请求。', 403)
}

async function readJsonBody(req) {
  const contentType = String(req.headers['content-type'] || '').split(';', 1)[0].trim().toLowerCase()
  if (contentType !== 'application/json') {
    throw new ReviewError('UNSUPPORTED_MEDIA', '请求必须使用 application/json。', 415)
  }
  const declared = Number(req.headers['content-length'])
  if (Number.isFinite(declared) && declared > JSON_BODY_LIMIT) {
    throw new ReviewError('BODY_TOO_LARGE', '请求内容过大。', 413)
  }
  const chunks = []
  let total = 0
  for await (const raw of req) {
    const chunk = Buffer.isBuffer(raw) ? raw : Buffer.from(raw)
    total += chunk.length
    if (total > JSON_BODY_LIMIT) throw new ReviewError('BODY_TOO_LARGE', '请求内容过大。', 413)
    chunks.push(chunk)
  }
  let parsed
  try {
    parsed = JSON.parse(Buffer.concat(chunks).toString('utf8'))
  } catch {
    throw new ReviewError('INVALID_JSON', '请求内容不是有效的 JSON。', 400)
  }
  if (parsed === null || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new ReviewError('INVALID_JSON', '请求内容格式无效。', 400)
  }
  return parsed
}

function methodNotAllowed(res, allowed) {
  res.setHeader('allow', allowed)
  sendJson(res, 405, { error: { code: 'METHOD_NOT_ALLOWED', message: `只支持 ${allowed} 方法。` } })
}

async function handleRequest(ctx, service, req, res, peer, controller, activeTasks) {
  requireOwner(peer)
  const url = new URL(String(req.url || '/'), 'http://ppt-review.invalid')
  const pathname = url.pathname
  if (pathname !== ROUTE_PREFIX && !pathname.startsWith(`${ROUTE_PREFIX}/`)) {
    throw new ReviewError('NOT_FOUND', '接口不存在。', 404)
  }
  const action = pathname.slice(ROUTE_PREFIX.length)
  const method = req.method || 'GET'

  if (action === '/files') {
    if (method !== 'GET') return methodNotAllowed(res, 'GET')
    sendJson(res, 200, await service.listCourseware())
    return
  }
  if (action === '/batch') {
    if (method === 'GET') {
      const ids = String(url.searchParams.get('ids') || '').split(',').filter(Boolean)
      sendJson(res, 200, await service.getBatch(ids))
      return
    }
    if (method !== 'POST') return methodNotAllowed(res, 'GET, POST')
    requireSameOrigin(req)
    const body = await readJsonBody(req)
    const taskId = Array.isArray(body.ids) ? batchIdForIds(body.ids) : null
    if (taskId && !activeTasks.has(taskId)) activeTasks.set(taskId, controller)
    try {
      const batch = await service.summarize(body.ids, controller.signal)
      sendJson(res, 200, { batch })
    } finally {
      if (taskId && activeTasks.get(taskId) === controller) activeTasks.delete(taskId)
    }
    return
  }
  if (action === '/file') {
    if (method !== 'GET') return methodNotAllowed(res, 'GET')
    const id = url.searchParams.get('id')
    if (!id) throw new ReviewError('BAD_ID', '缺少课件编号。', 400)
    sendJson(res, 200, await service.getCourseware(id, { reextract: url.searchParams.get('reextract') === '1' }))
    return
  }
  if (action === '/upload') {
    if (method !== 'POST') return methodNotAllowed(res, 'POST')
    requireSameOrigin(req)
    const name = url.searchParams.get('name')
    if (name === null || name === '') throw new ReviewError('BAD_NAME', '缺少文件名。', 400)
    const result = await service.saveUpload(name, req, { signal: controller.signal })
    sendJson(res, 201, result)
    return
  }
  if (action === '/analyze') {
    if (method !== 'POST') return methodNotAllowed(res, 'POST')
    requireSameOrigin(req)
    const body = await readJsonBody(req)
    if (!activeTasks.has(body.id)) activeTasks.set(body.id, controller)
    try {
      const result = await service.analyze(body.id, controller.signal)
      sendJson(res, 200, result)
    } finally {
      if (activeTasks.get(body.id) === controller) activeTasks.delete(body.id)
    }
    return
  }
  if (action === '/ask') {
    if (method !== 'POST') return methodNotAllowed(res, 'POST')
    requireSameOrigin(req)
    const body = await readJsonBody(req)
    if (!activeTasks.has(body.id)) activeTasks.set(body.id, controller)
    try {
      const result = await service.ask(body.id, body.question, controller.signal)
      sendJson(res, 200, result)
    } finally {
      if (activeTasks.get(body.id) === controller) activeTasks.delete(body.id)
    }
    return
  }
  if (action === '/cancel') {
    if (method !== 'POST') return methodNotAllowed(res, 'POST')
    requireSameOrigin(req)
    const body = await readJsonBody(req)
    const taskId = typeof body.id === 'string' ? body.id : (Array.isArray(body.ids) ? batchIdForIds(body.ids) : null)
    const target = taskId ? activeTasks.get(taskId) : null
    if (target) target.abort(new Error('用户取消'))
    sendJson(res, 200, { cancelled: Boolean(target) })
    return
  }
  if (action === '/store-dir') {
    if (method !== 'POST') return methodNotAllowed(res, 'POST')
    requireSameOrigin(req)
    const body = await readJsonBody(req)
    sendJson(res, 200, await service.switchStoreDir(body.path))
    return
  }
  throw new ReviewError('NOT_FOUND', '接口不存在。', 404)
}

/**
 * Register the plugin's routes on the Host web server. The returned disposer
 * unregisters them; no other routes or UI content are touched.
 */
export function registerHttpRoutes(ctx, service) {
  const activeTasks = new Map()
  const dispose = ctx.webServer.register({
    kind: 'prefix',
    path: ROUTE_PREFIX,
    auth: 'required',
    handler: async (req, res, peer) => {
      const controller = new AbortController()
      const onClose = () => {
        if (!res.writableEnded) controller.abort(new Error('客户端已断开'))
      }
      res.on('close', onClose)
      try {
        await handleRequest(ctx, service, req, res, peer, controller, activeTasks)
      } catch (error) {
        if (!(error instanceof ReviewError)) {
          const message = error && typeof error.message === 'string' ? error.message : String(error)
          ctx.logger?.error?.(`ppt-review-assistant: request failed (${req.method} ${req.url || ''}): ${message}`)
        }
        if (res.writableEnded || res.destroyed) return
        try {
          sendError(res, error)
        } catch {
          if (!res.writableEnded) res.end()
        }
      } finally {
        res.removeListener('close', onClose)
      }
    },
  })
  return () => { dispose() }
}
