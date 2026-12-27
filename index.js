/**
 * Host half of the PPT review assistant.
 *
 * Registers an owner-only HTTP surface used by the Client half and calls the
 * configured DSH model through `ctx.llm`; credentials never reach the browser.
 * All plugin effects are released on unload.
 */
import { resolveStoreDir, createReviewService } from './lib/service.js'
import { registerHttpRoutes } from './lib/http.js'

export const inject = ['webServer', 'llm', 'agentDefaultModel']

/**
 * @param {import('@deepseek-ai/cordis').Context} ctx
 * @param {{ storeDir?: string } | undefined} config
 */
export function apply(ctx, config) {
  const service = createReviewService({
    llm: ctx.llm,
    agentDefaultModel: ctx.agentDefaultModel,
    storeDir: resolveStoreDir(config),
    logger: ctx.logger,
  })
  ctx.effect(() => registerHttpRoutes(ctx, service), 'ppt-review-assistant: owner-only routes')
}
