import Schema from '@deepseek-ai/schemastery';
import { projection, selectRange } from './core.js';

export const name = 'auto-continue';
export const inject = ['sessionProjections', 'agentPresets'];
export const Config = Schema.object({
  enabled: Schema.boolean().default(true),
  maxSteps: Schema.natural().min(2).default(90),
  summaryTimeoutMs: Schema.natural().min(1000).max(2147483647).default(90000),
});

export async function apply(ctx, config = Config({})) {
  if (!config.enabled) return;
  const counts = await ctx.sessionProjections.register(projection);
  const retryAt = new WeakMap();
  const lifetime = new AbortController();
  ctx.effect(() => () => lifetime.abort(), 'auto-continue: stop pending compaction');

  async function compactIfDue(agent, signal) {
    const { session } = agent;
    if (session.header.origin === 'subagent') return;
    const { maxSteps, summaryTimeoutMs } = config;
    const state = counts.stateOf(session);
    if (state.steps < maxSteps) {
      retryAt.delete(session);
      return;
    }
    if ((retryAt.get(session) ?? 0) > state.steps) return;
    // Don't make a second summary request if native pressure just failed.
    if (state.failedAt === state.steps) return;
    const delay = retryAt.has(session) ? maxSteps : Math.min(5, maxSteps);
    retryAt.set(session, state.steps + delay);
    const backend = ctx.agentPresets.serviceFor(agent, 'compaction');
    if (!backend) throw new Error('当前预设未启用压缩服务');
    const range = selectRange(session, state, maxSteps);
    if (!range) throw new Error('没有可安全压缩的历史区间');
    ctx.logger.info(`auto-continue: ${session.id} 已完成 ${state.steps} 步，开始压缩较早的上下文`);
    const stop = AbortSignal.any([signal, lifetime.signal, AbortSignal.timeout(summaryTimeoutMs)]);
    // Await the native transaction including compaction/end, even on timeout.
    // Only the summary has a deadline. The user's turn keeps its own signal.
    await backend.compactRegion(range.start, range.end, agent, stop);
    retryAt.delete(session);
    ctx.logger.info(`auto-continue: ${session.id} 完成 ${state.steps} 步后已在原对话压缩上下文`);
  }

  ctx.on('agent/pre-step', async ({ agent, signal }, next) => {
    // Let admission and DSH's own pressure policy finish first. Respect a
    // rejected step and return the exact decision, including queued inputs.
    const decision = await next();
    if (decision.kind !== 'enter' || signal.aborted || lifetime.signal.aborted) return decision;
    try {
      await compactIfDue(agent, signal);
    } catch (error) {
      if (!signal.aborted && !lifetime.signal.aborted) {
        const retry = retryAt.get(agent.session);
        const hint = retry ? `，累计到 ${retry} 步再试` : '';
        ctx.logger.warn(`auto-continue: ${agent.session.id} 本次压缩未完成，继续原对话${hint} (${String(error)})`);
      }
    }
    return decision;
  }, { prepend: true });
}
