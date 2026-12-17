// Run with ELECTRON_RUN_AS_NODE=1 and the installed DSH_NODE_EXECUTABLE.
// No real sessions, provider connections, or writes to the user's profile.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { createRequire } = require('node:module');
const anchor = path.join(process.env.DSH_INSTALL_DIR, 'package.json');
const runtime = createRequire(anchor);
const load = name => import(pathToFileURL(runtime.resolve(`@deepseek-ai/${name}`)).href);
const root = path.resolve(__dirname, '../dsh-auto-continue');
const deadline = setTimeout(() => { console.error('Test deadline exceeded'); process.exit(124); }, 30000);

async function main() {
  assert(process.versions.electron);
  const manifest = require(path.join(root, 'package.json'));
  assert.equal(manifest.engines.dsh, runtime(anchor).version);
  for (const file of manifest.files) assert(fs.existsSync(path.join(root, file)), file);
  const yaml = runtime('js-yaml');
  const patch = path.join(root, 'cordis.patch.yml');
  const [{insert: [row]}] = yaml.load(fs.readFileSync(patch, 'utf8'));
  assert.equal(row.id, 'auto-continue');
  assert.equal(row.name, manifest.name);
  assert.equal(row.config.maxSteps, 90);
  const { Context } = await load('cordis');
  const { Loader } = await load('cordis-plugin-loader');
  const { SessionStore } = await load('dsh-session');
  const { SessionProjectionRegistry } = await load('dsh-session-projection');
  const { AgentRegistry } = await load('dsh-agent');
  const { AgentLoop } = await load('dsh-agent-loop');
  const { AgentPresetRegistry } = await load('dsh-agent-preset-registry');
  const { TokenMeter } = await load('dsh-token-meter');
  const { createUserMessage, createToolResultMessage } = await load('dsh-llm');
  const { createRuntimeResolution, PluginPackages } = await load('dsh-app-boot');
  const { BasicCompactionEngine } = await load('dsh-compaction-basic');
  const profile = { name: 'desktop', dir: process.env.DSH_PROFILE_DIR,
    patchPath: path.join(process.env.DSH_PROFILE_DIR, 'cordis.patch.yml'), patches: [], skippedBundles: [],
    layers: [{ packageName: manifest.name, packageDir: root, patchPaths: [patch], patches: [] }] };
  const current = await createRuntimeResolution({ installAnchor: anchor, profile, home: process.env.DSH_HOME });
  // The previous package is still linked when testing before installation.
  // Model only the expected link here and re-run without overrides after install.
  const resolution = process.argv.includes('--installed') ? current : {
    ...current, linkedRoots: [{ name: manifest.name, realPath: root }],
  };
  const host = new Context();
  try {
    await host.plugin(PluginPackages, { resolution });
    const entry = pathToFileURL(path.join(root, 'index.js')).href;
    for (const dep of Object.keys(manifest.peerDependencies)) {
      const pkg = host.pluginPackages.packageOf(dep, entry);
      assert(pkg?.dir.includes('app.asar'), `Host must resolve ${dep}`);
    }
    const plugin = await import(entry);
    assert.equal(plugin.name, row.id);
    assert.deepEqual(plugin.Config({}), row.config);
    const { projection } = await import(pathToFileURL(path.join(root, 'core.js')).href);
    console.log(`PASS DSH ${runtime(anchor).version} resolves ${manifest.name} ${manifest.version} and peers`);
    if (process.argv.includes('--installed')) {
      const link = path.join(profile.dir, 'node_modules', manifest.name);
      assert.equal(fs.realpathSync(link), fs.realpathSync(root));
      assert.equal(require(path.join(link, 'package.json')).version, manifest.version);
      for (const locale of ['zh', 'en']) {
        const { meta } = require(path.join(link, 'locale', locale + '.json'));
        assert(meta.title.includes('90') && meta.description.includes('90'));
        console.log(`PASS ${locale} ${meta.title}`);
      }
      const meta = host.pluginPackages.metaOf(manifest.name, pathToFileURL(path.join(profile.dir, 'cordis.yml')).href);
      assert(meta && !meta.error, JSON.stringify(meta?.error));
      console.log('PASS linked bundle and display metadata', JSON.stringify(meta).slice(0, 500));
    }
    const input = text => createUserMessage({ source: {kind: 'user'}, content: [{type: 'text', text}] });
    async function test(title, options, check) {
      const ctx = new Context();
      ctx.baseUrl = pathToFileURL(anchor).href;
      const log = [], errors = [], attempts = [], received = [], requests = [];
      const schema = [{ name: 'probe', description: 'In-memory test', parameters: { type: 'object', properties: {} } }];
      const prompt = { sections: [], contexts: [], variables: {}, tools: schema };
      let handle, release;
      const data = { ctx, log, attempts, requests, received, input };
      try {
        ctx.on('session/event', (session, event) => log.push(event));
        ctx.on('agent/error', ({error}) => errors.push(error));
        ctx.provide('systemPrompt', {
          variable() { return () => {}; }, context() { return () => {}; }, getContextOrder() { return 0; },
          async assemble() { return prompt; }, refreshContext() { return prompt; },
        });
        ctx.provide('tools', {
          async resolve() { return { schemas: schema, dispose() {} }; },
          async execute({agent, calls, log: position}) {
            for (const call of calls) {
              const message = createToolResultMessage({ callId: call.id, isError: false,
                content: [{type: 'text', text: `result ${call.id} ${'x'.repeat(600)}`}] });
              agent.session.append('tool/result', { ...position, message }, { surfaceOp: 'append' });
            }
            options.afterTool?.(data);
            return { concluded: false, additionalContexts: [] };
          },
        });
        ctx.provide('llm', {
          imageRequestPricing() {},
          async resolveModelInfo() { return { context: {contextWindow: 1000000} }; },
          async prepareCall(config) { return { config, stream: request => ctx.llm.stream(request) }; },
          async *stream(request) {
            if (request.purpose === 'compaction') {
              attempts.push(requests.length);
              await options.onSummary?.(data, request);
              yield { type: 'text-delta', index: 0, text: `Checkpoint ${attempts.length}. Continue the original task.` };
            } else {
              const n = requests.push(request.sessionId);
              if (n > 250) throw new Error('Runaway fixture');
              if (options.capture?.includes(n)) received.push(request.messages);
              if (n < options.finish) {
                const count = n % 5 === 0 ? 2 : 1;
                for (let i = 0; i < count; i++) yield { type: 'block-end', index: i, block: {
                  type: 'tool-call', id: `step-${n}-${i}`, name: 'probe', arguments: '{}' } };
              } else yield { type: 'text-delta', index: 0, text: 'Done' };
            }
            yield { type: 'finish', reason: { kind: 'stop' } };
          },
        });
        for (const pkg of [Loader, SessionStore, SessionProjectionRegistry, AgentRegistry, TokenMeter, AgentLoop]) await ctx.plugin(pkg, {});
        ctx.loader.builtins.group = (await load('cordis-plugin-group')).default;
        await ctx.plugin(AgentPresetRegistry, { default: 'fixture' });
        assert(ctx.agentPresets, 'Agent presets must activate');
        release = await ctx.agentPresets.register({id: 'fixture', plugins: options.missing ? [] : [{
          id: 'compaction', name: 'cordis:group', group: true, isolate: {compaction: true},
          config: [{id: 'compaction-basic', name: '@deepseek-ai/dsh-compaction-basic'}],
        }]});
        const preset = await ctx.agentPresets.resolve('fixture');
        assert(!preset.broken, preset.broken);
        await ctx.plugin(plugin, {...row.config, ...options.config});
        handle = await ctx.agents.create({sessionId: 'root', meta: { cwd: process.cwd(), ...options.meta },
          agentOptions: {provider: 'fixture', model: 'test'}, setup: async scoped => { await ctx.agentPresets.mount(scoped); }});
        const agent = data.agent = handle.agent;
        data.backend = ctx.agentPresets.serviceFor(agent, 'compaction');
        if (!options.missing) assert(data.backend instanceof BasicCompactionEngine, 'Native preset engine');
        assert.equal(ctx.get('compaction'), undefined, 'No Host compaction service');
        data.run = async (text = 'Run the work') => {
          agent.followup(input(text));
          await agent.whenIdle();
          assert.deepEqual(errors, []);
        };
        data.state = () => ctx.sessionProjections.stateOf(agent.session, projection.key);
        await check(data);
        assert(requests.every(id => id === 'root'));
        assert.equal(ctx.agents.list().length, 1);
        if (options.config?.enabled !== false) {
          const replay = log.reduce(projection.apply, projection.init(agent.session.header, 0));
          assert.deepEqual(projection.stateSchema.parse(replay), data.state());
        }
        console.log(`PASS ${title} | steps=${requests.length} summaries after=[${attempts}]`);
      } finally {
        await handle?.dispose();
        await release?.();
        await ctx.fiber.dispose();
      }
    }

    await test('one turn, two checkpoints, parallel tools, tail preserved', { finish: 181, capture: [91,181] }, async f => {
      await f.run();
      assert.equal(f.requests.length, 181);
      assert.deepEqual(f.attempts, [90, 180]);
      assert.equal(f.state().steps, 1);
      assert.deepEqual(f.log.filter(e => e.type === 'turn/end').map(e => e.data.reason.kind), ['completed']);
      assert.equal(f.log.filter(e => e.type === 'request/header' && e.data.reason === 'series').length, 2);
      for (const [i, messages] of f.received.entries()) {
        assert.equal(messages.filter(m => m.source?.kind === 'compact-checkpoint').length, 1);
        assert.equal(messages.filter(m => m.role === 'assistant').length, 6);
        assert.deepEqual(messages.filter(m => m.role === 'tool').map(m => m.toolCallId),
          messages.flatMap(m => m.content.filter(b => b.type === 'tool-call').map(b => b.id)));
        assert.equal(messages.at(-1).toolCallId, `step-${(i+1)*90}-1`);
      }
    });

    await test('idle at the boundary; resume on the next real input', {finish: 90, capture: [91]}, async f => {
      await f.run();
      assert.equal(f.state().steps, 90);
      assert.deepEqual(f.attempts, []);
      await f.run('Resume the same work');
      assert.deepEqual(f.attempts, [90]);
      assert.equal(f.received[0].at(-1).content[0].text, 'Resume the same work');
      assert.equal(f.state().steps, 1);
      const fork = f.log.reduce(projection.apply, projection.init({}, f.log.length));
      assert.equal(fork.steps, 0);
    });
    await test('summary failure releases the turn and retries once after five steps', {
      finish: 101, capture: [91,96],
      onSummary(f) { if (f.attempts.length === 1) throw new Error('Simulated service outage'); },
    }, async f => {
      await f.run();
      assert.equal(f.requests.length, 101);
      assert.deepEqual(f.attempts, [90,95]);
      assert.equal(f.state().steps, 6);
      assert.equal(f.received[0].filter(m => m.role === 'assistant').length, 90);
      assert.equal(f.received[1].filter(m => m.role === 'assistant').length, 6);
      assert.equal(f.log.filter(e => e.type === 'compaction/end' && e.data.error).length, 1);
    });
    await test('repeated failures respect backoff', {
      finish: 186, onSummary() { throw new Error('Simulated repeated failure'); },
    }, async f => {
      await f.run();
      assert.deepEqual(f.attempts, [90, 95, 185]);
      assert.equal(f.state().steps, 186);
      assert.equal(f.log.filter(e => e.type === 'compaction/end' && e.data.error).length, 3);
    });
    await test('summary deadline affects only the summary', {
      finish: 92, config: { summaryTimeoutMs: 1000 },
      onSummary(f, request) {
        return new Promise((_, reject) => request.signal.addEventListener('abort', () => reject(request.signal.reason), { once: true }));
      },
    }, async f => {
      await f.run();
      assert.deepEqual(f.attempts, [90]);
      assert.equal(f.requests.length, 92);
      assert.equal(f.log.findLast(e => e.type === 'turn/end').data.reason.kind, 'completed');
      assert.match(f.log.find(e => e.type === 'compaction/end').data.error, /timeout/i);
    });
    await test('user stop during a summary remains authoritative', {
      finish: 93, onSummary(f, request) {
        f.agent.cancel({kind: 'user'});
        request.signal.throwIfAborted();
      },
    }, async f => {
      await f.run();
      assert.deepEqual(f.attempts, [90]);
      assert.equal(f.requests.length, 90);
      assert.equal(f.log.findLast(e => e.type === 'turn/end').data.reason.kind, 'aborted');
      assert(!f.log.some(e => e.type === 'compaction/summary'));
    });
    await test('pending and mid-summary input each keep their identity', {
      finish: 93, capture: [91,92],
      afterTool(f) {
        if (f.requests.length === 90) f.agent.inject(f.before = input('Instruction queued at 90'));
      },
      onSummary(f) { f.agent.steer(f.during = input('Correction during summary')); },
    }, async f => {
      await f.run();
      assert.deepEqual(f.attempts, [90]);
      for (const [i, msg] of [f.before, f.during].entries()) {
        assert.equal(f.log.filter(e => e.type === 'user/message' && e.data.id === msg.id).length, 1);
        assert(f.received[i].some(m => m.id === msg.id));
      }
    });
    await test('successful manual compaction restarts the count', {finish: 90}, async f => {
      await f.run();
      const result = await f.backend.compactNow(f.agent, new AbortController().signal);
      assert(result);
      assert.equal(f.state().steps, 0);
      await f.run('Another turn');
      assert.equal(f.state().steps, 1);
      assert.deepEqual(f.attempts, [90]);
    });
    await test('no duplicate summary when another pre-step listener compacts', {finish: 92}, async f => {
      f.ctx.on('agent/pre-step', async ({agent, signal}, next) => {
        if (f.requests.length === 90) {
          const nodes = agent.session.surface.nodes;
          const start = nodes[f.state().systemHead ? 1 : 0];
          await f.backend.compactRegion(start, nodes[nodes.indexOf(f.state().recent[0])-1], agent, signal);
        }
        return next();
      });
      await f.run();
      assert.deepEqual(f.attempts, [90]);
      assert.equal(f.state().steps, 2);
    });
    await test('rejected admission does not initiate a summary', {finish: 91}, async f => {
      f.ctx.on('agent/pre-step', (_payload, next) => f.requests.length === 90 ? {kind: 'reject'} : next());
      await f.run();
      assert.deepEqual(f.attempts, []);
      assert.equal(f.requests.length, 90);
      assert.equal(f.log.findLast(e => e.type === 'turn/end').data.reason.kind, 'blocked');
    });
    for (const [title, options] of [['subagent', {meta: {origin: 'subagent'}}], ['no backend', {missing: true}],
      ['disabled', {config: {enabled: false}}]]) {
      await test(title, {finish: 91, ...options}, async f => {
        await f.run();
        assert.deepEqual(f.attempts, []);
        assert.equal(f.requests.length, 91);
      });
    }
  } finally { await host.fiber.dispose(); }
}
main().catch(error => { console.error(error); process.exitCode = 1; }).finally(() => clearTimeout(deadline));
