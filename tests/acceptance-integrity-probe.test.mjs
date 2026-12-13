import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildAcceptanceIntegrityProbe } from '../scripts/build-acceptance-integrity-probe.mjs';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const buildId = 'a'.repeat(64);
const manifestSha256 = 'b'.repeat(64);

test('positive and negative pages differ only in two valid SRI digests over identical resources', async () => {
  const work = join(root, '.local', 'integrity-probe-tests');
  await mkdir(work, { recursive: true });
  const run = await mkdtemp(join(work, 'run-'));
  const outDir = join(run, 'probe');
  const result = await buildAcceptanceIntegrityProbe({ buildId, manifestSha256, outDir });
  const positive = await readFile(join(outDir, 'positive.html'), 'utf8');
  const negative = await readFile(join(outDir, 'negative.html'), 'utf8');
  const normalizedPositive = positive.replaceAll(
    /integrity="sha384-[A-Za-z0-9+/=]+"/g,
    'integrity="DIGEST"',
  );
  const normalizedNegative = negative.replaceAll(
    /integrity="sha384-[A-Za-z0-9+/=]+"/g,
    'integrity="DIGEST"',
  );
  assert.equal(normalizedPositive, normalizedNegative);
  assert.equal((positive.match(/integrity=/g) || []).length, 2);
  for (const [path, good] of [
    ['target.js', result.identities.goodModuleSri],
    ['target.css', result.identities.goodCssSri],
  ]) {
    const bytes = await readFile(join(outDir, path));
    assert.equal(good, `sha384-${createHash('sha384').update(bytes).digest('base64')}`);
    assert.notEqual(good, result.identities.badSri);
  }
  assert.equal(Buffer.from(result.identities.badSri.slice(7), 'base64').length, 48);
  assert.ok(!positive.includes(`目标模块已执行 · ${result.runId}`));
  assert.ok(
    (await readFile(join(outDir, 'target.js'), 'utf8')).includes(
      `目标模块已执行 · ${result.runId}`,
    ),
  );
  assert.equal(result.expectations.negative.moduleEvent, 'error');
  assert.equal(result.expectations.negative.cssEvent, 'error');
  assert.equal(result.nativePass, false);
  await assert.rejects(
    buildAcceptanceIntegrityProbe({ buildId, manifestSha256, outDir }),
    /EEXIST/,
  );
});

test('malformed source identities are rejected before publication', async () => {
  await assert.rejects(
    buildAcceptanceIntegrityProbe({
      buildId: '../outside',
      manifestSha256,
      outDir: join(root, 'must-not-exist'),
    }),
    /SHA-256/,
  );
});
