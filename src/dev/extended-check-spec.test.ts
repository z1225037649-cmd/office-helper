import { describe, expect, it } from 'vitest';
import {
  assertExtendedConfig,
  assertSourcePath,
  extendedMarker,
  extendedRows,
  fixtureText,
  peerFixtureConfig,
  type ExtendedConfig,
} from './extended-check-spec';

function config(host: 'office' | 'wps', kind: 'text' | 'sheet', legacy = false): ExtendedConfig {
  const run = 'b'.repeat(32);
  const matrix = `${host}-${kind}` as const;
  const extension = kind === 'text' ? 'docx' : 'xlsx';
  const fileName = legacy
    ? `OfficeHelper-Extended-Test.${extension}`
    : `OfficeHelper-Extended-Test-${run}-${matrix}.${extension}`;
  const directory = `C:\\workspace\\output\\native\\extended\\${run}`;
  return {
    schema: 1,
    run,
    host,
    kind,
    matrix,
    fileName,
    fixturePath: `${directory}\\fixtures\\${matrix}\\${fileName}`,
    resultDirectory: `${directory}\\results\\${matrix}`,
    text: fixtureText(run, matrix),
    values: structuredClone(extendedRows),
    notice: {
      title: `扩展诊断通知 ${run}`,
      time: '2026年11月28日 09:00（测试数据）',
      location: '隔离验收室（测试数据）',
      body: `${extendedMarker}\nRUN=${run}\nMATRIX=${matrix}`,
      contact: '测试联系人，不发送通知',
    },
  };
}

describe('只从原已核验配置派生同轮唯一 peer', () => {
  it.each([
    ['office', 'text'],
    ['office', 'sheet'],
    ['wps', 'text'],
    ['wps', 'sheet'],
  ] as const)('%s-%s 只能派生另一 host 的同类型专用样本', (host, kind) => {
    const source = config(host, kind);
    const before = structuredClone(source);
    const peer = peerFixtureConfig(source);
    expect(() => assertExtendedConfig(peer)).not.toThrow();
    expect(peer.run).toBe(source.run);
    expect(peer.kind).toBe(source.kind);
    expect(peer.host).toBe(host === 'wps' ? 'office' : 'wps');
    expect(peer.fixturePath).toBe(
      `C:\\workspace\\output\\native\\extended\\${source.run}\\fixtures\\${peer.matrix}\\${peer.fileName}`,
    );
    expect(peer.text).toBe(fixtureText(source.run, peer.matrix));
    expect(peer.notice.body).toBe(`${extendedMarker}\nRUN=${source.run}\nMATRIX=${peer.matrix}`);
    expect(source).toEqual(before);
    expect(peerFixtureConfig(peer)).toEqual(source);
    expect(() => assertSourcePath(peer.fixturePath, source)).toThrow('不是本轮专用样本');
  });

  it.each(['text', 'sheet'] as const)('保留 %s 旧文件名约束但仍隔离精确 peer 路径', (kind) => {
    const source = config('wps', kind, true);
    const peer = peerFixtureConfig(source);
    expect(peer.fileName).toBe(source.fileName);
    expect(peer.fixturePath).not.toBe(source.fixturePath);
    expect(() => assertSourcePath(source.fixturePath, peer)).toThrow();
  });

  it('不能从错轮目录、伪造标记或非专用路径派生 peer', () => {
    const source = config('wps', 'sheet');
    for (const changed of [
      { ...source, fixturePath: source.fixturePath.replaceAll(source.run, 'c'.repeat(32)) },
      { ...source, text: fixtureText('c'.repeat(32), source.matrix) },
      { ...source, fixturePath: 'C:\\personal\\ordinary.xlsx' },
      { ...source, resultDirectory: 'C:\\personal\\results' },
    ])
      expect(() => peerFixtureConfig(changed)).toThrow();
  });
});
