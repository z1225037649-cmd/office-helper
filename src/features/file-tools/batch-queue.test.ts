import { describe, it, expect, vi } from 'vitest';
import { processQueue, batchOutputs, type BatchItem } from './batch-queue';
import { reserveName } from './layout';
import { NativeOfficeUnavailableError } from '../../services/native-office';

const pending = (count: number): BatchItem[] =>
  Array.from({ length: count }, () => ({ state: 'pending' }));
const output = (name: string) => ({ name, blob: new Blob([name]) });
const never = () => false;
describe('本次文件队列', () => {
  it('20 份中间失败不中断，同名重试不改写已成功副本', async () => {
    const generate = vi.fn(async (index: number, used: Set<string>) => {
      const file = output(reserveName('同名', '.pdf', used));
      if (index === 7) throw new Error('格式异常');
      return file;
    });
    const first = await processQueue(pending(20), 'pending', generate, vi.fn(), never);
    expect(generate).toHaveBeenCalledTimes(20);
    expect(first[7]).toMatchObject({ state: 'failed', message: '格式异常' });
    const done = batchOutputs(first);
    expect(done).toHaveLength(19);
    expect(done.at(-1)?.name).toBe('同名 (19).pdf');
    const retry = vi.fn(async (_index: number, used: Set<string>) =>
      output(reserveName('同名', '.pdf', used)),
    );
    const result = await processQueue(first, 'failed', retry, vi.fn(), never);
    expect(retry).toHaveBeenCalledTimes(1);
    expect(retry.mock.calls[0]?.[0]).toBe(7);
    expect(batchOutputs(result)[7]?.name).toBe('同名 (20).pdf');
    expect(result[19]).toBe(first[19]);
    expect(batchOutputs(result)).toHaveLength(20);
  });
  it('先停止再继续只跑余项，单项重试与 WPS 回退互不影响', async () => {
    let stop = false;
    const initial = await processQueue(
      pending(4),
      'pending',
      async (index) => {
        if (index === 0) throw new NativeOfficeUnavailableError('不可用');
        if (index === 1) throw new Error('损坏');
        stop = true;
        return output('副本.pdf');
      },
      vi.fn(),
      () => stop,
    );
    expect(initial.map((item) => item.state)).toEqual(['failed', 'failed', 'done', 'pending']);
    const generate = vi.fn(async (index: number) => output(index + '.pdf'));
    let items = initial;
    for (const action of ['pending', 'builtin', 1, 'failed', 2] as const)
      items = await processQueue(items, action, generate, vi.fn(), never);
    expect(generate.mock.calls.map((call) => call[0])).toEqual([3, 0, 1]);
    expect(batchOutputs(items)).toHaveLength(4);
  });
  it('超过累计上限或产生重复文件名时保留其余输出', async () => {
    const result = await processQueue(
      pending(4),
      'pending',
      async (index) => {
        if (index === 1) return { name: '大.pdf', blob: { size: 150 * 1024 * 1024 } as Blob };
        return output(['A.pdf', '', 'a.pdf', 'B.pdf'][index]!);
      },
      vi.fn(),
      never,
    );
    expect(result.map((item) => item.state)).toEqual(['done', 'failed', 'failed', 'done']);
    expect(batchOutputs(result).map((item) => item.name)).toEqual(['A.pdf', 'B.pdf']);
  });
});
