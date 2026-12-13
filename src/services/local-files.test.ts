import { afterEach, expect, it, vi } from 'vitest';
import { backupFiles, forgetFiles, recentFiles, rememberFile, watchFiles } from './local-files';

afterEach(forgetFiles);

it('原件与结果各自保留最近 30 份，重复引用及超限文件不会挤掉已有文件', () => {
  const source = new File(['原件'], '原件.txt');
  const listener = vi.fn();
  const stop = watchFiles(listener);
  backupFiles([source, source]);
  for (let i = 0; i < 32; i++) rememberFile(`输出${i}.txt`, new Blob([String(i)]));
  const before = recentFiles();
  expect(before).toHaveLength(31);
  expect(before.at(-1)?.blob).toBe(source);
  expect(before[0]?.name).toBe('输出31.txt');
  const oversized = new Blob();
  Object.defineProperty(oversized, 'size', { value: 151 * 1024 * 1024 });
  rememberFile('大型文件', oversized);
  expect(recentFiles()).toBe(before);
  expect(listener).toHaveBeenCalledTimes(33);
  stop();
  forgetFiles();
  expect(listener).toHaveBeenCalledTimes(33);
  expect(recentFiles()).toEqual([]);
});
