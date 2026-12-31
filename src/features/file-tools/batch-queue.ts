import { NativeOfficeUnavailableError } from '../../services/native-office';
import type { OutputFile } from './outputs';

export type BatchItem =
  | { state: 'pending' | 'running' }
  | { state: 'failed'; message: string; builtin: boolean }
  | { state: 'done'; output: OutputFile };

export type BatchAction = 'pending' | 'failed' | 'builtin' | number;

export function batchOutputs(items: readonly BatchItem[]) {
  return items.flatMap((item) => (item.state === 'done' ? [item.output] : []));
}

export async function processQueue(
  initial: readonly BatchItem[],
  action: BatchAction,
  generate: (index: number, used: Set<string>) => Promise<OutputFile>,
  onProgress: (items: BatchItem[]) => void,
  stopped: () => boolean,
) {
  const items = [...initial];
  const outputs = batchOutputs(items);
  const used = new Set(outputs.map((output) => output.name.toLowerCase()));
  let bytes = outputs.reduce((sum, output) => sum + output.blob.size, 0);
  for (const [index, item] of items.entries()) {
    if (stopped()) break;
    if (
      action === 'pending'
        ? item.state !== 'pending'
        : item.state !== 'failed' ||
          (action === 'builtin' && !item.builtin) ||
          (typeof action === 'number' && action !== index)
    )
      continue;
    items[index] = { state: 'running' };
    onProgress([...items]);
    try {
      const output = await generate(index, new Set(used));
      const name = output.name.toLowerCase();
      if (used.has(name)) throw new Error('输出文件名冲突，已保留之前的副本。');
      if (bytes + output.blob.size > 150 * 1024 * 1024)
        throw new Error('结果累计超过 150 MB，请分批处理。');
      used.add(name);
      bytes += output.blob.size;
      items[index] = { state: 'done', output };
    } catch (reason) {
      items[index] = {
        state: 'failed',
        message:
          reason instanceof Error && reason.message ? reason.message : '处理失败，请检查源文件。',
        builtin: reason instanceof NativeOfficeUnavailableError,
      };
    }
    onProgress([...items]);
  }
  return items;
}
