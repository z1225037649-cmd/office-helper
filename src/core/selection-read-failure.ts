import { HelperError } from './errors';

const excelSelectionReadFailures = new WeakSet<object>();

/**
 * Called only by the Office adapter at a known, read-only Excel selection-read
 * boundary. Raw native errors never become runner authority merely by carrying
 * a similarly named property.
 */
export function excelSelectionReadUnavailable(error: unknown): HelperError | undefined {
  if (!error || typeof error !== 'object') return undefined;
  try {
    // Do not evaluate native messages, causes, inherited properties or getters.
    const code = Object.getOwnPropertyDescriptor(error, 'code');
    if (!code || !('value' in code) || code.value !== 'InvalidSelection') return undefined;
  } catch {
    return undefined;
  }
  const failure = new HelperError(
    'UNAVAILABLE',
    '当前选区无法读取。请回到原文件，选择单一区域后重试。',
  );
  excelSelectionReadFailures.add(failure);
  return failure;
}

/** Only an error produced by the trusted read boundary carries this signal. */
export function isExcelSelectionReadUnavailable(error: unknown): error is HelperError {
  return !!error && typeof error === 'object' && excelSelectionReadFailures.has(error);
}
