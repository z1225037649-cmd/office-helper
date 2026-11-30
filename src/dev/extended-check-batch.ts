import type { ExtendedCheckSession } from './extended-check-session';
import type { ExtendedFeature } from './extended-check-spec';

type CoreCycleSession = Pick<
  ExtendedCheckSession,
  'prepare' | 'cancel' | 'supersede' | 'confirm' | 'undo'
> & { readonly state: Pick<ExtendedCheckSession['state'], 'undo'> };

const coreFeatures = new Set<ExtendedFeature>([
  'sheet.autofit',
  'sheet.wrap',
  'sheet.header',
  'sheet.print',
  'sheet.checkRecords',
]);

/** Development-only click reduction; the session owns all execution and evidence. */
export async function runExtendedCoreCycle(
  session: CoreCycleSession,
  feature: ExtendedFeature,
): Promise<void> {
  if (!coreFeatures.has(feature))
    throw new Error('批量诊断仅支持表格排版、打印设置及记录检查，不支持文件输出或通知。');

  await session.prepare(feature);
  await session.cancel();
  await session.prepare(feature);
  await session.supersede();
  await session.prepare(feature);
  await session.confirm();
  if (session.state.undo) await session.undo();
}
