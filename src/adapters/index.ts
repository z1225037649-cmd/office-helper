import type { DocumentKind, HostAdapter } from '../core/contracts';
import { HelperError } from '../core/errors';
import { MockAdapter } from './mock/adapter';

/** 显式宿主连接失败时不能悄悄切到演示模式。 */
export async function createAdapter(
  search: string,
  demoKind: DocumentKind = 'text',
): Promise<HostAdapter> {
  const params = new URLSearchParams(search);
  const host = params.get('host') ?? 'mock';
  if (host === 'mock') return new MockAdapter(demoKind);
  if (host === 'office')
    throw new HelperError('HOST_CONNECTION', '此版本仅支持 WPS。请从 WPS 文字或表格打开小帮手。');
  if (host === 'wps') {
    const kind = params.get('kind');
    if (kind !== 'text' && kind !== 'sheet')
      throw new HelperError('HOST_CONNECTION', 'WPS 入口未指定文字或表格类型。');
    const { WpsAdapter } = await import('./wps/adapter');
    const { withWpsPrintPreview } = await import('./wps/print-preview');
    const adapter = new WpsAdapter(kind);
    if (kind === 'sheet') await adapter.readSelectionSummary();
    else await adapter.readSelection();
    return withWpsPrintPreview(adapter);
  }
  throw new HelperError('HOST_CONNECTION', '无法识别这个插件入口。');
}
