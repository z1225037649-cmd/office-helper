import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  NativeOfficeUnavailableError,
  paginateWord,
  refreshWordFields,
  renderOfficePdf,
  revealDownload,
} from './native-office';

describe('本机 WPS 不可用响应', () => {
  afterEach(() => vi.unstubAllGlobals());

  function respond(status: number, message: string, errorMarker?: string) {
    vi.stubGlobal(
      'fetch',
      vi.fn(
        async () =>
          new Response(message, {
            status,
            headers: {
              'X-Office-Helper': 'local-file',
              ...(errorMarker ? { 'X-Office-Helper-Error': errorMarker } : {}),
            },
          }),
      ),
    );
  }

  it('只把便携服务标记的 COM 不可用响应分类为可切换错误', async () => {
    respond(503, '当前 WPS 无法提供自动处理功能，请改用助手内置的 DOCX/PDF 工具。');
    await expect(renderOfficePdf(new File(['document'], 'report.docx'))).rejects.not.toBeInstanceOf(
      NativeOfficeUnavailableError,
    );

    respond(
      503,
      '当前 WPS 无法提供自动处理功能，请改用助手内置的 DOCX/PDF 工具。',
      'native-unavailable',
    );
    await expect(renderOfficePdf(new File(['document'], 'report.docx'))).rejects.toBeInstanceOf(
      NativeOfficeUnavailableError,
    );
  });

  it.each([503, 504])(
    '待清理响应 %i 提供内置预览选项，保留清理提示且不自动重试',
    async (status) => {
      const message = '临时副本已保留，请检查助手创建的窗口。';
      respond(status, message, 'cleanup-pending');
      const bytes = new Uint8Array([1]);
      const actions = [
        () => renderOfficePdf(new File(['document'], 'report.docx')),
        () => renderOfficePdf(new File(['workbook'], 'report.xlsx')),
        () => refreshWordFields(bytes),
        () => paginateWord(bytes, { firstNumberedPage: 1, firstNumber: 1, header: '', footer: '' }),
      ];
      for (const action of actions) {
        const request = action();
        await expect(request).rejects.toBeInstanceOf(NativeOfficeUnavailableError);
        await expect(request).rejects.toThrow(message);
      }
      expect(fetch).toHaveBeenCalledTimes(actions.length);
    },
  );

  it('打开下载位置和无关状态码不会触发内置转换', async () => {
    respond(503, '临时副本已保留。', 'cleanup-pending');
    const reveal = revealDownload('report.pdf', new Blob(['pdf']));
    await expect(reveal).rejects.toThrow('临时副本已保留。');
    await expect(reveal).rejects.not.toBeInstanceOf(NativeOfficeUnavailableError);
    respond(409, 'WPS 正忙。', 'cleanup-pending');
    await expect(renderOfficePdf(new File(['report'], 'report.docx'))).rejects.not.toBeInstanceOf(
      NativeOfficeUnavailableError,
    );
  });

  it('保留没有 COM 故障标记的服务错误原意', async () => {
    for (const failure of [
      { status: 409, message: 'WPS 正忙。' },
      { status: 503, message: '其他服务暂不可用。' },
    ]) {
      respond(failure.status, failure.message);

      await expect(renderOfficePdf(new File(['document'], 'report.docx'))).rejects.toThrow(
        failure.message,
      );
      await expect(
        renderOfficePdf(new File(['document'], 'report.docx')),
      ).rejects.not.toBeInstanceOf(NativeOfficeUnavailableError);
    }
  });
});
