import { afterEach, describe, expect, it, vi } from 'vitest';
import { NativeOfficeUnavailableError, renderOfficePdf } from './native-office';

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
