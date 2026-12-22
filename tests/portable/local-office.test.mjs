import { test } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import JSZip from 'jszip';
import { localOffice } from '../../portable/local-office.mjs';

test('a killed PowerShell timeout reports that WPS state is unknown and the copy was retained', async (t) => {
  const server = http.createServer((request, response) => {
    void localOffice(request, response, async () => {
      throw Object.assign(new Error('Timed out'), {
        killed: true,
        cleanupFailed: true,
        signal: 'SIGTERM',
      });
    });
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(() =>
    new Promise((resolve) => {
      server.closeAllConnections();
      server.close(resolve);
    }),
  );

  const origin = 'http://127.0.0.1:' + server.address().port;
  const archive = await new JSZip().file('report.txt', 'Report').generateAsync({ type: 'nodebuffer' });
  const response = await fetch(origin + '/local-office/word-pdf', {
    method: 'POST',
    headers: {
      origin,
      'x-office-helper': 'local-file',
      'content-type': 'application/octet-stream',
    },
    body: archive,
  });

  assert.equal(response.status, 504);
  assert.match(await response.text(), /无法确认 WPS 是否退出/u);
});
