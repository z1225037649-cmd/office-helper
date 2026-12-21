import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';

const run = promisify(execFile);
const script = fileURLToPath(new URL('./local-office.ps1', import.meta.url));
const actions = new Set(['word-pdf', 'excel-pdf', 'contents', 'pages', 'reveal']);
const maxFile = 100 * 1024 * 1024;
const docx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
let processing = false;

function validPageSettings(options) {
  const validNumber = (n) => Number.isInteger(n) && n > 0 && n <= 32767;
  const validText = (s) => typeof s === 'string' && s.length <= 200 && !/\p{Cc}/u.test(s);
  return (
    validNumber(options?.firstNumberedPage) &&
    validNumber(options.firstNumber) &&
    validText(options.header) &&
    validText(options.footer)
  );
}

function validDownload(item) {
  return (
    typeof item?.name === 'string' &&
    item.name.length <= 255 &&
    !/[\\/:*?"<>|\p{Cc}]/u.test(item.name) &&
    !/[. ]$/u.test(item.name) &&
    /\.(?:pdf|docx|xlsx|txt|csv|tsv|zip|png|jpe?g|bmp|webp)$/iu.test(item.name) &&
    /^[a-f0-9]{64}$/u.test(item.digest) &&
    Number.isSafeInteger(item.size) &&
    item.size >= 0 &&
    item.size <= 150 * 1024 * 1024
  );
}

async function processOffice(action, body, settings) {
  const root = tmpdir();
  const folder = await mkdtemp(join(root, 'OfficeHelper-'));
  let failure;
  try {
    const input = action === 'excel-pdf' ? 'input.xlsx' : 'input.docx';
    if (action !== 'reveal') await writeFile(join(folder, input), body, { flag: 'wx' });
    if (settings)
      await writeFile(join(folder, 'settings.json'), JSON.stringify(settings), { flag: 'wx' });
    const powershell = join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe');
    await run(
      powershell,
      // The override applies only to this bundled-script child process.
      [
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy',
        'Bypass',
        '-STA',
        '-File',
        script,
        action,
        folder,
      ],
      {
        windowsHide: true,
        env: { ...process.env, PSModulePath: join(dirname(powershell), 'Modules') },
        timeout: 120_000,
      },
    );
    if (action === 'reveal') return;
    const pdf = action.endsWith('-pdf');
    const path = join(folder, pdf ? 'result.pdf' : 'input.docx');
    if ((await stat(path)).size > 150 * 1024 * 1024) throw new Error('size');
    const bytes = await readFile(path);
    if (
      pdf ? !bytes.subarray(0, 5).equals(Buffer.from('%PDF-')) : bytes.readUInt32LE() !== 0x04034b50
    )
      throw new Error('format');
    return bytes;
  } catch (error) {
    failure = error;
    throw error;
  } finally {
    try {
      if (dirname(folder) !== root) throw new Error('Unexpected temporary folder');
      await rm(folder, { recursive: true, force: true, maxRetries: 4 });
    } catch (error) {
      if (!failure) throw Object.assign(error, { cleanupFailed: true });
      failure.cleanupFailed = true;
    }
  }
}

// Only same-origin loopback clients can submit an in-memory copy. All paths are server-owned.
export async function localOffice(request, response, runOffice = processOffice) {
  const { host, origin } = request.headers;
  const protocol = request.socket.encrypted ? 'https' : 'http';
  const action = request.url.slice('/local-office/'.length);
  response.setHeader('Cache-Control', 'no-store');
  response.setHeader('X-Content-Type-Options', 'nosniff');
  response.setHeader('X-Office-Helper', 'local-file');
  const fail = (code, message) =>
    response.writeHead(code, { 'Content-Type': 'text/plain; charset=utf-8' }).end(message);
  if (!actions.has(action)) return fail(404, '没有这个本机操作。');
  if (request.method !== 'POST') return fail(405, '需要提交文件。');
  if (
    !/^(localhost|127\.0\.0\.1|\[::1\])(?::\d+)?$/iu.test(host ?? '') ||
    origin !== `${protocol}://${host}` ||
    request.headers['x-office-helper'] !== 'local-file' ||
    request.headers['content-type'] !== 'application/octet-stream'
  )
    return fail(403, '请在小帮手窗口操作。');
  const size = Number(request.headers['content-length']);
  if (!Number.isSafeInteger(size) || size < 1 || size > (action === 'reveal' ? 4096 : maxFile))
    return fail(413, '请检查文件大小，单份文档最大 100 MB。');
  if (processing) return fail(409, '本机正在处理另一份文件，请稍后重试。');
  processing = true;
  try {
    const parts = [];
    for await (const part of request) parts.push(part);
    const body = Buffer.concat(parts);
    if (body.length !== size) return fail(400, '文件未完整收到，请重试。');
    let settings;
    if (action === 'reveal') {
      settings = JSON.parse(body.toString('utf8'));
      if (!validDownload(settings)) return fail(400, '请核对文件名称。');
    } else {
      if (size < 22 || body.readUInt32LE() !== 0x04034b50)
        return fail(400, '请选择有效的 DOCX 或 XLSX 文件。');
      if (action === 'pages') {
        settings = JSON.parse(decodeURIComponent(request.headers['x-page-settings'] ?? 'null'));
        if (!validPageSettings(settings)) return fail(400, '请核对页眉、页脚和页码设置。');
      }
    }
    if (process.platform !== 'win32') return fail(503, '此功能需要 Windows 桌面环境。');
    const bytes = await runOffice(action, body, settings);
    if (!bytes) return response.writeHead(204).end();
    response.setHeader('Content-Type', action.endsWith('-pdf') ? 'application/pdf' : docx);
    response.end(bytes);
  } catch (error) {
    if (error instanceof SyntaxError || error instanceof URIError)
      return fail(400, '本机操作参数无效。');
    if (error.killed)
      return fail(
        504,
        error.cleanupFailed
          ? '本机操作超时，临时副本仍被占用。请检查办公软件和系统临时文件夹。'
          : '本机操作超时，请检查办公软件后重试。',
      );
    if (error.cleanupFailed) return fail(500, '临时副本清理失败，请检查系统临时文件夹和办公软件。');
    if (error.code === 'ENOSPC') return fail(507, '本机磁盘空间不足，请清理后重试。');
    if (error.code === 24)
      return fail(
        404,
        '在系统下载文件夹中找不到相同内容的文件。请检查浏览器下载记录，或再次下载。',
      );
    if (action === 'reveal') return fail(500, '无法打开系统下载文件夹，请检查浏览器下载记录。');
    if (error.code === 21)
      return fail(422, '指定页超出文档页数，或该页位于无法插入分节符的表格中。');
    if (error.code === 22) return fail(422, '未找到可更新的 WPS 原生目录，请先生成动态目录。');
    if (error.code === 23)
      return fail(422, '文件含有外部数据连接、嵌入程序、宏或不支持的内容，请用原软件检查后导出。');
    if (error.code === 25) {
      response.setHeader('X-Office-Helper-Error', 'native-unavailable');
      return fail(503, '当前 WPS 无法提供自动处理功能，请改用助手内置的 DOCX/PDF 工具。');
    }
    if (error.code === 26)
      return fail(409, 'WPS 返回了正在使用的实例。请保存文档后重试，或改用纯前端 DOCX/PDF 工具。');
    return fail(
      422,
      '当前 WPS 版本不支持这项本机操作，或文件无法正常打开。请改用纯前端 DOCX/PDF 工具，或在 WPS 中手动处理。',
    );
  } finally {
    processing = false;
  }
}
