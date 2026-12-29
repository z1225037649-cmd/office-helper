import { execFile } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { lstat, mkdir, readFile, readdir, realpath, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { isDeepStrictEqual, promisify } from 'node:util';

const run = promisify(execFile);
const script = fileURLToPath(new URL('./local-office.ps1', import.meta.url));
const actions = new Set(['word-pdf', 'excel-pdf', 'contents', 'pages', 'reveal']);
const maxFile = 100 * 1024 * 1024;
const docx = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
let processing = false;
const activeOperations = new Set();
const activeTaskFolders = new Set();
let ownerIdentityPromise;
const taskProduct = 'office-helper-local-office';
const taskName = /^task-([a-f0-9]{32})$/u;
const taskFiles = new Set([
  'task.json',
  'automation.json',
  'automation.tmp',
  'settings.json',
  'input.docx',
  'input.xlsx',
  'result.pdf',
  '~$input.docx',
  '~$input.xlsx',
]);

function localOfficeOptions(options = {}) {
  const powershell =
    options.powershell ??
    join(process.env.WINDIR ?? '', 'System32/WindowsPowerShell/v1.0/powershell.exe');
  return {
    taskRoot:
      options.taskRoot ??
      join(process.env.LOCALAPPDATA ?? tmpdir(), 'OfficeHelperWpsPortable/local-office-tasks'),
    execute: options.execute ?? run,
    timeoutMs: options.timeoutMs ?? 120_000,
    powershell,
  };
}

function samePath(left, right) {
  return process.platform === 'win32'
    ? resolve(left).toLowerCase() === resolve(right).toLowerCase()
    : resolve(left) === resolve(right);
}

async function currentOwnerIdentity(powershell) {
  if (!ownerIdentityPromise) {
    ownerIdentityPromise = run(
      powershell,
      [
        '-NoProfile',
        '-NonInteractive',
        '-Command',
        '$ErrorActionPreference = "Stop"; $process = [Diagnostics.Process]::GetProcessById([int]$env:OFFICE_HELPER_OWNER_PID); try { $process.StartTime.ToUniversalTime().Ticks.ToString() } finally { $process.Dispose() }',
      ],
      {
        windowsHide: true,
        env: { ...process.env, OFFICE_HELPER_OWNER_PID: String(process.pid) },
        timeout: 10_000,
      },
    )
      .then(({ stdout }) => {
        const ownerStartTicks = stdout.trim();
        if (!/^[0-9]{10,20}$/u.test(ownerStartTicks))
          throw new Error('Unknown task writer identity');
        return { ownerProcessId: process.pid, ownerStartTicks };
      })
      .catch((error) => {
        ownerIdentityPromise = undefined;
        throw error;
      });
  }
  return ownerIdentityPromise;
}

async function checkedTaskRoot(root, create) {
  if (create) await mkdir(root, { recursive: true });
  const info = await lstat(root);
  if (!info.isDirectory() || info.isSymbolicLink() || !samePath(await realpath(root), root))
    throw new Error('Unexpected local Office task root');
}

async function readTask(root, name) {
  const match = taskName.exec(name);
  if (!match) throw new Error('Unexpected local Office task name');
  const folder = join(root, name);
  const info = await lstat(folder);
  if (
    !info.isDirectory() ||
    info.isSymbolicLink() ||
    !samePath(dirname(await realpath(folder)), root)
  )
    throw new Error('Unexpected local Office task directory');
  for (const entry of await readdir(folder)) {
    const child = await lstat(join(folder, entry));
    if (!taskFiles.has(entry) || !child.isFile() || child.isSymbolicLink())
      throw new Error('Unexpected local Office task entry');
  }
  const receipt = JSON.parse(await readFile(join(folder, 'task.json'), 'utf8'));
  const state = JSON.parse(await readFile(join(folder, 'automation.json'), 'utf8'));
  if (
    receipt.schema !== 1 ||
    receipt.product !== taskProduct ||
    receipt.id !== match[1] ||
    !Number.isInteger(receipt.ownerProcessId) ||
    receipt.ownerProcessId <= 0 ||
    !/^[0-9]{10,20}$/u.test(receipt.ownerStartTicks ?? '') ||
    !actions.has(receipt.action) ||
    state.schema !== 1 ||
    state.id !== receipt.id
  )
    throw new Error('Invalid local Office task receipt');
  return { folder, receipt, state };
}

async function recoverTask(root, name, options, allowOwnActive = false) {
  const { folder, receipt } = await readTask(root, name);
  let isCurrentOwner = false;
  if (receipt.ownerProcessId === process.pid) {
    const owner = await currentOwnerIdentity(options.powershell);
    isCurrentOwner = receipt.ownerStartTicks === owner.ownerStartTicks;
  }
  const mayRecoverOwn = isCurrentOwner && (allowOwnActive || !activeTaskFolders.has(folder));
  const probe = async (action) => {
    const result = await options.execute(
      options.powershell,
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
        receipt.id,
      ],
      {
        windowsHide: true,
        env: { ...process.env, PSModulePath: join(dirname(options.powershell), 'Modules') },
        timeout: 10_000,
      },
    );
    const status = JSON.parse(result.stdout);
    return status.id === receipt.id && status.processState === 'exited';
  };
  // Another server can see this task between mkdir, COM activation and state updates.
  // Its writer must be proved gone before even a prepared/safe record may be reclaimed.
  if (!mayRecoverOwn && !(await probe('recover-owner'))) return false;
  // The automation child may have advanced to activating while the writer exited.
  // Read its atomic state again only after the writer check, never trust an older prepared copy.
  const { receipt: checkedReceipt, state } = await readTask(root, name);
  if (!isDeepStrictEqual(checkedReceipt, receipt)) return false;
  // Reveal passes only parsed settings to Shell.Application; its task files never enter WPS.
  let safe = receipt.action === 'reveal' || state.phase === 'prepared' || state.phase === 'safe';
  if (!safe && Number.isInteger(state.processId) && state.processId > 0) {
    if (!/^[0-9]{10,20}$/u.test(state.processStartTicks ?? '')) return false;
    safe = await probe('recover');
  }
  if (!safe) return false;
  // Recheck the receipt and path immediately before removing only this exact owned task.
  const current = await readTask(root, name);
  if (!isDeepStrictEqual(current.receipt, receipt) || !isDeepStrictEqual(current.state, state))
    return false;
  await rm(folder, { recursive: true, force: true, maxRetries: 4 });
  return true;
}

export async function recoverLocalOfficeTasks(overrides = {}) {
  const options = localOfficeOptions(overrides);
  const summary = { pendingCount: 0, recoveredCount: 0 };
  try {
    await checkedTaskRoot(options.taskRoot, false);
  } catch (error) {
    if (error.code !== 'ENOENT') summary.pendingCount++;
    return summary;
  }
  let entries;
  try {
    entries = await readdir(options.taskRoot);
  } catch {
    summary.pendingCount++;
    return summary;
  }
  for (const name of entries) {
    if (activeTaskFolders.has(join(options.taskRoot, name))) continue;
    try {
      if (await recoverTask(options.taskRoot, name, options)) summary.recoveredCount++;
      else summary.pendingCount++;
    } catch {
      // Missing/corrupt receipts, inaccessible processes and unexpected files stay pending.
      summary.pendingCount++;
    }
  }
  return summary;
}

export async function waitForLocalOfficeIdle() {
  await Promise.all(activeOperations);
  return recoverLocalOfficeTasks();
}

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

// Stop retaining request bytes as soon as the declared length is exceeded. Detach our
// collector and drain the rest of that request without keeping it in memory so the server
// can return a clear 413 response without leaving an unread body on the connection.
function readRequestBody(request, size) {
  return new Promise((resolve, reject) => {
    const parts = [];
    let received = 0;
    let tooLarge = false;
    let settled = false;
    const cleanup = () => {
      request.off('data', onData);
      request.off('end', onEnd);
      request.off('error', onError);
      request.off('aborted', onAborted);
      request.off('close', onClose);
    };
    const onData = (part) => {
      if (tooLarge) return;
      received += part.length;
      if (received > size) {
        tooLarge = true;
        parts.length = 0;
        request.resume();
        settled = true;
        resolve({ tooLarge: true });
        return;
      }
      parts.push(part);
    };
    const onEnd = () => {
      cleanup();
      if (!settled)
        resolve(received === size ? { body: Buffer.concat(parts) } : { incomplete: true });
    };
    const onError = (error) => {
      cleanup();
      if (!settled) reject(error);
    };
    const onAborted = () => {
      cleanup();
      if (!settled) resolve({ incomplete: true });
    };
    const onClose = () => {
      cleanup();
      if (!settled) resolve({ incomplete: true });
    };
    request.on('data', onData);
    request.once('end', onEnd);
    request.once('error', onError);
    request.once('aborted', onAborted);
    request.once('close', onClose);
  });
}

export async function processOffice(action, body, settings, overrides = {}) {
  const options = localOfficeOptions(overrides);
  // Locating a verified download uses Explorer alone. It neither activates WPS
  // nor needs to inspect or reclaim any previous automation task.
  if (action !== 'reveal') {
    const recovery = await recoverLocalOfficeTasks(options);
    if (recovery.pendingCount)
      throw Object.assign(new Error('Local Office cleanup is pending'), {
        cleanupFailed: true,
        cleanupPending: true,
      });
  }
  const root = options.taskRoot;
  const owner = await currentOwnerIdentity(options.powershell);
  await checkedTaskRoot(root, true);
  const id = randomBytes(16).toString('hex');
  const name = 'task-' + id;
  const folder = join(root, name);
  await mkdir(folder);
  activeTaskFolders.add(folder);
  let failure;
  try {
    await writeFile(
      join(folder, 'task.json'),
      JSON.stringify({ schema: 1, product: taskProduct, id, action, ...owner }),
      { flag: 'wx' },
    );
    await writeFile(
      join(folder, 'automation.json'),
      JSON.stringify({ schema: 1, id, phase: 'prepared' }),
      {
        flag: 'wx',
      },
    );
    const input = action === 'excel-pdf' ? 'input.xlsx' : 'input.docx';
    if (action !== 'reveal') await writeFile(join(folder, input), body, { flag: 'wx' });
    if (settings)
      await writeFile(join(folder, 'settings.json'), JSON.stringify(settings), { flag: 'wx' });
    await options.execute(
      options.powershell,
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
        id,
      ],
      {
        windowsHide: true,
        env: { ...process.env, PSModulePath: join(dirname(options.powershell), 'Modules') },
        timeout: options.timeoutMs,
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
      if (!(await recoverTask(root, name, options, true)))
        throw new Error('Local Office cleanup pending');
    } catch (error) {
      if (!failure) throw Object.assign(error, { cleanupFailed: true, cleanupPending: true });
      failure.cleanupFailed = true;
      failure.cleanupPending = true;
    } finally {
      activeTaskFolders.delete(folder);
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
  const fail = (code, message) => {
    if (!request.readableEnded) request.resume();
    return response.writeHead(code, { 'Content-Type': 'text/plain; charset=utf-8' }).end(message);
  };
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
  let completeOperation;
  const activeOperation = new Promise((resolve) => {
    completeOperation = resolve;
  });
  activeOperations.add(activeOperation);
  try {
    const received = await readRequestBody(request, size);
    if (received.tooLarge) return fail(413, '请检查文件大小，单份文档最大 100 MB。');
    if (received.incomplete) return fail(400, '文件未完整收到，请重试。');
    const { body } = received;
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
    if (process.platform !== 'win32' && runOffice === processOffice)
      return fail(503, '此功能需要 Windows 桌面环境。');
    const bytes = await runOffice(action, body, settings);
    if (!bytes) return response.writeHead(204).end();
    response.setHeader('Content-Type', action.endsWith('-pdf') ? 'application/pdf' : docx);
    response.end(bytes);
  } catch (error) {
    if ((error instanceof SyntaxError || error instanceof URIError) && !error.cleanupFailed)
      return fail(400, '本机操作参数无效。');
    if (error.cleanupPending) response.setHeader('X-Office-Helper-Error', 'cleanup-pending');
    if (error.killed)
      return fail(
        504,
        error.cleanupFailed
          ? '本机操作超时，无法确认 WPS 是否退出。临时副本已保留；请正常关闭助手创建的 WPS 窗口，再点击停止并清理挂载或重新尝试。'
          : '本机操作超时，请检查办公软件后重试。',
      );
    if (error.cleanupPending) {
      const detail =
        error.code === 25
          ? 'WPS 自动处理启动失败。'
          : error.code === 26
            ? '无法确认 WPS 是否为独立实例。'
            : '';
      return fail(
        503,
        detail +
          '本机任务尚未安全清理，临时副本已保留。若有助手打开的副本窗口，请正常关闭后点击“停止并清理挂载”。无法确认归属的记录会保留，请勿结束其他文档的进程。',
      );
    }
    if (error.cleanupFailed) return fail(500, '任务副本清理失败，请检查办公软件并重试停止清理。');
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
    if (error.code === 29) {
      response.setHeader('X-Office-Helper-Error', 'native-unavailable');
      return fail(
        503,
        '无法确认当前 WPS 支持安全识别独立实例，未启动自动处理。请改用助手内置工具，或在 WPS 中手动处理。',
      );
    }
    if (error.code === 25) {
      response.setHeader('X-Office-Helper-Error', 'native-unavailable');
      return fail(503, '当前 WPS 无法提供自动处理功能，请改用助手内置的 DOCX/PDF 工具。');
    }
    if (error.code === 26)
      return fail(
        409,
        '无法确认本次 WPS 是否为独立实例。请关闭其他 WPS 窗口后重试，或改用纯前端 DOCX/PDF 工具。',
      );
    return fail(
      422,
      '当前 WPS 版本不支持这项本机操作，或文件无法正常打开。请改用纯前端 DOCX/PDF 工具，或在 WPS 中手动处理。',
    );
  } finally {
    processing = false;
    activeOperations.delete(activeOperation);
    completeOperation();
  }
}
