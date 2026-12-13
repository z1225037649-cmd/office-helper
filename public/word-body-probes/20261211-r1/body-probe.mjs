// Standalone observer. No local imports, product runtime, getFile or document writes.
export const PROBE = Object.freeze({
  schema: 'word-early-body-ooxml-observation/v1',
  sourceUrl: 'https://localhost:3443/word-body-probes/20261211-r1/index.html',
  sdkUrl: 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js',
  maxCodeUnits: 16_000_000,
  maxUtf8Bytes: 48_000_000,
  maxLedgerEvents: 32,
  timeoutMs: 15_000,
});

class ProbeFailure extends Error {
  constructor(code) { super(code); this.code = code; }
}
const fail = (code) => { throw new ProbeFailure(code); };
const safeCode = (error) => error instanceof ProbeFailure ? error.code : 'CAPTURE_FAILED';
const hex = (bytes) => Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
const defaultHash = async (bytes) => hex(new Uint8Array(await globalThis.crypto.subtle.digest('SHA-256', bytes.slice().buffer)));
const deepFreeze = (value) => {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) deepFreeze(child);
    Object.freeze(value);
  }
  return value;
};

export function readOfficeHostMetadata(office, ready) {
  try {
    if (ready?.host !== (office?.HostType?.Word ?? 'Word')) fail('WORD_HOST_REQUIRED');
    if (office.context.requirements.isSetSupported('WordApi', '1.1') !== true) fail('WORD_API_1_1_REQUIRED');
    const platform = ready.platform;
    const knownPlatforms = ['PC', 'Mac', 'OfficeOnline', 'iOS', 'Android', 'Universal'];
    const version = office.context.diagnostics?.version;
    return deepFreeze({
      host: 'Word',
      platform: knownPlatforms.includes(platform) ? platform : 'unknown',
      version: typeof version === 'string' && /^\d{1,5}(?:\.\d{1,5}){0,4}$/u.test(version) ? version : null,
      versionSource: 'Office.context.diagnostics.version',
      wordApi11: true,
      connectionReads: 'Office.onReady and host/platform/version/requirements metadata only',
    });
  } catch (error) {
    if (error instanceof ProbeFailure) throw error;
    fail('HOST_METADATA_UNAVAILABLE');
  }
}

function bounded(start, code, timers, timeoutMs) {
  return new Promise((resolve, reject) => {
    let complete = false;
    const settle = (fn, value) => {
      if (complete) return;
      complete = true;
      timers.clearTimeout(timer);
      fn(value);
    };
    const timer = timers.setTimeout(() => settle(reject, new ProbeFailure(code)), timeoutMs);
    try {
      Promise.resolve(start()).then(
        (value) => settle(resolve, value),
        () => settle(reject, new ProbeFailure(code)),
      );
    } catch { settle(reject, new ProbeFailure(code)); }
  });
}

export async function connectOfficeMetadata({ windowObject, documentObject, timeoutMs = PROBE.timeoutMs }) {
  if (!windowObject.Office) {
    await bounded(() => new Promise((resolve, reject) => {
      const script = documentObject.createElement('script');
      script.src = PROBE.sdkUrl;
      script.onload = () => resolve();
      script.onerror = () => { script.remove(); reject(); };
      documentObject.head.appendChild(script);
    }), 'SDK_CONNECTION_FAILED', windowObject, timeoutMs);
  }
  const office = windowObject.Office;
  if (typeof office?.onReady !== 'function') fail('SDK_CONNECTION_FAILED');
  const ready = await bounded(() => office.onReady(), 'HOST_CONNECTION_FAILED', windowObject, timeoutMs);
  return readOfficeHostMetadata(office, ready);
}

/** This session counts public calls made by this page; it does not audit native internals. */
export function createBodyProbeSession(options) {
  const {
    buildId, hostMetadata, word,
    sha256 = defaultHash,
    now = () => new Date().toISOString(),
    monotonic = () => globalThis.performance.now(),
    observationId = globalThis.crypto.randomUUID(),
    timers = globalThis,
    timeoutMs = PROBE.timeoutMs,
    maxCodeUnits = PROBE.maxCodeUnits,
    maxUtf8Bytes = PROBE.maxUtf8Bytes,
  } = options;
  if (!/^[a-f0-9]{64}$/u.test(buildId)) fail('BUILD_ID_REQUIRED');
  if (!(timeoutMs > 0 && timeoutMs <= PROBE.timeoutMs)) fail('INVALID_LIMIT');
  if (!(Number.isInteger(maxCodeUnits) && maxCodeUnits > 0 && maxCodeUnits <= PROBE.maxCodeUnits)) fail('INVALID_LIMIT');
  if (!(Number.isInteger(maxUtf8Bytes) && maxUtf8Bytes > 0 && maxUtf8Bytes <= PROBE.maxUtf8Bytes)) fail('INVALID_LIMIT');
  const metadata = deepFreeze({ ...hostMetadata });
  const limits = deepFreeze({ maxCodeUnits, maxUtf8Bytes, maxLedgerEvents: PROBE.maxLedgerEvents, overallTimeoutMs: timeoutMs });
  let state = 'idle';
  let report = null;
  let rawText = null;
  let rawBytes = null;
  let capturePromise;
  let resolveCapture;
  let settled = false;
  let timer;
  let startedAt;
  let startedMs;
  let declaration = false;
  let ledgerTruncated = false;
  const ledger = [];
  const calls = { wordRun: 0, runCallbacks: 0, bodyGetOoxml: 0, contextSync: 0, valueReads: 0 };
  const emit = (operation, event, fields = {}) => {
    if (settled) return;
    if (ledger.length >= PROBE.maxLedgerEvents) { ledgerTruncated = true; fail('LEDGER_LIMIT'); }
    ledger.push({ sequence: ledger.length + 1, operation, event, ...fields });
  };
  const finish = (status, errorCode = null, value = null, bytes = null, digest = null) => {
    if (settled) return;
    if (ledger.length < PROBE.maxLedgerEvents) emit('capture', 'settled', { status, errorCode });
    else { ledgerTruncated = true; status = 'failed'; errorCode = 'LEDGER_LIMIT'; }
    settled = true;
    timers.clearTimeout(timer);
    state = status;
    if (status === 'captured') { rawText = value; rawBytes = bytes.slice(); }
    report = deepFreeze({
      schema: PROBE.schema, buildId, observationId, captureSequence: 1,
      expectedSourceUrl: PROBE.sourceUrl, status, errorCode,
      source: 'Word.Body.getOoxml', hostMetadata: metadata, limits,
      operatorFirstContentCallDeclared: declaration,
      startedAt, endedAt: now(), durationMs: Math.max(0, monotonic() - startedMs),
      timingScope: 'Overall page-observed duration only; ledger order is not per-native-API timing.',
      observedPublicCallCounts: { ...calls }, ledger: ledger.slice(), ledgerTruncated,
      raw: status === 'captured' ? {
        encoding: 'UTF-8', codeUnits: value.length, utf8Bytes: bytes.byteLength, sha256: digest,
        bomAdded: false, newlineAdded: false,
      } : null,
      limitations: [
        'Operator-declared first content call after opening and any human protection decision; not evidence of pre-open memory.',
        'Does not establish that other add-ins or Office SDK/native internals never read the document.',
        'Body OOXML is a host-returned representation; capture success is not structural-preservation acceptance.',
        'Office CDN SDK and native bridge bytes are external and not bound by this build.',
        'Timeout cannot cancel an already dispatched host request; late settlement cannot turn this observation into success.',
        'Downloads require separate clicks; a request does not establish a completed file or its path.',
      ],
    });
    resolveCapture(report);
  };

  function capture({ operatorFirstContentCallConfirmed = false } = {}) {
    if (capturePromise) return capturePromise;
    state = 'capturing';
    declaration = operatorFirstContentCallConfirmed === true;
    startedAt = now();
    startedMs = monotonic();
    capturePromise = new Promise((resolve) => { resolveCapture = resolve; });
    emit('capture', 'started');
    timer = timers.setTimeout(() => finish('failed', 'CAPTURE_TIMEOUT'), timeoutMs);
    void (async () => {
      let nativeValue;
      try {
        if (!declaration) fail('OPERATOR_DECLARATION_REQUIRED');
        if (metadata.host !== 'Word') fail('WORD_HOST_REQUIRED');
        if (metadata.wordApi11 !== true) fail('WORD_API_1_1_REQUIRED');
        if (typeof word?.run !== 'function') fail('WORD_RUN_UNAVAILABLE');
        calls.wordRun += 1;
        emit('Word.run', 'invoked');
        try {
          await word.run(async (context) => {
            if (settled) return;
            calls.runCallbacks += 1;
            if (calls.runCallbacks !== 1) fail('RUN_CALLBACK_REPEATED');
            emit('Word.run', 'callback-entered');
            let result;
            try {
              calls.bodyGetOoxml += 1;
              emit('Body.getOoxml', 'invoked');
              result = context.document.body.getOoxml();
            } catch { fail('BODY_READ_FAILED'); }
            try {
              calls.contextSync += 1;
              emit('context.sync', 'invoked');
              await context.sync();
            } catch { fail('SYNC_FAILED'); }
            if (settled) return;
            emit('context.sync', 'fulfilled');
            let value;
            try { calls.valueReads += 1; value = result.value; }
            catch { fail('VALUE_READ_FAILED'); }
            emit('Body.value', 'received', { stringReturned: typeof value === 'string', codeUnits: typeof value === 'string' ? value.length : null });
            if (typeof value !== 'string') fail('NON_STRING_RETURN');
            if (!value.length) fail('EMPTY_RETURN');
            if (value.length > maxCodeUnits) fail('BODY_CODE_UNIT_LIMIT');
            nativeValue = value;
          });
        } catch (error) {
          if (settled) return;
          if (error instanceof ProbeFailure) throw error;
          fail('WORD_RUN_FAILED');
        }
        if (settled) return;
        emit('Word.run', 'fulfilled');
        if (calls.runCallbacks !== 1 || calls.contextSync !== 1 || calls.valueReads !== 1) fail('RUN_CONTRACT_FAILED');
        const bytes = new TextEncoder().encode(nativeValue);
        if (bytes.byteLength > maxUtf8Bytes) fail('BODY_UTF8_BYTE_LIMIT');
        // Reject non-round-trippable UTF-16 rather than silently replace native code units.
        if (new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes) !== nativeValue) fail('NON_ROUNDTRIP_UNICODE');
        emit('UTF8', 'encoded', { bytes: bytes.byteLength, codeUnits: nativeValue.length });
        let digest;
        try { digest = await sha256(bytes.slice()); }
        catch { fail('HASH_FAILED'); }
        if (settled) return;
        if (typeof digest !== 'string' || !/^[a-f0-9]{64}$/u.test(digest)) fail('HASH_FAILED');
        emit('SHA256', 'fulfilled');
        finish('captured', null, nativeValue, bytes, digest);
      } catch (error) { if (!settled) finish('failed', safeCode(error)); }
    })();
    return capturePromise;
  }
  return Object.freeze({
    capture,
    get state() { return state; },
    get report() { return report; },
    getRawText: () => state === 'captured' ? rawText : null,
    getRawBytes: () => state === 'captured' ? rawBytes.slice() : null,
  });
}

function requestDownload(windowObject, documentObject, bytes, type, filename) {
  const url = windowObject.URL.createObjectURL(new windowObject.Blob([bytes], { type }));
  const anchor = documentObject.createElement('a');
  try {
    anchor.href = url;
    anchor.download = filename;
    documentObject.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    windowObject.setTimeout(() => windowObject.URL.revokeObjectURL(url), 1000);
  }
}

export async function mountBodyProbe({ windowObject = globalThis.window, documentObject = globalThis.document } = {}) {
  const element = (id) => {
    const found = documentObject.getElementById(id);
    if (!found) fail('PAGE_ELEMENT_MISSING');
    return found;
  };
  const status = element('probe-status');
  const summary = element('probe-summary');
  const captureButton = element('capture-body');
  const rawButton = element('download-body');
  const reportButton = element('download-report');
  const declarationBox = element('operator-first-call');
  captureButton.disabled = rawButton.disabled = reportButton.disabled = true;
  declarationBox.disabled = true;
  let session;
  try {
    const location = new URL(windowObject.location.href);
    const expected = new URL(PROBE.sourceUrl);
    if (location.origin !== expected.origin || location.pathname !== expected.pathname) fail('ENTRY_URL_MISMATCH');
    const buildId = element('body-build-id').content;
    if (!/^[a-f0-9]{64}$/u.test(buildId)) fail('BUILD_ID_REQUIRED');
    element('probe-build-id').textContent = buildId;
    const metadata = await connectOfficeMetadata({ windowObject, documentObject });
    if (!windowObject.crypto?.subtle || !windowObject.crypto?.randomUUID) fail('CRYPTO_REQUIRED');
    session = createBodyProbeSession({
      buildId, hostMetadata: metadata, word: windowObject.Word,
      sha256: async (bytes) => hex(new Uint8Array(await windowObject.crypto.subtle.digest('SHA-256', bytes.slice().buffer))),
      observationId: windowObject.crypto.randomUUID(), timers: windowObject,
    });
    declarationBox.disabled = false;
    const updateCapture = () => { captureButton.disabled = !declarationBox.checked || session.state !== 'idle'; };
    declarationBox.addEventListener('change', updateCapture);
    captureButton.addEventListener('click', () => {
      if (captureButton.disabled || session.state !== 'idle') return;
      captureButton.disabled = declarationBox.disabled = true;
      status.textContent = '正在只读采集 Body 原串；本页这一次机会已使用。';
      void session.capture({ operatorFirstContentCallConfirmed: declarationBox.checked }).then((report) => {
        summary.textContent = JSON.stringify(report, null, 2);
        reportButton.disabled = false;
        rawButton.disabled = report.status !== 'captured';
        status.textContent = report.status === 'captured'
          ? '原串已采集并绑定 UTF-8 大小与 SHA-256。请分别点击下载并核对实际文件。'
          : `本次采集失败（${report.errorCode}）；采集保持禁用，可下载调用记录。`;
      });
    });
    rawButton.addEventListener('click', () => {
      const bytes = session.getRawBytes();
      if (rawButton.disabled || !bytes) return;
      try {
        requestDownload(windowObject, documentObject, bytes, 'application/xml;charset=utf-8', 'word-early-body-ooxml.xml');
        status.textContent = '已请求下载原始 XML；需在宿主外核对实际文件大小、SHA-256 和路径。';
      } catch { status.textContent = 'XML 下载请求未完成；未重新调用 Body，可以再次点击下载。'; }
    });
    reportButton.addEventListener('click', () => {
      if (reportButton.disabled || !session.report) return;
      try {
        requestDownload(windowObject, documentObject, new TextEncoder().encode(JSON.stringify(session.report, null, 2) + '\n'), 'application/json;charset=utf-8', 'word-early-body-ooxml-observation.json');
        status.textContent = '已请求下载调用记录；需核对实际下载文件。';
      } catch { status.textContent = '调用记录下载请求未完成，可以再次点击下载。'; }
    });
    status.textContent = 'Word 已连接；本页尚未读取文档内容。核对并勾选声明后可采集一次。';
    updateCapture();
    return { session, hostMetadata: metadata };
  } catch (error) {
    status.textContent = `独立 Body 页面未就绪（${safeCode(error)}）；尚未由本页调用文档内容读取。`;
    return { session: null, errorCode: safeCode(error) };
  }
}

if (typeof window !== 'undefined' && typeof document !== 'undefined') {
  void mountBodyProbe().catch(() => {
    const status = document.getElementById('probe-status');
    if (status) status.textContent = '独立页面未完成初始化；没有自动采集，请保留现场。';
  });
}
