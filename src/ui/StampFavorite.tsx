import { useEffect, useState } from 'react';

const key = 'office-helper.local-stamp.v1';
const prefix = 'data:image/png;base64,';
const maxBytes = 1024 * 1024;

export function StampFavorite({
  bytes,
  busy,
  onUse,
}: {
  bytes?: Uint8Array;
  busy: boolean;
  onUse?: (file: File) => void;
}) {
  const [exists, setExists] = useState(false);
  const [consent, setConsent] = useState(false);
  const [notice, setNotice] = useState('');
  useEffect(() => {
    function refresh() {
      try {
        setExists(localStorage.getItem(key) !== null);
        setConsent(false);
        setNotice('');
      } catch {
        setNotice('无法访问本机收藏。');
      }
    }
    refresh();
    window.addEventListener('storage', refresh);
    return () => window.removeEventListener('storage', refresh);
  }, []);
  useEffect(() => setConsent(false), [bytes]);
  function perform(action: 'save' | 'use' | 'delete') {
    try {
      if (action === 'delete') {
        localStorage.removeItem(key);
        setExists(false);
        setNotice('已删除本机收藏，本次编辑中的图片不变。');
      } else if (action === 'save') {
        if (!bytes || !consent) return;
        if (bytes.byteLength > maxBytes) {
          setNotice('处理后的图片超过 1 MB，无法收藏，请缩小后重试。');
          return;
        }
        let raw = '';
        for (let offset = 0; offset < bytes.length; offset += 8192)
          raw += String.fromCharCode(...bytes.subarray(offset, offset + 8192));
        localStorage.setItem(key, prefix + btoa(raw));
        setExists(true);
        setNotice('已保存处理后的印章图片。');
      } else {
        const data = localStorage.getItem(key);
        if (!data?.startsWith(prefix) || data.length > prefix.length + 4 * Math.ceil(maxBytes / 3))
          throw new Error();
        const image = Uint8Array.from(atob(data.slice(prefix.length)), (char) =>
          char.charCodeAt(0),
        );
        if (!image.length || image.length > maxBytes) throw new Error();
        onUse?.(new File([image], '本机收藏.png', { type: 'image/png' }));
        setNotice('已载入收藏，使用图片原有透明度。');
      }
      setConsent(false);
    } catch {
      setNotice('收藏操作失败，请检查本机存储空间或删除损坏的收藏。');
    }
  }
  if (!onUse && !exists) return null;
  return (
    <fieldset disabled={busy}>
      <legend>本机印章收藏（可选）</legend>
      <p>
        仅可收藏一枚处理后的 PNG（最多 1
        MB）。图片未加密，同一浏览器配置的使用者可能读取。请勿在公用电脑收藏。普通配置备份和清空配置均不涉及收藏，请在此单独删除。
      </p>
      {exists && (
        <div className="preview-buttons">
          {onUse && (
            <button type="button" className="secondary-button" onClick={() => perform('use')}>
              使用本机收藏
            </button>
          )}
          <button type="button" className="secondary-button" onClick={() => perform('delete')}>
            删除本机收藏
          </button>
        </div>
      )}
      {bytes && (
        <>
          <label className="tool-option">
            <input
              type="checkbox"
              checked={consent}
              onChange={(event) => setConsent(event.target.checked)}
            />
            我了解风险，同意在本机保存当前印章图片
          </label>
          <button
            type="button"
            className="secondary-button"
            disabled={!consent}
            onClick={() => perform('save')}
          >
            {exists ? '替换本机收藏' : '收藏当前印章'}
          </button>
        </>
      )}
      {notice && <p role="status">{notice}</p>}
    </fieldset>
  );
}
