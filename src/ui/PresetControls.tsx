import { useEffect, useState } from 'react';
import {
  configChangedEvent,
  maximumPresetNameLength,
  type NamedPreset,
  type PresetLibrary,
} from '../services/preset-library';

interface PresetControlsProps<Settings extends object> {
  context?: unknown;
  title: string;
  description: string;
  library: PresetLibrary<Settings>;
  busy: boolean;
  ready?: boolean;
  capture: () => Settings;
  apply: (preset: NamedPreset<Settings>) => string | void;
}

export function PresetControls<Settings extends object>({
  context,
  title,
  description,
  library,
  busy,
  ready = true,
  capture,
  apply,
}: PresetControlsProps<Settings>) {
  const [items, setItems] = useState<NamedPreset<Settings>[]>([]);
  const [selectedId, setSelectedId] = useState('');
  const [name, setName] = useState('');
  const [notice, setNotice] = useState('');
  const [error, setError] = useState('');
  const selected = items.find((item) => item.id === selectedId);

  useEffect(() => {
    function refresh(event?: Event) {
      if (event && 'key' in event && event.key && event.key !== library.key) return;
      setNotice('');
      setSelectedId('');
      setName('');
      try {
        setItems(library.read(localStorage));
        setError('');
      } catch (reason) {
        setItems([]);
        setError(reason instanceof TypeError ? reason.message : '无法读取本机方案。');
      }
    }
    refresh();
    window.addEventListener(configChangedEvent, refresh);
    window.addEventListener('storage', refresh);
    return () => {
      window.removeEventListener(configChangedEvent, refresh);
      window.removeEventListener('storage', refresh);
    };
  }, [library]);

  useEffect(() => {
    setNotice('');
  }, [context]);
  function run(action: 'save' | 'update' | 'apply' | 'delete') {
    setError('');
    setNotice('');
    try {
      if (action === 'save') {
        const id = crypto.randomUUID();
        setItems(library.save(localStorage, name, capture(), id));
        setName(name.trim());
        setSelectedId(id);
        setNotice(`已在本机保存「${name.trim()}」。`);
      } else if (selected && action === 'update') {
        setItems(library.update(localStorage, selected, name, capture()));
        setName(name.trim());
        setNotice(`已更新「${name.trim()}」。`);
      } else if (selected && action === 'delete') {
        setItems(library.remove(localStorage, selected.id));
        setSelectedId('');
        setName('');
        setNotice(`已删除「${selected.name}」。`);
      } else if (selected && action === 'apply') {
        const message = apply(selected);
        setNotice(`已应用「${selected.name}」。${message ?? '请核对参数并重新预览。'}`);
      }
    } catch (reason) {
      setError(reason instanceof TypeError ? reason.message : '请检查本机存储设置后重试。');
    }
  }

  return (
    <section className="preset-library" aria-label={title}>
      <h3>{title}</h3>
      <p>{description}</p>
      <div className="preset-fields">
        <label>
          已保存方案
          <select
            value={selectedId}
            disabled={busy || !items.length}
            onChange={(event) => {
              const id = event.currentTarget.value;
              setSelectedId(id);
              setName(items.find((item) => item.id === id)?.name ?? '');
              setNotice('');
              setError('');
            }}
          >
            <option value="">选择方案</option>
            {items.map((item) => (
              <option key={item.id} value={item.id}>
                {item.name}
              </option>
            ))}
          </select>
        </label>
        <label>
          方案名称
          <input
            type="text"
            value={name}
            maxLength={maximumPresetNameLength}
            disabled={busy}
            onChange={(event) => setName(event.currentTarget.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter') event.preventDefault();
            }}
          />
        </label>
      </div>
      <div className="preview-buttons">
        <button
          type="button"
          className="secondary-button"
          disabled={busy || !selected || !ready}
          onClick={() => run('apply')}
        >
          应用方案
        </button>
        <button
          type="button"
          className="secondary-button"
          disabled={busy || !ready || !name.trim()}
          onClick={() => run('save')}
        >
          保存当前方案
        </button>
        {selected && (
          <>
            <button
              type="button"
              className="secondary-button"
              disabled={busy || !ready || !name.trim()}
              onClick={() => run('update')}
            >
              更新所选方案
            </button>
            <button
              type="button"
              className="secondary-button"
              disabled={busy}
              onClick={() => run('delete')}
            >
              删除所选方案
            </button>
          </>
        )}
      </div>
      {error && <p role="alert">{error}</p>}
      {notice && <p role="status">{notice}</p>}
    </section>
  );
}
