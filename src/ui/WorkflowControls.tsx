import { useEffect, useState } from 'react';
import {
  deleteWorkflow,
  readWorkflows,
  saveWorkflow,
  type SavedWorkflow,
} from '../services/workflows';
import './workflow-controls.css';

interface WorkflowControlsProps {
  busy: boolean;
  input: string;
  onUse: (input: string) => void;
  onRun: (input: string) => void;
}

export function WorkflowControls({ busy, input, onUse, onRun }: WorkflowControlsProps) {
  const [name, setName] = useState('');
  const [items, setItems] = useState<SavedWorkflow[]>([]);
  const [message, setMessage] = useState('');

  function refresh() {
    try {
      setItems(readWorkflows(localStorage));
      setMessage('');
    } catch {
      setMessage('无法读取已保存的流程，请检查本机存储。');
    }
  }

  useEffect(() => {
    refresh();
    window.addEventListener('storage', refresh);
    return () => window.removeEventListener('storage', refresh);
  }, []);

  function save() {
    try {
      setItems(saveWorkflow(localStorage, name, input));
      setMessage(`“${name.trim()}”已保存到本机。`);
      setName('');
    } catch (error) {
      setMessage(error instanceof TypeError ? error.message : '流程保存失败，请检查本机存储。');
    }
  }

  function remove(item: SavedWorkflow) {
    try {
      setItems(deleteWorkflow(localStorage, item));
      setMessage(`已删除“${item.name}”。`);
    } catch {
      setMessage('删除失败，请检查本机存储。');
    }
  }

  return (
    <details className="workflow-controls">
      <summary>常用流程（{items.length}）</summary>
      <p className="form-note">保存当前输入的指令，调用时可先修改，再逐步预览。</p>
      <label className="form-field">
        流程名称
        <input
          type="text"
          value={name}
          disabled={busy}
          placeholder="例如，排版后导出"
          onChange={(event) => setName(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') event.preventDefault();
          }}
        />
      </label>
      <button
        type="button"
        className="secondary-button"
        disabled={busy || !name.trim() || !input.trim()}
        onClick={save}
      >
        保存当前指令到本机
      </button>
      {message && <p role="status">{message}</p>}
      {items.map((item) => (
        <div key={item.name} className="workflow-entry">
          <strong>{item.name}</strong>
          <p>{item.input}</p>
          <div>
            <button
              type="button"
              className="secondary-button"
              disabled={busy}
              aria-label={`直接复用：${item.name}`}
              onClick={() => onRun(item.input)}
            >
              直接复用
            </button>
            <button
              type="button"
              className="secondary-button"
              disabled={busy}
              aria-label={`填入流程：${item.name}`}
              onClick={() => onUse(item.input)}
            >
              填入指令
            </button>
            <button
              type="button"
              className="secondary-button"
              disabled={busy}
              aria-label={`删除流程：${item.name}`}
              onClick={() => remove(item)}
            >
              删除
            </button>
          </div>
        </div>
      ))}
    </details>
  );
}
