import { useEffect, useRef, useState, type RefObject } from 'react';
import { ArrowRight } from 'lucide-react';

interface CommandInputProps {
  value: string;
  busy: boolean;
  protectFocus: boolean;
  placeholder: string;
  inputRef: RefObject<HTMLInputElement | null>;
  onChange: (value: string) => void;
  onSubmit: () => void;
}

export function CommandInput({
  value,
  busy,
  protectFocus,
  placeholder,
  inputRef,
  onChange,
  onSubmit,
}: CommandInputProps) {
  const [editing, setEditing] = useState(false);
  const [focusFailed, setFocusFailed] = useState(false);
  const composing = useRef(false);

  const paneFocused = () => document.visibilityState !== 'hidden' && document.hasFocus();
  const hasInputFocus = () => document.activeElement === inputRef.current && paneFocused();

  function lock() {
    setEditing(false);
    composing.current = false;
  }

  useEffect(() => {
    if (!protectFocus) return;
    const onVisibility = () => {
      if (document.visibilityState === 'hidden') lock();
    };
    window.addEventListener('blur', lock);
    document.addEventListener('visibilitychange', onVisibility);
    return () => {
      window.removeEventListener('blur', lock);
      document.removeEventListener('visibilitychange', onVisibility);
    };
  }, [protectFocus]);

  useEffect(() => {
    if (busy) lock();
  }, [busy]);

  function focusInput() {
    if (busy) return;
    // Request focus only in response to a click, never on a timer or after a
    // background host read. DOM focus is a prerequisite, not proof of WPS routing.
    window.focus();
    inputRef.current?.focus({ preventScroll: true });
    const focused = hasInputFocus();
    setEditing(focused);
    setFocusFailed(!focused);
  }

  function inputSessionActive() {
    return !protectFocus || (editing && hasInputFocus());
  }

  return (
    <form
      className="request-form"
      onSubmit={(event) => {
        event.preventDefault();
        if (busy || !value.trim() || composing.current) return;
        // An implicit Enter may also name the default submit button. Require
        // actual button focus when the input has already lost its editing lock.
        if (!inputSessionActive()) {
          const button = event.currentTarget.querySelector('button[type=submit]');
          lock();
          if (!button || document.activeElement !== button || !paneFocused()) return;
        }
        onSubmit();
      }}
    >
      <label htmlFor="request">想怎么处理？</label>
      {protectFocus && (
        <div className="request-focus-controls">
          <button type="button" className="secondary-button" disabled={busy} onClick={focusInput}>
            点击输入指令
          </button>
          <p id="request-focus-help" role="status">
            {focusFailed
              ? '未取得输入框焦点，请重新点击，也可直接选择下方功能。'
              : editing
                ? '请确认光标在输入框内后再输入。切回文档后，再次输入需重新点击。'
                : '先点击输入框，看到框内光标后再输入；也可直接选择下方功能。'}
          </p>
        </div>
      )}
      <div className="request-input">
        <input
          id="request"
          type="text"
          ref={inputRef}
          value={value}
          disabled={busy}
          readOnly={protectFocus && !editing}
          aria-describedby={protectFocus ? 'request-focus-help' : undefined}
          onClick={protectFocus ? focusInput : undefined}
          onBlur={lock}
          onChange={(event) => {
            if (inputSessionActive()) onChange(event.target.value);
            else lock();
          }}
          onPaste={(event) => {
            if (!inputSessionActive()) {
              event.preventDefault();
              lock();
            }
          }}
          onCompositionStart={() => {
            composing.current = true;
          }}
          onCompositionEnd={() => {
            composing.current = false;
          }}
          onKeyDown={(event) => {
            if (event.key !== 'Enter') return;
            if (!inputSessionActive()) {
              event.preventDefault();
              lock();
              return;
            }
            // An IME uses Enter to commit a word, not to submit a command.
            if (composing.current || event.nativeEvent.isComposing || event.keyCode === 229)
              event.preventDefault();
          }}
          placeholder={placeholder}
          maxLength={300}
          autoComplete="off"
        />
        <button type="submit" disabled={busy || !value.trim()} aria-label="理解这句话">
          <ArrowRight size={18} />
        </button>
      </div>
    </form>
  );
}
