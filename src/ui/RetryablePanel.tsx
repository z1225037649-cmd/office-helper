import {
  Component,
  lazy,
  Suspense,
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ComponentType,
  type ReactNode,
} from 'react';

export type PanelLoader<P extends object> = () => Promise<{ default: ComponentType<P> }>;

class PanelErrorBoundary extends Component<
  { children: ReactNode; onRetry: (source: HTMLButtonElement) => void },
  { error?: Error }
> {
  state: { error?: Error } = {};

  static getDerivedStateFromError(error: Error) {
    return { error };
  }

  render() {
    if (this.state.error) {
      return (
        <div role="alert" className="support-panel-error">
          <p>工具暂时无法加载。此页中的其他内容和结果仍然可用。</p>
          <button
            className="secondary-button"
            onClick={(event) => this.props.onRetry(event.currentTarget)}
          >
            重新打开此工具
          </button>
        </div>
      );
    }
    return this.props.children;
  }
}

interface FocusRequest {
  source: Element | null;
  allowed: boolean;
}

function paneFocused() {
  return (
    typeof document !== 'undefined' && document.hasFocus() && document.visibilityState !== 'hidden'
  );
}

// One user action can claim focus once. Returning to WPS or editing elsewhere
// cancels that request, even if the pane regains focus before work finishes.
export function usePendingFocus(onMount = false) {
  const pending = useRef<FocusRequest>({
    // The opening button disappears on mount. A delayed details toggle may
    // instead find a different, still-connected control that must keep focus.
    source: null,
    allowed: onMount && paneFocused(),
  });
  const request = useCallback((source: Element | null = document.activeElement) => {
    pending.current = { source, allowed: paneFocused() };
  }, []);
  const consume = useCallback(() => {
    const { source, allowed } = pending.current;
    pending.current = { source: null, allowed: false };
    if (!allowed || !paneFocused()) return false;
    const active = document.activeElement;
    return (
      !active ||
      active === source ||
      active === document.body ||
      active === document.documentElement
    );
  }, []);
  useLayoutEffect(() => {
    const cancelFocus = () => {
      pending.current.allowed = false;
    };
    const onVisibility = () => {
      if (document.visibilityState === 'hidden') cancelFocus();
    };
    const onFocus = (event: FocusEvent) => {
      if (
        event.target !== pending.current.source &&
        event.target !== document.body &&
        event.target !== document.documentElement
      )
        cancelFocus();
    };
    window.addEventListener('blur', cancelFocus);
    document.addEventListener('visibilitychange', onVisibility);
    document.addEventListener('focusin', onFocus);
    return () => {
      window.removeEventListener('blur', cancelFocus);
      document.removeEventListener('visibilitychange', onVisibility);
      document.removeEventListener('focusin', onFocus);
    };
  }, []);
  return { request, consume };
}

function FocusPanel({ selector, consume }: { selector: string; consume: () => boolean }) {
  const ref = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    if (!consume()) return;
    const target = ref.current?.parentElement?.querySelector<HTMLElement>(selector);
    if (target) {
      if (!target.matches('summary, button, input, select, textarea, a[href]'))
        target.tabIndex = -1;
      target.focus({ preventScroll: true });
    }
  }, [selector, consume]);
  return <span ref={ref} aria-hidden="true" hidden />;
}

export function RetryablePanel<P extends object>({
  load,
  panelProps,
  loadingLabel,
  focusSelector,
  focusOnMount = true,
}: {
  load: PanelLoader<P>;
  panelProps: P;
  loadingLabel: string;
  focusSelector: string;
  focusOnMount?: boolean;
}) {
  const [attempt, setAttempt] = useState(0);
  const { request, consume } = usePendingFocus(focusOnMount);
  const Panel = useMemo(() => lazy(load), [load, attempt]);
  return (
    <PanelErrorBoundary
      key={attempt}
      onRetry={(source) => {
        request(source);
        setAttempt((value) => value + 1);
      }}
    >
      <Suspense fallback={<p>{loadingLabel}</p>}>
        <Panel {...panelProps} />
        <FocusPanel selector={focusSelector} consume={consume} />
      </Suspense>
    </PanelErrorBoundary>
  );
}
