import {
  Component,
  lazy,
  Suspense,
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

function FocusPanel({ selector, request }: { selector: string; request: FocusRequest }) {
  const ref = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    // A panel may finish loading after the user returned to WPS or started
    // typing elsewhere. Restore focus only while the original request owns it.
    if (!request.allowed || !document.hasFocus() || document.visibilityState === 'hidden') return;
    const active = document.activeElement;
    if (
      active !== request.source &&
      active !== document.body &&
      active !== document.documentElement
    )
      return;
    const target = ref.current?.parentElement?.querySelector<HTMLElement>(selector);
    if (target) {
      if (!target.matches('summary, button, input, select, textarea, a[href]'))
        target.tabIndex = -1;
      target.focus({ preventScroll: true });
    }
  }, [selector, request]);
  return <span ref={ref} aria-hidden="true" hidden />;
}

export function RetryablePanel<P extends object>({
  load,
  panelProps,
  loadingLabel,
  focusSelector,
}: {
  load: PanelLoader<P>;
  panelProps: P;
  loadingLabel: string;
  focusSelector: string;
}) {
  const [attempt, setAttempt] = useState(0);
  const [focusRequest, setFocusRequest] = useState<FocusRequest>(() => ({
    source: typeof document === 'undefined' ? null : document.activeElement,
    allowed: true,
  }));
  const Panel = useMemo(() => lazy(load), [load, attempt]);
  useLayoutEffect(() => {
    const cancelFocus = () => {
      focusRequest.allowed = false;
    };
    const onVisibility = () => {
      if (document.visibilityState === 'hidden') cancelFocus();
    };
    const onFocus = (event: FocusEvent) => {
      if (
        event.target !== focusRequest.source &&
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
  }, [focusRequest]);
  return (
    <PanelErrorBoundary
      key={attempt}
      onRetry={(source) => {
        setFocusRequest({ source, allowed: true });
        setAttempt((value) => value + 1);
      }}
    >
      <Suspense fallback={<p>{loadingLabel}</p>}>
        <Panel {...panelProps} />
        <FocusPanel selector={focusSelector} request={focusRequest} />
      </Suspense>
    </PanelErrorBoundary>
  );
}
