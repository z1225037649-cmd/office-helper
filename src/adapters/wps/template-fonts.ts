import type { WpsApplication } from './bridge';

// Writer exposes a synchronous, one-based list. Yield between batches so the
// user can cancel without waiting for every native call to finish.
const batchSize = 50;
const maximumFonts = 8192;

export async function unlistedWriterFonts(
  requested: readonly string[],
  application: () => WpsApplication,
  active: () => boolean,
): Promise<string[] | undefined> {
  try {
    if (!active()) return;
    const required = [...new Set(requested)];
    if (!required.length) return [];
    const app = application();
    const fonts = app.FontNames;
    if (!fonts || typeof fonts.Item !== 'function') return;
    const count = fonts.Count;
    if (!Number.isSafeInteger(count) || count < 1 || count > maximumFonts) return;
    const seen = new Set<string>();
    for (let i = 1; i <= count; i++) {
      if (!active()) return;
      const name = fonts.Item(i);
      if (typeof name !== 'string' || !name.trim() || seen.has(name)) return;
      seen.add(name);
      if (i % batchSize === 0 || i === count) {
        if (i < count) await new Promise<void>((resolve) => setTimeout(resolve, 0));
        if (!active() || application() !== app || fonts.Count !== count) return;
      }
    }
    return active() ? required.filter((name) => !seen.has(name)) : undefined;
  } catch {
    // Some versions expose the collection without a callable Item method.
    return;
  }
}
