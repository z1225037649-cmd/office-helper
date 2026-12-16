const batchSize = 150;
const maximumFonts = 8192;

/** Only return the requested names that were not listed. Never read the document. */
export async function unlistedWordFonts(
  requested: readonly string[],
  active: () => boolean,
): Promise<string[] | undefined> {
  try {
    if (!active() || Office.context.requirements.isSetSupported('WordApiDesktop', '1.4') !== true)
      return;
    const required = [...new Set(requested)];
    if (!required.length) return [];
    const missing = await Word.run(async (context) => {
      if (!active()) return;
      const fonts = context.application.fontNames;
      const initial = fonts.getCount();
      await context.sync();
      if (!active()) return;
      const count = initial.value;
      if (!Number.isSafeInteger(count) || count < 1 || count > maximumFonts) return;
      const seen = new Set<string>();
      for (let start = 0; start < count; start += batchSize) {
        const batch = Array.from({ length: Math.min(batchSize, count - start) }, (_, index) =>
          fonts.getItemAt(start + index),
        );
        const endCount = start + batch.length === count ? fonts.getCount() : undefined;
        await context.sync();
        if (!active() || (endCount && endCount.value !== count)) return;
        for (const { value } of batch) {
          if (typeof value !== 'string' || !value.trim() || seen.has(value)) return;
          seen.add(value);
        }
      }
      return required.filter((name) => !seen.has(name));
    });
    return active() ? missing : undefined;
  } catch {
    return undefined;
  }
}
