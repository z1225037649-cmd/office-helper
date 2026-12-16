import type { WordTemplateBodyObservation } from '../../dev/word-template-diagnostic';
import type { WordTemplateCollectorPort } from './template-native-collector';

// WordApi 1.3. An absent or unrecognized return value proves no location change.
const unequalRelations = new Set<string>([
  'Unrelated',
  'ContainsStart',
  'ContainsEnd',
  'Contains',
  'InsideStart',
  'InsideEnd',
  'Inside',
  'AdjacentBefore',
  'OverlapsBefore',
  'Before',
  'AdjacentAfter',
  'OverlapsAfter',
  'After',
] satisfies Exclude<`${Word.LocationRelation}`, 'Equal'>[]);

/** Private to the DEV session. The range never enters the snapshot or the content hash. */
export class WordTemplateBodyAnchor {
  private range?: Word.Range;
  private running = false;
  private retired = false;
  private observation: WordTemplateBodyObservation = 'incomplete';

  constructor(
    readonly lifetime: AbortSignal,
    readonly generation: number,
  ) {
    lifetime.addEventListener('abort', this.retire, { once: true });
  }

  get active(): boolean {
    return !this.retired && !this.lifetime.aborted;
  }

  get status(): WordTemplateBodyObservation {
    if (this.observation === 'different-before' || this.observation === 'different-after')
      return this.observation;
    return this.active ? this.observation : 'expired';
  }

  readonly retire = (): void => {
    this.retired = true;
    this.lifetime.removeEventListener('abort', this.retire);
    if (!this.running) void this.release();
  };

  private async release(): Promise<void> {
    const range = this.range;
    this.range = undefined;
    if (!range) return;
    try {
      await Word.run(range, async (context) => {
        range.untrack();
        await context.sync();
      });
    } catch {
      // A closed document can reject cleanup. Its handle is already invalid locally.
    }
  }

  port(phase: 'baseline' | 'fresh', current: () => boolean): WordTemplateCollectorPort {
    this.observation = 'incomplete';
    const guard = () => {
      if (!this.active || !current()) throw new Error('Expired read');
    };
    return {
      isSetSupported: (set, version) =>
        typeof Office !== 'undefined' && Office.context.requirements.isSetSupported(set, version),
      run: async (read) => {
        guard();
        const original = this.range;
        if (this.running || (phase === 'fresh') !== !!original) throw new Error('Invalid pair');
        this.running = true;
        let started = false;
        const inspect = async (context: Word.RequestContext) => {
          guard();
          if (started || !this.running) throw new Error('Unexpected callback');
          started = true;
          const body = context.document.body;
          const anchor = original ?? body.getRange('Whole').track();
          this.range = anchor;
          const compare = async (stage: 'different-before' | 'different-after') => {
            guard();
            const comparison = body.getRange('Whole').compareLocationWith(anchor);
            await context.sync();
            guard();
            const relation = comparison.value;
            if (relation !== 'Equal') {
              if (!unequalRelations.has(relation)) throw new Error('Unknown location relation');
              this.observation = stage;
              this.retire();
              throw new Error('Body range changed');
            }
          };
          await compare('different-before');
          const result = await read(context);
          await compare('different-after');
          this.observation = 'equal-before-and-after';
          return result;
        };
        try {
          return await (original ? Word.run(original, inspect) : Word.run(inspect));
        } finally {
          this.running = false;
          if (!this.active) void this.release();
        }
      },
    };
  }
}
