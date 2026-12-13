import { MAX_UNDO_STEPS } from '../../core/contracts';

/** The runner opts in after confirming a write. Direct callers keep single-step semantics. */
export class UndoStack<T extends { token: string }> {
  private readonly changes: T[] = [];
  private retained = false;

  constructor(private readonly release?: (change: T) => void) {}

  get current() {
    return this.changes[0];
  }

  some(predicate: (change: T) => boolean) {
    return this.changes.some(predicate);
  }

  push(change: T) {
    if (!this.retained) this.clear();
    this.changes.unshift(change);
    this.retained = false;
    if (this.changes.length > MAX_UNDO_STEPS) {
      const removed = this.changes.pop()!;
      this.release?.(removed);
    }
  }

  /** A caller may discard older records but never reorder or skip an intervening write. */
  retain(tokens: readonly string[]) {
    let count = 0;
    while (count < this.changes.length && this.changes[count]!.token === tokens[count]) count++;
    while (this.changes.length > count) {
      const removed = this.changes.pop()!;
      this.release?.(removed);
    }
    this.retained = count > 0;
    return count;
  }

  pop(alreadyReleased = false) {
    const removed = this.changes.shift();
    if (removed && !alreadyReleased) this.release?.(removed);
    this.retained = this.changes.length > 0;
  }

  clear() {
    this.retain([]);
  }
}
