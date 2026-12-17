import { toolPairingBalancedBefore } from '@deepseek-ai/dsh-compaction';
import { z } from 'zod';

const KEEP = 6;
const seq = z.number().int().nonnegative();

// Only store anchors, never messages. A fork inherits its head, but starts
// its own step count. The registry replays these facts on a normal resume.
export const projection = {
  key: 'autoContinue',
  stateVersion: 3,
  stateSchema: z.object({
    inherited: seq, systemHead: z.boolean().nullable(), steps: seq,
    first: seq.nullable(), recent: z.array(seq), failedAt: seq.nullable(),
  }),
  init(_header, inherited) {
    return { inherited, systemHead: null, steps: 0, first: null, recent: [], failedAt: null };
  },
  apply(state, event) {
    if (state.systemHead === null && event.surfaceOp === 'append') {
      state = { ...state, systemHead: event.type === 'system/message' };
    }
    if (event.seq < state.inherited) return state;
    switch (event.type) {
      case 'compaction/end':
        // Manual and pressure checkpoints count too. Pruning alone does not.
        if (event.data.error !== undefined) return { ...state, failedAt: state.steps };
        return { ...state, steps: 0, failedAt: null, first: null, recent: [] };
      case 'step/start':
        return state.first === null ? state : { ...state, first: null };
      case 'step/end': {
        const recent = state.first === null ? state.recent : [...state.recent, state.first].slice(-KEEP);
        return { ...state, steps: state.steps + 1, recent, first: null };
      }
      default:
        // A replacement can have a higher seq than the nodes it precedes.
        // Only an original, non-system append can start a retained step.
        if (event.surfaceOp === 'append' && event.type !== 'system/message' && state.first === null) {
          return { ...state, first: event.seq };
        }
        return state;
    }
  },
};

export function selectRange(session, state, maxSteps) {
  const nodes = session.surface.nodes;
  const start = state.systemHead === false ? 0 : 1;
  const keep = Math.min(KEEP, maxSteps - 1, state.recent.length);
  if (keep < 1) return null;
  // Resolve by position. After the first compaction the old checkpoint can
  // sit at the beginning of the conversation with a newer seq than its tail.
  let cut = nodes.indexOf(state.recent.at(-keep));
  while (cut > start && !toolPairingBalancedBefore(session, nodes[cut])) cut--;
  if (cut <= start || !toolPairingBalancedBefore(session, nodes[start])) return null;
  return { start: nodes[start], end: nodes[cut - 1] };
}
