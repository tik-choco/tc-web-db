/** Debounced saving that knows whether everything has reached storage. */
export type SaveState = 'saved' | 'unsaved' | 'saving' | 'failed';

export interface Saver {
  /** Notes a change and schedules a save. */
  touch(): void;
  /** Saves now; `true` once nothing is left to save. */
  flush(): Promise<boolean>;
  /** Drops pending changes, after any running save has ended. */
  discard(): Promise<void>;
  dirty(): boolean;
}

export function createSaver(
  write: () => Promise<void>,
  onState: (state: SaveState, error?: unknown) => void,
  delay = 400,
): Saver {
  let revision = 0;
  let stored = 0;
  let timer: ReturnType<typeof setTimeout> | undefined;
  // Saves run one after another, so an older one can never land last.
  let queue: Promise<boolean> = Promise.resolve(true);

  const save = (): Promise<boolean> =>
    (queue = queue.then(async () => {
      if (revision === stored) return true;
      const target = revision;
      onState('saving');
      try {
        await write();
      } catch (e) {
        onState('failed', e);
        return false;
      }
      stored = target;
      onState(revision === stored ? 'saved' : 'unsaved');
      return true;
    }));

  return {
    touch() {
      revision++;
      onState('unsaved');
      clearTimeout(timer);
      timer = setTimeout(() => void save(), delay);
    },
    async flush() {
      clearTimeout(timer);
      do {
        if (!(await save())) return false;
      } while (revision !== stored);
      return true;
    },
    async discard() {
      clearTimeout(timer);
      await queue;
      stored = revision;
      onState('saved');
    },
    dirty: () => revision !== stored,
  };
}
