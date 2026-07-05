import type { SyncAction } from './syncAction';

export interface SyncSummary {
  readonly creates: number;
  readonly updates: number;
  readonly deletes: number;
  readonly conflicts: number;
}

export interface SyncResult {
  readonly workbookPath: string;
  readonly dryRun: boolean;
  readonly actions: readonly SyncAction[];
  readonly summary: SyncSummary;
}
