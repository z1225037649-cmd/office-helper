import type { IncomingMessage, ServerResponse } from 'node:http';
export function localOffice(request: IncomingMessage, response: ServerResponse): Promise<unknown>;
export interface LocalOfficeRecoverySummary {
  pendingCount: number;
  recoveredCount: number;
}
export function waitForLocalOfficeIdle(): Promise<LocalOfficeRecoverySummary>;
export function recoverLocalOfficeTasks(): Promise<LocalOfficeRecoverySummary>;
