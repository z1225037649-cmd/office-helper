import type { IncomingMessage, ServerResponse } from 'node:http';
export function localOffice(request: IncomingMessage, response: ServerResponse): Promise<unknown>;
export function waitForLocalOfficeIdle(): Promise<void[]>;
