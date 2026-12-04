// Types of labs-server.mjs for its TypeScript tests (src/tooling/labs-server.test.ts).
import type { AddressInfo } from 'node:net';

/** The part of a Node HTTP server that the port policy drives. */
export interface ListenableServer {
  once(event: 'error' | 'listening', listener: (error: Error) => void): void;
  off(event: 'error' | 'listening', listener: (error: Error) => void): void;
  listen(port: number, host: string): void;
  address(): AddressInfo | string | null;
}

export interface ListenerOptions {
  host: string;
  port: number;
  strictPort?: boolean;
}

export function listenLabsServer(
  server: ListenableServer,
  options: ListenerOptions,
): Promise<{ port: number; url: string }>;
