/**
 * Mirador's app plugin API, version 28, as this plugin uses it, with what it takes from a newer one when it is there.
 */

export interface AppHost<Document = unknown> {
  parse(text: string): Document;
  serialize(document: Document): string;
  apply(document: Document, operation: unknown, author: AppAuthor): { document: Document; inverse: unknown; summary: string; touched?: string[] };
  /** From API 43 on Mirador passes `asked`, with the part of the document the agent asked app_state for. */
  describe(document: Document, asked?: { part?: string }): string;
  documentFor?(file: string): string | null;
  create?(openedFile?: string): Document;
  tasks?: Record<string, AppTask<Document>>;
}

export interface AppTask<Document = unknown> {
  title: string;
  run(context: AppTaskContext<Document>): Promise<string>;
}

export interface AppTaskContext<Document = unknown> {
  document: Document;
  file(path: string): string;
  documentFolder: string;
  workspaceFolder: string;
  pluginFolder: string;
  author: AppAuthor;
  apply(operation: unknown): Promise<AppChange>;
  progress(done: number | null, text?: string): void;
  signal: AbortSignal;
}

export interface AppTaskState {
  name: string;
  title: string;
  runId: number;
  state: "running" | "done" | "failed" | "stopped";
  author: AppAuthor;
  done: number | null;
  text: string | null;
  summary: string | null;
  problem: string | null;
  startedAt: number;
  endedAt: number | null;
}

export type AppAuthor =
  | { kind: "agent"; conversationId: string; turnSeq: number | null }
  | { kind: "you" }
  | { kind: "outside" };

export interface AppChange {
  seq: number;
  author: AppAuthor;
  summary: string;
  touched: string[];
  at: number;
}

export interface AppDocumentState<Document = unknown> {
  workspaceId: string;
  app: string;
  document: Document;
  lastChange: AppChange | null;
  problem: string | null;
  task: AppTaskState | null;
}

export interface MiradorBridge<Document = unknown> {
  onState(listener: (state: AppDocumentState<Document>) => void): () => void;
  apply(operation: unknown): void;
  prompt(text: string, options?: { images?: Blob[] }): Promise<void>;
  readFile(path: string): Promise<Blob>;
  mediaUrl(path: string): Promise<string>;
  run(task: string): void;
  stopTask(): void;
  storage: Storage;
}

declare global {
  interface Window {
    mirador: MiradorBridge;
  }
}
