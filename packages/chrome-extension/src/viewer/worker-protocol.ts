// Messages between the viewer page (RemoteHost) and the document worker.
import type { HostMessage, WebviewMessage } from '@office-workbench/core';
import type { FileFormat } from '../common/files';

export interface HostState {
  editable: boolean;
  dirty: boolean;
  canUndo: boolean;
  canRedo: boolean;
}

type Call =
  | { method: 'init'; format: FileFormat; fileName: string; data: Uint8Array }
  | { method: 'handle'; message: WebviewMessage }
  | { method: 'undo' }
  | { method: 'redo' }
  | { method: 'contents' }
  | { method: 'markSaved' }
  | { method: 'reset'; data: Uint8Array };

export type WorkerRequest = Call & { id: number };

export type WorkerReply =
  | { id: number; ok: true; result: unknown; state: HostState }
  | { id: number; ok: false; error: { message: string; name: string; encoding: boolean }; state: HostState };

/** The results of the calls that return something. */
export type CallResult<M extends Call['method']> = M extends 'handle' | 'undo' | 'redo' | 'reset'
  ? HostMessage[]
  : M extends 'contents'
    ? Uint8Array
    : void;
