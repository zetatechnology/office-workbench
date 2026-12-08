// Page side of the document worker: the same operations as DocumentHost, run in the worker. The
// state (dirty, undo/redo availability) comes back with every reply and is kept here, so the
// header can read it synchronously.
import { EncodingError, type HostMessage, type WebviewMessage } from '@office-workbench/core';
import { isEditable, type FileFormat } from '../common/files';
import type { CallResult, HostState, WorkerReply, WorkerRequest } from './worker-protocol';

type Call = WorkerRequest extends infer R ? (R extends WorkerRequest ? Omit<R, 'id'> : never) : never;

export class RemoteHost {
  private readonly worker: Worker;
  private nextId = 1;
  private readonly pending = new Map<number, { resolve(value: unknown): void; reject(error: Error): void }>();
  private state: HostState;
  /** Called when `dirty`, `canUndo` or `canRedo` may have changed. */
  onDidChange: () => void = () => undefined;

  constructor(workerUrl: string, format: FileFormat) {
    this.state = { editable: isEditable(format), dirty: false, canUndo: false, canRedo: false };
    this.worker = new Worker(workerUrl);
    this.worker.onmessage = (event: MessageEvent<WorkerReply>) => this.receive(event.data);
    this.worker.onerror = (event) => {
      event.preventDefault();
      const error = new Error(event.message || 'The document worker stopped.');
      for (const { reject } of this.pending.values()) reject(error);
      this.pending.clear();
    };
  }

  get editable(): boolean {
    return this.state.editable;
  }

  get dirty(): boolean {
    return this.state.dirty;
  }

  get canUndo(): boolean {
    return this.state.canUndo;
  }

  get canRedo(): boolean {
    return this.state.canRedo;
  }

  /** Opens the file in the worker; `data` is handed over (no longer usable here). */
  init(format: FileFormat, fileName: string, data: Uint8Array): Promise<void> {
    return this.call<'init'>({ method: 'init', format, fileName, data }, [data.buffer]);
  }

  handle(message: WebviewMessage): Promise<HostMessage[]> {
    return this.call<'handle'>({ method: 'handle', message });
  }

  undo(): Promise<HostMessage[]> {
    return this.call<'undo'>({ method: 'undo' });
  }

  redo(): Promise<HostMessage[]> {
    return this.call<'redo'>({ method: 'redo' });
  }

  contents(): Promise<Uint8Array> {
    return this.call<'contents'>({ method: 'contents' });
  }

  markSaved(): Promise<void> {
    return this.call<'markSaved'>({ method: 'markSaved' });
  }

  /** Replaces the contents; `data` is handed over. */
  reset(data: Uint8Array): Promise<HostMessage[]> {
    return this.call<'reset'>({ method: 'reset', data }, [data.buffer]);
  }

  private call<M extends Call['method']>(call: Extract<Call, { method: M }>, transfer: Transferable[] = []): Promise<CallResult<M>> {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve: resolve as (value: unknown) => void, reject });
      this.worker.postMessage({ ...call, id }, transfer);
    });
  }

  private receive(reply: WorkerReply): void {
    const pending = this.pending.get(reply.id);
    this.pending.delete(reply.id);
    const changed =
      reply.state.dirty !== this.state.dirty || reply.state.canUndo !== this.state.canUndo || reply.state.canRedo !== this.state.canRedo;
    this.state = reply.state;
    if (changed) this.onDidChange();
    if (!pending) return;
    if (reply.ok) return pending.resolve(reply.result);
    const error = reply.error.encoding ? new EncodingError(reply.error.message) : new Error(reply.error.message);
    if (!reply.error.encoding) error.name = reply.error.name;
    pending.reject(error);
  }
}
