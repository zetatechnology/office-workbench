// Worker that holds the open file's DocumentHost, so parsing, edits and saving large files do not
// freeze the page. RemoteHost (remote-host.ts) is the page side.
import { EncodingError } from '@office-workbench/core';
import { DocumentHost } from './session';
import type { HostState, WorkerReply, WorkerRequest } from './worker-protocol';

let host: DocumentHost | undefined;

function state(): HostState {
  return { editable: !!host?.editable, dirty: !!host?.dirty, canUndo: !!host?.canUndo, canRedo: !!host?.canRedo };
}

async function run(request: WorkerRequest): Promise<{ result: unknown; transfer: Transferable[] }> {
  switch (request.method) {
    case 'init':
      host = new DocumentHost(request.format, request.fileName, request.data);
      return { result: undefined, transfer: [] };
    case 'handle':
      return { result: await host!.handle(request.message), transfer: [] };
    case 'undo':
      return { result: await host!.undo(), transfer: [] };
    case 'redo':
      return { result: await host!.redo(), transfer: [] };
    case 'contents': {
      // A copy: the session may keep the bytes it returns.
      const data = (await host!.contents()).slice();
      return { result: data, transfer: [data.buffer] };
    }
    case 'markSaved':
      host!.markSaved();
      return { result: undefined, transfer: [] };
    case 'reset':
      return { result: await host!.reset(request.data), transfer: [] };
  }
}

self.onmessage = async (event: MessageEvent<WorkerRequest>) => {
  const request = event.data;
  let reply: WorkerReply;
  let transfer: Transferable[] = [];
  try {
    const done = await run(request);
    transfer = done.transfer;
    reply = { id: request.id, ok: true, result: done.result, state: state() };
  } catch (e) {
    const error = e instanceof Error ? e : new Error(String(e));
    reply = {
      id: request.id,
      ok: false,
      error: { message: error.message, name: error.name, encoding: e instanceof EncodingError },
      state: state(),
    };
  }
  self.postMessage(reply, { transfer });
};
