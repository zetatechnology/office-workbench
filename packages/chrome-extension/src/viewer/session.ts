// The host side of one viewer tab: answers the view's requests from a core session and keeps the
// undo/redo history, the way the VS Code extension host does. Independent of the DOM and the
// Chrome APIs so it can be tested; reading and writing the file is up to the page.
import {
  CsvSession, EditError, PresentationSession, ViewerBackend, WordSession, WorkbookSession,
  type AnyEditOp, type EditSession, type HostMessage, type SessionEdit, type WebviewMessage,
} from '@office-workbench/core';
import type { FileFormat } from '../common/files';

export function isEditable(format: FileFormat): boolean {
  return format !== 'pdf';
}

function createSession(format: FileFormat, fileName: string, data: Uint8Array): EditSession<AnyEditOp> {
  switch (format) {
    case 'csv':
      return new CsvSession(fileName, data) as EditSession<AnyEditOp>;
    case 'xlsx':
      return new WorkbookSession(fileName, data) as EditSession<AnyEditOp>;
    case 'docx':
      return new WordSession(fileName, data) as EditSession<AnyEditOp>;
    default:
      return new PresentationSession(fileName, data) as EditSession<AnyEditOp>;
  }
}

/** One open file: the view's requests, edits with undo/redo, and whether there are unsaved changes. */
export class DocumentHost {
  private readonly session?: EditSession<AnyEditOp>;
  private readonly backend?: ViewerBackend;
  private data: Uint8Array;
  private undoStack: SessionEdit[] = [];
  private redoStack: SessionEdit[] = [];
  /** The edit on top of the undo stack when the file was last saved or loaded (null: none). */
  private savedAt: SessionEdit | null = null;
  /** Called when `dirty`, `canUndo` or `canRedo` may have changed. */
  onDidChange: () => void = () => undefined;

  constructor(
    readonly format: FileFormat,
    fileName: string,
    data: Uint8Array,
  ) {
    this.data = data;
    if (isEditable(format)) this.session = createSession(format, fileName, data);
    else this.backend = new ViewerBackend('pdf', fileName, async () => this.data);
  }

  get editable(): boolean {
    return !!this.session;
  }

  get dirty(): boolean {
    return this.top !== this.savedAt;
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  private get top(): SessionEdit | null {
    return this.undoStack.at(-1) ?? null;
  }

  /** Requests from the view (`save` is handled by the page, which owns the file). */
  async handle(message: WebviewMessage): Promise<HostMessage[]> {
    if (this.backend) return message.type === 'edit' ? [{ type: 'edited', ok: false }] : this.backend.handle(message);
    const session = this.session!;
    if (message.type === 'save') return [];
    if (message.type !== 'edit') return session.handle(message);
    try {
      const edit = await session.edit(message.op);
      this.undoStack.push(edit);
      this.redoStack = [];
      this.onDidChange();
      return [...edit.messages, { type: 'edited', ok: true }];
    } catch (e) {
      if (!(e instanceof EditError)) console.error(e);
      return [{ type: 'notice', message: e instanceof Error ? e.message : String(e) }, { type: 'edited', ok: false }];
    }
  }

  async undo(): Promise<HostMessage[]> {
    const edit = this.undoStack.pop();
    if (!edit) return [];
    this.redoStack.push(edit);
    this.onDidChange();
    return edit.undo();
  }

  async redo(): Promise<HostMessage[]> {
    const edit = this.redoStack.pop();
    if (!edit) return [];
    this.undoStack.push(edit);
    this.onDidChange();
    return edit.redo();
  }

  /** The file as it is now. Call `markSaved` once it is written. */
  contents(): Promise<Uint8Array> {
    if (!this.session) return Promise.resolve(this.data);
    return this.session.save();
  }

  markSaved(): void {
    this.savedAt = this.top;
    this.onDidChange();
  }

  /** Replaces the contents (the file changed on disk) and returns the messages to show it. */
  async reset(data: Uint8Array): Promise<HostMessage[]> {
    this.data = data;
    this.undoStack = [];
    this.redoStack = [];
    this.savedAt = null;
    this.onDidChange();
    if (this.backend) {
      this.backend.invalidate();
      return this.backend.handle({ type: 'ready' });
    }
    this.session!.reset(data);
    return this.session!.handle({ type: 'ready' });
  }
}
