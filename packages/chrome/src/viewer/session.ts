// The host side of one viewer tab: answers the view's requests from a core session, the way the
// VS Code extension host does. Independent of the DOM and the Chrome APIs so it can be tested.
import {
  CsvSession, PresentationSession, ViewerBackend, WordSession, WorkbookSession, type HostMessage, type WebviewMessage,
} from '@office-workbench/core';
import type { FileFormat } from '../common/files';

export interface ViewerHost {
  handle(message: WebviewMessage): Promise<HostMessage[]>;
}

const READ_ONLY_NOTICE = 'Editing is not available in Chrome yet.';

/**
 * Read-only for now: the sessions are the editable ones (so editing can be switched on later),
 * with their messages marked read-only and edits refused.
 */
export function createViewerHost(format: FileFormat, fileName: string, data: Uint8Array): ViewerHost {
  if (format === 'pdf') return new ViewerBackend('pdf', fileName, async () => data);
  const session =
    format === 'csv' ? new CsvSession(fileName, data)
    : format === 'xlsx' ? new WorkbookSession(fileName, data)
    : format === 'docx' ? new WordSession(fileName, data)
    : new PresentationSession(fileName, data);
  return {
    async handle(message) {
      switch (message.type) {
        case 'edit':
          return [{ type: 'notice', message: READ_ONLY_NOTICE }, { type: 'edited', ok: false }];
        case 'save':
          return [];
        default:
          return readOnly(await session.handle(message));
      }
    },
  };
}

/** Marks the messages that tell a view whether it may edit as read-only. */
export function readOnly(messages: HostMessage[]): HostMessage[] {
  return messages.flatMap((message): HostMessage[] => {
    switch (message.type) {
      case 'workbook':
        return [{ ...message, editable: false }];
      case 'presentation':
        return [{ ...message, editable: false }];
      case 'docx':
        return [{ ...message, blocks: undefined }];
      case 'docxOutline':
        return [];
      default:
        return [message];
    }
  });
}
