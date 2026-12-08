// The few extension and File System Access APIs used here that TypeScript's DOM library lacks.
// Kept minimal instead of depending on @types/chrome.

declare namespace chrome {
  namespace action {
    const onClicked: { addListener(callback: () => void): void };
  }
  namespace tabs {
    interface Tab {
      id?: number;
      windowId: number;
    }
    function create(properties: { url: string; active?: boolean; index?: number; openerTabId?: number }): Promise<Tab>;
    function getCurrent(): Promise<Tab | undefined>;
    function update(tabId: number, properties: { active?: boolean }): Promise<Tab | undefined>;
  }
  namespace windows {
    function update(windowId: number, properties: { focused?: boolean }): Promise<unknown>;
  }
  namespace runtime {
    function getURL(path: string): string;
  }
  namespace i18n {
    function getUILanguage(): string;
  }
}

interface FileSystemHandlePermissionDescriptor {
  mode?: 'read' | 'readwrite';
}

interface FileSystemHandle {
  queryPermission(descriptor?: FileSystemHandlePermissionDescriptor): Promise<PermissionState>;
  requestPermission(descriptor?: FileSystemHandlePermissionDescriptor): Promise<PermissionState>;
}

interface DataTransferItem {
  getAsFileSystemHandle?(): Promise<FileSystemHandle | null>;
}

interface OpenFilePickerOptions {
  multiple?: boolean;
  excludeAcceptAllOption?: boolean;
  id?: string;
  types?: { description?: string; accept: Record<string, string[]> }[];
}

interface SaveFilePickerOptions {
  suggestedName?: string;
  excludeAcceptAllOption?: boolean;
  id?: string;
  startIn?: FileSystemHandle;
  types?: { description?: string; accept: Record<string, string[]> }[];
}

interface Window {
  showOpenFilePicker?(options?: OpenFilePickerOptions): Promise<FileSystemFileHandle[]>;
  showSaveFilePicker?(options?: SaveFilePickerOptions): Promise<FileSystemFileHandle>;
}
