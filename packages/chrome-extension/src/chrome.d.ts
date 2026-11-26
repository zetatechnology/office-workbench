// The few extension and File System Access APIs used here that TypeScript's DOM library lacks.
// Kept minimal instead of depending on @types/chrome.

declare namespace chrome {
  namespace action {
    const onClicked: { addListener(callback: () => void): void };
  }
  namespace tabs {
    function create(properties: { url: string; active?: boolean; index?: number; openerTabId?: number }): Promise<unknown>;
  }
  namespace runtime {
    function getURL(path: string): string;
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
