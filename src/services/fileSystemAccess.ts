export interface FileSystemDirectoryHandleLike {
  name: string;
  queryPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  entries?: () => AsyncIterableIterator<[string, FileSystemHandleLike]>;
  getFileHandle: (name: string, options?: { create?: boolean }) => Promise<FileSystemFileHandleLike>;
}

export interface FileSystemHandleLike {
  kind: 'file' | 'directory';
  name: string;
  getFile?: () => Promise<File>;
}

export interface FileSystemFileHandleLike extends FileSystemHandleLike {
  createWritable: () => Promise<{
    write: (data: Blob | string | ArrayBuffer) => Promise<void>;
    close: () => Promise<void>;
  }>;
}

declare global {
  interface Window {
    showDirectoryPicker?: (options?: {
      id?: string;
      mode?: 'read' | 'readwrite';
    }) => Promise<FileSystemDirectoryHandleLike>;
  }
}

export function isFileSystemAccessSupported(): boolean {
  return typeof window !== 'undefined' && typeof window.showDirectoryPicker === 'function';
}

export async function pickLocalDirectory(
  mode: 'read' | 'readwrite' = 'read'
): Promise<FileSystemDirectoryHandleLike | null> {
  if (!isFileSystemAccessSupported() || !window.showDirectoryPicker) {
    throw new Error(
      'Tu navegador no soporta File System Access API. Usa Chrome o Edge en localhost/HTTPS, o arrastra tus archivos manualmente.'
    );
  }
  try {
    const handle = await window.showDirectoryPicker({ mode });
    return handle;
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return null;
    }
    throw err;
  }
}

export async function verifyDirectoryPermission(
  handle: FileSystemDirectoryHandleLike,
  mode: 'read' | 'readwrite' = 'read'
): Promise<boolean> {
  try {
    if (handle.queryPermission) {
      const current = await handle.queryPermission({ mode });
      if (current === 'granted') return true;
    }
    if (handle.requestPermission) {
      const requested = await handle.requestPermission({ mode });
      return requested === 'granted';
    }
    return true;
  } catch {
    return false;
  }
}

const VALID_ROOT_SCAN_EXTS = ['.xlsx', '.xls', '.csv', '.pdf'];

export interface ScannedLocalFile {
  file: File;
  relativePath: string;
}

export async function readSpreadsheetFilesFromDirectory(
  handle: FileSystemDirectoryHandleLike
): Promise<File[]> {
  const ok = await verifyDirectoryPermission(handle, 'read');
  if (!ok) {
    throw new Error('Permiso denegado para leer la carpeta seleccionada.');
  }
  if (!handle.entries) {
    throw new Error('No se pudo enumerar archivos en la carpeta seleccionada.');
  }

  const files: File[] = [];
  for await (const [, entry] of handle.entries()) {
    if (entry.kind === 'file' && entry.getFile) {
      const lower = entry.name.toLowerCase();
      if (
        !entry.name.startsWith('~$') &&
        VALID_ROOT_SCAN_EXTS.some((ext) => lower.endsWith(ext))
      ) {
        const file = await entry.getFile();
        files.push(file);
      }
    }
  }
  return files;
}

/**
 * Recursively walks a linked local root directory (e.g. UTILES_OFICINA_2026) and collects
 * all .xlsx / .xls / .csv / .pdf files with their normalized forward-slash relativePath.
 */
export async function walkDirectorySpreadsheetFiles(
  rootHandle: FileSystemDirectoryHandleLike
): Promise<ScannedLocalFile[]> {
  const ok = await verifyDirectoryPermission(rootHandle, 'read');
  if (!ok) {
    throw new Error('Permiso denegado para leer la carpeta raíz seleccionada.');
  }

  const collected: ScannedLocalFile[] = [];

  const traverse = async (dir: FileSystemDirectoryHandleLike, prefix: string): Promise<void> => {
    if (!dir.entries) return;
    for await (const [entryName, entry] of dir.entries()) {
      if (entryName.startsWith('.') || entryName.startsWith('~$')) continue;
      const rel = prefix ? `${prefix}/${entryName}` : entryName;
      if (entry.kind === 'directory') {
        await traverse(entry as unknown as FileSystemDirectoryHandleLike, rel);
      } else if (entry.kind === 'file' && entry.getFile) {
        const lower = entryName.toLowerCase();
        if (VALID_ROOT_SCAN_EXTS.some((ext) => lower.endsWith(ext))) {
          const file = await entry.getFile();
          collected.push({ file, relativePath: rel });
        }
      }
    }
  };

  await traverse(rootHandle, '');
  return collected;
}

export async function writeTextFileToDirectory(
  handle: FileSystemDirectoryHandleLike,
  fileName: string,
  content: string
): Promise<void> {
  const ok = await verifyDirectoryPermission(handle, 'readwrite');
  if (!ok) {
    throw new Error('Permiso de escritura denegado en la carpeta de respaldo.');
  }
  const fileHandle = await handle.getFileHandle(fileName, { create: true });
  const writable = await fileHandle.createWritable();
  await writable.write(content);
  await writable.close();
}

export function buildFileSignature(file: File): string {
  return `${file.name}::${file.size}::${file.lastModified}`;
}

export function triggerDownloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function downloadTextFile(content: string, fileName: string, mimeType = 'text/csv;charset=utf-8'): void {
  const blob = new Blob([content], { type: mimeType });
  triggerDownloadBlob(blob, fileName);
}

export function downloadArrayBuffer(buffer: ArrayBuffer, fileName: string, mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'): void {
  const blob = new Blob([buffer], { type: mimeType });
  triggerDownloadBlob(blob, fileName);
}

export async function copyToClipboardSmart(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // fallback below
  }
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}
