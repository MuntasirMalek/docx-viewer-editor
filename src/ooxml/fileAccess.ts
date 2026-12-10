import JSZip from 'jszip';
import { findChild, getAttr } from './parser';

export interface ChapterLoadItem {
  id: string;
  fileName: string;
  fileHandle?: FileSystemFileHandle;
  file?: File;
  startPage: number;
}

export function naturalSortFiles<T extends { fileName: string }>(items: T[]): T[] {
  return [...items].sort((a, b) =>
    a.fileName.localeCompare(b.fileName, undefined, { numeric: true, sensitivity: 'base' }),
  );
}

export async function readStartPageQuick(buffer: ArrayBuffer): Promise<number> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const docStr = await zip.file('word/document.xml')?.async('string');
    if (!docStr) return 1;
    const xml = new DOMParser().parseFromString(docStr, 'application/xml');
    const body = findChild(xml.documentElement, 'body');
    const sectPr = findChild(body, 'sectPr');
    const pgNumType = findChild(sectPr, 'pgNumType');
    const startStr = getAttr(pgNumType, 'start');
    if (startStr !== null) {
      const n = parseInt(startStr, 10);
      if (Number.isFinite(n) && n >= 0) return n;
    }
  } catch {
    // Fallback cleanly
  }
  return 1;
}

export async function readChapterBuffer(item: { fileHandle?: FileSystemFileHandle; file?: File }): Promise<ArrayBuffer> {
  if (item.fileHandle) {
    const f = await item.fileHandle.getFile();
    return await f.arrayBuffer();
  }
  if (item.file) {
    return await item.file.arrayBuffer();
  }
  throw new Error('No file or handle available for chapter.');
}

export async function writeBlobToHandle(handle: FileSystemFileHandle, blob: Blob): Promise<void> {
  // Request write permission if needed
  const h = handle as FileSystemFileHandle & {
    queryPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
    requestPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  };
  if (h.queryPermission) {
    let state = await h.queryPermission({ mode: 'readwrite' });
    if (state !== 'granted' && h.requestPermission) {
      state = await h.requestPermission({ mode: 'readwrite' });
    }
    if (state !== 'granted') {
      throw new Error('Write permission denied by browser.');
    }
  }
  const writable = await handle.createWritable();
  await writable.write(blob);
  await writable.close();
}

export function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export function hasFileSystemPicker(): boolean {
  return typeof window !== 'undefined' && 'showOpenFilePicker' in window;
}

export function hasDirectoryPicker(): boolean {
  return typeof window !== 'undefined' && 'showDirectoryPicker' in window;
}

export async function pickSingleOrMultipleDocx(): Promise<Array<{ fileName: string; fileHandle?: FileSystemFileHandle; file: File }>> {
  const win = window as unknown as {
    showOpenFilePicker?: (opts: unknown) => Promise<FileSystemFileHandle[]>;
  };
  if (win.showOpenFilePicker) {
    const handles = await win.showOpenFilePicker({
      multiple: true,
      types: [
        {
          description: 'Word Documents (.docx)',
          accept: { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'] },
        },
      ],
    });
    const out: Array<{ fileName: string; fileHandle?: FileSystemFileHandle; file: File }> = [];
    for (const handle of handles) {
      const file = await handle.getFile();
      out.push({ fileName: file.name, fileHandle: handle, file });
    }
    return out;
  }
  return [];
}

export async function pickBookDirectory(): Promise<{
  folderName: string;
  entries: Array<{ fileName: string; fileHandle: FileSystemFileHandle; file: File }>;
} | null> {
  const win = window as unknown as {
    showDirectoryPicker?: (opts?: unknown) => Promise<FileSystemDirectoryHandle>;
  };
  if (!win.showDirectoryPicker) return null;
  const dirHandle = await win.showDirectoryPicker({ mode: 'readwrite' });
  const entries: Array<{ fileName: string; fileHandle: FileSystemFileHandle; file: File }> = [];
  for await (const [name, handle] of (dirHandle as unknown as AsyncIterable<[string, FileSystemHandle]>)) {
    if (handle.kind === 'file' && name.toLowerCase().endsWith('.docx') && !name.startsWith('~$')) {
      const fh = handle as FileSystemFileHandle;
      const file = await fh.getFile();
      entries.push({ fileName: name, fileHandle: fh, file });
    }
  }
  return { folderName: dirHandle.name, entries };
}
