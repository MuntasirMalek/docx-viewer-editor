import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import { ChevronDown, ChevronLeft, ChevronRight } from 'lucide-react';
import { EditBar, HIGHLIGHT_PALETTE } from './components/EditBar';
import { PageCanvas } from './components/PageCanvas';
import { SearchBar } from './components/SearchBar';
import { Sidebar } from './components/Sidebar';
import { TopBar } from './components/TopBar';
import { WelcomeScreen } from './components/WelcomeScreen';
import {
  downloadBlob,
  hasDirectoryPicker,
  hasFileSystemPicker,
  naturalSortFiles,
  pickBookDirectory,
  pickSingleOrMultipleDocx,
  readChapterBuffer,
  readStartPageQuick,
  writeBlobToHandle,
} from './ooxml/fileAccess';
import { paginateDocument } from './ooxml/paginator';
import {
  cleanupActivePrint,
  exportPdfDirect,
  exportPdfVector,
  syncPrintPageSizeRule,
} from './ooxml/pdfExport';
import { disposeDocxPackage, parseDocxArrayBuffer } from './ooxml/parser';
import {
  ParagraphSnapshot,
  TextStyleKind,
  applyParagraphAlign,
  applyParagraphLineSpacing,
  applyParagraphStyle,
  captureParagraphSnapshot,
  clearParagraphOrSelectionFormatting,
  exportDocxBlob,
  insertImageIntoDoc,
  patchParagraphElement,
  restoreParagraphSnapshot,
  setStartPageNumber,
  toggleCheckboxHtml,
  toggleParagraphList,
} from './ooxml/serializer';
import {
  PersistedChapter,
  ZoomMode,
  clearPersistedSession,
  loadPersistedChapters,
  loadSessionMeta,
  savePersistedChapters,
  saveSessionMeta,
} from './ooxml/sessionStore';
import { BookChapterSummary, DocxPackage, PaginatedPage } from './ooxml/types';

interface UndoEntry {
  before: ParagraphSnapshot;
  after: ParagraphSnapshot;
}

interface FloatingPillState {
  x: number;
  y: number;
  range: Range;
  pId: string;
}

interface LaunchParamsLike {
  files?: FileSystemFileHandle[];
}

interface LaunchQueueLike {
  setConsumer: (consumer: (params: LaunchParamsLike) => void | Promise<void>) => void;
}

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed' }>;
}

export function App() {
  const [doc, setDoc] = useState<DocxPackage | null>(null);
  const [pages, setPages] = useState<PaginatedPage[]>([]);
  const [headingPageMap, setHeadingPageMap] = useState<Map<string, number>>(new Map());
  const [chapters, setChapters] = useState<BookChapterSummary[]>([]);
  const [activeChapterId, setActiveChapterId] = useState<string | null>(null);

  const [mode, setMode] = useState<'view' | 'edit'>('edit');
  const [layoutMode, setLayoutMode] = useState<'book' | 'scroll'>('book');
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [darkMode, setDarkMode] = useState(() =>
    typeof window !== 'undefined' ? localStorage.getItem('docx-viewer-dark') === '1' : false,
  );
  const [zoom, setZoom] = useState(1);
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit');
  const [topbarHidden, setTopbarHidden] = useState(true);
  const [currentPageNum, setCurrentPageNum] = useState(1);
  const [isDirty, setIsDirty] = useState(false);
  const [docVersion, setDocVersion] = useState(0);

  useEffect(() => {
    try {
      localStorage.setItem('docx-viewer-dark', darkMode ? '1' : '0');
    } catch {
      // Ignore storage errors in restricted contexts
    }
  }, [darkMode]);

  const pendingChapterLandRef = useRef<'first' | 'last'>('first');
  const shownHideHintRef = useRef(false);
  const chapterBuffersRef = useRef<Map<string, ArrayBuffer>>(new Map());
  const chaptersRef = useRef<BookChapterSummary[]>([]);
  chaptersRef.current = chapters;
  const activeChapterIdRef = useRef<string | null>(null);
  activeChapterIdRef.current = activeChapterId;
  const hydratedRef = useRef(false);
  const launchHandledRef = useRef(false);
  const persistTimerRef = useRef<number | null>(null);

  const [loadingMsg, setLoadingMsg] = useState<string | null>(null);
  const [toast, setToast] = useState<{ msg: string; error?: boolean } | null>(null);
  const [isSyncingBook, setIsSyncingBook] = useState(false);
  const [syncProgressText, setSyncProgressText] = useState('');
  const [isExportingPdf, setIsExportingPdf] = useState(false);
  const [installPrompt, setInstallPrompt] = useState<BeforeInstallPromptEvent | null>(null);

  // Editing state
  const [activePId, setActivePId] = useState<string | null>(null);
  const activeSnapshotRef = useRef<ParagraphSnapshot | null>(null);
  const [undoStack, setUndoStack] = useState<UndoEntry[]>([]);
  const [redoStack, setRedoStack] = useState<UndoEntry[]>([]);
  const [floatingPill, setFloatingPill] = useState<FloatingPillState | null>(null);

  const [activeStyle, setActiveStyle] = useState<TextStyleKind>('Normal');
  const [activeFont, setActiveFont] = useState('Calibri');
  const [activeFontSize, setActiveFontSize] = useState(11);
  const [activeTextColor, setActiveTextColor] = useState('#1e293b');
  const [activeHighlightColor, setActiveHighlightColor] = useState('#fef08a');
  const [activeAlign, setActiveAlign] = useState<'left' | 'center' | 'right' | 'justify'>('left');

  // Search state
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchRanges, setSearchRanges] = useState<Range[]>([]);
  const [searchIdx, setSearchIdx] = useState(0);

  const viewportRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const docRef = useRef<DocxPackage | null>(null);
  docRef.current = doc;

  const showToast = useCallback((msg: string, error = false) => {
    setToast({ msg, error });
  }, []);

  const handleHideTopbar = useCallback(() => {
    setTopbarHidden(true);
    if (!shownHideHintRef.current) {
      shownHideHintRef.current = true;
      showToast('Top bar hidden — click ▾ at top-right or press Esc to show');
    }
  }, [showToast]);

  const handleToggleTopbar = useCallback(() => {
    setTopbarHidden((prev) => {
      const next = !prev;
      if (next && !shownHideHintRef.current) {
        shownHideHintRef.current = true;
        showToast('Top bar hidden — click ▾ at top-right or press Esc to show');
      }
      return next;
    });
  }, [showToast]);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 3500);
    return () => clearTimeout(t);
  }, [toast]);

  // Fit page to screen helper (whole page in Book mode, fit width in Scroll mode)
  const computeFitZoom = useCallback(
    (pageWidthPx: number, pageHeightPx: number, overrideLayout?: 'book' | 'scroll') => {
      const vp = viewportRef.current;
      if (!vp || vp.clientWidth === 0 || vp.clientHeight === 0) return 1;
      const lm = overrideLayout ?? layoutMode;
      const isWide = vp.clientWidth > 680;
      const hPad = lm === 'book' && isWide ? 148 : 36;
      const vPad = lm === 'book' ? (isWide ? 36 : 92) : 40;
      const availW = Math.max(240, vp.clientWidth - hPad);
      const availH = Math.max(240, vp.clientHeight - vPad);
      const widthRatio = availW / pageWidthPx;
      const heightRatio = availH / pageHeightPx;
      const raw = lm === 'book' ? Math.min(widthRatio, heightRatio) : Math.min(1.35, widthRatio);
      return Math.floor(Math.min(2.0, Math.max(0.35, raw)) * 100) / 100;
    },
    [layoutMode],
  );

  // Fit full page width to viewport ("Zoom Fit In")
  const computeFitWidthZoom = useCallback(
    (pageWidthPx: number, pageHeightPx: number, overrideLayout?: 'book' | 'scroll') => {
      const vp = viewportRef.current;
      if (!vp || vp.clientWidth === 0) return 1.83;
      const availW = Math.max(240, vp.clientWidth - 10);
      const fitW = Math.floor(Math.min(2.5, Math.max(0.35, availW / pageWidthPx)) * 100) / 100;
      const fitScreen = computeFitZoom(pageWidthPx, pageHeightPx, overrideLayout);
      if (fitW < fitScreen + 0.15) {
        return Math.min(2.5, Math.floor(fitScreen * 1.5 * 100) / 100);
      }
      return fitW;
    },
    [computeFitZoom],
  );

  const handleToggleFitZoom = useCallback(() => {
    const curDoc = docRef.current;
    if (!curDoc) return;
    const fitZoom = computeFitZoom(curDoc.section.pageWidthPx, curDoc.section.pageHeightPx);
    const fitWidthZoom = computeFitWidthZoom(curDoc.section.pageWidthPx, curDoc.section.pageHeightPx);
    const isAtFit =
      zoomMode === 'fit' || (zoomMode === 'manual' && Math.abs(zoom - fitZoom) < 0.015);
    if (isAtFit) {
      setZoomMode('fit-width');
      setZoom(fitWidthZoom);
    } else {
      setZoomMode('fit');
      setZoom(fitZoom);
    }
  }, [computeFitWidthZoom, computeFitZoom, zoom, zoomMode]);

  useEffect(() => {
    if (!doc || (zoomMode !== 'fit' && zoomMode !== 'fit-width')) return;
    const vp = viewportRef.current;
    if (!vp) return;

    const applyFit = () => {
      const next =
        zoomMode === 'fit-width'
          ? computeFitWidthZoom(doc.section.pageWidthPx, doc.section.pageHeightPx, layoutMode)
          : computeFitZoom(doc.section.pageWidthPx, doc.section.pageHeightPx, layoutMode);
      setZoom((prev) => (Math.abs(prev - next) >= 0.01 ? next : prev));
    };

    const rafId = requestAnimationFrame(applyFit);
    const ro = new ResizeObserver(applyFit);
    ro.observe(vp);
    return () => {
      cancelAnimationFrame(rafId);
      ro.disconnect();
    };
  }, [doc, zoomMode, layoutMode, computeFitZoom, computeFitWidthZoom]);

  const runPagination = useCallback(async (targetDoc: DocxPackage, overrideStart?: number) => {
    const res = await paginateDocument(targetDoc, overrideStart);
    setPages(res.pages);
    setHeadingPageMap(res.headingPageMap);
    return res;
  }, []);

  const persistChapterList = useCallback(
    async (list: BookChapterSummary[], overrideChapterId?: string, overrideDirty?: boolean) => {
      const records: PersistedChapter[] = [];
      for (const ch of list) {
        const buf = chapterBuffersRef.current.get(ch.id);
        if (!buf) continue;
        records.push({
          id: ch.id,
          fileName: ch.fileName,
          buffer: buf,
          fileHandle: ch.fileHandle,
          startPage: ch.startPage,
          pageCount: ch.pageCount,
          dirty: ch.id === overrideChapterId && overrideDirty !== undefined ? overrideDirty : ch.dirty,
        });
      }
      if (records.length > 0) {
        await savePersistedChapters(records);
      }
    },
    [],
  );

  const schedulePersistEdits = useCallback(() => {
    if (!hydratedRef.current || !docRef.current) return;
    if (persistTimerRef.current !== null) {
      window.clearTimeout(persistTimerRef.current);
    }
    persistTimerRef.current = window.setTimeout(async () => {
      persistTimerRef.current = null;
      const curDoc = docRef.current;
      const chId = activeChapterIdRef.current;
      if (!curDoc || !chId) return;
      try {
        const blob = await exportDocxBlob(curDoc);
        const buf = await blob.arrayBuffer();
        chapterBuffersRef.current.set(chId, buf);
        const updatedList = chaptersRef.current.map((c) => (c.id === chId ? { ...c, dirty: true } : c));
        chaptersRef.current = updatedList;
        await persistChapterList(updatedList, chId, true);
      } catch {
        // Ignore background snapshot errors
      }
    }, 350);
  }, [persistChapterList]);

  const loadSingleBuffer = useCallback(
    async (
      buffer: ArrayBuffer,
      fileName: string,
      fileHandle?: FileSystemFileHandle,
      chapterList?: BookChapterSummary[],
      selectedChapterId?: string,
      opts?: { targetPageNum?: number; initialDirty?: boolean; skipPersist?: boolean },
    ) => {
      setLoadingMsg(`Opening ${fileName}...`);
      try {
        const parsed = await parseDocxArrayBuffer(buffer, fileName, fileHandle);
        const res = await paginateDocument(parsed);

        if (docRef.current) {
          disposeDocxPackage(docRef.current);
        }

        const firstPg = res.pages[0]?.displayPageNum ?? parsed.section.startPage;
        const lastPg = res.pages[res.pages.length - 1]?.displayPageNum ?? firstPg;
        const landTarget =
          opts?.targetPageNum !== undefined
            ? Math.max(firstPg, Math.min(lastPg, opts.targetPageNum))
            : pendingChapterLandRef.current === 'last' && res.pages.length > 0
              ? lastPg
              : firstPg;
        pendingChapterLandRef.current = 'first';

        setDoc(parsed);
        setPages(res.pages);
        setHeadingPageMap(res.headingPageMap);
        setCurrentPageNum(landTarget);
        setIsDirty(Boolean(opts?.initialDirty));
        setUndoStack([]);
        setRedoStack([]);
        activeSnapshotRef.current = null;
        setActivePId(null);
        setFloatingPill(null);
        setDocVersion((v) => v + 1);

        let nextChapters: BookChapterSummary[];
        let resolvedId: string;
        if (chapterList && selectedChapterId) {
          resolvedId = selectedChapterId;
          nextChapters = chapterList.map((c) =>
            c.id === selectedChapterId
              ? {
                  ...c,
                  startPage: parsed.section.startPage,
                  pageCount: res.pages.length,
                  dirty: Boolean(opts?.initialDirty),
                }
              : c,
          );
        } else {
          resolvedId = parsed.id;
          nextChapters = [
            {
              id: resolvedId,
              fileName,
              fileHandle,
              startPage: parsed.section.startPage,
              pageCount: res.pages.length,
              dirty: Boolean(opts?.initialDirty),
            },
          ];
        }
        chapterBuffersRef.current.set(resolvedId, buffer);
        chaptersRef.current = nextChapters;
        activeChapterIdRef.current = resolvedId;
        setChapters(nextChapters);
        setActiveChapterId(resolvedId);

        if (!opts?.skipPersist) {
          void persistChapterList(nextChapters);
        }

        requestAnimationFrame(() => {
          if (viewportRef.current) {
            viewportRef.current.scrollTop = 0;
          }
        });
      } catch (err) {
        console.error(err);
        showToast(err instanceof Error ? err.message : 'Failed to open DOCX file', true);
      } finally {
        setLoadingMsg(null);
      }
    },
    [persistChapterList, showToast],
  );

  const ingestFileItems = useCallback(
    async (rawItems: Array<{ fileName: string; fileHandle?: FileSystemFileHandle; file: File }>) => {
      if (rawItems.length === 0) return;
      const sorted = naturalSortFiles(rawItems);
      setLoadingMsg(`Indexing ${sorted.length} chapter(s)...`);
      try {
        chapterBuffersRef.current.clear();
        const summaries: BookChapterSummary[] = [];
        let firstBuffer: ArrayBuffer | null = null;
        for (let i = 0; i < sorted.length; i++) {
          const item = sorted[i];
          const buf = await item.file.arrayBuffer();
          if (i === 0) firstBuffer = buf;
          const startPage = await readStartPageQuick(buf);
          const id = `ch-${i}-${item.fileName}`;
          chapterBuffersRef.current.set(id, buf);
          summaries.push({
            id,
            fileName: item.fileName,
            fileHandle: item.fileHandle,
            file: item.file,
            startPage,
            pageCount: null,
            dirty: false,
          });
        }
        if (firstBuffer) {
          setMode('edit');
          setTopbarHidden(true);
          setSidebarOpen(false);
          setSearchOpen(false);
          setZoomMode('fit');
          setFloatingPill(null);
          await loadSingleBuffer(
            firstBuffer,
            summaries[0].fileName,
            summaries[0].fileHandle,
            summaries,
            summaries[0].id,
          );
        }
      } finally {
        setLoadingMsg(null);
      }
    },
    [loadSingleBuffer],
  );

  const ingestItemsRef = useRef(ingestFileItems);
  ingestItemsRef.current = ingestFileItems;

  // Handle macOS Finder "Open With" / double-click launches via PWA File Handling API
  useEffect(() => {
    const win = window as unknown as { launchQueue?: LaunchQueueLike };
    if (!win.launchQueue?.setConsumer) return;
    win.launchQueue.setConsumer(async (launchParams) => {
      const handles = launchParams?.files;
      if (!handles || handles.length === 0) return;
      const items: Array<{ fileName: string; fileHandle?: FileSystemFileHandle; file: File }> = [];
      for (const handle of handles) {
        if (handle.kind !== 'file') continue;
        try {
          const file = await handle.getFile();
          if (file.name.toLowerCase().endsWith('.docx') && !file.name.startsWith('~$')) {
            items.push({ fileName: file.name, fileHandle: handle, file });
          }
        } catch {
          // Skip unreadable handle
        }
      }
      if (items.length > 0) {
        launchHandledRef.current = true;
        await ingestItemsRef.current(items);
      }
    });
  }, []);

  // Restore last opened document & reading state across page refreshes
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const [savedChapters, meta] = await Promise.all([
          loadPersistedChapters(),
          Promise.resolve(loadSessionMeta()),
        ]);
        if (cancelled || launchHandledRef.current || docRef.current) return;
        if (!savedChapters || savedChapters.length === 0) return;

        if (meta) {
          setLayoutMode(meta.layoutMode);
          setZoomMode(meta.zoomMode);
          if (meta.zoomMode === 'manual') {
            setZoom(meta.zoom);
          }
        }

        chapterBuffersRef.current.clear();
        const summaries: BookChapterSummary[] = savedChapters.map((ch) => {
          chapterBuffersRef.current.set(ch.id, ch.buffer);
          return {
            id: ch.id,
            fileName: ch.fileName,
            fileHandle: ch.fileHandle,
            file: new File([ch.buffer], ch.fileName, {
              type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            }),
            startPage: ch.startPage,
            pageCount: ch.pageCount,
            dirty: ch.dirty,
          };
        });
        const targetCh = summaries.find((c) => c.id === meta?.activeChapterId) || summaries[0];
        const targetBuf = chapterBuffersRef.current.get(targetCh.id);
        if (targetBuf && !cancelled) {
          await loadSingleBuffer(targetBuf, targetCh.fileName, targetCh.fileHandle, summaries, targetCh.id, {
            targetPageNum: meta?.currentPageNum,
            initialDirty: targetCh.dirty,
            skipPersist: true,
          });
        }
      } finally {
        hydratedRef.current = true;
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [loadSingleBuffer]);

  // Keep UI session metadata synced for instant reload restoration
  useEffect(() => {
    if (!hydratedRef.current || !doc || !activeChapterId) return;
    saveSessionMeta({
      activeChapterId,
      currentPageNum,
      layoutMode,
      mode,
      zoomMode,
      zoom,
      topbarHidden,
    });
  }, [doc, activeChapterId, currentPageNum, layoutMode, mode, zoomMode, zoom, topbarHidden]);

  // Persist structural edits whenever docVersion updates while dirty
  useEffect(() => {
    if (!hydratedRef.current || !doc || !isDirty) return;
    schedulePersistEdits();
  }, [doc, docVersion, isDirty, schedulePersistEdits]);

  // Capture browser PWA install prompt
  useEffect(() => {
    const onBeforeInstall = (e: Event) => {
      e.preventDefault();
      setInstallPrompt(e as BeforeInstallPromptEvent);
    };
    const onInstalled = () => {
      setInstallPrompt(null);
      showToast('Installed! Now select "DOCX Reader & Editor" in Finder → Get Info → Open with.');
    };
    window.addEventListener('beforeinstallprompt', onBeforeInstall);
    window.addEventListener('appinstalled', onInstalled);
    return () => {
      window.removeEventListener('beforeinstallprompt', onBeforeInstall);
      window.removeEventListener('appinstalled', onInstalled);
    };
  }, [showToast]);

  const handleInstallApp = useCallback(async () => {
    if (!installPrompt) return;
    await installPrompt.prompt();
    const res = await installPrompt.userChoice;
    if (res.outcome === 'accepted') {
      setInstallPrompt(null);
    }
  }, [installPrompt]);

  const handleOpenFile = useCallback(async () => {
    if (hasFileSystemPicker()) {
      try {
        const picked = await pickSingleOrMultipleDocx();
        await ingestFileItems(picked);
      } catch (err) {
        if ((err as DOMException)?.name !== 'AbortError') {
          showToast('Could not open file', true);
        }
      }
    } else {
      fileInputRef.current?.click();
    }
  }, [ingestFileItems, showToast]);

  const handleOpenFolder = useCallback(async () => {
    try {
      const folder = await pickBookDirectory();
      if (!folder || folder.entries.length === 0) {
        showToast('No .docx files found in that folder', true);
        return;
      }
      await ingestFileItems(folder.entries);
      showToast(`Loaded ${folder.entries.length} chapters from "${folder.folderName}"`);
    } catch (err) {
      if ((err as DOMException)?.name !== 'AbortError') {
        showToast('Could not open folder', true);
      }
    }
  }, [ingestFileItems, showToast]);

  const handleSelectChapter = useCallback(
    async (chapterId: string) => {
      if (chapterId === activeChapterId) return;
      if (isDirty) {
        const ok = window.confirm('You have unsaved edits in the current chapter. Switch anyway?');
        if (!ok) return;
      }
      const ch = chapters.find((c) => c.id === chapterId);
      if (!ch) return;
      try {
        let buf: ArrayBuffer;
        try {
          buf = await readChapterBuffer(ch);
        } catch {
          const cached = chapterBuffersRef.current.get(ch.id);
          if (!cached) throw new Error('Failed to load chapter');
          buf = cached;
        }
        await loadSingleBuffer(buf, ch.fileName, ch.fileHandle, chapters, ch.id);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Failed to load chapter', true);
      }
    },
    [activeChapterId, chapters, isDirty, loadSingleBuffer, showToast],
  );

  // Sync continuous page numbers across every chapter in Book Folder
  const handleSyncBookPages = useCallback(async () => {
    if (chapters.length === 0 || isSyncingBook) return;
    setIsSyncingBook(true);
    setSyncProgressText('Starting...');

    try {
      let cursor = 1;
      const updatedSummaries: BookChapterSummary[] = [];
      let fallbackZip: JSZip | null = null;
      let savedInPlaceCount = 0;

      for (let i = 0; i < chapters.length; i++) {
        const ch = chapters[i];
        setSyncProgressText(`${i + 1}/${chapters.length}`);

        const isCurrent = docRef.current && ch.id === activeChapterId;
        let targetDoc: DocxPackage;
        let shouldDispose = false;

        if (isCurrent && docRef.current) {
          targetDoc = docRef.current;
        } else {
          let buf: ArrayBuffer;
          try {
            buf = await readChapterBuffer(ch);
          } catch {
            const cached = chapterBuffersRef.current.get(ch.id);
            if (!cached) throw new Error(`Failed to read chapter ${ch.fileName}`);
            buf = cached;
          }
          targetDoc = await parseDocxArrayBuffer(buf, ch.fileName, ch.fileHandle);
          shouldDispose = true;
        }

        const res = await paginateDocument(targetDoc, cursor);
        const pageCount = res.pages.length;
        setStartPageNumber(targetDoc, cursor);
        const blob = await exportDocxBlob(targetDoc);
        chapterBuffersRef.current.set(ch.id, await blob.arrayBuffer());

        if (ch.fileHandle) {
          try {
            await writeBlobToHandle(ch.fileHandle, blob);
            savedInPlaceCount++;
          } catch {
            if (!fallbackZip) fallbackZip = new JSZip();
            fallbackZip.file(ch.fileName, blob);
          }
        } else {
          if (!fallbackZip) fallbackZip = new JSZip();
          fallbackZip.file(ch.fileName, blob);
        }

        updatedSummaries.push({
          ...ch,
          startPage: cursor,
          pageCount,
          dirty: false,
        });

        if (isCurrent) {
          setPages(res.pages);
          setHeadingPageMap(res.headingPageMap);
          setCurrentPageNum(res.pages[0]?.displayPageNum ?? cursor);
          setDocVersion((v) => v + 1);
          setIsDirty(false);
        } else if (shouldDispose) {
          disposeDocxPackage(targetDoc);
        }

        cursor += pageCount;
      }

      setChapters(updatedSummaries);
      void persistChapterList(updatedSummaries);

      if (fallbackZip) {
        const zipBlob = await fallbackZip.generateAsync({ type: 'blob' });
        downloadBlob(zipBlob, 'Book_Continuous_Page_Numbers.zip');
        showToast(`Synced ${updatedSummaries.length} chapters (1–${cursor - 1}). Downloaded ZIP!`);
      } else {
        showToast(`Synced & saved ${savedInPlaceCount} chapters continuously (Pages 1–${cursor - 1})!`);
      }
    } catch (err) {
      console.error(err);
      showToast(err instanceof Error ? err.message : 'Failed to sync book page numbers', true);
    } finally {
      setIsSyncingBook(false);
      setSyncProgressText('');
    }
  }, [activeChapterId, chapters, isSyncingBook, showToast]);

  const handleSave = useCallback(async () => {
    if (!doc) return;
    if (persistTimerRef.current !== null) {
      window.clearTimeout(persistTimerRef.current);
      persistTimerRef.current = null;
    }
    setLoadingMsg('Saving .docx...');
    try {
      const blob = await exportDocxBlob(doc);
      const markSaved = async () => {
        const chId = activeChapterIdRef.current;
        if (!chId) return;
        const buf = await blob.arrayBuffer();
        chapterBuffersRef.current.set(chId, buf);
        const nextList = chaptersRef.current.map((c) => (c.id === chId ? { ...c, dirty: false } : c));
        setChapters(nextList);
        await persistChapterList(nextList, chId, false);
      };

      if (doc.fileHandle) {
        try {
          await writeBlobToHandle(doc.fileHandle, blob);
          setIsDirty(false);
          await markSaved();
          showToast(`Saved "${doc.fileName}" in place`);
          return;
        } catch {
          // Fallback to download if write permission wasn't granted
        }
      }
      downloadBlob(blob, doc.fileName);
      setIsDirty(false);
      await markSaved();
      showToast(`Exported "${doc.fileName}"`);
    } catch (err) {
      console.error(err);
      showToast(err instanceof Error ? err.message : 'Failed to save DOCX', true);
    } finally {
      setLoadingMsg(null);
    }
  }, [doc, persistChapterList, showToast]);

  const handleExportPdfDirect = useCallback(async () => {
    const curDoc = docRef.current;
    if (!curDoc || isExportingPdf) return;
    setIsExportingPdf(true);
    setLoadingMsg('Preparing PDF...');
    try {
      const res = await exportPdfDirect(curDoc, (cur, total) => {
        setLoadingMsg(`Exporting PDF (Page ${cur}/${total})...`);
      });
      setPages(res.pagination.pages);
      setHeadingPageMap(res.pagination.headingPageMap);
      downloadBlob(res.blob, res.fileName);
      showToast(`Exported "${res.fileName}" (${res.pageCount} ${res.pageCount === 1 ? 'page' : 'pages'})`);
    } catch (err) {
      console.error(err);
      showToast(err instanceof Error ? err.message : 'Failed to export PDF', true);
    } finally {
      setIsExportingPdf(false);
      setLoadingMsg(null);
    }
  }, [isExportingPdf, showToast]);

  const handleExportPdfVector = useCallback(async () => {
    const curDoc = docRef.current;
    if (!curDoc) return;
    setLoadingMsg('Preparing Vector PDF...');
    try {
      const pagination = await exportPdfVector(curDoc, () => {
        setLoadingMsg(null);
      });
      setPages(pagination.pages);
      setHeadingPageMap(pagination.headingPageMap);
    } catch (err) {
      console.error(err);
      showToast(err instanceof Error ? err.message : 'Failed to prepare Vector PDF', true);
    } finally {
      setLoadingMsg(null);
    }
  }, [showToast]);

  const handleCloseDoc = useCallback(async () => {
    if (isDirty) {
      const ok = window.confirm('You have unsaved changes not yet exported to .docx. Close this document?');
      if (!ok) return;
    }
    cleanupActivePrint();
    if (persistTimerRef.current !== null) {
      window.clearTimeout(persistTimerRef.current);
      persistTimerRef.current = null;
    }
    if (docRef.current) {
      disposeDocxPackage(docRef.current);
      docRef.current = null;
    }
    chapterBuffersRef.current.clear();
    chaptersRef.current = [];
    activeChapterIdRef.current = null;
    setDoc(null);
    setPages([]);
    setHeadingPageMap(new Map());
    setChapters([]);
    setActiveChapterId(null);
    setIsDirty(false);
    setTopbarHidden(true);
    setSidebarOpen(false);
    setMode('edit');
    setZoomMode('fit');
    setSearchOpen(false);
    setFloatingPill(null);
    setUndoStack([]);
    setRedoStack([]);
    activeSnapshotRef.current = null;
    setActivePId(null);
    await clearPersistedSession();
  }, [isDirty]);

  const handleJumpToPage = useCallback(
    (displayPage: number) => {
      if (!viewportRef.current || pages.length === 0) return;
      const minP = pages[0].displayPageNum;
      const maxP = pages[pages.length - 1].displayPageNum;
      const clamped = Math.max(minP, Math.min(maxP, displayPage));
      setCurrentPageNum(clamped);
      setFloatingPill(null);
      if (layoutMode === 'book') {
        viewportRef.current.scrollTo({ top: 0 });
      } else {
        const el = viewportRef.current.querySelector(`.docx-page-slot[data-page-num="${clamped}"]`) as HTMLElement | null;
        if (el) {
          el.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      }
    },
    [layoutMode, pages],
  );

  const activeChIdx = useMemo(
    () => chapters.findIndex((c) => c.id === activeChapterId),
    [chapters, activeChapterId],
  );
  const minDocPage = pages[0]?.displayPageNum ?? doc?.section.startPage ?? 1;
  const maxDocPage = pages[pages.length - 1]?.displayPageNum ?? minDocPage;

  const canPrevPage = currentPageNum > minDocPage || (!isDirty && activeChIdx > 0);
  const canNextPage =
    currentPageNum < maxDocPage || (!isDirty && activeChIdx >= 0 && activeChIdx < chapters.length - 1);

  const handlePrevPage = useCallback(() => {
    if (!doc || pages.length === 0) return;
    if (currentPageNum > minDocPage) {
      handleJumpToPage(currentPageNum - 1);
    } else if (!isDirty && activeChIdx > 0) {
      pendingChapterLandRef.current = 'last';
      handleSelectChapter(chapters[activeChIdx - 1].id);
    }
  }, [activeChIdx, chapters, currentPageNum, doc, handleJumpToPage, handleSelectChapter, isDirty, minDocPage, pages.length]);

  const handleNextPage = useCallback(() => {
    if (!doc || pages.length === 0) return;
    if (currentPageNum < maxDocPage) {
      handleJumpToPage(currentPageNum + 1);
    } else if (!isDirty && activeChIdx >= 0 && activeChIdx < chapters.length - 1) {
      pendingChapterLandRef.current = 'first';
      handleSelectChapter(chapters[activeChIdx + 1].id);
    }
  }, [activeChIdx, chapters, currentPageNum, doc, handleJumpToPage, handleSelectChapter, isDirty, maxDocPage, pages.length]);

  const handleJumpToHeading = useCallback(
    (pId: string, pageNum?: number) => {
      if (!viewportRef.current) return;
      const targetEl = viewportRef.current.querySelector(`[data-pid="${pId}"]`) as HTMLElement | null;
      const slotEl = targetEl?.closest('.docx-page-slot') as HTMLElement | null;
      const resolvedPage = pageNum ?? (slotEl ? parseInt(slotEl.dataset.pageNum || '', 10) : undefined);

      if (layoutMode === 'book' && resolvedPage !== undefined && Number.isFinite(resolvedPage)) {
        setCurrentPageNum(resolvedPage);
        requestAnimationFrame(() => {
          const el = viewportRef.current?.querySelector(`[data-pid="${pId}"]`) as HTMLElement | null;
          el?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        });
      } else if (targetEl) {
        targetEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
        if (resolvedPage !== undefined) setCurrentPageNum(resolvedPage);
      } else if (resolvedPage !== undefined) {
        handleJumpToPage(resolvedPage);
      }
    },
    [handleJumpToPage, layoutMode],
  );

  // Editing + Undo/Redo handlers
  const syncToolbarStateForParagraph = useCallback((pId: string, el?: HTMLElement | null) => {
    if (!docRef.current) return;
    const model = docRef.current.paragraphModels.get(pId);
    if (!model) return;
    const st = model.styleId;
    if (st === 'Title' || st === 'Heading1' || st === 'Heading2' || st === 'Heading3') {
      setActiveStyle(st);
    } else {
      setActiveStyle('Normal');
    }
    const al = model.cssStyle.textAlign;
    if (al === 'center' || al === 'right' || al === 'justify' || al === 'left') {
      setActiveAlign(al);
    } else {
      setActiveAlign('left');
    }
    if (el) {
      const cs = getComputedStyle(el);
      const px = parseFloat(cs.fontSize);
      if (Number.isFinite(px) && px > 0) {
        setActiveFontSize(Math.round(((px * 72) / 96) * 2) / 2);
      }
      const primary = cs.fontFamily?.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
      if (primary) setActiveFont(primary);
    }
  }, []);

  const handleFocusParagraph = useCallback(
    (pId: string, el: HTMLElement) => {
      setActivePId(pId);
      syncToolbarStateForParagraph(pId, el);
    },
    [syncToolbarStateForParagraph],
  );

  const handleBeginParagraphSnapshot = useCallback((pId: string) => {
    if (!docRef.current) return;
    if (activeSnapshotRef.current?.pId !== pId) {
      activeSnapshotRef.current = captureParagraphSnapshot(docRef.current, pId);
    }
  }, []);

  const commitUndoPair = useCallback((before: ParagraphSnapshot | null, pId: string) => {
    if (!docRef.current || !before) return;
    const after = captureParagraphSnapshot(docRef.current, pId);
    if (!after || after.html === before.html) return;
    setUndoStack((prev) => [...prev.slice(-49), { before, after }]);
    setRedoStack([]);
    activeSnapshotRef.current = after;
  }, []);

  const handleInputParagraph = useCallback(
    (pId: string, el: HTMLElement) => {
      if (!docRef.current) return;
      const before = activeSnapshotRef.current?.pId === pId ? activeSnapshotRef.current : captureParagraphSnapshot(docRef.current, pId);
      patchParagraphElement(docRef.current, pId, el);
      setIsDirty(true);
      commitUndoPair(before, pId);
      schedulePersistEdits();
    },
    [commitUndoPair, schedulePersistEdits],
  );

  const handleToggleCheckbox = useCallback(
    (pId: string, cbIdx: number) => {
      if (!docRef.current) return;
      const model = docRef.current.paragraphModels.get(pId);
      if (!model) return;
      const before = captureParagraphSnapshot(docRef.current, pId);
      const next = toggleCheckboxHtml(model.html, cbIdx);
      const tmp = document.createElement('div');
      tmp.innerHTML = next.html;
      patchParagraphElement(docRef.current, pId, tmp);
      commitUndoPair(before, pId);
      setIsDirty(true);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair],
  );

  const handleUndo = useCallback(() => {
    if (!docRef.current || undoStack.length === 0) return;
    const entry = undoStack[undoStack.length - 1];
    restoreParagraphSnapshot(docRef.current, entry.before);
    setUndoStack((prev) => prev.slice(0, -1));
    setRedoStack((prev) => [...prev, entry]);
    activeSnapshotRef.current = entry.before;
    setIsDirty(true);
    setDocVersion((v) => v + 1);
  }, [undoStack]);

  const handleRedo = useCallback(() => {
    if (!docRef.current || redoStack.length === 0) return;
    const entry = redoStack[redoStack.length - 1];
    restoreParagraphSnapshot(docRef.current, entry.after);
    setRedoStack((prev) => prev.slice(0, -1));
    setUndoStack((prev) => [...prev, entry]);
    activeSnapshotRef.current = entry.after;
    setIsDirty(true);
    setDocVersion((v) => v + 1);
  }, [redoStack]);

  const findEnclosingParagraph = (node: Node | null): HTMLElement | null => {
    let cur: Node | null = node;
    while (cur) {
      if (cur.nodeType === Node.ELEMENT_NODE && (cur as HTMLElement).hasAttribute('data-pid')) {
        return cur as HTMLElement;
      }
      cur = cur.parentNode;
    }
    return null;
  };

  const handleExecFormat = useCallback(
    (cmd: 'bold' | 'italic' | 'underline') => {
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const pEl = findEnclosingParagraph(sel.anchorNode);
      if (!pEl || !docRef.current) return;
      const pId = pEl.getAttribute('data-pid')!;
      const before = captureParagraphSnapshot(docRef.current, pId);
      document.execCommand('styleWithCSS', false, 'true');
      document.execCommand(cmd, false);
      patchParagraphElement(docRef.current, pId, pEl);
      commitUndoPair(before, pId);
      setIsDirty(true);
      schedulePersistEdits();
    },
    [commitUndoPair, schedulePersistEdits],
  );

  const handleTextColor = useCallback(
    (hex: string) => {
      setActiveTextColor(hex);
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0) return;
      const pEl = findEnclosingParagraph(sel.anchorNode);
      if (!pEl || !docRef.current) return;
      const pId = pEl.getAttribute('data-pid')!;
      const before = captureParagraphSnapshot(docRef.current, pId);
      document.execCommand('styleWithCSS', false, 'true');
      document.execCommand('foreColor', false, hex);
      patchParagraphElement(docRef.current, pId, pEl);
      commitUndoPair(before, pId);
      setIsDirty(true);
      schedulePersistEdits();
    },
    [commitUndoPair, schedulePersistEdits],
  );

  const wrapRangeWithHighlight = useCallback(
    (range: Range, pEl: HTMLElement, hlName: string, hex: string, syncDomVersion: boolean) => {
      if (!docRef.current || range.collapsed) return;
      const pId = pEl.getAttribute('data-pid');
      if (!pId) return;
      const before = captureParagraphSnapshot(docRef.current, pId);

      if (hlName === 'none') {
        // Unwrap any highlight marks overlapping the selection inside pEl
        const marks = Array.from(pEl.querySelectorAll('mark.docx-hl'));
        for (const m of marks) {
          if (range.intersectsNode(m)) {
            const parent = m.parentNode;
            if (!parent) continue;
            while (m.firstChild) parent.insertBefore(m.firstChild, m);
            parent.removeChild(m);
          }
        }
      } else {
        const mark = document.createElement('mark');
        mark.className = 'docx-hl';
        mark.setAttribute('data-hl', hlName);
        mark.style.backgroundColor = hex;
        try {
          const frag = range.extractContents();
          // Flatten nested mark.docx-hl inside extracted fragment
          frag.querySelectorAll('mark.docx-hl').forEach((inner) => {
            const par = inner.parentNode;
            if (!par) return;
            while (inner.firstChild) par.insertBefore(inner.firstChild, inner);
            par.removeChild(inner);
          });
          mark.appendChild(frag);
          range.insertNode(mark);
        } catch {
          return;
        }
      }

      window.getSelection()?.removeAllRanges();
      patchParagraphElement(docRef.current, pId, pEl);
      commitUndoPair(before, pId);
      setIsDirty(true);
      schedulePersistEdits();
      if (syncDomVersion) {
        setDocVersion((v) => v + 1);
      }
    },
    [commitUndoPair, schedulePersistEdits],
  );

  const resolveTargetParagraphId = useCallback((): string | null => {
    const sel = window.getSelection();
    const selP = sel && sel.rangeCount > 0 ? findEnclosingParagraph(sel.anchorNode) : null;
    if (selP) {
      const id = selP.getAttribute('data-pid');
      if (id) return id;
    }
    if (activePId && docRef.current?.paragraphNodes.has(activePId)) return activePId;
    const curPageObj = pages.find((p) => p.displayPageNum === currentPageNum) || pages[0];
    const firstPara = curPageObj?.slices.find((s) => s.kind === 'paragraph');
    if (firstPara && firstPara.kind === 'paragraph') return firstPara.block.pId;
    const anyPara = docRef.current?.bodyBlocks.find((b) => b.kind === 'paragraph');
    return anyPara && anyPara.kind === 'paragraph' ? anyPara.pId : null;
  }, [activePId, currentPageNum, pages]);

  const handleHighlight = useCallback(
    (hlName: string, hex: string) => {
      if (hex) setActiveHighlightColor(hex);
      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0 || sel.isCollapsed) {
        showToast('Select some text first to highlight', false);
        return;
      }
      const range = sel.getRangeAt(0);
      const startP = findEnclosingParagraph(range.startContainer);
      const endP = findEnclosingParagraph(range.endContainer);
      if (!startP || startP !== endP) {
        showToast('Highlight text within a single paragraph', false);
        return;
      }
      wrapRangeWithHighlight(range, startP, hlName, hex, false);
    },
    [showToast, wrapRangeWithHighlight],
  );

  const handleSelectionMouseUp = useCallback(() => {
    if (mode !== 'view') {
      setFloatingPill(null);
      return;
    }
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) {
      setFloatingPill(null);
      return;
    }
    const range = sel.getRangeAt(0);
    const startP = findEnclosingParagraph(range.startContainer);
    const endP = findEnclosingParagraph(range.endContainer);
    if (!startP || startP !== endP || range.toString().trim().length === 0) {
      setFloatingPill(null);
      return;
    }
    const pId = startP.getAttribute('data-pid');
    if (!pId) return;
    const rect = range.getBoundingClientRect();
    setFloatingPill({
      x: Math.max(110, Math.min(window.innerWidth - 110, rect.left + rect.width / 2)),
      y: Math.max(66, rect.top - 8),
      range: range.cloneRange(),
      pId,
    });
  }, [mode]);

  const wrapOrApplyInlineCss = useCallback(
    (prop: 'fontFamily' | 'fontSize', cssVal: string) => {
      if (!docRef.current) return;
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
        const range = sel.getRangeAt(0);
        const startP = findEnclosingParagraph(range.startContainer);
        const endP = findEnclosingParagraph(range.endContainer);
        if (startP && startP === endP) {
          const pId = startP.getAttribute('data-pid');
          if (!pId) return;
          const before = captureParagraphSnapshot(docRef.current, pId);
          const span = document.createElement('span');
          span.style[prop] = cssVal;
          try {
            span.appendChild(range.extractContents());
            range.insertNode(span);
            sel.removeAllRanges();
            patchParagraphElement(docRef.current, pId, startP);
            commitUndoPair(before, pId);
            setIsDirty(true);
            schedulePersistEdits();
            return;
          } catch {
            // Fall through to whole-paragraph update
          }
        }
      }

      const targetId = resolveTargetParagraphId();
      if (!targetId) return;
      const model = docRef.current.paragraphModels.get(targetId);
      const pDom = viewportRef.current?.querySelector(`[data-pid="${targetId}"]`) as HTMLElement | null;
      if (!model) return;
      const before = captureParagraphSnapshot(docRef.current, targetId);
      const tmp = document.createElement('div');
      tmp.innerHTML = model.html;
      tmp.querySelectorAll('span[style]').forEach((sp) => {
        (sp as HTMLElement).style[prop] = '';
      });
      const wrap = document.createElement('span');
      wrap.style[prop] = cssVal;
      while (tmp.firstChild) wrap.appendChild(tmp.firstChild);
      tmp.appendChild(wrap);
      model.cssStyle = { ...model.cssStyle, [prop]: cssVal };
      patchParagraphElement(docRef.current, targetId, tmp);
      if (pDom) pDom.style[prop] = cssVal;
      commitUndoPair(before, targetId);
      setIsDirty(true);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair, resolveTargetParagraphId, schedulePersistEdits],
  );

  const handleStyleChange = useCallback(
    async (styleKind: TextStyleKind) => {
      const pId = resolveTargetParagraphId();
      if (!pId || !docRef.current) return;
      const before = captureParagraphSnapshot(docRef.current, pId);
      applyParagraphStyle(docRef.current, pId, styleKind);
      setActiveStyle(styleKind);
      commitUndoPair(before, pId);
      setIsDirty(true);
      await runPagination(docRef.current);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair, resolveTargetParagraphId, runPagination],
  );

  const handleFontFamilyChange = useCallback(
    (font: string) => {
      setActiveFont(font);
      wrapOrApplyInlineCss('fontFamily', `'${font}', 'Inter', 'Hind Siliguri', sans-serif`);
    },
    [wrapOrApplyInlineCss],
  );

  const handleFontSizeChange = useCallback(
    async (pt: number) => {
      setActiveFontSize(pt);
      wrapOrApplyInlineCss('fontSize', `${pt}pt`);
      if (docRef.current) {
        await runPagination(docRef.current);
        setDocVersion((v) => v + 1);
      }
    },
    [runPagination, wrapOrApplyInlineCss],
  );

  const handleAlignChange = useCallback(
    (align: 'left' | 'center' | 'right' | 'justify') => {
      const pId = resolveTargetParagraphId();
      if (!pId || !docRef.current) return;
      const before = captureParagraphSnapshot(docRef.current, pId);
      applyParagraphAlign(docRef.current, pId, align);
      setActiveAlign(align);
      commitUndoPair(before, pId);
      setIsDirty(true);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair, resolveTargetParagraphId, schedulePersistEdits],
  );

  const handleLineSpacingChange = useCallback(
    async (lineMult: number) => {
      const pId = resolveTargetParagraphId();
      if (!pId || !docRef.current) return;
      const before = captureParagraphSnapshot(docRef.current, pId);
      applyParagraphLineSpacing(docRef.current, pId, lineMult);
      commitUndoPair(before, pId);
      setIsDirty(true);
      await runPagination(docRef.current);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair, resolveTargetParagraphId, runPagination],
  );

  const handleToggleList = useCallback(
    async (listType: 'checklist' | 'bullet' | 'number') => {
      const pId = resolveTargetParagraphId();
      if (!pId || !docRef.current) return;
      const before = captureParagraphSnapshot(docRef.current, pId);
      toggleParagraphList(docRef.current, pId, listType);
      commitUndoPair(before, pId);
      setIsDirty(true);
      await runPagination(docRef.current);
      setDocVersion((v) => v + 1);
    },
    [commitUndoPair, resolveTargetParagraphId, runPagination],
  );

  const handleClearFormatting = useCallback(async () => {
    const pId = resolveTargetParagraphId();
    if (!pId || !docRef.current) return;
    const pDom = viewportRef.current?.querySelector(`[data-pid="${pId}"]`) as HTMLElement | null;
    if (!pDom) return;
    const sel = window.getSelection();
    const range = sel && sel.rangeCount > 0 ? sel.getRangeAt(0) : null;
    const before = captureParagraphSnapshot(docRef.current, pId);
    clearParagraphOrSelectionFormatting(docRef.current, pId, pDom, range);
    commitUndoPair(before, pId);
    setIsDirty(true);
    await runPagination(docRef.current);
    setDocVersion((v) => v + 1);
  }, [commitUndoPair, resolveTargetParagraphId, runPagination]);

  const handleInsertImage = useCallback(
    async (file: File) => {
      if (!docRef.current) return;
      const anchor = resolveTargetParagraphId();
      setLoadingMsg('Inserting image...');
      try {
        const newPId = await insertImageIntoDoc(docRef.current, anchor, file);
        if (newPId) {
          setIsDirty(true);
          const res = await runPagination(docRef.current);
          setDocVersion((v) => v + 1);
          setChapters((prev) =>
            prev.map((c) => (c.id === activeChapterId ? { ...c, pageCount: res.pages.length, dirty: true } : c)),
          );
          showToast(`Inserted "${file.name}"`);
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Failed to insert image', true);
      } finally {
        setLoadingMsg(null);
      }
    },
    [activeChapterId, resolveTargetParagraphId, runPagination, showToast],
  );

  // Search implementation using CSS Custom Highlight API (non-destructive)
  useEffect(() => {
    const clearCssHighlights = () => {
      const cssAny = (window as unknown as { CSS?: { highlights?: Map<string, unknown> } }).CSS;
      if (cssAny?.highlights) {
        cssAny.highlights.delete('search-results');
        cssAny.highlights.delete('search-active');
      }
    };

    if (!searchOpen || !searchQuery.trim() || !viewportRef.current) {
      clearCssHighlights();
      setSearchRanges([]);
      setSearchIdx(0);
      return;
    }

    const q = searchQuery.trim().toLowerCase();
    const walker = document.createTreeWalker(viewportRef.current, NodeFilter.SHOW_TEXT);
    const matches: Range[] = [];
    let node: Node | null;
    while ((node = walker.nextNode())) {
      const parentEl = node.parentElement;
      if (!parentEl || parentEl.closest('.docx-page-header, .docx-page-footer')) continue;
      const val = (node.nodeValue || '').toLowerCase();
      let pos = 0;
      while ((pos = val.indexOf(q, pos)) !== -1) {
        const r = document.createRange();
        r.setStart(node, pos);
        r.setEnd(node, pos + q.length);
        matches.push(r);
        pos += q.length;
        if (matches.length >= 400) break;
      }
      if (matches.length >= 400) break;
    }

    setSearchRanges(matches);
    setSearchIdx(0);

    const cssAny = (window as unknown as { CSS?: { highlights?: Map<string, unknown> } }).CSS;
    const HighlightCtor = (window as unknown as { Highlight?: new (...ranges: Range[]) => unknown }).Highlight;
    if (cssAny?.highlights && HighlightCtor) {
      clearCssHighlights();
      if (matches.length > 0) {
        cssAny.highlights.set('search-results', new HighlightCtor(...matches));
        cssAny.highlights.set('search-active', new HighlightCtor(matches[0]));
      }
    }
    if (matches[0]) {
      const pEl = findEnclosingParagraph(matches[0].startContainer) || matches[0].startContainer.parentElement;
      const slot = pEl?.closest('.docx-page-slot') as HTMLElement | null;
      const targetPg = slot ? parseInt(slot.dataset.pageNum || '', 10) : NaN;
      if (layoutMode === 'book' && Number.isFinite(targetPg)) {
        setCurrentPageNum(targetPg);
        requestAnimationFrame(() => pEl?.scrollIntoView({ behavior: 'smooth', block: 'center' }));
      } else {
        pEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    }
  }, [searchOpen, searchQuery, pages, docVersion, layoutMode]);

  const jumpSearchMatch = useCallback(
    (nextIdx: number) => {
      if (searchRanges.length === 0) return;
      const wrapped = (nextIdx + searchRanges.length) % searchRanges.length;
      setSearchIdx(wrapped);
      const r = searchRanges[wrapped];
      const cssAny = (window as unknown as { CSS?: { highlights?: Map<string, unknown> } }).CSS;
      const HighlightCtor = (window as unknown as { Highlight?: new (...ranges: Range[]) => unknown }).Highlight;
      if (cssAny?.highlights && HighlightCtor) {
        cssAny.highlights.set('search-active', new HighlightCtor(r));
      }
      const pEl = findEnclosingParagraph(r.startContainer) || r.startContainer.parentElement;
      const slot = pEl?.closest('.docx-page-slot') as HTMLElement | null;
      const targetPg = slot ? parseInt(slot.dataset.pageNum || '', 10) : NaN;
      if (layoutMode === 'book' && Number.isFinite(targetPg)) {
        setCurrentPageNum(targetPg);
        requestAnimationFrame(() => pEl?.scrollIntoView({ behavior: 'smooth', block: 'center' }));
      } else {
        pEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    },
    [layoutMode, searchRanges],
  );

  // Global keyboard shortcuts (Ctrl/Cmd+S/F/Z, DOCX-only Cmd +/-/0 zoom, Hide/Show bar, Book arrows)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const mod = e.metaKey || e.ctrlKey;
      if (mod && docRef.current) {
        if (e.key === '+' || e.key === '=' || e.code === 'Equal' || e.code === 'NumpadAdd') {
          e.preventDefault();
          setZoomMode('manual');
          setZoom((prev) => Number(Math.min(2.5, prev + 0.1).toFixed(2)));
          return;
        }
        if (e.key === '-' || e.key === '_' || e.code === 'Minus' || e.code === 'NumpadSubtract') {
          e.preventDefault();
          setZoomMode('manual');
          setZoom((prev) => Number(Math.max(0.35, prev - 0.1).toFixed(2)));
          return;
        }
        if (e.key === '0' || e.code === 'Digit0' || e.code === 'Numpad0') {
          e.preventDefault();
          handleToggleFitZoom();
          return;
        }
      }
      if (mod && e.key.toLowerCase() === 's') {
        e.preventDefault();
        if (docRef.current) handleSave();
      } else if (mod && e.key.toLowerCase() === 'p') {
        if (docRef.current) {
          e.preventDefault();
          handleExportPdfVector();
        }
      } else if (mod && e.key.toLowerCase() === 'f') {
        if (docRef.current) {
          e.preventDefault();
          setSearchOpen(true);
        }
      } else if (mod && e.key.toLowerCase() === 'z' && mode === 'edit') {
        if (e.shiftKey) {
          e.preventDefault();
          handleRedo();
        } else {
          e.preventDefault();
          handleUndo();
        }
      } else if (docRef.current && !mod && !e.altKey) {
        const target = e.target as HTMLElement | null;
        const insideEditable =
          Boolean(target?.isContentEditable) ||
          ['INPUT', 'TEXTAREA', 'SELECT'].includes(target?.tagName || '');
        if (insideEditable) {
          if (e.key === 'Escape' && target?.isContentEditable) {
            e.preventDefault();
            target.blur();
          }
        } else {
          if (e.key === 'Escape' && topbarHidden) {
            e.preventDefault();
            setTopbarHidden(false);
          } else if (e.key.toLowerCase() === 'h') {
            e.preventDefault();
            handleToggleTopbar();
          } else if (layoutMode === 'book') {
            if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
              e.preventDefault();
              handlePrevPage();
            } else if (e.key === 'ArrowRight' || e.key === 'PageDown') {
              e.preventDefault();
              handleNextPage();
            }
          }
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleExportPdfVector, handleNextPage, handlePrevPage, handleRedo, handleSave, handleToggleFitZoom, handleToggleTopbar, handleUndo, layoutMode, mode, topbarHidden]);

  // Intercept trackpad pinch-to-zoom / Ctrl+wheel so only the DOCX page zooms
  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      if (!docRef.current) return;
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        const delta = -e.deltaY;
        const step = Math.abs(delta) < 25 ? delta * 0.008 : delta > 0 ? 0.1 : -0.1;
        setZoomMode('manual');
        setZoom((prev) => Number(Math.min(2.5, Math.max(0.35, prev + step)).toFixed(2)));
      }
    };
    window.addEventListener('wheel', onWheel, { passive: false });
    return () => window.removeEventListener('wheel', onWheel);
  }, []);

  // Keep dynamic @page print dimensions synced with the active document
  useEffect(() => {
    syncPrintPageSizeRule(doc);
  }, [doc]);

  // Cleanup ObjectURLs, print state & timers on unmount
  useEffect(() => {
    return () => {
      cleanupActivePrint();
      syncPrintPageSizeRule(null);
      if (persistTimerRef.current !== null) {
        window.clearTimeout(persistTimerRef.current);
      }
      if (docRef.current) disposeDocxPackage(docRef.current);
    };
  }, []);

  const canSaveInPlace = useMemo(() => Boolean(doc?.fileHandle), [doc]);

  return (
    <div
      className="app-shell"
      data-theme={darkMode ? 'dark' : 'light'}
      onDragOver={(e) => e.preventDefault()}
      onDrop={(e) => {
        if (!doc) return;
        e.preventDefault();
        const files = Array.from(e.dataTransfer.files).filter(
          (f) => f.name.toLowerCase().endsWith('.docx') && !f.name.startsWith('~$'),
        );
        if (files.length > 0) {
          ingestFileItems(files.map((f) => ({ fileName: f.name, file: f })));
        }
      }}
    >
      <style>{`
        ::highlight(search-results) { background-color: #fde047; color: #0f172a; }
        ::highlight(search-active) { background-color: #fb923c; color: #0f172a; }
      `}</style>

      <input
        ref={fileInputRef}
        type="file"
        accept=".docx"
        multiple
        style={{ display: 'none' }}
        onChange={(e) => {
          const files = Array.from(e.target.files || []).filter(
            (f) => f.name.toLowerCase().endsWith('.docx') && !f.name.startsWith('~$'),
          );
          if (files.length > 0) {
            ingestFileItems(files.map((f) => ({ fileName: f.name, file: f })));
          }
          e.target.value = '';
        }}
      />

      {!(doc && topbarHidden) && (
        <TopBar
          hasDoc={Boolean(doc)}
          fileName={doc?.fileName || ''}
          isDirty={isDirty}
          sidebarOpen={sidebarOpen}
          onToggleSidebar={() => setSidebarOpen((s) => !s)}
          onOpenFolder={handleOpenFolder}
          canOpenFolder={hasDirectoryPicker()}
          canInstall={Boolean(installPrompt)}
          onInstallApp={handleInstallApp}
          currentPageNum={currentPageNum}
          startPageNum={doc?.section.startPage ?? 1}
          totalPagesInDoc={pages.length}
          canPrevPage={canPrevPage}
          canNextPage={canNextPage}
          onPrevPage={handlePrevPage}
          onNextPage={handleNextPage}
          onJumpToPage={handleJumpToPage}
          zoom={zoom}
          zoomMode={zoomMode}
          onZoomChange={(z) => {
            setZoomMode('manual');
            setZoom(z);
          }}
          onFitScreen={handleToggleFitZoom}
          layoutMode={layoutMode}
          onToggleLayoutMode={() => {
            const next = layoutMode === 'book' ? 'scroll' : 'book';
            setLayoutMode(next);
            setZoomMode('fit');
            if (next === 'scroll') {
              requestAnimationFrame(() => handleJumpToPage(currentPageNum));
            } else {
              viewportRef.current?.scrollTo({ top: 0 });
            }
          }}
          mode={mode}
          onModeChange={(m) => {
            setMode(m);
            setFloatingPill(null);
          }}
          darkMode={darkMode}
          onToggleDarkMode={() => setDarkMode((d) => !d)}
          onToggleSearch={() => setSearchOpen((o) => !o)}
          onExportPdfDirect={handleExportPdfDirect}
          onExportPdfVector={handleExportPdfVector}
          isExportingPdf={isExportingPdf}
          onSave={handleSave}
          canSaveInPlace={canSaveInPlace}
          onHideTopbar={handleHideTopbar}
          onCloseDoc={handleCloseDoc}
        />
      )}

      {doc && topbarHidden && (
        <button
          className="show-topbar-btn"
          onClick={() => setTopbarHidden(false)}
          title="Show Top Bar (H / Esc)"
          aria-label="Show Top Bar"
        >
          <ChevronDown size={16} />
        </button>
      )}

      {doc && mode === 'edit' && !topbarHidden && (
        <EditBar
          canUndo={undoStack.length > 0}
          canRedo={redoStack.length > 0}
          onUndo={handleUndo}
          onRedo={handleRedo}
          activeStyle={activeStyle}
          onStyleChange={handleStyleChange}
          activeFont={activeFont}
          onFontFamilyChange={handleFontFamilyChange}
          activeFontSize={activeFontSize}
          onFontSizeChange={handleFontSizeChange}
          activeTextColor={activeTextColor}
          activeHighlightColor={activeHighlightColor}
          activeAlign={activeAlign}
          onExecFormat={handleExecFormat}
          onTextColor={handleTextColor}
          onHighlight={handleHighlight}
          onInsertImage={handleInsertImage}
          onAlignChange={handleAlignChange}
          onLineSpacingChange={handleLineSpacingChange}
          onToggleList={handleToggleList}
          onClearFormatting={handleClearFormatting}
        />
      )}

      {searchOpen && doc && (
        <SearchBar
          query={searchQuery}
          onQueryChange={setSearchQuery}
          matchCount={searchRanges.length}
          activeIdx={searchIdx}
          onNext={() => jumpSearchMatch(searchIdx + 1)}
          onPrev={() => jumpSearchMatch(searchIdx - 1)}
          onClose={() => setSearchOpen(false)}
        />
      )}

      {!doc ? (
        <WelcomeScreen
          onOpenFile={handleOpenFile}
          onOpenFolder={handleOpenFolder}
          canOpenFolder={hasDirectoryPicker()}
          canInstall={Boolean(installPrompt)}
          onInstallApp={handleInstallApp}
          onDropFiles={(files) => ingestFileItems(files.map((f) => ({ fileName: f.name, file: f })))}
        />
      ) : (
        <div className="workspace">
          {sidebarOpen && (
            <Sidebar
              headings={doc.headings}
              headingPageMap={headingPageMap}
              currentPageNum={currentPageNum}
              onJumpToHeading={handleJumpToHeading}
              chapters={chapters}
              activeChapterId={activeChapterId}
              onSelectChapter={handleSelectChapter}
              onSyncBookPages={handleSyncBookPages}
              isSyncingBook={isSyncingBook}
              syncProgressText={syncProgressText}
            />
          )}

          <div className="viewport-wrap">
            <main
              ref={viewportRef}
              className={`viewport ${layoutMode === 'book' ? 'is-book-mode' : ''} ${zoomMode === 'fit-width' ? 'is-fit-width' : ''}`}
              onScroll={() => floatingPill && setFloatingPill(null)}
            >
              <PageCanvas
                doc={doc}
                pages={pages}
                zoom={zoom}
                layoutMode={layoutMode}
                activePageNum={currentPageNum}
                editable={mode === 'edit'}
                docVersion={docVersion}
                viewportRef={viewportRef}
                onVisiblePageChange={setCurrentPageNum}
                onFocusParagraph={handleFocusParagraph}
                onBeginParagraphSnapshot={handleBeginParagraphSnapshot}
                onInputParagraph={handleInputParagraph}
                onToggleCheckbox={handleToggleCheckbox}
                onSelectionMouseUp={handleSelectionMouseUp}
              />
            </main>

            {layoutMode === 'book' && pages.length > 0 && (
              <>
                <button
                  className="book-nav-btn prev"
                  onClick={handlePrevPage}
                  disabled={!canPrevPage}
                  title="Previous Page (←)"
                  aria-label="Previous Page"
                >
                  <ChevronLeft size={24} />
                </button>
                <button
                  className="book-nav-btn next"
                  onClick={handleNextPage}
                  disabled={!canNextPage}
                  title="Next Page (→)"
                  aria-label="Next Page"
                >
                  <ChevronRight size={24} />
                </button>
              </>
            )}
          </div>
        </div>
      )}

      {floatingPill && mode === 'view' && (
        <div
          className="floating-hl-pill"
          style={{ left: `${floatingPill.x}px`, top: `${floatingPill.y}px` }}
          onMouseDown={(e) => e.preventDefault()}
        >
          {HIGHLIGHT_PALETTE.slice(0, 4).map((h) => (
            <button
              key={h.id}
              title={`Highlight ${h.label}`}
              onClick={() => {
                const pEl = viewportRef.current?.querySelector(`[data-pid="${floatingPill.pId}"]`) as HTMLElement | null;
                if (pEl) {
                  wrapRangeWithHighlight(floatingPill.range, pEl, h.id, h.hex, true);
                }
                setFloatingPill(null);
              }}
            >
              <span
                style={{
                  width: 15,
                  height: 15,
                  borderRadius: '50%',
                  background: h.hex,
                  border: '1px solid rgba(255,255,255,0.4)',
                  display: 'inline-block',
                }}
              />
            </button>
          ))}
          <span style={{ width: 1, height: 14, background: 'rgba(255,255,255,0.2)' }} />
          <button
            onClick={() => {
              navigator.clipboard?.writeText(floatingPill.range.toString());
              setFloatingPill(null);
              showToast('Copied');
            }}
          >
            Copy
          </button>
        </div>
      )}

      {loadingMsg && <div className="loading-banner">{loadingMsg}</div>}
      {toast && <div className={`toast ${toast.error ? 'error' : ''}`}>{toast.msg}</div>}
    </div>
  );
}

export default App;
