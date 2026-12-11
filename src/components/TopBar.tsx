import React, { useEffect, useState } from 'react';
import {
  BookOpen,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Download,
  Eye,
  FolderOpen,
  Home,
  Moon,
  PanelLeft,
  Pencil,
  Printer,
  Save,
  ScrollText,
  Search,
  Sun,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';

interface TopBarProps {
  hasDoc: boolean;
  fileName: string;
  isDirty: boolean;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  onOpenFolder: () => void;
  canOpenFolder: boolean;
  canInstall: boolean;
  onInstallApp: () => void;
  currentPageNum: number;
  startPageNum: number;
  totalPagesInDoc: number;
  canPrevPage: boolean;
  canNextPage: boolean;
  onPrevPage: () => void;
  onNextPage: () => void;
  onJumpToPage: (displayPage: number) => void;
  zoom: number;
  zoomMode: 'fit' | 'fit-width' | 'manual';
  onZoomChange: (z: number) => void;
  onFitScreen: () => void;
  layoutMode: 'book' | 'scroll';
  onToggleLayoutMode: () => void;
  mode: 'view' | 'edit';
  onModeChange: (m: 'view' | 'edit') => void;
  darkMode: boolean;
  onToggleDarkMode: () => void;
  onToggleSearch: () => void;
  onPrint: () => void;
  onSave: () => void;
  canSaveInPlace: boolean;
  onHideTopbar: () => void;
  onCloseDoc: () => void;
}

export const TopBar: React.FC<TopBarProps> = ({
  hasDoc,
  fileName,
  isDirty,
  sidebarOpen,
  onToggleSidebar,
  onOpenFolder,
  canOpenFolder,
  canInstall,
  onInstallApp,
  currentPageNum,
  startPageNum,
  totalPagesInDoc,
  canPrevPage,
  canNextPage,
  onPrevPage,
  onNextPage,
  onJumpToPage,
  zoom,
  zoomMode,
  onZoomChange,
  onFitScreen,
  layoutMode,
  onToggleLayoutMode,
  mode,
  onModeChange,
  darkMode,
  onToggleDarkMode,
  onToggleSearch,
  onPrint,
  onSave,
  canSaveInPlace,
  onHideTopbar,
  onCloseDoc,
}) => {
  const [pageDraft, setPageDraft] = useState(String(currentPageNum));

  useEffect(() => {
    setPageDraft(String(currentPageNum));
  }, [currentPageNum]);

  const endPageNum = totalPagesInDoc > 0 ? startPageNum + totalPagesInDoc - 1 : startPageNum;

  const commitPageJump = () => {
    const parsed = parseInt(pageDraft, 10);
    if (Number.isFinite(parsed)) {
      onJumpToPage(parsed);
    } else {
      setPageDraft(String(currentPageNum));
    }
  };

  return (
    <header className={`topbar${hasDoc ? '' : ' is-welcome'}`}>
      <div className="topbar-group topbar-left">
        {hasDoc && (
          <>
            <button
              className="icon-btn"
              onClick={onCloseDoc}
              title="Close Document & Return Home"
              aria-label="Back to Home"
            >
              <Home size={16} />
            </button>
            <button
              className={`icon-btn ${sidebarOpen ? 'active' : ''}`}
              onClick={onToggleSidebar}
              title="Toggle Outline & Chapters Sidebar"
            >
              <PanelLeft size={17} />
            </button>
          </>
        )}

        {canOpenFolder && (
          <button className="icon-btn outline" onClick={onOpenFolder} title="Open Book Folder (Multiple Chapters)">
            <FolderOpen size={16} />
            <span className="topbar-btn-label">Folder</span>
          </button>
        )}
      </div>

      {hasDoc && (
        <div className="topbar-group topbar-center">
          <div className="page-nav-pill" title={`Pages ${startPageNum}–${endPageNum} (${totalPagesInDoc} pages in chapter)`}>
            <button
              className="edit-btn"
              onClick={onPrevPage}
              disabled={!canPrevPage}
              title="Previous Page (←)"
            >
              <ChevronLeft size={16} />
            </button>

            <input
              className="page-input"
              aria-label="Current Page"
              value={pageDraft}
              onChange={(e) => setPageDraft(e.target.value)}
              onBlur={commitPageJump}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  commitPageJump();
                  (e.target as HTMLInputElement).blur();
                }
              }}
            />

            <span className="page-total-lbl">
              {startPageNum > 1 ? `/ ${endPageNum}` : `of ${totalPagesInDoc}`}
            </span>

            <button
              className="edit-btn"
              onClick={onNextPage}
              disabled={!canNextPage}
              title="Next Page (→)"
            >
              <ChevronRight size={16} />
            </button>
          </div>

          <div className="zoom-pill">
            <button
              className="edit-btn"
              onClick={() => onZoomChange(Math.max(0.35, Number((zoom - 0.1).toFixed(2))))}
              title="Zoom Out (⌘-)"
            >
              <ZoomOut size={15} />
            </button>
            <button
              className="zoom-lbl"
              onClick={onFitScreen}
              title={
                zoomMode === 'fit'
                  ? 'Fit to Screen — Click to Zoom Fit Width (⌘0)'
                  : zoomMode === 'fit-width'
                    ? 'Fit Width — Click to Fit to Screen (⌘0)'
                    : 'Click to Fit to Screen (⌘0)'
              }
            >
              {Math.round(zoom * 100)}%
            </button>
            <button
              className="edit-btn"
              onClick={() => onZoomChange(Math.min(2.5, Number((zoom + 0.1).toFixed(2))))}
              title="Zoom In (⌘+)"
            >
              <ZoomIn size={15} />
            </button>
          </div>
        </div>
      )}

      <div className="topbar-group topbar-right">
        {hasDoc && (
          <>
            <button className="icon-btn" onClick={onToggleSearch} title="Search in Document (Ctrl/Cmd + F)">
              <Search size={16} />
            </button>

            <button
              className={`icon-btn ${layoutMode === 'book' ? 'active' : ''}`}
              onClick={onToggleLayoutMode}
              title={
                layoutMode === 'book'
                  ? 'Book Mode (Single Page) — Click for Continuous Scroll'
                  : 'Scroll Mode — Click for Single-Page Book Mode'
              }
            >
              {layoutMode === 'book' ? <BookOpen size={16} /> : <ScrollText size={16} />}
            </button>
          </>
        )}

        {canInstall && (
          <button
            className="icon-btn outline"
            onClick={onInstallApp}
            title="Install as Standalone App (enables macOS Finder Open With)"
          >
            <Download size={15} />
            <span className="topbar-btn-label">Install App</span>
          </button>
        )}

        <button
          className={`icon-btn ${darkMode ? 'active' : ''}`}
          onClick={onToggleDarkMode}
          title={darkMode ? 'Switch to Light Mode' : 'Switch to Dark Mode'}
          aria-label="Toggle Dark Mode"
        >
          {darkMode ? <Sun size={16} /> : <Moon size={16} />}
        </button>

        {hasDoc && (
          <>
            <div className="mode-switch" role="tablist" aria-label="Viewer or Editor Mode">
              <button
                className={`mode-btn ${mode === 'view' ? 'active' : ''}`}
                onClick={() => onModeChange('view')}
                title="Clean PDF Reading Mode"
              >
                <Eye size={14} />
                <span>View</span>
              </button>
              <button
                className={`mode-btn ${mode === 'edit' ? 'active' : ''}`}
                onClick={() => onModeChange('edit')}
                title="Show Top Edit Toolbar & Edit Directly"
              >
                <Pencil size={14} />
                <span>Edit</span>
              </button>
            </div>

            <button className="icon-btn" onClick={onPrint} title="Print / Save as PDF">
              <Printer size={16} />
            </button>

            <button
              className="icon-btn primary"
              onClick={onSave}
              title={
                fileName
                  ? `${canSaveInPlace ? 'Save' : 'Export'} "${fileName}" (Ctrl/Cmd + S)`
                  : canSaveInPlace
                    ? 'Save changes directly to .docx (Ctrl/Cmd + S)'
                    : 'Download updated .docx'
              }
            >
              <Save size={15} />
              <span>{canSaveInPlace ? 'Save' : 'Export'}</span>
              {!canSaveInPlace && <span className="topbar-btn-label">.docx</span>}
              {isDirty && <span className="dirty-dot" title="Unsaved changes" />}
            </button>

            <button
              className="icon-btn"
              onClick={onHideTopbar}
              title="Hide Top Bar (H)"
              aria-label="Hide Top Bar"
            >
              <ChevronUp size={16} />
            </button>
          </>
        )}
      </div>
    </header>
  );
};
