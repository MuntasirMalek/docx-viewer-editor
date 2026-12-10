import React, { useEffect, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Eye,
  FileText,
  FolderOpen,
  PanelLeft,
  Pencil,
  Printer,
  Save,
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
  onOpenFile: () => void;
  onOpenFolder: () => void;
  canOpenFolder: boolean;
  currentPageNum: number;
  startPageNum: number;
  totalPagesInDoc: number;
  onJumpToPage: (displayPage: number) => void;
  zoom: number;
  onZoomChange: (z: number) => void;
  onFitWidth: () => void;
  mode: 'view' | 'edit';
  onModeChange: (m: 'view' | 'edit') => void;
  warmPaper: boolean;
  onToggleWarmPaper: () => void;
  onToggleSearch: () => void;
  onPrint: () => void;
  onSave: () => void;
  canSaveInPlace: boolean;
}

export const TopBar: React.FC<TopBarProps> = ({
  hasDoc,
  fileName,
  isDirty,
  sidebarOpen,
  onToggleSidebar,
  onOpenFile,
  onOpenFolder,
  canOpenFolder,
  currentPageNum,
  startPageNum,
  totalPagesInDoc,
  onJumpToPage,
  zoom,
  onZoomChange,
  onFitWidth,
  mode,
  onModeChange,
  warmPaper,
  onToggleWarmPaper,
  onToggleSearch,
  onPrint,
  onSave,
  canSaveInPlace,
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
    <header className="topbar">
      <div className="topbar-group topbar-left">
        {hasDoc && (
          <button
            className={`icon-btn ${sidebarOpen ? 'active' : ''}`}
            onClick={onToggleSidebar}
            title="Toggle Outline & Chapters Sidebar"
          >
            <PanelLeft size={17} />
          </button>
        )}

        <button className="icon-btn outline" onClick={onOpenFile} title="Open .docx File(s)">
          <FileText size={16} />
          <span className="topbar-btn-label">Open</span>
        </button>

        {canOpenFolder && (
          <button className="icon-btn outline" onClick={onOpenFolder} title="Open Book Folder (Multiple Chapters)">
            <FolderOpen size={16} />
            <span className="topbar-btn-label">Folder</span>
          </button>
        )}

        {hasDoc && (
          <div className="file-badge" title={fileName}>
            <span className="file-badge-name">{fileName}</span>
            {isDirty && <span className="dirty-dot" title="Unsaved changes" />}
          </div>
        )}
      </div>

      {hasDoc && (
        <div className="topbar-group topbar-center">
          <div className="page-nav-pill" title={`Pages ${startPageNum}–${endPageNum} (${totalPagesInDoc} pages in chapter)`}>
            <button
              className="edit-btn"
              onClick={() => onJumpToPage(currentPageNum - 1)}
              disabled={currentPageNum <= startPageNum}
              title="Previous Page"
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
              {startPageNum > 1 ? (
                <>
                  / {endPageNum}
                  <span className="topbar-btn-label"> ({totalPagesInDoc}p)</span>
                </>
              ) : (
                `of ${totalPagesInDoc}`
              )}
            </span>

            <button
              className="edit-btn"
              onClick={() => onJumpToPage(currentPageNum + 1)}
              disabled={currentPageNum >= endPageNum}
              title="Next Page"
            >
              <ChevronRight size={16} />
            </button>
          </div>

          <div className="zoom-pill">
            <button
              className="edit-btn"
              onClick={() => onZoomChange(Math.max(0.5, Number((zoom - 0.1).toFixed(2))))}
              title="Zoom Out"
            >
              <ZoomOut size={15} />
            </button>
            <button className="zoom-lbl" onClick={onFitWidth} title="Click to Fit Width">
              {Math.round(zoom * 100)}%
            </button>
            <button
              className="edit-btn"
              onClick={() => onZoomChange(Math.min(2.2, Number((zoom + 0.1).toFixed(2))))}
              title="Zoom In"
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
              className={`icon-btn ${warmPaper ? 'active' : ''}`}
              onClick={onToggleWarmPaper}
              title="Toggle Eye-Care Warm Paper"
            >
              <Sun size={16} />
            </button>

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
              title={canSaveInPlace ? 'Save changes directly to .docx (Ctrl/Cmd + S)' : 'Download updated .docx'}
            >
              <Save size={15} />
              <span>{canSaveInPlace ? 'Save' : 'Export'}</span>
              {!canSaveInPlace && <span className="topbar-btn-label">.docx</span>}
            </button>
          </>
        )}
      </div>
    </header>
  );
};
