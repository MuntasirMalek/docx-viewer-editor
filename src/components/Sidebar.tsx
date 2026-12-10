import React, { useState } from 'react';
import { RefreshCw } from 'lucide-react';
import { BookChapterSummary, HeadingItem } from '../ooxml/types';

interface SidebarProps {
  headings: HeadingItem[];
  headingPageMap: Map<string, number>;
  currentPageNum: number;
  onJumpToHeading: (pId: string, pageNum?: number) => void;
  chapters: BookChapterSummary[];
  activeChapterId: string | null;
  onSelectChapter: (chapterId: string) => void;
  onSyncBookPages: () => void;
  isSyncingBook: boolean;
  syncProgressText: string;
}

export const Sidebar: React.FC<SidebarProps> = ({
  headings,
  headingPageMap,
  currentPageNum,
  onJumpToHeading,
  chapters,
  activeChapterId,
  onSelectChapter,
  onSyncBookPages,
  isSyncingBook,
  syncProgressText,
}) => {
  const hasChapters = chapters.length > 1;
  const [tab, setTab] = useState<'chapters' | 'outline'>(hasChapters ? 'chapters' : 'outline');

  const activeTab = hasChapters ? tab : 'outline';

  return (
    <aside className="sidebar" aria-label="Document Navigation">
      {hasChapters && (
        <div className="sidebar-tabs">
          <button
            className={`sidebar-tab ${activeTab === 'chapters' ? 'active' : ''}`}
            onClick={() => setTab('chapters')}
          >
            Chapters ({chapters.length})
          </button>
          <button
            className={`sidebar-tab ${activeTab === 'outline' ? 'active' : ''}`}
            onClick={() => setTab('outline')}
          >
            Outline ({headings.length})
          </button>
        </div>
      )}

      {activeTab === 'chapters' && hasChapters && (
        <>
          <div className="sidebar-list">
            {chapters.map((ch) => {
              const isActive = ch.id === activeChapterId;
              const label = ch.fileName.replace(/\.docx$/i, '').replace(/_/g, ' ');
              const badge =
                ch.pageCount !== null
                  ? `p. ${ch.startPage}–${ch.startPage + ch.pageCount - 1}`
                  : `p. ${ch.startPage}+`;
              return (
                <button
                  key={ch.id}
                  className={`sidebar-item ${isActive ? 'active' : ''}`}
                  onClick={() => onSelectChapter(ch.id)}
                  title={ch.fileName}
                >
                  <span className="sidebar-item-text">{label}</span>
                  <span className="sidebar-page-pill">{badge}</span>
                </button>
              );
            })}
          </div>
          <div className="sidebar-footer">
            <button className="sync-btn" onClick={onSyncBookPages} disabled={isSyncingBook}>
              <RefreshCw size={14} className={isSyncingBook ? 'spin' : ''} />
              <span>{isSyncingBook ? syncProgressText || 'Syncing...' : 'Sync Continuous Page #s'}</span>
            </button>
            <p className="sync-hint">
              Calculates exact rendered pages across all chapters and writes continuous page numbers into every .docx.
            </p>
          </div>
        </>
      )}

      {activeTab === 'outline' && (
        <div className="sidebar-list">
          {headings.length === 0 ? (
            <div style={{ padding: '16px 10px', fontSize: '12.5px', color: '#64748b' }}>
              No headings found in this document.
            </div>
          ) : (
            headings.map((h) => {
              const pg = headingPageMap.get(h.pId);
              const isActive = pg === currentPageNum;
              return (
                <button
                  key={h.pId}
                  className={`sidebar-item ${h.level === 2 ? 'level-2' : ''} ${isActive ? 'active' : ''}`}
                  onClick={() => onJumpToHeading(h.pId, pg)}
                  title={h.text}
                >
                  <span className="sidebar-item-text">{h.text}</span>
                  {pg !== undefined && <span className="sidebar-page-pill">p. {pg}</span>}
                </button>
              );
            })
          )}
        </div>
      )}
    </aside>
  );
};
