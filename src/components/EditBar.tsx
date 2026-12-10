import React, { useEffect, useState } from 'react';
import {
  Bold,
  Eraser,
  Italic,
  RefreshCw,
  Redo2,
  StickyNote,
  Strikethrough,
  Underline,
  Undo2,
} from 'lucide-react';

export const HIGHLIGHT_PALETTE = [
  { id: 'yellow', label: 'Yellow', hex: '#fef08a' },
  { id: 'green', label: 'Green', hex: '#bbf7d0' },
  { id: 'pink', label: 'Pink', hex: '#fbcfe8' },
  { id: 'blue', label: 'Blue', hex: '#bae6fd' },
  { id: 'orange', label: 'Orange', hex: '#fde68a' },
];

export const TEXT_COLORS = [
  { label: 'Default Slate', hex: '#1e293b' },
  { label: 'Crimson Red', hex: '#b91c1c' },
  { label: 'Navy Blue', hex: '#1e3a8a' },
  { label: 'Forest Green', hex: '#15803d' },
  { label: 'Deep Purple', hex: '#6d28d9' },
];

interface EditBarProps {
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  onExecFormat: (cmd: 'bold' | 'italic' | 'underline' | 'strikeThrough', value?: string) => void;
  onTextColor: (hex: string) => void;
  onHighlight: (hlName: string, hex: string) => void;
  onOpenNoteDialog: () => void;
  startPage: number;
  onApplyStartPage: (n: number) => void;
  onReflow: () => void;
}

export const EditBar: React.FC<EditBarProps> = ({
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  onExecFormat,
  onTextColor,
  onHighlight,
  onOpenNoteDialog,
  startPage,
  onApplyStartPage,
  onReflow,
}) => {
  const [startDraft, setStartDraft] = useState(String(startPage));

  useEffect(() => {
    setStartDraft(String(startPage));
  }, [startPage]);

  const keepFocus = (e: React.MouseEvent) => e.preventDefault();

  const commitStartPage = () => {
    const parsed = parseInt(startDraft, 10);
    if (Number.isFinite(parsed) && parsed >= 1 && parsed !== startPage) {
      onApplyStartPage(parsed);
    } else {
      setStartDraft(String(startPage));
    }
  };

  return (
    <div className="editbar" role="toolbar" aria-label="Document Editing Options">
      <div className="edit-tool-group">
        <button className="edit-btn" onMouseDown={keepFocus} onClick={onUndo} disabled={!canUndo} title="Undo (Ctrl/Cmd+Z)">
          <Undo2 size={15} />
        </button>
        <button className="edit-btn" onMouseDown={keepFocus} onClick={onRedo} disabled={!canRedo} title="Redo (Ctrl/Cmd+Shift+Z)">
          <Redo2 size={15} />
        </button>
      </div>

      <div className="edit-tool-group">
        <button className="edit-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('bold')} title="Bold">
          <Bold size={15} />
        </button>
        <button className="edit-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('italic')} title="Italic">
          <Italic size={15} />
        </button>
        <button className="edit-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('underline')} title="Underline">
          <Underline size={15} />
        </button>
        <button className="edit-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('strikeThrough')} title="Strikethrough">
          <Strikethrough size={15} />
        </button>
      </div>

      <div className="edit-tool-group" title="Text Color">
        {TEXT_COLORS.map((c) => (
          <button
            key={c.hex}
            className="swatch-dot"
            style={{ backgroundColor: c.hex }}
            title={`Text Color: ${c.label}`}
            onMouseDown={keepFocus}
            onClick={() => onTextColor(c.hex)}
          />
        ))}
      </div>

      <div className="edit-tool-group" title="Highlighter">
        {HIGHLIGHT_PALETTE.map((h) => (
          <button
            key={h.id}
            className="hl-chip"
            style={{ backgroundColor: h.hex }}
            title={`Highlight ${h.label}`}
            onMouseDown={keepFocus}
            onClick={() => onHighlight(h.id, h.hex)}
          />
        ))}
        <button
          className="edit-btn"
          title="Remove Highlight"
          onMouseDown={keepFocus}
          onClick={() => onHighlight('none', '')}
        >
          <Eraser size={14} />
        </button>
      </div>

      <div className="edit-tool-group">
        <button className="edit-btn" onMouseDown={keepFocus} onClick={onOpenNoteDialog} title="Insert a Study Note Box">
          <StickyNote size={14} />
          <span>+ Note</span>
        </button>
      </div>

      <div className="edit-tool-group">
        <label className="start-page-box" title="Starting Page Number for this DOCX file">
          <span>Start Page #</span>
          <input
            className="start-page-input"
            type="number"
            min={1}
            value={startDraft}
            onChange={(e) => setStartDraft(e.target.value)}
            onBlur={commitStartPage}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                commitStartPage();
                (e.target as HTMLInputElement).blur();
              }
            }}
          />
        </label>
        <button className="edit-btn" onClick={onReflow} title="Re-calculate page breaks after editing">
          <RefreshCw size={14} />
          <span>Reflow</span>
        </button>
      </div>
    </div>
  );
};
