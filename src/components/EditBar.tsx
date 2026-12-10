import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowUpDown,
  Bold,
  ChevronDown,
  Highlighter,
  ImagePlus,
  Italic,
  List,
  ListChecks,
  ListOrdered,
  Minus,
  Plus,
  Redo2,
  RemoveFormatting,
  Underline,
  Undo2,
} from 'lucide-react';
import { TextStyleKind } from '../ooxml/serializer';

export const HIGHLIGHT_PALETTE = [
  { id: 'yellow', label: 'Yellow', hex: '#fef08a' },
  { id: 'green', label: 'Green', hex: '#bbf7d0' },
  { id: 'pink', label: 'Pink', hex: '#fbcfe8' },
  { id: 'blue', label: 'Blue', hex: '#bae6fd' },
  { id: 'orange', label: 'Orange', hex: '#fde68a' },
  { id: 'gray', label: 'Gray', hex: '#e2e8f0' },
];

export const TEXT_COLORS = [
  { label: 'Default Slate', hex: '#1e293b' },
  { label: 'Black', hex: '#000000' },
  { label: 'Crimson Red', hex: '#b91c1c' },
  { label: 'Orange', hex: '#c2410c' },
  { label: 'Amber Gold', hex: '#b45309' },
  { label: 'Forest Green', hex: '#15803d' },
  { label: 'Teal', hex: '#0f766e' },
  { label: 'Navy Blue', hex: '#1e3a8a' },
  { label: 'Royal Blue', hex: '#2563eb' },
  { label: 'Deep Purple', hex: '#6d28d9' },
];

const TEXT_STYLES: Array<{ id: TextStyleKind; label: string; previewClass: string }> = [
  { id: 'Normal', label: 'Normal text', previewClass: 'style-normal' },
  { id: 'Title', label: 'Title', previewClass: 'style-title' },
  { id: 'Heading1', label: 'Heading 1', previewClass: 'style-h1' },
  { id: 'Heading2', label: 'Heading 2', previewClass: 'style-h2' },
  { id: 'Heading3', label: 'Heading 3', previewClass: 'style-h3' },
];

const FONT_FAMILIES = [
  'Calibri',
  'Arial',
  'Inter',
  'Georgia',
  'Times New Roman',
  'Courier New',
  'Kohinoor Bangla',
  'Hind Siliguri',
  'Noto Sans Bengali',
];

const LINE_SPACINGS = [
  { label: 'Single (1.0)', val: 1.0 },
  { label: '1.15', val: 1.15 },
  { label: '1.3 (Book)', val: 1.3 },
  { label: '1.5', val: 1.5 },
  { label: 'Double (2.0)', val: 2.0 },
];

type DropdownId = 'style' | 'font' | 'color' | 'hl' | 'align' | 'spacing' | null;

interface EditBarProps {
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  activeStyle: TextStyleKind;
  onStyleChange: (style: TextStyleKind) => void;
  activeFont: string;
  onFontFamilyChange: (font: string) => void;
  activeFontSize: number;
  onFontSizeChange: (pt: number) => void;
  activeTextColor: string;
  activeHighlightColor: string;
  activeAlign: 'left' | 'center' | 'right' | 'justify';
  onExecFormat: (cmd: 'bold' | 'italic' | 'underline') => void;
  onTextColor: (hex: string) => void;
  onHighlight: (hlName: string, hex: string) => void;
  onInsertImage: (file: File) => void;
  onAlignChange: (align: 'left' | 'center' | 'right' | 'justify') => void;
  onLineSpacingChange: (lineMult: number) => void;
  onToggleList: (listType: 'checklist' | 'bullet' | 'number') => void;
  onClearFormatting: () => void;
}

export const EditBar: React.FC<EditBarProps> = ({
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  activeStyle,
  onStyleChange,
  activeFont,
  onFontFamilyChange,
  activeFontSize,
  onFontSizeChange,
  activeTextColor,
  activeHighlightColor,
  activeAlign,
  onExecFormat,
  onTextColor,
  onHighlight,
  onInsertImage,
  onAlignChange,
  onLineSpacingChange,
  onToggleList,
  onClearFormatting,
}) => {
  const [openMenu, setOpenMenu] = useState<DropdownId>(null);
  const [sizeDraft, setSizeDraft] = useState(String(activeFontSize));
  const barRef = useRef<HTMLDivElement>(null);
  const imgInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setSizeDraft(String(activeFontSize));
  }, [activeFontSize]);

  useEffect(() => {
    if (!openMenu) return;
    const onDown = (e: MouseEvent) => {
      if (barRef.current && !barRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [openMenu]);

  const keepFocus = (e: React.MouseEvent) => e.preventDefault();

  const toggleMenu = (id: DropdownId) => {
    setOpenMenu((prev) => (prev === id ? null : id));
  };

  const commitSize = () => {
    const parsed = parseFloat(sizeDraft);
    if (Number.isFinite(parsed) && parsed >= 6 && parsed <= 72) {
      onFontSizeChange(Math.round(parsed * 2) / 2);
    } else {
      setSizeDraft(String(activeFontSize));
    }
  };

  const currentStyleLabel = TEXT_STYLES.find((s) => s.id === activeStyle)?.label || 'Normal text';

  const AlignIcon =
    activeAlign === 'center'
      ? AlignCenter
      : activeAlign === 'right'
        ? AlignRight
        : activeAlign === 'justify'
          ? AlignJustify
          : AlignLeft;

  return (
    <div ref={barRef} className="editbar" role="toolbar" aria-label="Document Editing Options">
      <input
        ref={imgInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/gif"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onInsertImage(f);
          e.target.value = '';
        }}
      />

      {/* Undo / Redo */}
      <button className="docs-btn" onMouseDown={keepFocus} onClick={onUndo} disabled={!canUndo} title="Undo (Ctrl/Cmd+Z)">
        <Undo2 size={15} />
      </button>
      <button className="docs-btn" onMouseDown={keepFocus} onClick={onRedo} disabled={!canRedo} title="Redo (Ctrl/Cmd+Shift+Z)">
        <Redo2 size={15} />
      </button>

      <span className="edit-sep" />

      {/* Text Style Dropdown */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-dd-btn ${openMenu === 'style' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('style')}
          title="Text Style"
        >
          <span className="docs-dd-text">{currentStyleLabel}</span>
          <ChevronDown size={13} />
        </button>
        {openMenu === 'style' && (
          <div className="edit-dropdown-menu" role="menu">
            {TEXT_STYLES.map((st) => (
              <button
                key={st.id}
                className={`edit-dd-item ${st.previewClass} ${activeStyle === st.id ? 'active' : ''}`}
                onMouseDown={keepFocus}
                onClick={() => {
                  onStyleChange(st.id);
                  setOpenMenu(null);
                }}
              >
                {st.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Font Family Dropdown */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-dd-btn font-dd ${openMenu === 'font' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('font')}
          title="Font"
        >
          <span className="docs-dd-text">{activeFont}</span>
          <ChevronDown size={13} />
        </button>
        {openMenu === 'font' && (
          <div className="edit-dropdown-menu" role="menu">
            {FONT_FAMILIES.map((fn) => (
              <button
                key={fn}
                className={`edit-dd-item ${activeFont === fn ? 'active' : ''}`}
                style={{ fontFamily: fn }}
                onMouseDown={keepFocus}
                onClick={() => {
                  onFontFamilyChange(fn);
                  setOpenMenu(null);
                }}
              >
                {fn}
              </button>
            ))}
          </div>
        )}
      </div>

      <span className="edit-sep" />

      {/* Font Size Stepper (- 11 +) */}
      <div className="font-size-stepper" title="Font Size (pt)">
        <button
          className="docs-btn compact"
          onMouseDown={keepFocus}
          onClick={() => onFontSizeChange(Math.max(6, activeFontSize - 1))}
          title="Decrease font size"
        >
          <Minus size={13} />
        </button>
        <input
          className="font-size-input"
          aria-label="Font size"
          value={sizeDraft}
          onChange={(e) => setSizeDraft(e.target.value)}
          onBlur={commitSize}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitSize();
              (e.target as HTMLInputElement).blur();
            }
          }}
        />
        <button
          className="docs-btn compact"
          onMouseDown={keepFocus}
          onClick={() => onFontSizeChange(Math.min(72, activeFontSize + 1))}
          title="Increase font size"
        >
          <Plus size={13} />
        </button>
      </div>

      <span className="edit-sep" />

      {/* B / I / U / Text Color / Highlighter */}
      <button className="docs-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('bold')} title="Bold">
        <Bold size={15} />
      </button>
      <button className="docs-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('italic')} title="Italic">
        <Italic size={15} />
      </button>
      <button className="docs-btn" onMouseDown={keepFocus} onClick={() => onExecFormat('underline')} title="Underline">
        <Underline size={15} />
      </button>

      {/* Text Color A */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-btn color-btn ${openMenu === 'color' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('color')}
          title="Text Color"
        >
          <span className="text-color-a">A</span>
          <span className="color-bar" style={{ backgroundColor: activeTextColor }} />
        </button>
        {openMenu === 'color' && (
          <div className="edit-dropdown-menu swatch-grid" role="menu">
            {TEXT_COLORS.map((c) => (
              <button
                key={c.hex}
                className="swatch-dot"
                style={{ backgroundColor: c.hex }}
                title={c.label}
                onMouseDown={keepFocus}
                onClick={() => {
                  onTextColor(c.hex);
                  setOpenMenu(null);
                }}
              />
            ))}
          </div>
        )}
      </div>

      {/* Highlighter */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-btn color-btn ${openMenu === 'hl' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('hl')}
          title="Highlight Color"
        >
          <Highlighter size={14} />
          <span className="color-bar" style={{ backgroundColor: activeHighlightColor }} />
        </button>
        {openMenu === 'hl' && (
          <div className="edit-dropdown-menu swatch-grid" role="menu">
            {HIGHLIGHT_PALETTE.map((h) => (
              <button
                key={h.id}
                className="hl-chip"
                style={{ backgroundColor: h.hex }}
                title={`Highlight ${h.label}`}
                onMouseDown={keepFocus}
                onClick={() => {
                  onHighlight(h.id, h.hex);
                  setOpenMenu(null);
                }}
              />
            ))}
            <button
              className="hl-none-btn"
              title="No Highlight"
              onMouseDown={keepFocus}
              onClick={() => {
                onHighlight('none', '');
                setOpenMenu(null);
              }}
            >
              None
            </button>
          </div>
        )}
      </div>

      <span className="edit-sep" />

      {/* Insert Image */}
      <button
        className="docs-btn"
        onMouseDown={keepFocus}
        onClick={() => imgInputRef.current?.click()}
        title="Insert Image (.png / .jpg / .webp)"
        aria-label="Insert Image"
      >
        <ImagePlus size={16} />
      </button>

      <span className="edit-sep" />

      {/* Align Dropdown */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-dd-btn align-dd ${openMenu === 'align' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('align')}
          title="Alignment"
        >
          <AlignIcon size={15} />
          <ChevronDown size={12} />
        </button>
        {openMenu === 'align' && (
          <div className="edit-dropdown-menu align-menu" role="menu">
            <button
              className={`docs-btn ${activeAlign === 'left' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => {
                onAlignChange('left');
                setOpenMenu(null);
              }}
              title="Align Left"
            >
              <AlignLeft size={15} />
            </button>
            <button
              className={`docs-btn ${activeAlign === 'center' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => {
                onAlignChange('center');
                setOpenMenu(null);
              }}
              title="Align Center"
            >
              <AlignCenter size={15} />
            </button>
            <button
              className={`docs-btn ${activeAlign === 'right' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => {
                onAlignChange('right');
                setOpenMenu(null);
              }}
              title="Align Right"
            >
              <AlignRight size={15} />
            </button>
            <button
              className={`docs-btn ${activeAlign === 'justify' ? 'active' : ''}`}
              onMouseDown={keepFocus}
              onClick={() => {
                onAlignChange('justify');
                setOpenMenu(null);
              }}
              title="Justify"
            >
              <AlignJustify size={15} />
            </button>
          </div>
        )}
      </div>

      {/* Line Spacing Dropdown */}
      <div className="edit-dd-wrap">
        <button
          className={`docs-dd-btn align-dd ${openMenu === 'spacing' ? 'open' : ''}`}
          onMouseDown={keepFocus}
          onClick={() => toggleMenu('spacing')}
          title="Line Spacing"
        >
          <ArrowUpDown size={14} />
          <ChevronDown size={12} />
        </button>
        {openMenu === 'spacing' && (
          <div className="edit-dropdown-menu" role="menu">
            {LINE_SPACINGS.map((ls) => (
              <button
                key={ls.val}
                className="edit-dd-item"
                onMouseDown={keepFocus}
                onClick={() => {
                  onLineSpacingChange(ls.val);
                  setOpenMenu(null);
                }}
              >
                {ls.label}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Checklist / Bulleted List / Numbered List */}
      <button
        className="docs-btn"
        onMouseDown={keepFocus}
        onClick={() => onToggleList('checklist')}
        title="Checklist (☐)"
        aria-label="Checklist"
      >
        <ListChecks size={15} />
      </button>
      <button
        className="docs-btn"
        onMouseDown={keepFocus}
        onClick={() => onToggleList('bullet')}
        title="Bulleted list"
        aria-label="Bulleted list"
      >
        <List size={15} />
      </button>
      <button
        className="docs-btn"
        onMouseDown={keepFocus}
        onClick={() => onToggleList('number')}
        title="Numbered list"
        aria-label="Numbered list"
      >
        <ListOrdered size={15} />
      </button>

      <span className="edit-sep" />

      {/* Clear Formatting */}
      <button
        className="docs-btn"
        onMouseDown={keepFocus}
        onClick={onClearFormatting}
        title="Clear formatting"
        aria-label="Clear formatting"
      >
        <RemoveFormatting size={15} />
      </button>
    </div>
  );
};
