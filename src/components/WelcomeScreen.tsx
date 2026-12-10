import React, { useState } from 'react';
import { Download, FileText, FolderOpen, Upload } from 'lucide-react';

interface WelcomeScreenProps {
  onOpenFile: () => void;
  onOpenFolder: () => void;
  canOpenFolder: boolean;
  canInstall: boolean;
  onInstallApp: () => void;
  onDropFiles: (files: File[]) => void;
}

export const WelcomeScreen: React.FC<WelcomeScreenProps> = ({
  onOpenFile,
  onOpenFolder,
  canOpenFolder,
  canInstall,
  onInstallApp,
  onDropFiles,
}) => {
  const [dragging, setDragging] = useState(false);

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const files = Array.from(e.dataTransfer.files).filter(
      (f) => f.name.toLowerCase().endsWith('.docx') && !f.name.startsWith('~$'),
    );
    if (files.length > 0) {
      onDropFiles(files);
    }
  };

  return (
    <div className="welcome-wrap">
      <div
        className={`welcome-card ${dragging ? 'dragging' : ''}`}
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
      >
        <div className="welcome-icon">
          <FileText size={28} />
        </div>
        <h1 className="welcome-title">PDF-Style DOCX Reader &amp; Editor</h1>
        <p className="welcome-sub">
          Read your <code>.docx</code> chapters like a crisp paginated PDF with true continuous page numbers
          (e.g. <strong>487, 488…</strong>), highlight or edit inline, and save straight back to <code>.docx</code> —
          100% locally in your browser.
        </p>

        <div className="welcome-actions">
          <button className="welcome-btn primary" onClick={onOpenFile}>
            <Upload size={17} />
            <span>Open .docx File(s)</span>
          </button>

          {canOpenFolder && (
            <button className="welcome-btn" onClick={onOpenFolder}>
              <FolderOpen size={17} />
              <span>Open Book Folder</span>
            </button>
          )}

          {canInstall && (
            <button className="welcome-btn" onClick={onInstallApp}>
              <Download size={17} />
              <span>Install as Mac App</span>
            </button>
          )}
        </div>

        <div className="welcome-features">
          <div className="welcome-feat">
            <strong>True Continuous Page #s</strong>
            Honors Word <code>pgNumType w:start</code> and can auto-sync page numbers across all chapters in a book folder.
          </div>
          <div className="welcome-feat">
            <strong>Simple On-Top Edit Bar</strong>
            Toggle View/Edit anytime to bold, color, highlight, add study notes, or tick checkboxes (<code>☐</code> → <code>☑</code>).
          </div>
          <div className="welcome-feat">
            <strong>Lossless &amp; 100% Private</strong>
            No files are ever uploaded. Tables, Bangla fonts, styles, and embedded diagrams are preserved byte-for-byte.
          </div>
        </div>
      </div>
    </div>
  );
};
