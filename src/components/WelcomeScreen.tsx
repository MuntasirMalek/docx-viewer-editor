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
    <div
      className="welcome-wrap"
      onDragOver={(e) => {
        e.preventDefault();
        setDragging(true);
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={handleDrop}
    >
      <div className={`welcome-card ${dragging ? 'dragging' : ''}`}>
        <div className="welcome-icon">
          <FileText size={28} />
        </div>

        <h1 className="welcome-title">DOCX Reader &amp; Editor</h1>
        <p className="welcome-sub">
          Read, highlight, and edit Word documents like a book — privately in your browser.
        </p>

        <div className="welcome-actions">
          <button className="welcome-btn primary" onClick={onOpenFile}>
            <Upload size={17} />
            <span>Open .docx</span>
          </button>

          {canOpenFolder && (
            <button className="welcome-btn" onClick={onOpenFolder}>
              <FolderOpen size={17} />
              <span>Open Folder</span>
            </button>
          )}

          {canInstall && (
            <button className="welcome-btn" onClick={onInstallApp}>
              <Download size={17} />
              <span>Install App</span>
            </button>
          )}
        </div>

        <p className="welcome-drop-hint">or drag &amp; drop any .docx file anywhere</p>

        <div className="welcome-pills" aria-hidden="true">
          <span className="welcome-pill">100% Local</span>
          <span className="welcome-pill">Book Mode</span>
          <span className="welcome-pill">Dark Mode</span>
        </div>
      </div>
    </div>
  );
};
