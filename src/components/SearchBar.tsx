import React, { useEffect, useRef } from 'react';
import { ChevronDown, ChevronUp, X } from 'lucide-react';

interface SearchBarProps {
  query: string;
  onQueryChange: (q: string) => void;
  matchCount: number;
  activeIdx: number;
  onNext: () => void;
  onPrev: () => void;
  onClose: () => void;
}

export const SearchBar: React.FC<SearchBarProps> = ({
  query,
  onQueryChange,
  matchCount,
  activeIdx,
  onNext,
  onPrev,
  onClose,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  return (
    <div className="search-bar" role="search">
      <input
        ref={inputRef}
        type="text"
        placeholder="Search Bangla / English..."
        value={query}
        onChange={(e) => onQueryChange(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            if (e.shiftKey) onPrev();
            else onNext();
          } else if (e.key === 'Escape') {
            onClose();
          }
        }}
      />
      <span className="search-count">
        {query.trim() ? (matchCount > 0 ? `${activeIdx + 1} / ${matchCount}` : '0 / 0') : ''}
      </span>
      <button className="edit-btn" onClick={onPrev} disabled={matchCount === 0} title="Previous Match">
        <ChevronUp size={15} />
      </button>
      <button className="edit-btn" onClick={onNext} disabled={matchCount === 0} title="Next Match">
        <ChevronDown size={15} />
      </button>
      <button className="edit-btn" onClick={onClose} title="Close Search (Esc)">
        <X size={15} />
      </button>
    </div>
  );
};
