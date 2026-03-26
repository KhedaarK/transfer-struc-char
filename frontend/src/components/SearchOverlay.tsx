import React, { useState, useRef, useEffect, useMemo, useCallback } from 'react';
import { useCanvasStore } from '../stores/canvasStore';
import { Trie } from '../utils/trie';

interface SearchOverlayProps {
  isOpen: boolean;
  onClose: () => void;
}

export const SearchOverlay: React.FC<SearchOverlayProps> = ({ isOpen, onClose }) => {
  const [query, setQuery] = useState('');
  const [selectedIndex, setSelectedIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const {
    entities,
    selectEntity,
    setViewport,
    viewport,
    bounds,
    containerSize,
  } = useCanvasStore();

  // Build trie from entity names and codes
  const searchData = useMemo(() => {
    return entities.map((e) => ({
      id: e.id,
      searchText: `${e.name} ${e.entityCode} ${e.jurisdiction}`.toLowerCase(),
      name: e.name,
      code: e.entityCode,
      jurisdiction: e.jurisdiction,
      x: e.x,
      y: e.y,
      width: e.width,
      height: e.height,
    }));
  }, [entities]);

  const trie = useMemo(() => {
    const t = new Trie();
    searchData.forEach((item) => {
      t.insert(item.name);
      t.insert(item.code);
    });
    return t;
  }, [searchData]);

  // Filter results based on query
  const results = useMemo(() => {
    if (!query.trim()) return [];

    const lowerQuery = query.toLowerCase();
    return searchData
      .filter((item) => item.searchText.includes(lowerQuery))
      .slice(0, 10);
  }, [query, searchData]);

  // Focus input when opened
  useEffect(() => {
    if (isOpen && inputRef.current) {
      inputRef.current.focus();
      setQuery('');
      setSelectedIndex(0);
    }
  }, [isOpen]);

  // Reset selected index when results change
  useEffect(() => {
    setSelectedIndex(0);
  }, [results]);

  // Navigate to entity
  const navigateToEntity = useCallback((entity: typeof searchData[0]) => {
    selectEntity(entity.id);

    // Calculate viewport to center on entity
    const offsetX = -bounds.minX;
    const offsetY = -bounds.minY;
    const entityCenterX = entity.x + offsetX + entity.width / 2;
    const entityCenterY = entity.y + offsetY + entity.height / 2;

    // Center the entity in the viewport
    const newX = containerSize.width / 2 - entityCenterX * viewport.scale;
    const newY = containerSize.height / 2 - entityCenterY * viewport.scale;

    setViewport({ x: newX, y: newY });
    onClose();
  }, [selectEntity, setViewport, viewport.scale, bounds, containerSize, onClose]);

  // Handle keyboard navigation
  const handleKeyDown = useCallback((e: React.KeyboardEvent) => {
    if (e.key === 'Escape') {
      onClose();
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex((prev) => Math.min(prev + 1, results.length - 1));
      return;
    }

    if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex((prev) => Math.max(prev - 1, 0));
      return;
    }

    if (e.key === 'Enter' && results[selectedIndex]) {
      e.preventDefault();
      navigateToEntity(results[selectedIndex]);
      return;
    }
  }, [onClose, results, selectedIndex, navigateToEntity]);

  if (!isOpen) return null;

  return (
    <div
      style={{
        position: 'fixed',
        top: 0,
        left: 0,
        right: 0,
        bottom: 0,
        backgroundColor: 'rgba(0, 0, 0, 0.5)',
        display: 'flex',
        alignItems: 'flex-start',
        justifyContent: 'center',
        paddingTop: 100,
        zIndex: 2000,
      }}
      onClick={onClose}
    >
      <div
        style={{
          backgroundColor: '#fff',
          borderRadius: 12,
          width: 500,
          maxWidth: '90%',
          boxShadow: '0 8px 32px rgba(0, 0, 0, 0.3)',
          overflow: 'hidden',
        }}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Search input */}
        <div style={{ padding: 16, borderBottom: '1px solid #eee' }}>
          <div style={{ position: 'relative' }}>
            <svg
              width="20"
              height="20"
              viewBox="0 0 24 24"
              fill="none"
              stroke="#999"
              strokeWidth="2"
              style={{ position: 'absolute', left: 12, top: '50%', transform: 'translateY(-50%)' }}
            >
              <circle cx="11" cy="11" r="8" />
              <path d="m21 21-4.35-4.35" />
            </svg>
            <input
              ref={inputRef}
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              onKeyDown={handleKeyDown}
              placeholder="Search entities by name, code, or jurisdiction..."
              style={{
                width: '100%',
                padding: '12px 12px 12px 44px',
                fontSize: 16,
                border: '1px solid #ddd',
                borderRadius: 8,
                outline: 'none',
                boxSizing: 'border-box',
              }}
            />
          </div>
        </div>

        {/* Results */}
        <div style={{ maxHeight: 400, overflow: 'auto' }}>
          {query && results.length === 0 && (
            <div style={{ padding: 24, textAlign: 'center', color: '#999' }}>
              No entities found matching "{query}"
            </div>
          )}

          {results.map((result, index) => (
            <div
              key={result.id}
              onClick={() => navigateToEntity(result)}
              style={{
                padding: '12px 16px',
                cursor: 'pointer',
                backgroundColor: index === selectedIndex ? '#e3f2fd' : 'transparent',
                borderBottom: '1px solid #f0f0f0',
                transition: 'background-color 0.1s',
              }}
              onMouseEnter={() => setSelectedIndex(index)}
            >
              <div style={{ fontSize: 14, fontWeight: 500, color: '#333', marginBottom: 4 }}>
                {highlightMatch(result.name, query)}
              </div>
              <div style={{ display: 'flex', gap: 12, fontSize: 12, color: '#888' }}>
                <span style={{ fontFamily: 'monospace', color: '#1976d2' }}>
                  {highlightMatch(result.code, query)}
                </span>
                <span>{highlightMatch(result.jurisdiction, query)}</span>
              </div>
            </div>
          ))}
        </div>

        {/* Footer */}
        <div style={{
          padding: '8px 16px',
          backgroundColor: '#f9f9f9',
          borderTop: '1px solid #eee',
          fontSize: 11,
          color: '#888',
          display: 'flex',
          gap: 16,
        }}>
          <span><kbd style={kbdStyle}>↑↓</kbd> Navigate</span>
          <span><kbd style={kbdStyle}>Enter</kbd> Select</span>
          <span><kbd style={kbdStyle}>Esc</kbd> Close</span>
        </div>
      </div>
    </div>
  );
};

// Highlight matching text
const highlightMatch = (text: string, query: string): React.ReactNode => {
  if (!query.trim()) return text;

  const lowerText = text.toLowerCase();
  const lowerQuery = query.toLowerCase();
  const index = lowerText.indexOf(lowerQuery);

  if (index === -1) return text;

  return (
    <>
      {text.slice(0, index)}
      <mark style={{ backgroundColor: '#fff59d', padding: 0 }}>
        {text.slice(index, index + query.length)}
      </mark>
      {text.slice(index + query.length)}
    </>
  );
};

const kbdStyle: React.CSSProperties = {
  display: 'inline-block',
  padding: '2px 6px',
  backgroundColor: '#fff',
  border: '1px solid #ddd',
  borderRadius: 3,
  fontSize: 10,
  fontFamily: 'monospace',
};
