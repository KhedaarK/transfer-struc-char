import React, { useState, useRef, useEffect, useMemo, useCallback } from 'react';
import { Trie } from '../utils/trie';

interface SearchableSelectProps {
  options: string[];
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  label?: string;
}

export const SearchableSelect: React.FC<SearchableSelectProps> = ({
  options,
  value,
  onChange,
  placeholder = 'Type to search...',
  label,
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [isOpen, setIsOpen] = useState(false);
  const [highlightedIndex, setHighlightedIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const dropdownRef = useRef<HTMLDivElement>(null);

  // Build trie from options (memoized)
  const trie = useMemo(() => Trie.fromArray(options), [options]);

  // Filter options based on search term
  const filteredOptions = useMemo(() => {
    if (!searchTerm.trim()) {
      return options; // Show all options when no search (virtualized scrolling)
    }
    return trie.search(searchTerm); // Return all matches
  }, [searchTerm, trie, options]);

  // Reset highlighted index when filtered options change
  useEffect(() => {
    setHighlightedIndex(0);
  }, [filteredOptions]);

  // Close dropdown when clicking outside
  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (
        dropdownRef.current &&
        !dropdownRef.current.contains(e.target as Node) &&
        inputRef.current &&
        !inputRef.current.contains(e.target as Node)
      ) {
        setIsOpen(false);
      }
    };

    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const handleSelect = useCallback((option: string) => {
    onChange(option);
    setSearchTerm('');
    setIsOpen(false);
  }, [onChange]);

  const handleKeyDown = useCallback((e: React.KeyboardEvent) => {
    if (!isOpen) {
      if (e.key === 'ArrowDown' || e.key === 'Enter') {
        setIsOpen(true);
      }
      return;
    }

    switch (e.key) {
      case 'ArrowDown':
        e.preventDefault();
        setHighlightedIndex((prev) =>
          prev < filteredOptions.length - 1 ? prev + 1 : prev
        );
        break;
      case 'ArrowUp':
        e.preventDefault();
        setHighlightedIndex((prev) => (prev > 0 ? prev - 1 : 0));
        break;
      case 'Enter':
        e.preventDefault();
        if (filteredOptions[highlightedIndex]) {
          handleSelect(filteredOptions[highlightedIndex]);
        }
        break;
      case 'Escape':
        setIsOpen(false);
        setSearchTerm('');
        break;
    }
  }, [isOpen, filteredOptions, highlightedIndex, handleSelect]);

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    setSearchTerm(e.target.value);
    if (!isOpen) {
      setIsOpen(true);
    }
  };

  const handleClear = () => {
    onChange('');
    setSearchTerm('');
    setIsOpen(false);
  };

  return (
    <div style={{ position: 'relative' }}>
      {label && <label style={labelStyle}>{label}</label>}

      <div style={{ position: 'relative' }}>
        <input
          ref={inputRef}
          type="text"
          value={searchTerm || (isOpen ? '' : value)}
          onChange={handleInputChange}
          onFocus={() => setIsOpen(true)}
          onKeyDown={handleKeyDown}
          placeholder={value || placeholder}
          style={inputStyle}
        />

        {value && (
          <button
            onClick={handleClear}
            style={clearButtonStyle}
            title="Clear selection"
          >
            ×
          </button>
        )}
      </div>

      {isOpen && (
        <div ref={dropdownRef} style={dropdownStyle}>
          {filteredOptions.length === 0 ? (
            <div style={noResultsStyle}>No matches found</div>
          ) : (
            filteredOptions.map((option, index) => (
              <div
                key={option}
                onClick={() => handleSelect(option)}
                style={{
                  ...optionStyle,
                  backgroundColor:
                    index === highlightedIndex
                      ? '#e3f2fd'
                      : option === value
                      ? '#f5f5f5'
                      : '#fff',
                }}
                onMouseEnter={() => setHighlightedIndex(index)}
              >
                {highlightMatch(option, searchTerm)}
              </div>
            ))
          )}
          {filteredOptions.length > 50 && (
            <div style={moreResultsStyle}>
              {filteredOptions.length} results - scroll or type to narrow
            </div>
          )}
        </div>
      )}
    </div>
  );
};

// Highlight matching portion of text
const highlightMatch = (text: string, search: string): React.ReactNode => {
  if (!search.trim()) return text;

  const lowerText = text.toLowerCase();
  const lowerSearch = search.toLowerCase();
  const index = lowerText.indexOf(lowerSearch);

  if (index === -1) return text;

  return (
    <>
      {text.slice(0, index)}
      <strong style={{ color: '#1976d2' }}>
        {text.slice(index, index + search.length)}
      </strong>
      {text.slice(index + search.length)}
    </>
  );
};

const labelStyle: React.CSSProperties = {
  display: 'block',
  fontSize: 11,
  fontWeight: 600,
  color: '#666',
  marginBottom: 4,
  textTransform: 'uppercase',
  letterSpacing: '0.5px',
};

const inputStyle: React.CSSProperties = {
  width: '100%',
  padding: '8px 30px 8px 10px',
  border: '1px solid #ddd',
  borderRadius: 6,
  fontSize: 13,
  backgroundColor: '#fff',
  boxSizing: 'border-box',
};

const clearButtonStyle: React.CSSProperties = {
  position: 'absolute',
  right: 8,
  top: '50%',
  transform: 'translateY(-50%)',
  background: 'none',
  border: 'none',
  fontSize: 18,
  color: '#999',
  cursor: 'pointer',
  padding: 0,
  lineHeight: 1,
};

const dropdownStyle: React.CSSProperties = {
  position: 'absolute',
  top: '100%',
  left: 0,
  right: 0,
  maxHeight: 300,
  overflowY: 'auto',
  backgroundColor: '#fff',
  border: '1px solid #ddd',
  borderTop: 'none',
  borderRadius: '0 0 6px 6px',
  boxShadow: '0 4px 6px rgba(0,0,0,0.1)',
  zIndex: 1000,
};

const optionStyle: React.CSSProperties = {
  padding: '8px 10px',
  cursor: 'pointer',
  fontSize: 13,
  borderBottom: '1px solid #f0f0f0',
  transition: 'background-color 0.15s',
};

const noResultsStyle: React.CSSProperties = {
  padding: '12px 10px',
  color: '#999',
  fontSize: 13,
  textAlign: 'center',
};

const moreResultsStyle: React.CSSProperties = {
  padding: '8px 10px',
  color: '#666',
  fontSize: 11,
  textAlign: 'center',
  backgroundColor: '#f9f9f9',
  fontStyle: 'italic',
};
