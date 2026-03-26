import { useEffect, useCallback, useState } from 'react';
import { useCanvasStore } from '../stores/canvasStore';

interface ShortcutHandlers {
  onSearch?: () => void;
  onHelp?: () => void;
}

export const useKeyboardShortcuts = (handlers: ShortcutHandlers = {}) => {
  const {
    zoomIn,
    zoomOut,
    fitToView,
    resetView,
    selectEntity,
    viewport,
    setViewport,
    resetFilters,
  } = useCanvasStore();

  const [showHelp, setShowHelp] = useState(false);

  const handleKeyDown = useCallback((e: KeyboardEvent) => {
    // Don't handle shortcuts when typing in input fields
    const target = e.target as HTMLElement;
    if (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable) {
      // Allow Escape to blur inputs
      if (e.key === 'Escape') {
        target.blur();
      }
      return;
    }

    const isMod = e.metaKey || e.ctrlKey;

    // Ctrl/Cmd + F: Open search
    if (isMod && e.key === 'f') {
      e.preventDefault();
      handlers.onSearch?.();
      return;
    }

    // ? or Ctrl/Cmd + /: Show help
    if (e.key === '?' || (isMod && e.key === '/')) {
      e.preventDefault();
      setShowHelp((prev) => !prev);
      handlers.onHelp?.();
      return;
    }

    // Escape: Deselect entity or close help
    if (e.key === 'Escape') {
      if (showHelp) {
        setShowHelp(false);
      } else {
        selectEntity(null);
      }
      return;
    }

    // + or = : Zoom in
    if (e.key === '+' || e.key === '=') {
      e.preventDefault();
      zoomIn();
      return;
    }

    // - : Zoom out
    if (e.key === '-') {
      e.preventDefault();
      zoomOut();
      return;
    }

    // Home or 0: Fit to view
    if (e.key === 'Home' || e.key === '0') {
      e.preventDefault();
      fitToView();
      return;
    }

    // 1: Reset view to 100%
    if (e.key === '1') {
      e.preventDefault();
      resetView();
      return;
    }

    // Arrow keys: Pan canvas
    const panStep = 50;
    if (e.key === 'ArrowLeft') {
      e.preventDefault();
      setViewport({ x: viewport.x + panStep });
      return;
    }
    if (e.key === 'ArrowRight') {
      e.preventDefault();
      setViewport({ x: viewport.x - panStep });
      return;
    }
    if (e.key === 'ArrowUp') {
      e.preventDefault();
      setViewport({ y: viewport.y + panStep });
      return;
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setViewport({ y: viewport.y - panStep });
      return;
    }

    // R: Reset filters
    if (e.key === 'r' && !isMod) {
      e.preventDefault();
      resetFilters();
      return;
    }
  }, [
    handlers,
    zoomIn,
    zoomOut,
    fitToView,
    resetView,
    selectEntity,
    viewport,
    setViewport,
    resetFilters,
    showHelp,
  ]);

  useEffect(() => {
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [handleKeyDown]);

  return {
    showHelp,
    setShowHelp,
  };
};

// Keyboard shortcuts reference
export const KEYBOARD_SHORTCUTS = [
  { key: 'Ctrl/Cmd + F', description: 'Search entities' },
  { key: '?', description: 'Show/hide shortcuts' },
  { key: 'Esc', description: 'Deselect / Close' },
  { key: '+/-', description: 'Zoom in/out' },
  { key: 'Arrow keys', description: 'Pan canvas' },
  { key: 'Home or 0', description: 'Fit to view' },
  { key: '1', description: 'Reset to 100%' },
  { key: 'R', description: 'Reset filters' },
  { key: 'Space + drag', description: 'Pan canvas' },
  { key: 'Scroll', description: 'Zoom' },
];
