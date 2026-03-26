import React, { useState, useCallback, useEffect } from 'react';
import { useCanvasStore } from '../../stores/canvasStore';
import { exportSelectionToPdf } from '../../utils/pdfExport';

export const SelectionOverlay: React.FC = () => {
  const {
    captureSelection,
    setCaptureSelection,
    exitCaptureMode,
    containerSize,
    filename,
  } = useCanvasStore();

  const [isDragging, setIsDragging] = useState(false);
  const [dragStart, setDragStart] = useState({ x: 0, y: 0 });
  const [isExporting, setIsExporting] = useState(false);

  const selection = captureSelection || { x: 0, y: 0, width: 400, height: 300 };

  // Handle mouse down on selection area (for dragging)
  const handleSelectionMouseDown = useCallback((e: React.MouseEvent) => {
    e.stopPropagation();
    setIsDragging(true);
    setDragStart({ x: e.clientX - selection.x, y: e.clientY - selection.y });
  }, [selection]);

  // Handle mouse move for dragging
  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (isDragging) {
        const newX = Math.max(0, Math.min(e.clientX - dragStart.x, containerSize.width - selection.width));
        const newY = Math.max(0, Math.min(e.clientY - dragStart.y, containerSize.height - selection.height));
        setCaptureSelection({ ...selection, x: newX, y: newY });
      }
    };

    const handleMouseUp = () => {
      setIsDragging(false);
    };

    if (isDragging) {
      window.addEventListener('mousemove', handleMouseMove);
      window.addEventListener('mouseup', handleMouseUp);
      return () => {
        window.removeEventListener('mousemove', handleMouseMove);
        window.removeEventListener('mouseup', handleMouseUp);
      };
    }
  }, [isDragging, dragStart, selection, containerSize, setCaptureSelection]);

  // Handle escape key
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        exitCaptureMode();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [exitCaptureMode]);

  // Handle capture - hide the overlay before capturing
  const handleCapture = async () => {
    setIsExporting(true);
    try {
      const canvasEl = document.querySelector('.infinite-canvas-container') as HTMLElement;
      const overlayEl = document.querySelector('.capture-overlay') as HTMLElement;

      if (canvasEl && captureSelection) {
        // Temporarily hide the overlay so it doesn't appear in the PDF
        if (overlayEl) overlayEl.style.visibility = 'hidden';

        // Small delay to ensure the overlay is hidden before capture
        await new Promise(resolve => setTimeout(resolve, 50));

        await exportSelectionToPdf(
          captureSelection,
          canvasEl,
          `${filename?.replace(/\.xlsx?$/i, '') || 'structure-chart'}.pdf`
        );

        if (overlayEl) overlayEl.style.visibility = 'visible';
      }
      exitCaptureMode();
    } catch (err) {
      console.error('Export failed:', err);
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div
      className="capture-overlay"
      style={{
        position: 'absolute',
        top: 0,
        left: 0,
        right: 0,
        bottom: 0,
        zIndex: 1000,
        pointerEvents: 'auto',
      }}
    >
      {/* Dark overlay with cutout - using clip-path */}
      <div
        style={{
          position: 'absolute',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          backgroundColor: 'rgba(0, 0, 0, 0.5)',
          clipPath: `polygon(
            0% 0%,
            0% 100%,
            ${selection.x}px 100%,
            ${selection.x}px ${selection.y}px,
            ${selection.x + selection.width}px ${selection.y}px,
            ${selection.x + selection.width}px ${selection.y + selection.height}px,
            ${selection.x}px ${selection.y + selection.height}px,
            ${selection.x}px 100%,
            100% 100%,
            100% 0%
          )`,
        }}
      />

      {/* Selection rectangle - just a border indicator, no resize handles */}
      <div
        style={{
          position: 'absolute',
          left: selection.x,
          top: selection.y,
          width: selection.width,
          height: selection.height,
          border: '3px dashed #2196F3',
          backgroundColor: 'transparent',
          cursor: isDragging ? 'grabbing' : 'grab',
          boxSizing: 'border-box',
        }}
        onMouseDown={handleSelectionMouseDown}
      />

      {/* Buttons */}
      <div
        style={{
          position: 'absolute',
          left: selection.x + selection.width / 2,
          top: selection.y + selection.height + 20,
          transform: 'translateX(-50%)',
          display: 'flex',
          gap: 12,
        }}
      >
        <button
          onClick={handleCapture}
          disabled={isExporting}
          style={{
            padding: '10px 24px',
            backgroundColor: isExporting ? '#ccc' : '#2196F3',
            color: '#fff',
            border: 'none',
            borderRadius: 6,
            fontSize: 14,
            fontWeight: 600,
            cursor: isExporting ? 'wait' : 'pointer',
            boxShadow: '0 2px 8px rgba(0,0,0,0.2)',
          }}
        >
          {isExporting ? 'Exporting...' : 'Capture PDF'}
        </button>
        <button
          onClick={exitCaptureMode}
          disabled={isExporting}
          style={{
            padding: '10px 24px',
            backgroundColor: '#fff',
            color: '#333',
            border: '1px solid #ccc',
            borderRadius: 6,
            fontSize: 14,
            fontWeight: 500,
            cursor: 'pointer',
            boxShadow: '0 2px 8px rgba(0,0,0,0.1)',
          }}
        >
          Cancel
        </button>
      </div>

      {/* Instructions */}
      <div
        style={{
          position: 'absolute',
          top: 20,
          left: '50%',
          transform: 'translateX(-50%)',
          backgroundColor: 'rgba(0, 0, 0, 0.8)',
          color: '#fff',
          padding: '12px 20px',
          borderRadius: 8,
          fontSize: 14,
          textAlign: 'center',
        }}
      >
        Drag to position the capture area. Press Esc to cancel.
      </div>
    </div>
  );
};
