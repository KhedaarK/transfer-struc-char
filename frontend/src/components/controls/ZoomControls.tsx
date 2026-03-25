import React from 'react';
import { useCanvasStore } from '../../stores/canvasStore';

export const ZoomControls: React.FC = () => {
  const { viewport, zoomIn, zoomOut, fitToView, resetView } = useCanvasStore();

  const zoomPercentage = Math.round(viewport.scale * 100);

  const buttonStyle: React.CSSProperties = {
    width: 36,
    height: 36,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    backgroundColor: '#fff',
    border: '1px solid #e0e0e0',
    borderRadius: 6,
    cursor: 'pointer',
    fontSize: 18,
    color: '#333',
    transition: 'background-color 0.15s',
  };

  const hoverStyle = (e: React.MouseEvent<HTMLButtonElement>) => {
    e.currentTarget.style.backgroundColor = '#f5f5f5';
  };

  const unhoverStyle = (e: React.MouseEvent<HTMLButtonElement>) => {
    e.currentTarget.style.backgroundColor = '#fff';
  };

  return (
    <div
      style={{
        position: 'absolute',
        bottom: 16,
        left: '50%',
        transform: 'translateX(-50%)',
        display: 'flex',
        alignItems: 'center',
        gap: 8,
        padding: '8px 12px',
        backgroundColor: 'rgba(255, 255, 255, 0.95)',
        borderRadius: 10,
        boxShadow: '0 2px 8px rgba(0, 0, 0, 0.12)',
      }}
    >
      {/* Zoom out */}
      <button
        style={buttonStyle}
        onClick={zoomOut}
        onMouseEnter={hoverStyle}
        onMouseLeave={unhoverStyle}
        title="Zoom out"
      >
        <svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor">
          <path d="M3 7.5h10v1H3z" />
        </svg>
      </button>

      {/* Zoom percentage */}
      <div
        style={{
          minWidth: 50,
          textAlign: 'center',
          fontSize: 13,
          fontWeight: 500,
          color: '#333',
          userSelect: 'none',
        }}
      >
        {zoomPercentage}%
      </div>

      {/* Zoom in */}
      <button
        style={buttonStyle}
        onClick={zoomIn}
        onMouseEnter={hoverStyle}
        onMouseLeave={unhoverStyle}
        title="Zoom in"
      >
        <svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor">
          <path d="M7.5 3v4.5H3v1h4.5V13h1V8.5H13v-1H8.5V3z" />
        </svg>
      </button>

      {/* Divider */}
      <div
        style={{
          width: 1,
          height: 24,
          backgroundColor: '#e0e0e0',
          margin: '0 4px',
        }}
      />

      {/* Fit to view */}
      <button
        style={buttonStyle}
        onClick={fitToView}
        onMouseEnter={hoverStyle}
        onMouseLeave={unhoverStyle}
        title="Fit to view"
      >
        <svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor">
          <path d="M2 2h4v1H3v3H2V2zm12 0h-4v1h3v3h1V2zM2 14h4v-1H3v-3H2v4zm12 0h-4v-1h3v-3h1v4z" />
        </svg>
      </button>

      {/* Reset view */}
      <button
        style={buttonStyle}
        onClick={resetView}
        onMouseEnter={hoverStyle}
        onMouseLeave={unhoverStyle}
        title="Reset view (100%)"
      >
        <svg width="16" height="16" viewBox="0 0 16 16" fill="currentColor">
          <path d="M8 3a5 5 0 1 0 4.546 2.914l.908-.42A6 6 0 1 1 8 2v1z" />
          <path d="M8 1v4l3-2-3-2z" />
        </svg>
      </button>
    </div>
  );
};
