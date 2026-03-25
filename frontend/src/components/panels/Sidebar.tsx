import React from 'react';
import { FileUpload } from './FileUpload';
import { FilterPanel } from './FilterPanel';
import { useCanvasStore } from '../../stores/canvasStore';

const LegendItem: React.FC<{ shape: string; label: string; color: string }> = ({ shape, label, color }) => (
  <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 11 }}>
    <svg width="20" height="14" viewBox="0 0 20 14">
      {shape === 'rectangle' && (
        <rect x="1" y="1" width="18" height="12" rx="2" fill={color} stroke="#999" strokeWidth="1" />
      )}
      {shape === 'circle' && (
        <ellipse cx="10" cy="7" rx="9" ry="6" fill={color} stroke="#999" strokeWidth="1" />
      )}
      {shape === 'triangle' && (
        <polygon points="10,1 19,13 1,13" fill={color} stroke="#999" strokeWidth="1" />
      )}
      {shape === 'pentagon' && (
        <polygon points="10,1 18,5 15,13 5,13 2,5" fill={color} stroke="#999" strokeWidth="1" />
      )}
      {shape === 'diamond' && (
        <polygon points="10,1 19,7 10,13 1,7" fill={color} stroke="#999" strokeWidth="1" />
      )}
      {shape === 'hexagon' && (
        <polygon points="5,1 15,1 19,7 15,13 5,13 1,7" fill={color} stroke="#999" strokeWidth="1" />
      )}
    </svg>
    <span style={{ color: '#555' }}>{label}</span>
  </div>
);

export const Sidebar: React.FC = () => {
  const { filename, sessionId, error } = useCanvasStore();

  return (
    <div
      style={{
        width: 280,
        height: '100%',
        backgroundColor: '#fff',
        borderRight: '1px solid #e5e5e5',
        display: 'flex',
        flexDirection: 'column',
        overflow: 'hidden',
      }}
    >
      {/* Header */}
      <div
        style={{
          padding: '16px 20px',
          borderBottom: '1px solid #e5e5e5',
          backgroundColor: '#1a1a2e',
          color: '#fff',
        }}
      >
        <h1 style={{ margin: 0, fontSize: 16, fontWeight: 600 }}>
          Structure Charts
        </h1>
        {filename && (
          <div style={{ fontSize: 11, marginTop: 4, opacity: 0.8 }}>
            {filename}
          </div>
        )}
      </div>

      {/* Content */}
      <div
        style={{
          flex: 1,
          overflow: 'auto',
          padding: 20,
          display: 'flex',
          flexDirection: 'column',
          gap: 24,
        }}
      >
        {/* Error message */}
        {error && (
          <div
            style={{
              padding: 12,
              backgroundColor: '#ffebee',
              borderRadius: 6,
              color: '#c62828',
              fontSize: 12,
            }}
          >
            {error}
          </div>
        )}

        {/* File Upload */}
        <div>
          <h3 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#333' }}>
            UPLOAD FILE
          </h3>
          <FileUpload />
        </div>

        {/* Filters */}
        {sessionId && (
          <div>
            <h3 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#333' }}>
              FILTERS
            </h3>
            <FilterPanel />
          </div>
        )}

        {/* Legend */}
        <div>
          <h3 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#333' }}>
            LEGEND
          </h3>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
            <LegendItem shape="rectangle" label="Corporation" color="#FFFFFF" />
            <LegendItem shape="circle" label="LLC / Disregarded" color="#E8F5E9" />
            <LegendItem shape="triangle" label="Partnership" color="#FFF3E0" />
            <LegendItem shape="pentagon" label="CFC" color="#E3F2FD" />
            <LegendItem shape="diamond" label="Branch" color="#FCE4EC" />
            <LegendItem shape="hexagon" label="S-Corp / Trust" color="#F3E5F5" />
          </div>
        </div>

        {/* Keyboard shortcuts */}
        <div>
          <h3 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#333' }}>
            SHORTCUTS
          </h3>
          <div style={{ fontSize: 11, color: '#666', lineHeight: 1.8 }}>
            <div><kbd style={kbdStyle}>Space</kbd> + drag: Pan</div>
            <div><kbd style={kbdStyle}>Scroll</kbd>: Zoom</div>
            <div><kbd style={kbdStyle}>Esc</kbd>: Deselect</div>
            <div><kbd style={kbdStyle}>Click</kbd>: Select entity</div>
          </div>
        </div>
      </div>
    </div>
  );
};

const kbdStyle: React.CSSProperties = {
  display: 'inline-block',
  padding: '2px 6px',
  backgroundColor: '#f5f5f5',
  border: '1px solid #ddd',
  borderRadius: 3,
  fontSize: 10,
  fontFamily: 'monospace',
};
