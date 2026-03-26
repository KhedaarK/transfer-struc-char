import React, { useState, useCallback, useEffect } from 'react';
import { FileUpload } from './FileUpload';
import { FilterPanel } from './FilterPanel';
import { useCanvasStore } from '../../stores/canvasStore';
import { exportPptx } from '../../api/chartApi';
import { exportChartToPdf } from '../../utils/pdfExport';

const SIDEBAR_COLLAPSED_KEY = 'sidebar-collapsed';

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
  const {
    filename,
    sessionId,
    error,
    errorType,
    suggestions,
    warnings,
    setFilters,
    filterOptions,
    chartType,
    jurisdiction,
    businessType,
    selectedEntity,
    direction,
    collapseMiddleLevels,
    entities,
    connections,
    bounds,
    collapsedGroup,
  } = useCanvasStore();

  const [isExporting, setIsExporting] = useState(false);
  const [exportError, setExportError] = useState<string | null>(null);
  const [isPdfExporting, setIsPdfExporting] = useState(false);
  const [pdfExportError, setPdfExportError] = useState<string | null>(null);
  const [isCollapsed, setIsCollapsed] = useState(() => {
    const saved = localStorage.getItem(SIDEBAR_COLLAPSED_KEY);
    return saved === 'true';
  });

  useEffect(() => {
    localStorage.setItem(SIDEBAR_COLLAPSED_KEY, String(isCollapsed));
  }, [isCollapsed]);

  const handleExportPptx = useCallback(async () => {
    if (!sessionId) return;

    setIsExporting(true);
    setExportError(null);

    try {
      const response = await exportPptx({
        sessionId,
        chartType,
        jurisdiction: jurisdiction || undefined,
        businessType: businessType || undefined,
        entity: selectedEntity || undefined,
        direction,
        collapseMiddleLevels,
      });

      if (response.success && response.downloadUrl) {
        window.location.href = response.downloadUrl;
      } else {
        setExportError(response.error || 'Export failed');
      }
    } catch (err) {
      setExportError(err instanceof Error ? err.message : 'Export failed');
    } finally {
      setIsExporting(false);
    }
  }, [sessionId, chartType, jurisdiction, businessType, selectedEntity, direction, collapseMiddleLevels]);

  const handleExportPdf = useCallback(async () => {
    if (entities.length === 0) return;

    setIsPdfExporting(true);
    setPdfExportError(null);

    try {
      await exportChartToPdf({
        entities,
        connections,
        bounds,
        collapsedGroup,
        filename: `${filename?.replace(/\.xlsx?$/i, '') || 'structure-chart'}.pdf`,
        title: filename?.replace(/\.xlsx?$/i, '') || 'Structure Chart',
      });
    } catch (err) {
      setPdfExportError(err instanceof Error ? err.message : 'PDF export failed');
    } finally {
      setIsPdfExporting(false);
    }
  }, [entities, connections, bounds, collapsedGroup, filename]);

  const handleSuggestionClick = (suggestion: string) => {
    // Determine which filter to set based on available options
    if (filterOptions?.jurisdictions.includes(suggestion)) {
      setFilters({ jurisdiction: suggestion, chartType: 'jurisdiction' });
    } else if (filterOptions?.businessTypes.includes(suggestion)) {
      setFilters({ businessType: suggestion, chartType: 'business' });
    } else if (filterOptions?.entities.includes(suggestion)) {
      setFilters({ selectedEntity: suggestion, chartType: 'entity' });
    }
  };

  const getErrorIcon = () => {
    switch (errorType) {
      case 'no_results': return '🔍';
      case 'missing_filter': return '⚙️';
      case 'invalid_value': return '⚠️';
      default: return '❌';
    }
  };

  return (
    <div
      style={{
        width: isCollapsed ? 56 : 280,
        height: '100%',
        backgroundColor: '#fff',
        borderRight: '1px solid #e5e5e5',
        display: 'flex',
        flexDirection: 'column',
        overflow: 'hidden',
        transition: 'width 0.2s ease',
      }}
    >
      {/* Header */}
      <div
        style={{
          padding: isCollapsed ? '16px 12px' : '16px 20px',
          borderBottom: '1px solid #e5e5e5',
          backgroundColor: '#1a1a2e',
          color: '#fff',
          display: 'flex',
          alignItems: 'center',
          justifyContent: isCollapsed ? 'center' : 'space-between',
          gap: 8,
        }}
      >
        {!isCollapsed && (
          <div style={{ flex: 1, minWidth: 0 }}>
            <h1 style={{ margin: 0, fontSize: 16, fontWeight: 600 }}>
              Structure Charts
            </h1>
            {filename && (
              <div style={{ fontSize: 11, marginTop: 4, opacity: 0.8, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {filename}
              </div>
            )}
          </div>
        )}
        <button
          onClick={() => setIsCollapsed(!isCollapsed)}
          style={{
            background: 'rgba(255,255,255,0.1)',
            border: 'none',
            borderRadius: 4,
            padding: 6,
            cursor: 'pointer',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            color: '#fff',
            flexShrink: 0,
          }}
          title={isCollapsed ? 'Expand sidebar' : 'Collapse sidebar'}
        >
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            {isCollapsed ? (
              <polyline points="9 18 15 12 9 6" />
            ) : (
              <polyline points="15 18 9 12 15 6" />
            )}
          </svg>
        </button>
      </div>

      {/* Content */}
      {isCollapsed ? (
        <div style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', padding: '16px 0', gap: 16 }}>
          {/* File indicator */}
          {filename && (
            <div
              style={{
                width: 32,
                height: 32,
                borderRadius: 6,
                backgroundColor: '#e3f2fd',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
              }}
              title={filename}
            >
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#1976d2" strokeWidth="2">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
                <polyline points="14 2 14 8 20 8" />
              </svg>
            </div>
          )}

          {/* Filter indicator */}
          {sessionId && (chartType !== 'all' || jurisdiction || businessType || selectedEntity) && (
            <div
              style={{
                width: 32,
                height: 32,
                borderRadius: 6,
                backgroundColor: '#fff3e0',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
              }}
              title="Filters active"
            >
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#f57c00" strokeWidth="2">
                <polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3" />
              </svg>
            </div>
          )}

          {/* Export button */}
          {sessionId && (
            <button
              onClick={handleExportPptx}
              disabled={isExporting}
              style={{
                width: 32,
                height: 32,
                borderRadius: 6,
                backgroundColor: '#1a1a2e',
                border: 'none',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                cursor: isExporting ? 'wait' : 'pointer',
              }}
              title="Export PPTX"
            >
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#fff" strokeWidth="2">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
                <polyline points="7 10 12 15 17 10" />
                <line x1="12" y1="15" x2="12" y2="3" />
              </svg>
            </button>
          )}

          {/* Expand button at bottom */}
          <div style={{ flex: 1 }} />
          <button
            onClick={() => setIsCollapsed(false)}
            style={{
              width: 32,
              height: 32,
              borderRadius: 6,
              backgroundColor: '#f5f5f5',
              border: '1px solid #ddd',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              cursor: 'pointer',
            }}
            title="Expand sidebar"
          >
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#666" strokeWidth="2">
              <polyline points="9 18 15 12 9 6" />
            </svg>
          </button>
        </div>
      ) : (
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
        {/* Error message with suggestions */}
        {error && (
          <div
            style={{
              padding: 12,
              backgroundColor: '#fff3e0',
              border: '1px solid #ffb74d',
              borderRadius: 6,
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: suggestions?.length ? 10 : 0 }}>
              <span style={{ fontSize: 16 }}>{getErrorIcon()}</span>
              <span style={{ color: '#e65100', fontSize: 12, fontWeight: 500 }}>{error}</span>
            </div>
            {suggestions && suggestions.length > 0 && (
              <div>
                <div style={{ fontSize: 11, color: '#666', marginBottom: 8 }}>
                  Try one of these:
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
                  {suggestions.slice(0, 5).map((suggestion, idx) => (
                    <button
                      key={idx}
                      onClick={() => handleSuggestionClick(suggestion)}
                      style={{
                        padding: '4px 10px',
                        backgroundColor: '#fff',
                        border: '1px solid #ffb74d',
                        borderRadius: 12,
                        fontSize: 11,
                        cursor: 'pointer',
                        transition: 'all 0.2s',
                      }}
                      onMouseOver={(e) => {
                        e.currentTarget.style.backgroundColor = '#fff8e1';
                      }}
                      onMouseOut={(e) => {
                        e.currentTarget.style.backgroundColor = '#fff';
                      }}
                    >
                      {suggestion}
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Warnings */}
        {warnings && warnings.length > 0 && (
          <div
            style={{
              padding: 12,
              backgroundColor: '#e3f2fd',
              border: '1px solid #64b5f6',
              borderRadius: 6,
            }}
          >
            {warnings.map((warning, idx) => (
              <div key={idx} style={{ display: 'flex', alignItems: 'flex-start', gap: 8 }}>
                <span style={{ fontSize: 14 }}>ℹ️</span>
                <span style={{ color: '#1565c0', fontSize: 11 }}>{warning}</span>
              </div>
            ))}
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

        {/* Export */}
        {sessionId && (
          <div>
            <h3 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#333' }}>
              EXPORT
            </h3>
            <button
              onClick={handleExportPptx}
              disabled={isExporting}
              style={{
                width: '100%',
                padding: '10px 16px',
                backgroundColor: isExporting ? '#ccc' : '#1a1a2e',
                color: '#fff',
                border: 'none',
                borderRadius: 6,
                fontSize: 13,
                fontWeight: 500,
                cursor: isExporting ? 'wait' : 'pointer',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                gap: 8,
                transition: 'background-color 0.2s',
              }}
              onMouseOver={(e) => {
                if (!isExporting) e.currentTarget.style.backgroundColor = '#2a2a4e';
              }}
              onMouseOut={(e) => {
                if (!isExporting) e.currentTarget.style.backgroundColor = '#1a1a2e';
              }}
            >
              {isExporting ? (
                <>
                  <span style={{
                    width: 14,
                    height: 14,
                    border: '2px solid #fff',
                    borderTopColor: 'transparent',
                    borderRadius: '50%',
                    animation: 'spin 0.8s linear infinite'
                  }} />
                  Exporting...
                </>
              ) : (
                <>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
                    <polyline points="7 10 12 15 17 10" />
                    <line x1="12" y1="15" x2="12" y2="3" />
                  </svg>
                  Download PPTX
                </>
              )}
            </button>
            {exportError && (
              <div style={{
                marginTop: 8,
                padding: 8,
                backgroundColor: '#ffebee',
                borderRadius: 4,
                color: '#c62828',
                fontSize: 11
              }}>
                {exportError}
              </div>
            )}

            {/* PDF Export Button */}
            <button
              onClick={handleExportPdf}
              disabled={isPdfExporting || entities.length === 0}
              style={{
                width: '100%',
                marginTop: 8,
                padding: '10px 16px',
                backgroundColor: isPdfExporting ? '#ccc' : '#1a1a2e',
                color: '#fff',
                border: 'none',
                borderRadius: 6,
                fontSize: 13,
                fontWeight: 500,
                cursor: isPdfExporting ? 'wait' : 'pointer',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                gap: 8,
                transition: 'background-color 0.2s',
              }}
              onMouseOver={(e) => {
                if (!isPdfExporting) e.currentTarget.style.backgroundColor = '#2a2a4e';
              }}
              onMouseOut={(e) => {
                if (!isPdfExporting) e.currentTarget.style.backgroundColor = '#1a1a2e';
              }}
            >
              {isPdfExporting ? (
                <>
                  <span style={{
                    width: 14,
                    height: 14,
                    border: '2px solid #fff',
                    borderTopColor: 'transparent',
                    borderRadius: '50%',
                    animation: 'spin 0.8s linear infinite'
                  }} />
                  Exporting...
                </>
              ) : (
                <>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
                    <polyline points="14 2 14 8 20 8" />
                    <line x1="12" y1="18" x2="12" y2="12" />
                    <line x1="9" y1="15" x2="15" y2="15" />
                  </svg>
                  Download PDF
                </>
              )}
            </button>
            {pdfExportError && (
              <div style={{
                marginTop: 8,
                padding: 8,
                backgroundColor: '#ffebee',
                borderRadius: 4,
                color: '#c62828',
                fontSize: 11
              }}>
                {pdfExportError}
              </div>
            )}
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
      )}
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
