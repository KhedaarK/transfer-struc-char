import React, { useState, useCallback } from 'react';
import { exportPptx } from '../api/chartApi';
import { exportSvgToPdf } from '../utils/pdfExport';

interface Filters {
  chartType: string;
  jurisdiction: string;
  businessType: string;
  entity: string;
  direction: string;
}

interface ExportPanelProps {
  sessionId: string;
  filters: Filters;
  svgRef: React.RefObject<SVGSVGElement>;
  slideTitle?: string;
}

const ExportPanel: React.FC<ExportPanelProps> = ({ sessionId, filters, svgRef, slideTitle }) => {
  const [exporting, setExporting] = useState<'pptx' | 'pdf' | null>(null);
  const [error, setError] = useState<string | null>(null);

  const handleExportPptx = useCallback(async () => {
    setExporting('pptx');
    setError(null);
    try {
      const response = await exportPptx({
        sessionId,
        chartType: filters.chartType,
        jurisdiction: filters.jurisdiction || undefined,
        businessType: filters.businessType || undefined,
        entity: filters.entity || undefined,
        direction: filters.direction,
      });
      if (response.success && response.downloadUrl) {
        window.location.href = response.downloadUrl;
      } else {
        setError(response.error || 'Export failed');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Export failed');
    } finally {
      setExporting(null);
    }
  }, [sessionId, filters]);

  const handleExportPdf = useCallback(async () => {
    if (!svgRef.current) {
      setError('Chart not ready for export');
      return;
    }

    setExporting('pdf');
    setError(null);
    try {
      await exportSvgToPdf(svgRef.current, {
        filename: `${slideTitle || 'structure-chart'}.pdf`,
        orientation: 'landscape',
        title: slideTitle,
      });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'PDF export failed');
    } finally {
      setExporting(null);
    }
  }, [svgRef, slideTitle]);

  return (
    <div style={styles.container}>
      <h3 style={styles.title}>Export</h3>

      <div style={styles.buttons}>
        <button
          onClick={handleExportPptx}
          disabled={exporting !== null}
          style={{
            ...styles.button,
            ...(exporting === 'pptx' ? styles.buttonDisabled : {}),
          }}
        >
          {exporting === 'pptx' ? 'Exporting...' : 'Download PPTX'}
        </button>

        <button
          onClick={handleExportPdf}
          disabled={exporting !== null}
          style={{
            ...styles.button,
            ...styles.buttonSecondary,
            ...(exporting === 'pdf' ? styles.buttonDisabled : {}),
          }}
        >
          {exporting === 'pdf' ? 'Generating PDF...' : 'Download PDF'}
        </button>
      </div>

      {error && <div style={styles.error}>{error}</div>}
    </div>
  );
};

const styles: Record<string, React.CSSProperties> = {
  container: {
    borderTop: '1px solid #eee',
    paddingTop: '16px',
  },
  title: {
    fontSize: '13px',
    fontWeight: 600,
    color: '#333',
    marginBottom: '12px',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  buttons: {
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  button: {
    padding: '10px 16px',
    fontSize: '13px',
    fontWeight: 500,
    border: 'none',
    borderRadius: '6px',
    cursor: 'pointer',
    background: '#1a1a2e',
    color: 'white',
    transition: 'all 0.2s',
  },
  buttonSecondary: {
    background: '#fff',
    color: '#1a1a2e',
    border: '1px solid #1a1a2e',
  },
  buttonDisabled: {
    opacity: 0.6,
    cursor: 'not-allowed',
  },
  error: {
    marginTop: '8px',
    padding: '8px',
    fontSize: '12px',
    color: '#d32f2f',
    background: '#ffebee',
    borderRadius: '4px',
  },
};

export default ExportPanel;
