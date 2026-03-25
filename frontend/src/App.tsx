import React, { useState, useCallback, useRef } from 'react';
import FileUpload from './components/FileUpload';
import FilterPanel from './components/FilterPanel';
import ExportPanel from './components/ExportPanel';
import ChartCanvas from './components/ChartCanvas';
import { uploadFile, getChartData, ChartDataParams } from './api/chartApi';
import type { ChartData, FilterOptions } from './types/chart';

const App: React.FC = () => {
  const [sessionId, setSessionId] = useState<string | null>(null);
  const [filename, setFilename] = useState<string>('');
  const [options, setOptions] = useState<FilterOptions | null>(null);
  const [chartData, setChartData] = useState<ChartData | null>(null);
  const [currentSlide, setCurrentSlide] = useState(0);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Ref for SVG canvas (used for PDF export)
  const svgRef = useRef<SVGSVGElement>(null);

  // Current filter state
  const [filters, setFilters] = useState({
    chartType: 'all',
    jurisdiction: '',
    businessType: '',
    entity: '',
    direction: 'both',
  });

  const handleFileUpload = useCallback(async (file: File) => {
    setLoading(true);
    setError(null);
    try {
      const response = await uploadFile(file);
      if (response.success) {
        setSessionId(response.sessionId);
        setFilename(response.filename);
        setOptions(response.options);
        // Auto-load chart data
        await loadChartData(response.sessionId, filters);
      } else {
        setError(response.error || 'Upload failed');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Upload failed');
    } finally {
      setLoading(false);
    }
  }, [filters]);

  const loadChartData = useCallback(async (sid: string, f: typeof filters) => {
    setLoading(true);
    setError(null);
    try {
      const params: ChartDataParams = {
        sessionId: sid,
        chartType: f.chartType,
        jurisdiction: f.jurisdiction || undefined,
        businessType: f.businessType || undefined,
        entity: f.entity || undefined,
        direction: f.direction,
      };
      const response = await getChartData(params);
      if (response.success) {
        setChartData(response.chartData);
        setCurrentSlide(0);
      } else {
        setError(response.error || 'Failed to load chart data');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load chart data');
    } finally {
      setLoading(false);
    }
  }, []);

  const handleFilterChange = useCallback((newFilters: typeof filters) => {
    setFilters(newFilters);
    if (sessionId) {
      loadChartData(sessionId, newFilters);
    }
  }, [sessionId, loadChartData]);

  const currentSlideData = chartData?.slides?.[currentSlide] || null;

  return (
    <div style={styles.container}>
      <header style={styles.header}>
        <h1 style={styles.title}>Structure Chart Viewer</h1>
        {filename && <span style={styles.filename}>{filename}</span>}
      </header>

      <div style={styles.main}>
        {/* Sidebar */}
        <aside style={styles.sidebar}>
          <FileUpload onUpload={handleFileUpload} loading={loading} />

          {options && (
            <FilterPanel
              options={options}
              filters={filters}
              onChange={handleFilterChange}
            />
          )}

          {sessionId && (
            <ExportPanel
              sessionId={sessionId}
              filters={filters}
              svgRef={svgRef}
              slideTitle={currentSlideData?.title}
            />
          )}

          {/* Slide navigation */}
          {chartData && chartData.slides.length > 1 && (
            <div style={styles.slideNav}>
              <h3 style={styles.sectionTitle}>Slides</h3>
              <div style={styles.slideButtons}>
                {chartData.slides.map((slide, idx) => (
                  <button
                    key={idx}
                    onClick={() => setCurrentSlide(idx)}
                    style={{
                      ...styles.slideButton,
                      ...(idx === currentSlide ? styles.slideButtonActive : {}),
                    }}
                  >
                    {idx + 1}. {slide.title}
                  </button>
                ))}
              </div>
            </div>
          )}
        </aside>

        {/* Main chart area */}
        <main style={styles.chartArea}>
          {error && (
            <div style={styles.error}>
              {error}
            </div>
          )}

          {loading && (
            <div style={styles.loading}>
              <div style={styles.loadingSpinner} />
              <span>Loading chart...</span>
            </div>
          )}

          {!loading && !chartData && !error && (
            <div style={styles.placeholder}>
              <div style={styles.placeholderIcon}>
                <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="#ccc" strokeWidth="1.5">
                  <rect x="3" y="3" width="18" height="18" rx="2" />
                  <path d="M3 9h18M9 21V9" />
                </svg>
              </div>
              <p style={styles.placeholderText}>Upload an Excel file to view the structure chart</p>
            </div>
          )}

          {!loading && currentSlideData && (
            <ChartCanvas ref={svgRef} slideData={currentSlideData} />
          )}
        </main>
      </div>
    </div>
  );
};

const styles: Record<string, React.CSSProperties> = {
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100vh',
    overflow: 'hidden',
    fontFamily: 'system-ui, -apple-system, BlinkMacSystemFont, sans-serif',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: '20px',
    padding: '12px 20px',
    background: '#1a1a2e',
    color: 'white',
    borderBottom: '1px solid #333',
  },
  title: {
    margin: 0,
    fontSize: '18px',
    fontWeight: 600,
    letterSpacing: '-0.02em',
  },
  filename: {
    fontSize: '13px',
    color: '#aaa',
    background: '#2a2a4e',
    padding: '4px 12px',
    borderRadius: '4px',
  },
  main: {
    display: 'flex',
    flex: 1,
    overflow: 'hidden',
  },
  sidebar: {
    width: '280px',
    background: '#fff',
    borderRight: '1px solid #e5e5e5',
    padding: '16px',
    overflowY: 'auto',
    display: 'flex',
    flexDirection: 'column',
    gap: '16px',
    boxShadow: '2px 0 8px rgba(0,0,0,0.03)',
  },
  chartArea: {
    flex: 1,
    background: '#f5f5f5',
    position: 'relative',
    overflow: 'hidden',
  },
  error: {
    position: 'absolute',
    top: '20px',
    left: '50%',
    transform: 'translateX(-50%)',
    background: '#f44336',
    color: 'white',
    padding: '12px 24px',
    borderRadius: '6px',
    fontSize: '14px',
    zIndex: 100,
    boxShadow: '0 4px 12px rgba(244, 67, 54, 0.3)',
  },
  loading: {
    position: 'absolute',
    top: '50%',
    left: '50%',
    transform: 'translate(-50%, -50%)',
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '12px',
    fontSize: '14px',
    color: '#666',
  },
  loadingSpinner: {
    width: '32px',
    height: '32px',
    border: '3px solid #e5e5e5',
    borderTopColor: '#1a1a2e',
    borderRadius: '50%',
    animation: 'spin 0.8s linear infinite',
  },
  placeholder: {
    position: 'absolute',
    top: '50%',
    left: '50%',
    transform: 'translate(-50%, -50%)',
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '16px',
  },
  placeholderIcon: {
    opacity: 0.5,
  },
  placeholderText: {
    fontSize: '15px',
    color: '#888',
    textAlign: 'center',
    margin: 0,
  },
  slideNav: {
    borderTop: '1px solid #eee',
    paddingTop: '16px',
  },
  sectionTitle: {
    fontSize: '13px',
    fontWeight: 600,
    color: '#333',
    marginBottom: '8px',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  slideButtons: {
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
  },
  slideButton: {
    padding: '8px 12px',
    background: '#f5f5f5',
    border: '1px solid #e5e5e5',
    borderRadius: '6px',
    textAlign: 'left',
    cursor: 'pointer',
    fontSize: '12px',
    color: '#333',
    transition: 'all 0.15s',
  },
  slideButtonActive: {
    background: '#1a1a2e',
    color: 'white',
    borderColor: '#1a1a2e',
  },
};

export default App;
