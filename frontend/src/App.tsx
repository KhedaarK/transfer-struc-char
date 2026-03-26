import React, { useEffect, useCallback, useState } from 'react';
import axios from 'axios';
import { Sidebar } from './components/panels/Sidebar';
import { InfiniteCanvas } from './components/canvas/InfiniteCanvas';
import { DetailPanel } from './components/panels/DetailPanel';
import { KeyboardShortcutsHelp } from './components/KeyboardShortcutsHelp';
import { SearchOverlay } from './components/SearchOverlay';
import { useCanvasStore } from './stores/canvasStore';
import { getChartData, ChartDataParams } from './api/chartApi';
import { computeLayout, computeLayoutWithCollapsedGroup } from './utils/layoutEngine';
import { computeCollapsedLevels } from './utils/levelCollapse';
import { useKeyboardShortcuts } from './hooks/useKeyboardShortcuts';

const App: React.FC = () => {
  const {
    sessionId,
    chartType,
    jurisdiction,
    businessType,
    selectedEntity,
    direction,
    isLoading,
    setLoading,
    setError,
    setWarnings,
    clearWarnings,
    setRawData,
    setLayoutData,
    fitToView,
    collapseMiddleLevels,
    collapsedGroupExpanded,
  } = useCanvasStore();

  const [showSearch, setShowSearch] = useState(false);

  // Initialize keyboard shortcuts
  const { showHelp, setShowHelp } = useKeyboardShortcuts({
    onSearch: () => setShowSearch(true),
  });

  // Load chart data when session or filters change
  const loadChartData = useCallback(async () => {
    if (!sessionId) return;

    setLoading(true);
    setError(null, null, []);
    clearWarnings();

    try {
      const params: ChartDataParams = {
        sessionId,
        chartType,
        jurisdiction: jurisdiction || undefined,
        businessType: businessType || undefined,
        entity: selectedEntity || undefined,
        direction,
      };

      const response = await getChartData(params);

      if (response.success && response.chartData?.slides?.length > 0) {
        // Handle warnings from the response
        if (response.warnings?.length) {
          setWarnings(response.warnings);
        }

        // Get first slide data (we'll merge all slides for now)
        const allEntities = response.chartData.slides.flatMap((s) => s.entities);
        const allConnections = response.chartData.slides.flatMap((s) => s.connections);

        // Deduplicate entities by id
        const uniqueEntities = Array.from(
          new Map(allEntities.map((e) => [e.id, e])).values()
        );
        const uniqueConnections = Array.from(
          new Map(allConnections.map((c) => [c.id, c])).values()
        );

        setRawData(uniqueEntities, uniqueConnections);

        // Apply level collapsing if enabled and not expanded
        if (collapseMiddleLevels && !collapsedGroupExpanded) {
          const collapsedData = computeCollapsedLevels(
            uniqueEntities,
            uniqueConnections,
            {
              chartType,
              direction,
              selectedEntityId: selectedEntity || undefined,
            }
          );

          if (collapsedData.collapsedGroup) {
            // Compute layout with collapsed group
            const layoutResult = await computeLayoutWithCollapsedGroup(
              collapsedData.visibleEntities,
              collapsedData.visibleConnections,
              collapsedData.collapsedGroup,
              collapsedData.boundaryParentIds,
              collapsedData.boundaryChildIds
            );
            setLayoutData(
              layoutResult.entities,
              layoutResult.connections,
              layoutResult.bounds,
              layoutResult.collapsedGroup
            );
          } else {
            // Not enough levels to collapse, use normal layout
            const layoutResult = await computeLayout(uniqueEntities, uniqueConnections);
            setLayoutData(layoutResult.entities, layoutResult.connections, layoutResult.bounds, null);
          }
        } else {
          // Compute normal layout using ELK.js
          const layoutResult = await computeLayout(uniqueEntities, uniqueConnections);
          setLayoutData(layoutResult.entities, layoutResult.connections, layoutResult.bounds, null);
        }

        // Fit view after layout is computed
        setTimeout(() => {
          fitToView();
        }, 100);
      } else {
        // Handle error response from API
        setError(
          response.error || 'No chart data available',
          response.errorType || null,
          response.suggestions || []
        );
      }
    } catch (err) {
      // Handle axios error with enhanced response data
      if (axios.isAxiosError(err) && err.response?.data) {
        const data = err.response.data;
        setError(
          data.error || 'Failed to load chart data',
          data.errorType || 'server_error',
          data.suggestions || []
        );
      } else {
        setError(
          err instanceof Error ? err.message : 'Failed to load chart data',
          'unknown',
          []
        );
      }
    } finally {
      setLoading(false);
    }
  }, [
    sessionId,
    chartType,
    jurisdiction,
    businessType,
    selectedEntity,
    direction,
    collapseMiddleLevels,
    collapsedGroupExpanded,
    setLoading,
    setError,
    setWarnings,
    clearWarnings,
    setRawData,
    setLayoutData,
    fitToView,
  ]);

  // Trigger data load when session or filters change
  useEffect(() => {
    if (sessionId) {
      loadChartData();
    }
  }, [sessionId, chartType, jurisdiction, businessType, selectedEntity, direction, collapseMiddleLevels, collapsedGroupExpanded, loadChartData]);

  return (
    <div style={styles.container}>
      {/* Sidebar */}
      <Sidebar />

      {/* Main canvas area */}
      <main style={styles.canvasArea}>
        {/* Loading overlay */}
        {isLoading && (
          <div style={styles.loadingOverlay}>
            <div style={styles.loadingSpinner} />
            <span>Loading chart...</span>
          </div>
        )}

        {/* Empty state */}
        {!sessionId && !isLoading && (
          <div style={styles.emptyState}>
            <svg width="64" height="64" viewBox="0 0 24 24" fill="none" stroke="#ccc" strokeWidth="1.5">
              <rect x="3" y="3" width="18" height="18" rx="2" />
              <path d="M3 9h18M9 21V9" />
            </svg>
            <p>Upload an Excel file to view the structure chart</p>
          </div>
        )}

        {/* Infinite Canvas */}
        {sessionId && !isLoading && <InfiniteCanvas />}

        {/* Detail Panel (slide-out) */}
        <DetailPanel />
      </main>

      {/* Global styles for spinner animation */}
      <style>{`
        @keyframes spin {
          to { transform: rotate(360deg); }
        }
      `}</style>

      {/* Keyboard shortcuts help modal */}
      <KeyboardShortcutsHelp isOpen={showHelp} onClose={() => setShowHelp(false)} />

      {/* Global search overlay */}
      <SearchOverlay isOpen={showSearch} onClose={() => setShowSearch(false)} />
    </div>
  );
};

const styles: Record<string, React.CSSProperties> = {
  container: {
    display: 'flex',
    height: '100vh',
    overflow: 'hidden',
    fontFamily: 'system-ui, -apple-system, BlinkMacSystemFont, sans-serif',
  },
  canvasArea: {
    flex: 1,
    position: 'relative',
    overflow: 'hidden',
    backgroundColor: '#f5f5f5',
  },
  loadingOverlay: {
    position: 'absolute',
    top: 0,
    left: 0,
    right: 0,
    bottom: 0,
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    gap: 16,
    backgroundColor: 'rgba(255, 255, 255, 0.9)',
    zIndex: 200,
    fontSize: 14,
    color: '#666',
  },
  loadingSpinner: {
    width: 40,
    height: 40,
    border: '3px solid #e5e5e5',
    borderTopColor: '#1a1a2e',
    borderRadius: '50%',
    animation: 'spin 0.8s linear infinite',
  },
  emptyState: {
    position: 'absolute',
    top: '50%',
    left: '50%',
    transform: 'translate(-50%, -50%)',
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: 20,
    color: '#888',
    fontSize: 15,
    textAlign: 'center',
  },
};

export default App;
