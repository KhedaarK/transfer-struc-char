import React, { useMemo, forwardRef, useCallback, useState } from 'react';
import { TransformWrapper, TransformComponent, ReactZoomPanPinchRef } from 'react-zoom-pan-pinch';
import EntityBox from './EntityBox';
import ConnectionLine from './ConnectionLine';
import OwnershipLabel from './OwnershipLabel';
import type { SlideData } from '../types/chart';

interface ChartCanvasProps {
  slideData: SlideData;
}

const ChartCanvas = forwardRef<SVGSVGElement, ChartCanvasProps>(({ slideData }, ref) => {
  const { entities, connections, bounds, title } = slideData;
  const [scale, setScale] = useState(0.8);
  const transformRef = React.useRef<ReactZoomPanPinchRef>(null);

  // Calculate SVG viewBox with padding
  const viewBox = useMemo(() => {
    const padding = 80;
    return {
      x: (bounds.minX || 0) - padding,
      y: (bounds.minY || 0) - padding,
      width: bounds.width + padding * 2,
      height: bounds.height + padding * 2,
    };
  }, [bounds]);

  // Fit to view - scale to fit all content
  const handleFitToView = useCallback(() => {
    if (transformRef.current) {
      transformRef.current.resetTransform();
      // Center and fit
      setTimeout(() => {
        transformRef.current?.centerView(0.7);
      }, 50);
    }
  }, []);

  return (
    <div style={styles.container}>
      <div style={styles.titleBar}>
        <h2 style={styles.slideTitle}>{title}</h2>
        <span style={styles.info}>
          {entities.length} entities, {connections.length} connections
        </span>
      </div>

      <TransformWrapper
        ref={transformRef}
        initialScale={0.8}
        minScale={0.1}
        maxScale={3}
        centerOnInit
        wheel={{ step: 0.1 }}
        onTransformed={(_, state) => setScale(state.scale)}
      >
        {({ zoomIn, zoomOut, resetTransform }) => (
          <>
            <div style={styles.controls}>
              <button onClick={() => zoomOut()} style={styles.controlButton} title="Zoom Out">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <line x1="5" y1="12" x2="19" y2="12" />
                </svg>
              </button>
              <span style={styles.zoomLabel}>{Math.round(scale * 100)}%</span>
              <button onClick={() => zoomIn()} style={styles.controlButton} title="Zoom In">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <line x1="12" y1="5" x2="12" y2="19" />
                  <line x1="5" y1="12" x2="19" y2="12" />
                </svg>
              </button>
              <div style={styles.controlDivider} />
              <button onClick={handleFitToView} style={styles.controlButton} title="Fit to View">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <rect x="3" y="3" width="18" height="18" rx="2" />
                  <path d="M9 3v18M15 3v18M3 9h18M3 15h18" opacity="0.5" />
                </svg>
              </button>
              <button onClick={() => resetTransform()} style={styles.controlButton} title="Reset View">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8" />
                  <path d="M3 3v5h5" />
                </svg>
              </button>
            </div>

            <TransformComponent
              wrapperStyle={styles.wrapper}
              contentStyle={styles.content}
            >
              <svg
                ref={ref}
                viewBox={`${viewBox.x} ${viewBox.y} ${viewBox.width} ${viewBox.height}`}
                width={viewBox.width}
                height={viewBox.height}
                style={styles.svg}
              >
                {/* Definitions */}
                <defs>
                  {/* Figma-style dot pattern */}
                  <pattern
                    id="dots"
                    width="24"
                    height="24"
                    patternUnits="userSpaceOnUse"
                  >
                    <circle cx="12" cy="12" r="1" fill="#d4d4d4" />
                  </pattern>
                  {/* Arrow marker for connection lines */}
                  <marker
                    id="arrowhead"
                    markerWidth="8"
                    markerHeight="6"
                    refX="7"
                    refY="3"
                    orient="auto"
                  >
                    <path d="M0,0 L8,3 L0,6 L2,3 Z" fill="#666" />
                  </marker>
                  {/* Drop shadow for entities */}
                  <filter id="entityShadow" x="-20%" y="-20%" width="140%" height="140%">
                    <feDropShadow dx="0" dy="2" stdDeviation="3" floodOpacity="0.1" />
                  </filter>
                </defs>

                {/* Dot pattern background */}
                <rect
                  x={viewBox.x}
                  y={viewBox.y}
                  width={viewBox.width}
                  height={viewBox.height}
                  fill="#fafafa"
                />
                <rect
                  x={viewBox.x}
                  y={viewBox.y}
                  width={viewBox.width}
                  height={viewBox.height}
                  fill="url(#dots)"
                />

                {/* Draw connections first (below entities) */}
                {connections.map((conn) => (
                  <ConnectionLine key={conn.id} connection={conn} />
                ))}

                {/* Ownership labels */}
                {connections.map((conn) => (
                  <OwnershipLabel key={`label-${conn.id}`} connection={conn} />
                ))}

                {/* Draw entities on top */}
                {entities.map((entity) => (
                  <EntityBox key={entity.id} entity={entity} />
                ))}
              </svg>
            </TransformComponent>
          </>
        )}
      </TransformWrapper>
    </div>
  );
});

ChartCanvas.displayName = 'ChartCanvas';

const styles: Record<string, React.CSSProperties> = {
  container: {
    width: '100%',
    height: '100%',
    display: 'flex',
    flexDirection: 'column',
    background: '#f5f5f5',
  },
  titleBar: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '10px 16px',
    background: '#fff',
    borderBottom: '1px solid #e5e5e5',
    boxShadow: '0 1px 3px rgba(0,0,0,0.05)',
  },
  slideTitle: {
    margin: 0,
    fontSize: '15px',
    fontWeight: 600,
    color: '#1e1e1e',
  },
  info: {
    fontSize: '12px',
    color: '#888',
  },
  controls: {
    position: 'absolute',
    bottom: '16px',
    left: '50%',
    transform: 'translateX(-50%)',
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
    padding: '6px 8px',
    background: 'white',
    borderRadius: '8px',
    boxShadow: '0 2px 8px rgba(0,0,0,0.12)',
    zIndex: 10,
  },
  controlButton: {
    width: '32px',
    height: '32px',
    border: 'none',
    borderRadius: '6px',
    background: 'transparent',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    color: '#333',
    transition: 'background 0.15s',
  },
  zoomLabel: {
    fontSize: '12px',
    fontWeight: 500,
    color: '#666',
    minWidth: '40px',
    textAlign: 'center',
  },
  controlDivider: {
    width: '1px',
    height: '20px',
    background: '#e5e5e5',
    margin: '0 4px',
  },
  wrapper: {
    width: '100%',
    height: '100%',
  },
  content: {
    width: '100%',
    height: '100%',
  },
  svg: {
    display: 'block',
  },
};

export default ChartCanvas;
