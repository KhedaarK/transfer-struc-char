import React, { useCallback, useRef } from 'react';
import { useCanvasStore } from '../../stores/canvasStore';

const MINIMAP_WIDTH = 180;
const MINIMAP_HEIGHT = 120;

export const Minimap: React.FC = () => {
  const minimapRef = useRef<HTMLDivElement>(null);

  const {
    entities,
    bounds,
    viewport,
    containerSize,
    setViewport,
  } = useCanvasStore();

  // Don't render if no entities
  if (entities.length === 0 || bounds.width === 0) {
    return null;
  }

  // Calculate scale to fit content in minimap
  const scaleX = (MINIMAP_WIDTH - 20) / bounds.width;
  const scaleY = (MINIMAP_HEIGHT - 20) / bounds.height;
  const minimapScale = Math.min(scaleX, scaleY);

  // Calculate viewport rectangle in minimap coordinates
  const viewportWidth = containerSize.width / viewport.scale;
  const viewportHeight = containerSize.height / viewport.scale;
  const viewportX = -viewport.x / viewport.scale;
  const viewportY = -viewport.y / viewport.scale;

  // Convert to minimap coordinates
  const viewRectX = (viewportX - bounds.minX) * minimapScale + 10;
  const viewRectY = (viewportY - bounds.minY) * minimapScale + 10;
  const viewRectWidth = viewportWidth * minimapScale;
  const viewRectHeight = viewportHeight * minimapScale;

  // Handle click to navigate
  const handleMinimapClick = useCallback((e: React.MouseEvent) => {
    const rect = minimapRef.current?.getBoundingClientRect();
    if (!rect) return;

    const clickX = e.clientX - rect.left;
    const clickY = e.clientY - rect.top;

    // Convert minimap coords to canvas coords
    const canvasX = (clickX - 10) / minimapScale + bounds.minX;
    const canvasY = (clickY - 10) / minimapScale + bounds.minY;

    // Center viewport on clicked point
    const newViewportX = -(canvasX * viewport.scale - containerSize.width / 2);
    const newViewportY = -(canvasY * viewport.scale - containerSize.height / 2);

    setViewport({ x: newViewportX, y: newViewportY });
  }, [minimapScale, bounds, viewport.scale, containerSize, setViewport]);

  return (
    <div
      ref={minimapRef}
      onClick={handleMinimapClick}
      style={{
        position: 'absolute',
        bottom: 16,
        right: 16,
        width: MINIMAP_WIDTH,
        height: MINIMAP_HEIGHT,
        backgroundColor: 'rgba(255, 255, 255, 0.95)',
        borderRadius: 8,
        boxShadow: '0 2px 8px rgba(0, 0, 0, 0.12)',
        cursor: 'pointer',
        overflow: 'hidden',
      }}
    >
      {/* Minimap content */}
      <svg
        width={MINIMAP_WIDTH}
        height={MINIMAP_HEIGHT}
        style={{ display: 'block' }}
      >
        {/* Background */}
        <rect
          x={0}
          y={0}
          width={MINIMAP_WIDTH}
          height={MINIMAP_HEIGHT}
          fill="#fafafa"
        />

        {/* Entity dots */}
        {entities.map((entity) => {
          const dotX = (entity.x - bounds.minX + entity.width / 2) * minimapScale + 10;
          const dotY = (entity.y - bounds.minY + entity.height / 2) * minimapScale + 10;
          return (
            <circle
              key={entity.id}
              cx={dotX}
              cy={dotY}
              r={3}
              fill="#666"
            />
          );
        })}

        {/* Viewport rectangle */}
        <rect
          x={Math.max(0, viewRectX)}
          y={Math.max(0, viewRectY)}
          width={Math.min(viewRectWidth, MINIMAP_WIDTH)}
          height={Math.min(viewRectHeight, MINIMAP_HEIGHT)}
          fill="rgba(33, 150, 243, 0.15)"
          stroke="#2196F3"
          strokeWidth={1.5}
          rx={2}
        />
      </svg>

      {/* Label */}
      <div
        style={{
          position: 'absolute',
          top: 4,
          left: 6,
          fontSize: 9,
          color: '#999',
          textTransform: 'uppercase',
          letterSpacing: '0.5px',
          fontWeight: 500,
        }}
      >
        Overview
      </div>
    </div>
  );
};
