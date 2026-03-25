import React from 'react';
import type { CanvasBounds } from '../../stores/canvasStore';

interface CanvasBackgroundProps {
  bounds: CanvasBounds;
}

export const CanvasBackground: React.FC<CanvasBackgroundProps> = ({ bounds }) => {
  const gridSize = 24;
  const dotRadius = 1;

  // Calculate grid coverage
  const startX = Math.floor(bounds.minX / gridSize) * gridSize;
  const startY = Math.floor(bounds.minY / gridSize) * gridSize;
  const endX = Math.ceil(bounds.maxX / gridSize) * gridSize;
  const endY = Math.ceil(bounds.maxY / gridSize) * gridSize;

  const width = endX - startX || 2000;
  const height = endY - startY || 2000;

  return (
    <svg
      style={{
        position: 'absolute',
        top: startY,
        left: startX,
        width,
        height,
        pointerEvents: 'none',
      }}
    >
      <defs>
        <pattern
          id="dotPattern"
          width={gridSize}
          height={gridSize}
          patternUnits="userSpaceOnUse"
        >
          <circle
            cx={gridSize / 2}
            cy={gridSize / 2}
            r={dotRadius}
            fill="#ddd"
          />
        </pattern>
      </defs>
      <rect
        x={0}
        y={0}
        width={width}
        height={height}
        fill="#fafafa"
      />
      <rect
        x={0}
        y={0}
        width={width}
        height={height}
        fill="url(#dotPattern)"
      />
    </svg>
  );
};
