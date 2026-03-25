import React from 'react';
import type { LayoutConnection } from '../../stores/canvasStore';

interface ConnectionLineProps {
  connection: LayoutConnection;
  offsetX: number;
  offsetY: number;
}

export const ConnectionLine: React.FC<ConnectionLineProps> = ({
  connection,
  offsetX,
  offsetY,
}) => {
  const { points, ownership } = connection;

  if (points.length < 2) return null;

  // Build path string
  const pathData = points
    .map((point, i) => {
      const x = point.x + offsetX;
      const y = point.y + offsetY;
      return i === 0 ? `M ${x} ${y}` : `L ${x} ${y}`;
    })
    .join(' ');

  // Calculate label position (middle of path)
  const midIndex = Math.floor(points.length / 2);
  const labelPoint = points[midIndex];
  const labelX = labelPoint.x + offsetX;
  const labelY = labelPoint.y + offsetY;

  // Hide 100% ownership labels
  const showLabel = ownership < 100;

  return (
    <g className="connection-line">
      {/* Connection path */}
      <path
        d={pathData}
        fill="none"
        stroke="#666"
        strokeWidth={1.5}
        strokeLinecap="round"
        strokeLinejoin="round"
        markerEnd="url(#arrowhead)"
      />

      {/* Ownership label */}
      {showLabel && (
        <g>
          {/* Label background */}
          <rect
            x={labelX - 18}
            y={labelY - 10}
            width={36}
            height={20}
            rx={4}
            fill="white"
            stroke="#ccc"
            strokeWidth={1}
          />
          {/* Label text */}
          <text
            x={labelX}
            y={labelY}
            textAnchor="middle"
            dominantBaseline="middle"
            fill="#333"
            fontSize={10}
            fontWeight={500}
            fontFamily="system-ui, -apple-system, sans-serif"
          >
            {ownership.toFixed(0)}%
          </text>
        </g>
      )}
    </g>
  );
};
