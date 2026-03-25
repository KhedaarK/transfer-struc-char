import React from 'react';
import type { Connection } from '../types/chart';

interface OwnershipLabelProps {
  connection: Connection;
}

const OwnershipLabel: React.FC<OwnershipLabelProps> = ({ connection }) => {
  const { ownership, labelPosition } = connection;

  // Skip 100% ownership labels to reduce clutter
  if (ownership >= 99.9) return null;

  const labelWidth = 32;
  const labelHeight = 14;
  const x = labelPosition.x - labelWidth / 2;
  const y = labelPosition.y - labelHeight / 2;

  // Format ownership percentage
  const formatted = ownership % 1 === 0
    ? `${ownership}%`
    : `${ownership.toFixed(2)}%`;

  return (
    <g>
      {/* Background rectangle */}
      <rect
        x={x}
        y={y}
        width={labelWidth}
        height={labelHeight}
        fill="white"
        stroke="black"
        strokeWidth={0.5}
        rx={2}
        ry={2}
      />
      {/* Text */}
      <text
        x={labelPosition.x}
        y={labelPosition.y}
        textAnchor="middle"
        dominantBaseline="middle"
        fontSize="8"
        fontWeight="bold"
        fill="black"
      >
        {formatted}
      </text>
    </g>
  );
};

export default OwnershipLabel;
