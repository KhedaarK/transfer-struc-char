import React from 'react';
import type { Connection } from '../types/chart';

interface ConnectionLineProps {
  connection: Connection;
}

const ConnectionLine: React.FC<ConnectionLineProps> = ({ connection }) => {
  const { path } = connection;

  if (path.length < 2) return null;

  // Build SVG path from points with slight curve at corners
  const buildPath = () => {
    if (path.length < 2) return '';

    let d = `M ${path[0].x} ${path[0].y}`;

    for (let i = 1; i < path.length; i++) {
      d += ` L ${path[i].x} ${path[i].y}`;
    }

    return d;
  };

  return (
    <path
      d={buildPath()}
      fill="none"
      stroke="#666"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      markerEnd="url(#arrowhead)"
    />
  );
};

export default ConnectionLine;
