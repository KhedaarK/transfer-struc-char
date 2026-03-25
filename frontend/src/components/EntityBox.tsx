import React, { useState } from 'react';
import type { Entity } from '../types/chart';

interface EntityBoxProps {
  entity: Entity;
}

const EntityBox: React.FC<EntityBoxProps> = ({ entity }) => {
  const { position, shapeType, name, jurisdiction } = entity;
  const { left, top, width, height } = position;
  const [isHovered, setIsHovered] = useState(false);

  // Truncate text if too long
  const truncatedName = name.length > 22 ? name.slice(0, 20) + '..' : name;
  const truncatedJurisdiction = jurisdiction.length > 25 ? jurisdiction.slice(0, 23) + '..' : jurisdiction;

  // Center coordinates
  const cx = left + width / 2;
  const cy = top + height / 2;

  // Render shape based on type
  const renderShape = () => {
    const strokeWidth = 1.5;
    const fill = 'white';
    const stroke = '#333';

    switch (shapeType) {
      case 'circle':
        // Ellipse to fit the box dimensions
        return (
          <ellipse
            cx={cx}
            cy={cy}
            rx={width / 2 - strokeWidth}
            ry={height / 2 - strokeWidth}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
        );

      case 'triangle':
        // Upward pointing triangle (partnership)
        const triPoints = [
          `${cx},${top + strokeWidth + 2}`,
          `${left + strokeWidth + 2},${top + height - strokeWidth}`,
          `${left + width - strokeWidth - 2},${top + height - strokeWidth}`,
        ].join(' ');
        return (
          <polygon
            points={triPoints}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
        );

      case 'pentagon':
        // Pentagon (CFC)
        const pentRadius = Math.min(width, height) / 2 - strokeWidth - 1;
        const pentPoints = [];
        for (let i = 0; i < 5; i++) {
          const angle = (Math.PI / 2) + (2 * Math.PI * i) / 5;
          const px = cx + pentRadius * Math.cos(angle);
          const py = cy - pentRadius * Math.sin(angle);
          pentPoints.push(`${px},${py}`);
        }
        return (
          <polygon
            points={pentPoints.join(' ')}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
        );

      case 'diamond':
        // Diamond (Branch)
        const diaPoints = [
          `${cx},${top + strokeWidth + 2}`,
          `${left + width - strokeWidth - 2},${cy}`,
          `${cx},${top + height - strokeWidth - 2}`,
          `${left + strokeWidth + 2},${cy}`,
        ].join(' ');
        return (
          <polygon
            points={diaPoints}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
        );

      case 'hexagon':
        // Hexagon (S-Corp, Trust)
        const hexWidth = width - strokeWidth * 2 - 4;
        const hexPoints = [
          `${left + hexWidth * 0.25 + strokeWidth + 2},${top + strokeWidth + 2}`,
          `${left + hexWidth * 0.75 + strokeWidth + 2},${top + strokeWidth + 2}`,
          `${left + width - strokeWidth - 2},${cy}`,
          `${left + hexWidth * 0.75 + strokeWidth + 2},${top + height - strokeWidth - 2}`,
          `${left + hexWidth * 0.25 + strokeWidth + 2},${top + height - strokeWidth - 2}`,
          `${left + strokeWidth + 2},${cy}`,
        ].join(' ');
        return (
          <polygon
            points={hexPoints}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
        );

      case 'rectangle':
      default:
        return (
          <rect
            x={left}
            y={top}
            width={width}
            height={height}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
            rx={4}
            ry={4}
          />
        );
    }
  };

  return (
    <g
      onMouseEnter={() => setIsHovered(true)}
      onMouseLeave={() => setIsHovered(false)}
      style={{ cursor: 'default' }}
      filter={isHovered ? 'url(#entityShadow)' : undefined}
    >
      {renderShape()}
      {/* Entity name */}
      <text
        x={cx}
        y={cy - 4}
        textAnchor="middle"
        dominantBaseline="middle"
        fontSize="11"
        fontWeight="600"
        fill="#1e1e1e"
        fontFamily="system-ui, -apple-system, sans-serif"
      >
        {truncatedName}
      </text>
      {/* Jurisdiction */}
      <text
        x={cx}
        y={cy + 10}
        textAnchor="middle"
        dominantBaseline="middle"
        fontSize="9"
        fill="#666"
        fontFamily="system-ui, -apple-system, sans-serif"
      >
        {truncatedJurisdiction}
      </text>
    </g>
  );
};

export default EntityBox;
