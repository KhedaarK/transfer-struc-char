import React, { useCallback } from 'react';
import type { LayoutEntity } from '../../stores/canvasStore';

interface EntityNodeProps {
  entity: LayoutEntity;
  isSelected: boolean;
  isHovered: boolean;
  onSelect: (id: string | null) => void;
  onHover: (id: string | null) => void;
  offsetX: number;
  offsetY: number;
}

// Truncate text to fit in box
const truncate = (text: string, maxLength: number): string => {
  if (text.length <= maxLength) return text;
  return text.substring(0, maxLength - 2) + '...';
};

// Shape path generators
const getShapePath = (
  shapeType: string,
  width: number,
  height: number,
  x: number,
  y: number
): string => {
  const cx = x + width / 2;
  const cy = y + height / 2;

  switch (shapeType) {
    case 'circle': {
      // Ellipse approximated with bezier curves
      const rx = width / 2;
      const ry = height / 2;
      const kappa = 0.5522848;
      const ox = rx * kappa;
      const oy = ry * kappa;
      return `
        M ${cx - rx} ${cy}
        C ${cx - rx} ${cy - oy}, ${cx - ox} ${cy - ry}, ${cx} ${cy - ry}
        C ${cx + ox} ${cy - ry}, ${cx + rx} ${cy - oy}, ${cx + rx} ${cy}
        C ${cx + rx} ${cy + oy}, ${cx + ox} ${cy + ry}, ${cx} ${cy + ry}
        C ${cx - ox} ${cy + ry}, ${cx - rx} ${cy + oy}, ${cx - rx} ${cy}
        Z
      `;
    }

    case 'triangle': {
      // Upward pointing triangle
      return `
        M ${cx} ${y}
        L ${x + width} ${y + height}
        L ${x} ${y + height}
        Z
      `;
    }

    case 'pentagon': {
      // 5-sided polygon
      const r = Math.min(width, height) / 2;
      const points = [];
      for (let i = 0; i < 5; i++) {
        const angle = (i * 2 * Math.PI) / 5 - Math.PI / 2;
        points.push(`${cx + r * Math.cos(angle)} ${cy + r * Math.sin(angle)}`);
      }
      return `M ${points.join(' L ')} Z`;
    }

    case 'diamond': {
      // Diamond shape
      return `
        M ${cx} ${y}
        L ${x + width} ${cy}
        L ${cx} ${y + height}
        L ${x} ${cy}
        Z
      `;
    }

    case 'hexagon': {
      // 6-sided polygon
      const rh = width / 2;
      const rv = height / 2;
      const points = [];
      for (let i = 0; i < 6; i++) {
        const angle = (i * Math.PI) / 3;
        points.push(`${cx + rh * Math.cos(angle)} ${cy + rv * Math.sin(angle)}`);
      }
      return `M ${points.join(' L ')} Z`;
    }

    case 'rectangle':
    default: {
      // Rounded rectangle
      const r = 6;
      return `
        M ${x + r} ${y}
        L ${x + width - r} ${y}
        Q ${x + width} ${y}, ${x + width} ${y + r}
        L ${x + width} ${y + height - r}
        Q ${x + width} ${y + height}, ${x + width - r} ${y + height}
        L ${x + r} ${y + height}
        Q ${x} ${y + height}, ${x} ${y + height - r}
        L ${x} ${y + r}
        Q ${x} ${y}, ${x + r} ${y}
        Z
      `;
    }
  }
};

// Fill color based on shape type
const getFillColor = (shapeType: string): string => {
  switch (shapeType) {
    case 'circle':
      return '#E8F5E9'; // Light green
    case 'triangle':
      return '#FFF3E0'; // Light orange
    case 'pentagon':
      return '#E3F2FD'; // Light blue
    case 'diamond':
      return '#FCE4EC'; // Light pink
    case 'hexagon':
      return '#F3E5F5'; // Light purple
    case 'rectangle':
    default:
      return '#FFFFFF'; // White
  }
};

export const EntityNode: React.FC<EntityNodeProps> = ({
  entity,
  isSelected,
  isHovered,
  onSelect,
  onHover,
  offsetX,
  offsetY,
}) => {
  const { x, y, width, height, name, jurisdiction, shapeType, entityCode } = entity;

  const adjustedX = x + offsetX;
  const adjustedY = y + offsetY;

  const handleClick = useCallback((e: React.MouseEvent) => {
    e.stopPropagation();
    onSelect(entity.id);
  }, [entity.id, onSelect]);

  const handleMouseEnter = useCallback(() => {
    onHover(entity.id);
  }, [entity.id, onHover]);

  const handleMouseLeave = useCallback(() => {
    onHover(null);
  }, [onHover]);

  const shapePath = getShapePath(shapeType, width, height, adjustedX, adjustedY);
  const fillColor = getFillColor(shapeType);

  // Text positioning
  const textX = adjustedX + width / 2;
  const nameY = adjustedY + height / 2 - 10;
  const codeY = adjustedY + height / 2 + 4;
  const jurisdictionY = adjustedY + height / 2 + 18;

  // Border styling
  const strokeColor = isSelected ? '#2196F3' : isHovered ? '#666' : '#999';
  const strokeWidth = isSelected ? 2.5 : isHovered ? 2 : 1.5;

  return (
    <g
      className="entity-node"
      onClick={handleClick}
      onMouseEnter={handleMouseEnter}
      onMouseLeave={handleMouseLeave}
      style={{ cursor: 'pointer' }}
    >
      {/* Drop shadow when selected or hovered */}
      {(isSelected || isHovered) && (
        <path
          d={shapePath}
          fill="rgba(0,0,0,0.1)"
          transform="translate(3, 3)"
        />
      )}

      {/* Shape background */}
      <path
        d={shapePath}
        fill={fillColor}
        stroke={strokeColor}
        strokeWidth={strokeWidth}
      />

      {/* Entity name */}
      <text
        x={textX}
        y={nameY}
        textAnchor="middle"
        dominantBaseline="middle"
        fill="#1e1e1e"
        fontSize={11}
        fontWeight={600}
        fontFamily="system-ui, -apple-system, sans-serif"
      >
        {truncate(name, 22)}
      </text>

      {/* Entity code */}
      <text
        x={textX}
        y={codeY}
        textAnchor="middle"
        dominantBaseline="middle"
        fill="#888"
        fontSize={9}
        fontFamily="monospace"
      >
        {truncate(entityCode, 20)}
      </text>

      {/* Jurisdiction */}
      <text
        x={textX}
        y={jurisdictionY}
        textAnchor="middle"
        dominantBaseline="middle"
        fill="#666"
        fontSize={9}
        fontFamily="system-ui, -apple-system, sans-serif"
      >
        {truncate(jurisdiction, 25)}
      </text>
    </g>
  );
};
