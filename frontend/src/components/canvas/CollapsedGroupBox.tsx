import React from 'react';
import type { LayoutCollapsedGroup } from '../../types/chart';

interface CollapsedGroupBoxProps {
  group: LayoutCollapsedGroup;
  onExpand: (groupId: string) => void;
}

export const CollapsedGroupBox: React.FC<CollapsedGroupBoxProps> = ({ group, onExpand }) => {
  const handleClick = (e: React.MouseEvent) => {
    e.stopPropagation();
    onExpand(group.id);
  };

  return (
    <g
      onClick={handleClick}
      style={{ cursor: 'pointer' }}
      className="collapsed-group-box"
    >
      {/* Background rectangle */}
      <rect
        x={group.x}
        y={group.y}
        width={group.width}
        height={group.height}
        fill="#E5E7EB"
        stroke="#9CA3AF"
        strokeWidth={1.5}
        strokeDasharray="6,3"
        rx={6}
        ry={6}
      />

      {/* Hover overlay */}
      <rect
        x={group.x}
        y={group.y}
        width={group.width}
        height={group.height}
        fill="transparent"
        rx={6}
        ry={6}
        style={{ transition: 'fill 0.2s' }}
        onMouseEnter={(e) => {
          (e.target as SVGRectElement).style.fill = 'rgba(0,0,0,0.05)';
        }}
        onMouseLeave={(e) => {
          (e.target as SVGRectElement).style.fill = 'transparent';
        }}
      />

      {/* Label */}
      <text
        x={group.x + group.width / 2}
        y={group.y + group.height / 2 - 12}
        textAnchor="middle"
        fill="#333"
        fontSize={11}
        fontWeight={600}
      >
        {group.label}
      </text>

      {/* Entity count and level range */}
      <text
        x={group.x + group.width / 2}
        y={group.y + group.height / 2 + 2}
        textAnchor="middle"
        fill="#666"
        fontSize={9}
      >
        {group.entityCount} entities · L{group.levelRange[0]}-{group.levelRange[1]}
      </text>

      {/* Click to expand hint */}
      <text
        x={group.x + group.width / 2}
        y={group.y + group.height / 2 + 16}
        textAnchor="middle"
        fill="#2196F3"
        fontSize={9}
        fontWeight={500}
      >
        Click to expand
      </text>
    </g>
  );
};
