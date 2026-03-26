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
        strokeWidth={2}
        strokeDasharray="8,4"
        rx={12}
        ry={12}
      />

      {/* Hover overlay */}
      <rect
        x={group.x}
        y={group.y}
        width={group.width}
        height={group.height}
        fill="transparent"
        rx={12}
        ry={12}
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
        y={group.y + group.height / 2 - 20}
        textAnchor="middle"
        fill="#333"
        fontSize={16}
        fontWeight={600}
      >
        {group.label}
      </text>

      {/* Entity count and level range */}
      <text
        x={group.x + group.width / 2}
        y={group.y + group.height / 2 + 5}
        textAnchor="middle"
        fill="#666"
        fontSize={13}
      >
        {group.entityCount} entities · Levels {group.levelRange[0]}-{group.levelRange[1]}
      </text>

      {/* Click to expand hint */}
      <text
        x={group.x + group.width / 2}
        y={group.y + group.height / 2 + 28}
        textAnchor="middle"
        fill="#2196F3"
        fontSize={12}
        fontWeight={500}
      >
        Click to expand
      </text>

      {/* Expand icon */}
      <g transform={`translate(${group.x + group.width / 2}, ${group.y + group.height - 20})`}>
        <circle r={12} fill="#2196F3" opacity={0.1} />
        <path
          d="M-5,-2 L0,4 L5,-2"
          stroke="#2196F3"
          strokeWidth={2}
          fill="none"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </g>
    </g>
  );
};
