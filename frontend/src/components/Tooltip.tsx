import React, { useState, useEffect, useRef } from 'react';
import type { LayoutEntity } from '../stores/canvasStore';

interface TooltipProps {
  entity: LayoutEntity | null;
  visible: boolean;
  containerRef: React.RefObject<HTMLElement>;
  scale: number;
  viewportX: number;
  viewportY: number;
  offsetX: number;
  offsetY: number;
}

export const Tooltip: React.FC<TooltipProps> = ({
  entity,
  visible,
  containerRef,
  scale,
  viewportX,
  viewportY,
  offsetX,
  offsetY,
}) => {
  const tooltipRef = useRef<HTMLDivElement>(null);
  const [position, setPosition] = useState({ x: 0, y: 0 });

  useEffect(() => {
    if (!entity || !containerRef.current || !visible) return;

    // Calculate tooltip position based on entity position, offset, and viewport
    // Entity position needs to be adjusted by offset (same as in EntityNode)
    const adjustedX = entity.x + offsetX;
    const adjustedY = entity.y + offsetY;

    const entityCenterX = (adjustedX + entity.width / 2) * scale + viewportX;
    const entityTop = adjustedY * scale + viewportY;

    // Position tooltip above the entity
    setPosition({
      x: entityCenterX,
      y: entityTop - 10,
    });
  }, [entity, visible, scale, viewportX, viewportY, offsetX, offsetY, containerRef]);

  if (!visible || !entity) return null;

  // Get entity type label
  const getTypeLabel = (type: string): string => {
    const typeMap: Record<string, string> = {
      'CORPORATE': 'Corporation',
      'PARTNERSHIP': 'Partnership',
      'LLC': 'LLC',
      'DISREGARDED': 'Disregarded Entity',
      'CFC': 'Controlled Foreign Corp',
      'BRANCH': 'Branch',
      'S_CORP': 'S-Corporation',
      'TRUST': 'Trust',
    };
    return typeMap[type] || type;
  };

  return (
    <div
      ref={tooltipRef}
      style={{
        position: 'absolute',
        left: position.x,
        top: position.y,
        transform: 'translate(-50%, -100%)',
        backgroundColor: 'rgba(30, 30, 30, 0.95)',
        color: '#fff',
        padding: '10px 14px',
        borderRadius: 8,
        fontSize: 12,
        lineHeight: 1.5,
        maxWidth: 320,
        boxShadow: '0 4px 12px rgba(0,0,0,0.3)',
        zIndex: 1000,
        pointerEvents: 'none',
        whiteSpace: 'nowrap',
      }}
    >
      {/* Arrow */}
      <div
        style={{
          position: 'absolute',
          bottom: -6,
          left: '50%',
          transform: 'translateX(-50%)',
          width: 0,
          height: 0,
          borderLeft: '6px solid transparent',
          borderRight: '6px solid transparent',
          borderTop: '6px solid rgba(30, 30, 30, 0.95)',
        }}
      />

      {/* Entity Name */}
      <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 6 }}>
        {entity.name}
      </div>

      {/* Details Grid */}
      <div style={{ display: 'grid', gridTemplateColumns: 'auto 1fr', gap: '4px 12px' }}>
        <span style={{ color: '#999' }}>Code:</span>
        <span style={{ fontFamily: 'monospace' }}>{entity.entityCode}</span>

        <span style={{ color: '#999' }}>Type:</span>
        <span>{getTypeLabel(entity.type)}</span>

        <span style={{ color: '#999' }}>Jurisdiction:</span>
        <span>{entity.jurisdiction}</span>

        <span style={{ color: '#999' }}>Level:</span>
        <span>{entity.level}</span>
      </div>
    </div>
  );
};
