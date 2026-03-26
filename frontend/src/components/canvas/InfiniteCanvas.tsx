import React, { useRef, useEffect, useCallback, useState, useMemo } from 'react';
import { useCanvasStore } from '../../stores/canvasStore';
import { EntityNode } from './EntityNode';
import { ConnectionLine } from './ConnectionLine';
import { CollapsedGroupBox } from './CollapsedGroupBox';
import { CanvasBackground } from './CanvasBackground';
import { Minimap } from './Minimap';
import { ZoomControls } from '../controls/ZoomControls';
import { Tooltip } from '../Tooltip';

const MIN_SCALE = 0.1;
const MAX_SCALE = 3;

export const InfiniteCanvas: React.FC = () => {
  const containerRef = useRef<HTMLDivElement>(null);
  const [isSpacePressed, setIsSpacePressed] = useState(false);
  const [isPanning, setIsPanning] = useState(false);
  const [panStart, setPanStart] = useState({ x: 0, y: 0 });

  const {
    entities,
    connections,
    bounds,
    viewport,
    setViewport,
    setContainerSize,
    selectedEntityId,
    hoveredEntityId,
    selectEntity,
    hoverEntity,
    collapsedGroup,
    setCollapsedGroupExpanded,
  } = useCanvasStore();

  // Track container size
  useEffect(() => {
    const container = containerRef.current;
    if (!container) return;

    const observer = new ResizeObserver((entries) => {
      const { width, height } = entries[0].contentRect;
      setContainerSize(width, height);
    });

    observer.observe(container);
    return () => observer.disconnect();
  }, [setContainerSize]);

  // Handle keyboard events
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.code === 'Space' && !e.repeat) {
        e.preventDefault();
        setIsSpacePressed(true);
      }
      if (e.code === 'Escape') {
        selectEntity(null);
      }
    };

    const handleKeyUp = (e: KeyboardEvent) => {
      if (e.code === 'Space') {
        setIsSpacePressed(false);
        setIsPanning(false);
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    window.addEventListener('keyup', handleKeyUp);

    return () => {
      window.removeEventListener('keydown', handleKeyDown);
      window.removeEventListener('keyup', handleKeyUp);
    };
  }, [selectEntity]);

  // Handle wheel zoom
  const handleWheel = useCallback((e: React.WheelEvent) => {
    e.preventDefault();

    const container = containerRef.current;
    if (!container) return;

    const rect = container.getBoundingClientRect();
    const mouseX = e.clientX - rect.left;
    const mouseY = e.clientY - rect.top;

    // Calculate zoom
    const zoomFactor = e.deltaY > 0 ? 0.9 : 1.1;
    const newScale = Math.max(MIN_SCALE, Math.min(viewport.scale * zoomFactor, MAX_SCALE));

    // Zoom toward cursor position
    const scaleRatio = newScale / viewport.scale;
    const newX = mouseX - (mouseX - viewport.x) * scaleRatio;
    const newY = mouseY - (mouseY - viewport.y) * scaleRatio;

    setViewport({ x: newX, y: newY, scale: newScale });
  }, [viewport, setViewport]);

  // Handle mouse down for panning
  const handleMouseDown = useCallback((e: React.MouseEvent) => {
    // Middle mouse button or space+left click for panning
    if (e.button === 1 || (e.button === 0 && isSpacePressed)) {
      e.preventDefault();
      setIsPanning(true);
      setPanStart({ x: e.clientX - viewport.x, y: e.clientY - viewport.y });
    }
  }, [isSpacePressed, viewport.x, viewport.y]);

  // Handle mouse move for panning
  const handleMouseMove = useCallback((e: React.MouseEvent) => {
    if (!isPanning) return;

    const newX = e.clientX - panStart.x;
    const newY = e.clientY - panStart.y;
    setViewport({ x: newX, y: newY });
  }, [isPanning, panStart, setViewport]);

  // Handle mouse up to stop panning
  const handleMouseUp = useCallback(() => {
    setIsPanning(false);
  }, []);

  // Click on canvas background to deselect
  const handleCanvasClick = useCallback((e: React.MouseEvent) => {
    if (e.target === e.currentTarget) {
      selectEntity(null);
    }
  }, [selectEntity]);

  // Double-click to zoom in at cursor position
  const handleDoubleClick = useCallback((e: React.MouseEvent) => {
    const container = containerRef.current;
    if (!container) return;

    const rect = container.getBoundingClientRect();
    const mouseX = e.clientX - rect.left;
    const mouseY = e.clientY - rect.top;

    // Zoom in by 1.5x at the cursor position
    const zoomFactor = 1.5;
    const newScale = Math.min(viewport.scale * zoomFactor, MAX_SCALE);
    const scaleRatio = newScale / viewport.scale;

    const newX = mouseX - (mouseX - viewport.x) * scaleRatio;
    const newY = mouseY - (mouseY - viewport.y) * scaleRatio;

    setViewport({ x: newX, y: newY, scale: newScale });
  }, [viewport, setViewport]);

  // Handle expand collapsed group
  const handleExpandCollapsedGroup = useCallback(() => {
    setCollapsedGroupExpanded(true);
  }, [setCollapsedGroupExpanded]);

  // Cursor style based on state
  const getCursorStyle = () => {
    if (isPanning) return 'grabbing';
    if (isSpacePressed) return 'grab';
    return 'default';
  };

  return (
    <div
      ref={containerRef}
      className="infinite-canvas-container"
      style={{
        position: 'relative',
        width: '100%',
        height: '100%',
        overflow: 'hidden',
        backgroundColor: '#f5f5f5',
        cursor: getCursorStyle(),
      }}
      onWheel={handleWheel}
      onMouseDown={handleMouseDown}
      onMouseMove={handleMouseMove}
      onMouseUp={handleMouseUp}
      onMouseLeave={handleMouseUp}
      onDoubleClick={handleDoubleClick}
    >
      {/* Transformed canvas layer */}
      <div
        style={{
          position: 'absolute',
          transformOrigin: '0 0',
          transform: `translate(${viewport.x}px, ${viewport.y}px) scale(${viewport.scale})`,
          willChange: 'transform',
          transition: isPanning ? 'none' : 'transform 0.15s ease-out',
        }}
        onClick={handleCanvasClick}
      >
        {/* Background grid pattern */}
        <CanvasBackground bounds={bounds} />

        {/* SVG layer for connections and entities */}
        <svg
          width={bounds.width || 1000}
          height={bounds.height || 1000}
          style={{
            position: 'absolute',
            top: bounds.minY,
            left: bounds.minX,
            overflow: 'visible',
          }}
        >
          {/* Arrow marker definition */}
          <defs>
            <marker
              id="arrowhead"
              markerWidth="10"
              markerHeight="7"
              refX="9"
              refY="3.5"
              orient="auto"
            >
              <polygon points="0 0, 10 3.5, 0 7" fill="#666" />
            </marker>
          </defs>

          {/* Connection lines (rendered below entities) */}
          <g className="connections-layer">
            {connections.map((connection) => (
              <ConnectionLine
                key={connection.id}
                connection={connection}
                offsetX={-bounds.minX}
                offsetY={-bounds.minY}
              />
            ))}
          </g>

          {/* Entity nodes (rendered above connections) */}
          <g className="entities-layer">
            {entities.map((entity) => (
              <EntityNode
                key={entity.id}
                entity={entity}
                isSelected={selectedEntityId === entity.id}
                isHovered={hoveredEntityId === entity.id}
                onSelect={selectEntity}
                onHover={hoverEntity}
                offsetX={-bounds.minX}
                offsetY={-bounds.minY}
              />
            ))}
          </g>

          {/* Collapsed Group Box (when levels are collapsed) */}
          {collapsedGroup && (
            <CollapsedGroupBox
              group={{
                ...collapsedGroup,
                x: collapsedGroup.x + (-bounds.minX),
                y: collapsedGroup.y + (-bounds.minY),
              }}
              onExpand={handleExpandCollapsedGroup}
            />
          )}
        </svg>
      </div>

      {/* Fixed UI overlays */}
      <ZoomControls />
      <Minimap />

      {/* Entity Tooltip */}
      <Tooltip
        entity={entities.find(e => e.id === hoveredEntityId) || null}
        visible={!!hoveredEntityId && !isPanning}
        containerRef={containerRef}
        scale={viewport.scale}
        viewportX={viewport.x}
        viewportY={viewport.y}
        offsetX={-bounds.minX}
        offsetY={-bounds.minY}
      />

      {/* Info bar */}
      <div
        style={{
          position: 'absolute',
          top: 12,
          left: 12,
          backgroundColor: 'rgba(255, 255, 255, 0.9)',
          padding: '8px 12px',
          borderRadius: 6,
          fontSize: 12,
          color: '#333',
          boxShadow: '0 1px 3px rgba(0,0,0,0.1)',
        }}
      >
        {entities.length} entities, {connections.length} connections
      </div>
    </div>
  );
};
