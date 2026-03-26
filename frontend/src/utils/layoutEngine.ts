import ELK, { ElkNode, ElkExtendedEdge } from 'elkjs/lib/elk.bundled.js';
import type { Entity, Connection, LayoutCollapsedGroup } from '../types/chart';
import type { LayoutEntity, LayoutConnection, CanvasBounds } from '../stores/canvasStore';

// Fixed entity dimensions (no resizing)
export const ENTITY_WIDTH = 200;
export const ENTITY_HEIGHT = 80;

const elk = new ELK();

// ELK layout options for layered (Sugiyama) algorithm
const layoutOptions = {
  'elk.algorithm': 'layered',
  'elk.direction': 'DOWN',
  'elk.layered.spacing.nodeNodeBetweenLayers': '120',
  'elk.layered.spacing.nodeNode': '80',
  'elk.spacing.nodeNode': '80',
  'elk.layered.crossingMinimization.strategy': 'LAYER_SWEEP',
  'elk.layered.nodePlacement.strategy': 'BRANDES_KOEPF',
  'elk.edgeRouting': 'ORTHOGONAL',
  'elk.layered.unnecessaryBendpoints': 'true',
  'elk.hierarchyHandling': 'INCLUDE_CHILDREN',
  'elk.padding': '[top=50,left=50,bottom=50,right=50]',
};

export interface LayoutResult {
  entities: LayoutEntity[];
  connections: LayoutConnection[];
  bounds: CanvasBounds;
}

export async function computeLayout(
  rawEntities: Entity[],
  rawConnections: Connection[]
): Promise<LayoutResult> {
  if (rawEntities.length === 0) {
    return {
      entities: [],
      connections: [],
      bounds: { width: 0, height: 0, minX: 0, minY: 0, maxX: 0, maxY: 0 }
    };
  }

  // Build ELK graph
  const elkGraph: ElkNode = {
    id: 'root',
    layoutOptions,
    children: rawEntities.map((entity) => ({
      id: entity.id,
      width: ENTITY_WIDTH,
      height: ENTITY_HEIGHT,
    })),
    edges: rawConnections.map((conn) => ({
      id: conn.id,
      sources: [conn.parentId],
      targets: [conn.childId],
    })) as ElkExtendedEdge[],
  };

  try {
    const layoutedGraph = await elk.layout(elkGraph);

    // Extract positioned entities
    const entities: LayoutEntity[] = (layoutedGraph.children || []).map((node) => {
      const rawEntity = rawEntities.find((e) => e.id === node.id)!;
      return {
        id: rawEntity.id,
        entityCode: rawEntity.entityCode,
        name: rawEntity.name,
        type: rawEntity.type,
        jurisdiction: rawEntity.jurisdiction,
        shapeType: rawEntity.shapeType,
        level: rawEntity.level,
        x: node.x || 0,
        y: node.y || 0,
        width: ENTITY_WIDTH,
        height: ENTITY_HEIGHT,
      };
    });

    // Extract connection edge points
    const connections: LayoutConnection[] = (layoutedGraph.edges || []).map((edge) => {
      const rawConn = rawConnections.find((c) => c.id === edge.id)!;

      // ELK provides sections with bend points
      let points: Array<{ x: number; y: number }> = [];

      if (edge.sections && edge.sections.length > 0) {
        const section = edge.sections[0];
        points.push({ x: section.startPoint.x, y: section.startPoint.y });
        if (section.bendPoints) {
          points.push(...section.bendPoints.map((bp) => ({ x: bp.x, y: bp.y })));
        }
        points.push({ x: section.endPoint.x, y: section.endPoint.y });
      } else {
        // Fallback: straight line between entity centers
        const sourceEntity = entities.find((e) => e.id === rawConn.parentId);
        const targetEntity = entities.find((e) => e.id === rawConn.childId);
        if (sourceEntity && targetEntity) {
          points = [
            { x: sourceEntity.x + ENTITY_WIDTH / 2, y: sourceEntity.y + ENTITY_HEIGHT },
            { x: targetEntity.x + ENTITY_WIDTH / 2, y: targetEntity.y }
          ];
        }
      }

      return {
        id: rawConn.id,
        parentId: rawConn.parentId,
        childId: rawConn.childId,
        parentCode: rawConn.parentCode,
        childCode: rawConn.childCode,
        ownership: rawConn.ownership,
        points,
      };
    });

    // Calculate bounds
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;

    entities.forEach((entity) => {
      minX = Math.min(minX, entity.x);
      minY = Math.min(minY, entity.y);
      maxX = Math.max(maxX, entity.x + ENTITY_WIDTH);
      maxY = Math.max(maxY, entity.y + ENTITY_HEIGHT);
    });

    // Add padding
    const padding = 100;
    minX -= padding;
    minY -= padding;
    maxX += padding;
    maxY += padding;

    const bounds: CanvasBounds = {
      width: maxX - minX,
      height: maxY - minY,
      minX,
      minY,
      maxX,
      maxY,
    };

    return { entities, connections, bounds };
  } catch (error) {
    console.error('ELK layout error:', error);

    // Fallback: simple grid layout
    return fallbackGridLayout(rawEntities, rawConnections);
  }
}

// Simple fallback layout if ELK fails
function fallbackGridLayout(
  rawEntities: Entity[],
  rawConnections: Connection[]
): LayoutResult {
  const cols = Math.ceil(Math.sqrt(rawEntities.length));
  const hGap = 80;
  const vGap = 100;

  const entities: LayoutEntity[] = rawEntities.map((entity, i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    return {
      id: entity.id,
      entityCode: entity.entityCode,
      name: entity.name,
      type: entity.type,
      jurisdiction: entity.jurisdiction,
      shapeType: entity.shapeType,
      level: entity.level,
      x: col * (ENTITY_WIDTH + hGap),
      y: row * (ENTITY_HEIGHT + vGap),
      width: ENTITY_WIDTH,
      height: ENTITY_HEIGHT,
    };
  });

  const connections: LayoutConnection[] = rawConnections.map((conn) => {
    const source = entities.find((e) => e.id === conn.parentId);
    const target = entities.find((e) => e.id === conn.childId);
    return {
      id: conn.id,
      parentId: conn.parentId,
      childId: conn.childId,
      parentCode: conn.parentCode,
      childCode: conn.childCode,
      ownership: conn.ownership,
      points: source && target ? [
        { x: source.x + ENTITY_WIDTH / 2, y: source.y + ENTITY_HEIGHT },
        { x: target.x + ENTITY_WIDTH / 2, y: target.y }
      ] : [],
    };
  });

  const padding = 100;
  const maxCol = Math.min(rawEntities.length, cols);
  const maxRow = Math.ceil(rawEntities.length / cols);

  const bounds: CanvasBounds = {
    width: maxCol * (ENTITY_WIDTH + hGap) + padding * 2,
    height: maxRow * (ENTITY_HEIGHT + vGap) + padding * 2,
    minX: -padding,
    minY: -padding,
    maxX: maxCol * (ENTITY_WIDTH + hGap) + padding,
    maxY: maxRow * (ENTITY_HEIGHT + vGap) + padding,
  };

  return { entities, connections, bounds };
}

// Layout result with collapsed group
export interface LayoutResultWithCollapsedGroup extends LayoutResult {
  collapsedGroup: LayoutCollapsedGroup | null;
}

/**
 * Compute layout with collapsed group box positioning
 */
export async function computeLayoutWithCollapsedGroup(
  visibleEntities: Entity[],
  visibleConnections: Connection[],
  collapsedGroup: LayoutCollapsedGroup | null,
  boundaryParentIds: string[],
  boundaryChildIds: string[]
): Promise<LayoutResultWithCollapsedGroup> {
  // First compute layout for visible entities
  const baseLayout = await computeLayout(visibleEntities, visibleConnections);

  if (!collapsedGroup) {
    return { ...baseLayout, collapsedGroup: null };
  }

  // Position the collapsed group box between top and bottom sections
  const topEntities = baseLayout.entities.filter(e => boundaryParentIds.includes(e.id));
  const bottomEntities = baseLayout.entities.filter(e => boundaryChildIds.includes(e.id));

  let groupY = 0;
  let groupX = 0;
  const groupWidth = 300;
  const groupHeight = 100;

  if (topEntities.length > 0 && bottomEntities.length > 0) {
    const topMaxY = Math.max(...topEntities.map(e => e.y + e.height));
    const bottomMinY = Math.min(...bottomEntities.map(e => e.y));

    // Center vertically between top and bottom
    groupY = topMaxY + (bottomMinY - topMaxY - groupHeight) / 2;

    // Center horizontally across all boundary entities
    const allX = [...topEntities, ...bottomEntities].map(e => e.x + e.width / 2);
    groupX = (Math.min(...allX) + Math.max(...allX)) / 2 - groupWidth / 2;
  } else if (topEntities.length > 0) {
    const topMaxY = Math.max(...topEntities.map(e => e.y + e.height));
    groupY = topMaxY + 60;
    groupX = topEntities.reduce((sum, e) => sum + e.x, 0) / topEntities.length;
  } else if (bottomEntities.length > 0) {
    const bottomMinY = Math.min(...bottomEntities.map(e => e.y));
    groupY = bottomMinY - groupHeight - 60;
    groupX = bottomEntities.reduce((sum, e) => sum + e.x, 0) / bottomEntities.length;
  } else {
    // No boundary entities, center in the layout
    groupX = (baseLayout.bounds.minX + baseLayout.bounds.maxX) / 2 - groupWidth / 2;
    groupY = (baseLayout.bounds.minY + baseLayout.bounds.maxY) / 2 - groupHeight / 2;
  }

  const positionedCollapsedGroup: LayoutCollapsedGroup = {
    ...collapsedGroup,
    x: groupX,
    y: groupY,
    width: groupWidth,
    height: groupHeight,
  };

  // Update bounds to include collapsed group
  const newBounds = { ...baseLayout.bounds };
  newBounds.minX = Math.min(newBounds.minX, groupX - 50);
  newBounds.maxX = Math.max(newBounds.maxX, groupX + groupWidth + 50);
  newBounds.minY = Math.min(newBounds.minY, groupY - 50);
  newBounds.maxY = Math.max(newBounds.maxY, groupY + groupHeight + 50);
  newBounds.width = newBounds.maxX - newBounds.minX;
  newBounds.height = newBounds.maxY - newBounds.minY;

  // Add synthetic connections to/from the collapsed box
  const syntheticConnections: LayoutConnection[] = [];
  const collapsedBoxCenterX = groupX + groupWidth / 2;
  const collapsedBoxTopY = groupY;
  const collapsedBoxBottomY = groupY + groupHeight;

  // Connections from boundary parents to the top of collapsed box
  topEntities.forEach((entity, index) => {
    const entityCenterX = entity.x + entity.width / 2;
    const entityBottomY = entity.y + entity.height;

    syntheticConnections.push({
      id: `synthetic-to-box-${index}`,
      parentId: entity.id,
      childId: 'collapsed-box',
      parentCode: entity.entityCode,
      childCode: 'collapsed-box',
      ownership: 100, // Hide label for synthetic connections
      points: [
        { x: entityCenterX, y: entityBottomY },
        { x: entityCenterX, y: entityBottomY + 20 },
        { x: collapsedBoxCenterX, y: entityBottomY + 20 },
        { x: collapsedBoxCenterX, y: collapsedBoxTopY }
      ]
    });
  });

  // Connections from the bottom of collapsed box to boundary children
  bottomEntities.forEach((entity, index) => {
    const entityCenterX = entity.x + entity.width / 2;
    const entityTopY = entity.y;

    syntheticConnections.push({
      id: `synthetic-from-box-${index}`,
      parentId: 'collapsed-box',
      childId: entity.id,
      parentCode: 'collapsed-box',
      childCode: entity.entityCode,
      ownership: 100, // Hide label for synthetic connections
      points: [
        { x: collapsedBoxCenterX, y: collapsedBoxBottomY },
        { x: collapsedBoxCenterX, y: collapsedBoxBottomY + 20 },
        { x: entityCenterX, y: collapsedBoxBottomY + 20 },
        { x: entityCenterX, y: entityTopY }
      ]
    });
  });

  return {
    ...baseLayout,
    connections: [...baseLayout.connections, ...syntheticConnections],
    bounds: newBounds,
    collapsedGroup: positionedCollapsedGroup,
  };
}
