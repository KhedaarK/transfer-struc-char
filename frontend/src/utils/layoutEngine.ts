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

const COLLAPSED_BOX_NODE_ID = 'collapsed-box-node';

/**
 * Compute layout with collapsed group box as a virtual node in the ELK graph.
 * This ensures the collapsed box gets proper spacing and doesn't overlap other entities.
 */
export async function computeLayoutWithCollapsedGroup(
  visibleEntities: Entity[],
  visibleConnections: Connection[],
  collapsedGroup: LayoutCollapsedGroup | null,
  boundaryParentIds: string[],
  boundaryChildIds: string[]
): Promise<LayoutResultWithCollapsedGroup> {
  // If no collapsed group, just compute normal layout
  if (!collapsedGroup) {
    const baseLayout = await computeLayout(visibleEntities, visibleConnections);
    return { ...baseLayout, collapsedGroup: null };
  }

  // Create a virtual entity for the collapsed box
  const collapsedBoxVirtualEntity: Entity = {
    id: COLLAPSED_BOX_NODE_ID,
    entityCode: 'COLLAPSED',
    name: collapsedGroup.label,
    type: 'collapsed',
    jurisdiction: '',
    shapeType: 'rectangle',
    level: (collapsedGroup.levelRange[0] + collapsedGroup.levelRange[1]) / 2,
    position: { x: 0, y: 0, left: 0, top: 0, width: ENTITY_WIDTH, height: ENTITY_HEIGHT }
  };

  // Create augmented entity list with collapsed box as a real node
  const augmentedEntities: Entity[] = [...visibleEntities, collapsedBoxVirtualEntity];

  // Create synthetic connections to/from the collapsed box
  const syntheticConnectionsForLayout: Connection[] = [];

  // Connections from boundary parents to collapsed box
  boundaryParentIds.forEach((parentId, i) => {
    syntheticConnectionsForLayout.push({
      id: `to-collapsed-${i}`,
      parentId,
      childId: COLLAPSED_BOX_NODE_ID,
      parentCode: '',
      childCode: '',
      ownership: 100,
      path: [],
      labelPosition: { x: 0, y: 0 }
    });
  });

  // Connections from collapsed box to boundary children
  boundaryChildIds.forEach((childId, i) => {
    syntheticConnectionsForLayout.push({
      id: `from-collapsed-${i}`,
      parentId: COLLAPSED_BOX_NODE_ID,
      childId,
      parentCode: '',
      childCode: '',
      ownership: 100,
      path: [],
      labelPosition: { x: 0, y: 0 }
    });
  });

  // Combine all connections for ELK layout
  const augmentedConnections: Connection[] = [...visibleConnections, ...syntheticConnectionsForLayout];

  // Build ELK graph with collapsed box as a real node
  const elkGraph: ElkNode = {
    id: 'root',
    layoutOptions,
    children: augmentedEntities.map((entity) => ({
      id: entity.id,
      width: ENTITY_WIDTH,
      height: ENTITY_HEIGHT,
    })),
    edges: augmentedConnections.map((conn) => ({
      id: conn.id,
      sources: [conn.parentId],
      targets: [conn.childId],
    })) as ElkExtendedEdge[],
  };

  try {
    const layoutedGraph = await elk.layout(elkGraph);

    // Extract all positioned entities (including collapsed box)
    const allLayoutEntities: LayoutEntity[] = (layoutedGraph.children || []).map((node) => {
      const rawEntity = augmentedEntities.find((e) => e.id === node.id)!;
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

    // Extract collapsed box position and separate from regular entities
    const collapsedBoxEntity = allLayoutEntities.find(e => e.id === COLLAPSED_BOX_NODE_ID);
    const realEntities = allLayoutEntities.filter(e => e.id !== COLLAPSED_BOX_NODE_ID);

    // Extract connection edge points
    const allConnections: LayoutConnection[] = (layoutedGraph.edges || []).map((edge) => {
      const rawConn = augmentedConnections.find((c) => c.id === edge.id)!;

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
        const sourceEntity = allLayoutEntities.find((e) => e.id === rawConn.parentId);
        const targetEntity = allLayoutEntities.find((e) => e.id === rawConn.childId);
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

    // Separate real connections from synthetic ones (but keep synthetic for rendering)
    const realConnections = allConnections.filter(c =>
      c.parentId !== COLLAPSED_BOX_NODE_ID && c.childId !== COLLAPSED_BOX_NODE_ID
    );
    const syntheticConnections = allConnections.filter(c =>
      c.parentId === COLLAPSED_BOX_NODE_ID || c.childId === COLLAPSED_BOX_NODE_ID
    );

    // Calculate bounds
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;

    allLayoutEntities.forEach((entity) => {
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

    // Create positioned collapsed group from ELK-computed position
    const positionedCollapsedGroup: LayoutCollapsedGroup = {
      ...collapsedGroup,
      x: collapsedBoxEntity?.x || 0,
      y: collapsedBoxEntity?.y || 0,
      width: ENTITY_WIDTH,
      height: ENTITY_HEIGHT,
    };

    return {
      entities: realEntities,
      connections: [...realConnections, ...syntheticConnections],
      bounds,
      collapsedGroup: positionedCollapsedGroup,
    };
  } catch (error) {
    console.error('ELK layout error with collapsed group:', error);

    // Fallback: simple layout without collapsed group integration
    const baseLayout = await computeLayout(visibleEntities, visibleConnections);
    return { ...baseLayout, collapsedGroup };
  }
}
