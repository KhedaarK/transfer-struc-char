import type { Entity, Connection, LayoutCollapsedGroup } from '../types/chart';

export interface CollapsedLevelResult {
  visibleEntities: Entity[];
  visibleConnections: Connection[];
  collapsedGroup: LayoutCollapsedGroup | null;
  hiddenEntities: Entity[];
  boundaryParentIds: string[];  // IDs of visible entities that connect to collapsed
  boundaryChildIds: string[];   // IDs of visible entities that connect from collapsed
}

export interface CollapseOptions {
  chartType: string;
  direction: string;
  selectedEntityId?: string;
}

/**
 * Determines which levels to show/hide based on filter mode
 */
export function computeCollapsedLevels(
  entities: Entity[],
  connections: Connection[],
  options: CollapseOptions
): CollapsedLevelResult {
  if (entities.length === 0) {
    return {
      visibleEntities: [],
      visibleConnections: [],
      collapsedGroup: null,
      hiddenEntities: [],
      boundaryParentIds: [],
      boundaryChildIds: [],
    };
  }

  // Get unique levels and sort them
  const levels = [...new Set(entities.map(e => Math.floor(e.level)))].sort((a, b) => a - b);

  // Need at least 7 levels to collapse (3 top + 1 middle + 3 bottom)
  if (levels.length <= 6) {
    return {
      visibleEntities: entities,
      visibleConnections: connections,
      collapsedGroup: null,
      hiddenEntities: [],
      boundaryParentIds: [],
      boundaryChildIds: [],
    };
  }

  // Determine top and bottom levels based on mode
  const { topLevels, bottomLevels, middleLevels } = determineLevelRanges(
    levels,
    entities,
    options
  );

  // If no middle levels to collapse, return original data
  if (middleLevels.length === 0) {
    return {
      visibleEntities: entities,
      visibleConnections: connections,
      collapsedGroup: null,
      hiddenEntities: [],
      boundaryParentIds: [],
      boundaryChildIds: [],
    };
  }

  // Categorize entities
  const topEntities = entities.filter(e => topLevels.includes(Math.floor(e.level)));
  const bottomEntities = entities.filter(e => bottomLevels.includes(Math.floor(e.level)));
  const hiddenEntities = entities.filter(e => middleLevels.includes(Math.floor(e.level)));
  const visibleEntities = [...topEntities, ...bottomEntities];

  // Categorize connections
  const visibleEntityIds = new Set(visibleEntities.map(e => e.id));
  const hiddenEntityIds = new Set(hiddenEntities.map(e => e.id));

  const visibleConnections = connections.filter(
    c => visibleEntityIds.has(c.parentId) && visibleEntityIds.has(c.childId)
  );

  // Find boundary connections (entities that connect to/from collapsed section)
  const boundaryParentIds: string[] = [];
  const boundaryChildIds: string[] = [];

  connections.forEach(c => {
    // Connection from visible to hidden (top to collapsed)
    if (visibleEntityIds.has(c.parentId) && hiddenEntityIds.has(c.childId)) {
      if (!boundaryParentIds.includes(c.parentId)) {
        boundaryParentIds.push(c.parentId);
      }
    }
    // Connection from hidden to visible (collapsed to bottom)
    if (hiddenEntityIds.has(c.parentId) && visibleEntityIds.has(c.childId)) {
      if (!boundaryChildIds.includes(c.childId)) {
        boundaryChildIds.push(c.childId);
      }
    }
  });

  // Create collapsed group metadata
  const collapsedGroup: LayoutCollapsedGroup = {
    id: 'enterprise-ownership-collapsed',
    label: 'Enterprise Ownership',
    x: 0,  // Will be computed during layout
    y: 0,
    width: 300,
    height: 100,
    entityCount: hiddenEntities.length,
    levelRange: [Math.min(...middleLevels), Math.max(...middleLevels)],
    collapsedEntityIds: hiddenEntities.map(e => e.id),
  };

  return {
    visibleEntities,
    visibleConnections,
    collapsedGroup,
    hiddenEntities,
    boundaryParentIds,
    boundaryChildIds,
  };
}

function determineLevelRanges(
  sortedLevels: number[],
  entities: Entity[],
  options: CollapseOptions
): { topLevels: number[]; bottomLevels: number[]; middleLevels: number[] } {
  const { chartType, direction, selectedEntityId } = options;

  if (chartType === 'all' || chartType === 'jurisdiction' || chartType === 'business' || chartType === 'combined') {
    // "All Entities" and filter modes: Top 3 from root, bottom 3 from deepest leaves
    const topLevels = sortedLevels.slice(0, 3);
    const bottomLevels = sortedLevels.slice(-3);
    // Ensure no overlap between top and bottom
    const bottomSet = new Set(bottomLevels);
    const middleLevels = sortedLevels.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
    return { topLevels, bottomLevels, middleLevels };
  }

  if (chartType === 'entity' && selectedEntityId) {
    const selectedEntity = entities.find(e => e.id === selectedEntityId);
    if (!selectedEntity) {
      // Fallback to default behavior
      const topLevels = sortedLevels.slice(0, 3);
      const bottomLevels = sortedLevels.slice(-3);
      const bottomSet = new Set(bottomLevels);
      const middleLevels = sortedLevels.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
      return { topLevels, bottomLevels, middleLevels };
    }

    const selectedLevel = Math.floor(selectedEntity.level);

    switch (direction) {
      case 'up': {
        // Top 3 levels toward root from selected entity, hide middle
        const levelsAbove = sortedLevels.filter(l => l <= selectedLevel);
        if (levelsAbove.length <= 6) {
          return { topLevels: levelsAbove, bottomLevels: [], middleLevels: [] };
        }
        const topLevels = levelsAbove.slice(0, 3);
        const bottomLevels = levelsAbove.slice(-3);
        const bottomSet = new Set(bottomLevels);
        const middleLevels = levelsAbove.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
        return { topLevels, bottomLevels, middleLevels };
      }

      case 'down': {
        // Bottom 3 from entity downward, hide middle
        const levelsBelow = sortedLevels.filter(l => l >= selectedLevel);
        if (levelsBelow.length <= 6) {
          return { topLevels: [], bottomLevels: levelsBelow, middleLevels: [] };
        }
        const topLevels = levelsBelow.slice(0, 3);
        const bottomLevels = levelsBelow.slice(-3);
        const bottomSet = new Set(bottomLevels);
        const middleLevels = levelsBelow.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
        return { topLevels, bottomLevels, middleLevels };
      }

      case 'both':
      default: {
        // Top 3 from root, bottom 3 from leaves
        const topLevels = sortedLevels.slice(0, 3);
        const bottomLevels = sortedLevels.slice(-3);
        const bottomSet = new Set(bottomLevels);
        const middleLevels = sortedLevels.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
        return { topLevels, bottomLevels, middleLevels };
      }
    }
  }

  // Default fallback
  const topLevels = sortedLevels.slice(0, 3);
  const bottomLevels = sortedLevels.slice(-3);
  const bottomSet = new Set(bottomLevels);
  const middleLevels = sortedLevels.filter(l => !topLevels.includes(l) && !bottomSet.has(l));
  return { topLevels, bottomLevels, middleLevels };
}
