import { create } from 'zustand';
import type { Entity, Connection, FilterOptions, LayoutCollapsedGroup } from '../types/chart';

// Entity with computed position from ELK layout
export interface LayoutEntity extends Omit<Entity, 'position'> {
  x: number;
  y: number;
  width: number;
  height: number;
}

// Connection with computed edge points from ELK layout
export interface LayoutConnection {
  id: string;
  parentId: string;
  childId: string;
  parentCode: string;
  childCode: string;
  ownership: number;
  points: Array<{ x: number; y: number }>;
}

export interface Viewport {
  x: number;
  y: number;
  scale: number;
}

export interface CanvasBounds {
  width: number;
  height: number;
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
}

interface CanvasState {
  // Session and data
  sessionId: string | null;
  filename: string | null;
  isLoading: boolean;
  error: string | null;
  errorType: string | null;
  suggestions: string[];
  warnings: string[];

  // Raw data from API
  rawEntities: Entity[];
  rawConnections: Connection[];

  // Computed layout data
  entities: LayoutEntity[];
  connections: LayoutConnection[];
  bounds: CanvasBounds;

  // Filter options
  filterOptions: FilterOptions | null;

  // Current filters
  chartType: string;
  jurisdiction: string;
  businessType: string;
  selectedEntity: string;
  direction: string;

  // Viewport state
  viewport: Viewport;
  containerSize: { width: number; height: number };

  // Interaction state
  selectedEntityId: string | null;
  hoveredEntityId: string | null;
  isPanning: boolean;
  detailPanelOpen: boolean;

  // Collapsed levels feature
  collapseMiddleLevels: boolean;
  collapsedGroupExpanded: boolean;
  collapsedGroup: LayoutCollapsedGroup | null;

  // Actions
  setSessionId: (sessionId: string, filename: string) => void;
  setLoading: (loading: boolean) => void;
  setError: (error: string | null, errorType?: string | null, suggestions?: string[]) => void;
  setWarnings: (warnings: string[]) => void;
  clearWarnings: () => void;
  setRawData: (entities: Entity[], connections: Connection[]) => void;
  setLayoutData: (entities: LayoutEntity[], connections: LayoutConnection[], bounds: CanvasBounds, collapsedGroup?: LayoutCollapsedGroup | null) => void;
  setCollapseMiddleLevels: (enabled: boolean) => void;
  setCollapsedGroupExpanded: (expanded: boolean) => void;
  setFilterOptions: (options: FilterOptions) => void;
  setFilters: (filters: Partial<{ chartType: string; jurisdiction: string; businessType: string; selectedEntity: string; direction: string }>) => void;
  resetFilters: () => void;
  setViewport: (viewport: Partial<Viewport>) => void;
  setContainerSize: (width: number, height: number) => void;
  selectEntity: (id: string | null) => void;
  hoverEntity: (id: string | null) => void;
  setIsPanning: (isPanning: boolean) => void;
  setDetailPanelOpen: (open: boolean) => void;
  zoomIn: () => void;
  zoomOut: () => void;
  fitToView: () => void;
  resetView: () => void;
  panTo: (x: number, y: number) => void;
  reset: () => void;
}

const MIN_SCALE = 0.1;
const MAX_SCALE = 3;
const ZOOM_STEP = 0.2;

const initialState = {
  sessionId: null,
  filename: null,
  isLoading: false,
  error: null,
  errorType: null,
  suggestions: [] as string[],
  warnings: [] as string[],
  rawEntities: [],
  rawConnections: [],
  entities: [],
  connections: [],
  bounds: { width: 0, height: 0, minX: 0, minY: 0, maxX: 0, maxY: 0 },
  filterOptions: null,
  chartType: 'all',
  jurisdiction: '',
  businessType: '',
  selectedEntity: '',
  direction: 'both',
  viewport: { x: 0, y: 0, scale: 1 },
  containerSize: { width: 0, height: 0 },
  selectedEntityId: null,
  hoveredEntityId: null,
  isPanning: false,
  detailPanelOpen: false,
  collapseMiddleLevels: false,
  collapsedGroupExpanded: false,
  collapsedGroup: null,
};

export const useCanvasStore = create<CanvasState>((set, get) => ({
  ...initialState,

  setSessionId: (sessionId, filename) => set({ sessionId, filename }),

  setLoading: (isLoading) => set({ isLoading }),

  setError: (error, errorType = null, suggestions = []) => set({ error, errorType, suggestions }),

  setWarnings: (warnings) => set({ warnings }),

  clearWarnings: () => set({ warnings: [] }),

  setRawData: (rawEntities, rawConnections) => set({ rawEntities, rawConnections }),

  setLayoutData: (entities, connections, bounds, collapsedGroup = null) => set({ entities, connections, bounds, collapsedGroup }),

  setCollapseMiddleLevels: (collapseMiddleLevels) => set({
    collapseMiddleLevels,
    collapsedGroupExpanded: false  // Reset expansion when toggle changes
  }),

  setCollapsedGroupExpanded: (collapsedGroupExpanded) => set({ collapsedGroupExpanded }),

  setFilterOptions: (filterOptions) => set({ filterOptions }),

  setFilters: (filters) => set(filters),

  resetFilters: () => set({
    chartType: 'all',
    jurisdiction: '',
    businessType: '',
    selectedEntity: '',
    direction: 'both',
    collapseMiddleLevels: false,
  }),

  setViewport: (viewport) => set((state) => ({
    viewport: { ...state.viewport, ...viewport }
  })),

  setContainerSize: (width, height) => set({ containerSize: { width, height } }),

  selectEntity: (id) => set({ selectedEntityId: id, detailPanelOpen: id !== null }),

  hoverEntity: (id) => set({ hoveredEntityId: id }),

  setIsPanning: (isPanning) => set({ isPanning }),

  setDetailPanelOpen: (open) => set({ detailPanelOpen: open }),

  zoomIn: () => set((state) => ({
    viewport: {
      ...state.viewport,
      scale: Math.min(state.viewport.scale + ZOOM_STEP, MAX_SCALE)
    }
  })),

  zoomOut: () => set((state) => ({
    viewport: {
      ...state.viewport,
      scale: Math.max(state.viewport.scale - ZOOM_STEP, MIN_SCALE)
    }
  })),

  fitToView: () => {
    const state = get();
    const { bounds, containerSize } = state;

    if (bounds.width === 0 || bounds.height === 0) return;

    const padding = 100;
    const scaleX = (containerSize.width - padding * 2) / bounds.width;
    const scaleY = (containerSize.height - padding * 2) / bounds.height;
    const scale = Math.min(scaleX, scaleY, 1);

    const centerX = bounds.minX + bounds.width / 2;
    const centerY = bounds.minY + bounds.height / 2;

    set({
      viewport: {
        x: containerSize.width / 2 - centerX * scale,
        y: containerSize.height / 2 - centerY * scale,
        scale: Math.max(MIN_SCALE, Math.min(scale, MAX_SCALE))
      }
    });
  },

  resetView: () => set({
    viewport: { x: 0, y: 0, scale: 1 }
  }),

  panTo: (x, y) => set((state) => ({
    viewport: { ...state.viewport, x, y }
  })),

  reset: () => set(initialState),
}));
