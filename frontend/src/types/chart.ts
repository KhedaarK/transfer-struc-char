export interface Position {
  x: number;
  y: number;
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface Entity {
  id: string;
  entityCode: string;
  name: string;
  type: string;
  jurisdiction: string;
  shapeType: 'rectangle' | 'circle' | 'triangle' | 'pentagon' | 'diamond' | 'hexagon';
  position: Position;
  level: number;
}

export interface PathPoint {
  x: number;
  y: number;
}

export interface Connection {
  id: string;
  parentId: string;
  childId: string;
  parentCode: string;
  childCode: string;
  ownership: number;
  path: PathPoint[];
  labelPosition: PathPoint;
}

export interface Bounds {
  width: number;
  height: number;
  minX: number;
  minY: number;
}

export interface Layout {
  boxWidth: number;
  boxHeight: number;
}

export interface SlideData {
  title: string;
  entities: Entity[];
  connections: Connection[];
  bounds: Bounds;
  layout: Layout;
}

export interface ChartData {
  isMultipleSlides: boolean;
  baseTitle: string;
  slides: SlideData[];
}

export interface FilterOptions {
  jurisdictions: string[];
  businessTypes: string[];
  entities: string[];
  totalEntities: number;
  totalRelationships: number;
}

export interface UploadResponse {
  success: boolean;
  sessionId: string;
  filename: string;
  options: FilterOptions;
  error?: string;
}

export interface ChartDataResponse {
  success: boolean;
  chartData: ChartData;
  options: FilterOptions;
  error?: string;
  errorType?: 'no_results' | 'missing_filter' | 'invalid_value' | 'server_error';
  suggestions?: string[];
  warnings?: string[];
}

export interface ExportResponse {
  success: boolean;
  downloadUrl?: string;
  pptxDownloadUrl?: string;
  error?: string;
}

export interface LayoutCollapsedGroup {
  id: string;
  label: string;
  x: number;
  y: number;
  width: number;
  height: number;
  entityCount: number;
  levelRange: [number, number];
  collapsedEntityIds: string[];
}
