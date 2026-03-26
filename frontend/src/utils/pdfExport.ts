import html2canvas from 'html2canvas';
import jsPDF from 'jspdf';
import type { LayoutEntity, LayoutConnection, CanvasBounds } from '../stores/canvasStore';
import type { LayoutCollapsedGroup } from '../types/chart';

interface ExportOptions {
  filename?: string;
  orientation?: 'portrait' | 'landscape';
  scale?: number;
  title?: string;
}

interface ChartExportOptions {
  entities: LayoutEntity[];
  connections: LayoutConnection[];
  bounds: CanvasBounds;
  collapsedGroup?: LayoutCollapsedGroup | null;
  filename?: string;
  title?: string;
}

// Shape path generators (from EntityNode.tsx)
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
      const rx = width / 2;
      const ry = height / 2;
      const kappa = 0.5522848;
      const ox = rx * kappa;
      const oy = ry * kappa;
      return `M ${cx - rx} ${cy} C ${cx - rx} ${cy - oy}, ${cx - ox} ${cy - ry}, ${cx} ${cy - ry} C ${cx + ox} ${cy - ry}, ${cx + rx} ${cy - oy}, ${cx + rx} ${cy} C ${cx + rx} ${cy + oy}, ${cx + ox} ${cy + ry}, ${cx} ${cy + ry} C ${cx - ox} ${cy + ry}, ${cx - rx} ${cy + oy}, ${cx - rx} ${cy} Z`;
    }
    case 'triangle': {
      return `M ${cx} ${y} L ${x + width} ${y + height} L ${x} ${y + height} Z`;
    }
    case 'pentagon': {
      const r = Math.min(width, height) / 2;
      const points = [];
      for (let i = 0; i < 5; i++) {
        const angle = (i * 2 * Math.PI) / 5 - Math.PI / 2;
        points.push(`${cx + r * Math.cos(angle)} ${cy + r * Math.sin(angle)}`);
      }
      return `M ${points.join(' L ')} Z`;
    }
    case 'diamond': {
      return `M ${cx} ${y} L ${x + width} ${cy} L ${cx} ${y + height} L ${x} ${cy} Z`;
    }
    case 'hexagon': {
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
      const r = 6;
      return `M ${x + r} ${y} L ${x + width - r} ${y} Q ${x + width} ${y}, ${x + width} ${y + r} L ${x + width} ${y + height - r} Q ${x + width} ${y + height}, ${x + width - r} ${y + height} L ${x + r} ${y + height} Q ${x} ${y + height}, ${x} ${y + height - r} L ${x} ${y + r} Q ${x} ${y}, ${x + r} ${y} Z`;
    }
  }
};

// Fill color based on shape type (from EntityNode.tsx)
const getFillColor = (shapeType: string): string => {
  switch (shapeType) {
    case 'circle': return '#E8F5E9';
    case 'triangle': return '#FFF3E0';
    case 'pentagon': return '#E3F2FD';
    case 'diamond': return '#FCE4EC';
    case 'hexagon': return '#F3E5F5';
    case 'rectangle':
    default: return '#FFFFFF';
  }
};

// Truncate text helper
const truncate = (text: string, maxLength: number): string => {
  if (text.length <= maxLength) return text;
  return text.substring(0, maxLength - 2) + '...';
};

// Build SVG string for chart export
function buildChartSvg(
  entities: LayoutEntity[],
  connections: LayoutConnection[],
  bounds: CanvasBounds,
  collapsedGroup?: LayoutCollapsedGroup | null
): string {
  const padding = 40;
  const width = bounds.width + padding * 2;
  const height = bounds.height + padding * 2;
  const offsetX = -bounds.minX + padding;
  const offsetY = -bounds.minY + padding;

  let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" style="background: white; font-family: system-ui, -apple-system, sans-serif;">`;

  // Arrow marker definition
  svg += `<defs><marker id="arrowhead" markerWidth="10" markerHeight="7" refX="9" refY="3.5" orient="auto"><polygon points="0 0, 10 3.5, 0 7" fill="#666" /></marker></defs>`;

  // Connections layer
  svg += '<g class="connections">';
  for (const connection of connections) {
    if (connection.points.length < 2) continue;

    const pathData = connection.points
      .map((point, i) => {
        const x = point.x + offsetX;
        const y = point.y + offsetY;
        return i === 0 ? `M ${x} ${y}` : `L ${x} ${y}`;
      })
      .join(' ');

    svg += `<path d="${pathData}" fill="none" stroke="#666" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" marker-end="url(#arrowhead)" />`;

    // Ownership label (hide 100%)
    if (connection.ownership < 100) {
      const midIndex = Math.floor(connection.points.length / 2);
      const labelPoint = connection.points[midIndex];
      const labelX = labelPoint.x + offsetX;
      const labelY = labelPoint.y + offsetY;

      svg += `<rect x="${labelX - 18}" y="${labelY - 10}" width="36" height="20" rx="4" fill="white" stroke="#ccc" stroke-width="1" />`;
      svg += `<text x="${labelX}" y="${labelY}" text-anchor="middle" dominant-baseline="middle" fill="#333" font-size="10" font-weight="500">${connection.ownership.toFixed(0)}%</text>`;
    }
  }
  svg += '</g>';

  // Entities layer
  svg += '<g class="entities">';
  for (const entity of entities) {
    const x = entity.x + offsetX;
    const y = entity.y + offsetY;
    const { width: w, height: h, name, jurisdiction, shapeType } = entity;

    const shapePath = getShapePath(shapeType, w, h, x, y);
    const fillColor = getFillColor(shapeType);

    // Shape
    svg += `<path d="${shapePath}" fill="${fillColor}" stroke="#999" stroke-width="1.5" />`;

    // Entity name
    const textX = x + w / 2;
    const nameY = y + h / 2 - 6;
    svg += `<text x="${textX}" y="${nameY}" text-anchor="middle" dominant-baseline="middle" fill="#1e1e1e" font-size="12" font-weight="600">${truncate(name, 22)}</text>`;

    // Jurisdiction
    const jurisdictionY = y + h / 2 + 10;
    svg += `<text x="${textX}" y="${jurisdictionY}" text-anchor="middle" dominant-baseline="middle" fill="#666" font-size="10">${truncate(jurisdiction, 25)}</text>`;
  }
  svg += '</g>';

  // Collapsed group box (if any)
  if (collapsedGroup) {
    const gx = collapsedGroup.x + offsetX;
    const gy = collapsedGroup.y + offsetY;
    const gw = collapsedGroup.width;
    const gh = collapsedGroup.height;

    svg += `<rect x="${gx}" y="${gy}" width="${gw}" height="${gh}" rx="8" fill="#f0f4f8" stroke="#90caf9" stroke-width="2" stroke-dasharray="8 4" />`;
    svg += `<text x="${gx + gw / 2}" y="${gy + gh / 2}" text-anchor="middle" dominant-baseline="middle" fill="#1976d2" font-size="14" font-weight="600">${collapsedGroup.label}</text>`;
  }

  svg += '</svg>';
  return svg;
}

/**
 * Export chart data to PDF by building an SVG and converting it
 */
export async function exportChartToPdf(options: ChartExportOptions): Promise<void> {
  const {
    entities,
    connections,
    bounds,
    collapsedGroup,
    filename = 'structure-chart.pdf',
    title,
  } = options;

  const padding = 40;
  const width = bounds.width + padding * 2;
  const height = bounds.height + padding * 2;
  const orientation = width > height ? 'landscape' : 'portrait';

  // Build SVG string
  const svgString = buildChartSvg(entities, connections, bounds, collapsedGroup);

  // Create temporary container
  const container = document.createElement('div');
  container.style.position = 'absolute';
  container.style.left = '-9999px';
  container.style.top = '0';
  container.style.background = 'white';
  container.style.padding = '20px';

  // Add title if provided
  if (title) {
    const titleDiv = document.createElement('div');
    titleDiv.style.fontSize = '18px';
    titleDiv.style.fontWeight = '600';
    titleDiv.style.marginBottom = '16px';
    titleDiv.style.color = '#333';
    titleDiv.style.fontFamily = 'system-ui, -apple-system, sans-serif';
    titleDiv.textContent = title;
    container.appendChild(titleDiv);
  }

  // Parse SVG string and append
  const parser = new DOMParser();
  const svgDoc = parser.parseFromString(svgString, 'image/svg+xml');
  const svgElement = svgDoc.documentElement;
  container.appendChild(svgElement);
  document.body.appendChild(container);

  try {
    const scale = 2;
    const canvas = await html2canvas(container, {
      scale,
      backgroundColor: '#ffffff',
      logging: false,
      useCORS: true,
    });

    const imgWidth = canvas.width / scale;
    const imgHeight = canvas.height / scale;
    const imgData = canvas.toDataURL('image/png');

    const pdf = new jsPDF({
      orientation,
      unit: 'px',
      format: [imgWidth, imgHeight],
    });

    pdf.addImage(imgData, 'PNG', 0, 0, imgWidth, imgHeight);
    pdf.save(filename);
  } finally {
    document.body.removeChild(container);
  }
}

/**
 * Export an SVG element to PDF using html2canvas and jsPDF
 */
export async function exportSvgToPdf(
  svgElement: SVGSVGElement,
  options: ExportOptions = {}
): Promise<void> {
  const {
    filename = 'structure-chart.pdf',
    orientation = 'landscape',
    scale = 2,
    title,
  } = options;

  // Create a temporary container for rendering
  const container = document.createElement('div');
  container.style.position = 'absolute';
  container.style.left = '-9999px';
  container.style.top = '0';
  container.style.background = 'white';
  container.style.padding = '20px';

  // Clone the SVG
  const svgClone = svgElement.cloneNode(true) as SVGSVGElement;

  // Get viewBox dimensions
  const viewBox = svgElement.viewBox.baseVal;
  const width = viewBox.width || svgElement.clientWidth || 1200;
  const height = viewBox.height || svgElement.clientHeight || 800;

  // Set explicit dimensions on clone
  svgClone.setAttribute('width', String(width));
  svgClone.setAttribute('height', String(height));
  svgClone.style.background = 'white';

  // Add title if provided
  if (title) {
    const titleDiv = document.createElement('div');
    titleDiv.style.fontSize = '18px';
    titleDiv.style.fontWeight = '600';
    titleDiv.style.marginBottom = '16px';
    titleDiv.style.color = '#333';
    titleDiv.style.fontFamily = 'system-ui, -apple-system, sans-serif';
    titleDiv.textContent = title;
    container.appendChild(titleDiv);
  }

  container.appendChild(svgClone);
  document.body.appendChild(container);

  try {
    // Convert to canvas
    const canvas = await html2canvas(container, {
      scale,
      backgroundColor: '#ffffff',
      logging: false,
      useCORS: true,
    });

    // Calculate PDF dimensions (A4-like aspect ratio for landscape)
    const imgWidth = canvas.width;
    const imgHeight = canvas.height;

    // Create PDF with custom dimensions based on content
    const pdf = new jsPDF({
      orientation,
      unit: 'px',
      format: [imgWidth / scale, imgHeight / scale],
    });

    const imgData = canvas.toDataURL('image/png');
    pdf.addImage(imgData, 'PNG', 0, 0, imgWidth / scale, imgHeight / scale);
    pdf.save(filename);
  } finally {
    document.body.removeChild(container);
  }
}

/**
 * Export multiple slides to a single PDF
 */
export async function exportMultiSlidesToPdf(
  slides: Array<{ svgElement: SVGSVGElement; title: string }>,
  filename: string = 'structure-charts.pdf'
): Promise<void> {
  if (slides.length === 0) return;

  const scale = 2;
  let pdf: jsPDF | null = null;

  for (let i = 0; i < slides.length; i++) {
    const { svgElement, title } = slides[i];

    // Create temporary container
    const container = document.createElement('div');
    container.style.position = 'absolute';
    container.style.left = '-9999px';
    container.style.top = '0';
    container.style.background = 'white';
    container.style.padding = '20px';

    // Add title
    const titleDiv = document.createElement('div');
    titleDiv.style.fontSize = '18px';
    titleDiv.style.fontWeight = '600';
    titleDiv.style.marginBottom = '16px';
    titleDiv.style.color = '#333';
    titleDiv.style.fontFamily = 'system-ui, -apple-system, sans-serif';
    titleDiv.textContent = title;
    container.appendChild(titleDiv);

    // Clone SVG
    const svgClone = svgElement.cloneNode(true) as SVGSVGElement;
    const viewBox = svgElement.viewBox.baseVal;
    const width = viewBox.width || 1200;
    const height = viewBox.height || 800;
    svgClone.setAttribute('width', String(width));
    svgClone.setAttribute('height', String(height));
    svgClone.style.background = 'white';
    container.appendChild(svgClone);
    document.body.appendChild(container);

    try {
      const canvas = await html2canvas(container, {
        scale,
        backgroundColor: '#ffffff',
        logging: false,
        useCORS: true,
      });

      const imgWidth = canvas.width / scale;
      const imgHeight = canvas.height / scale;
      const imgData = canvas.toDataURL('image/png');

      if (i === 0) {
        // First page - create PDF
        pdf = new jsPDF({
          orientation: 'landscape',
          unit: 'px',
          format: [imgWidth, imgHeight],
        });
        pdf.addImage(imgData, 'PNG', 0, 0, imgWidth, imgHeight);
      } else if (pdf) {
        // Subsequent pages
        pdf.addPage([imgWidth, imgHeight], 'landscape');
        pdf.addImage(imgData, 'PNG', 0, 0, imgWidth, imgHeight);
      }
    } finally {
      document.body.removeChild(container);
    }
  }

  if (pdf) {
    pdf.save(filename);
  }
}
