import html2canvas from 'html2canvas';
import jsPDF from 'jspdf';

interface ExportOptions {
  filename?: string;
  orientation?: 'portrait' | 'landscape';
  scale?: number;
  title?: string;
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
