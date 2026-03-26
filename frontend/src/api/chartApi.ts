import axios from 'axios';
import type { UploadResponse, ChartDataResponse, ExportResponse, FilterOptions } from '../types/chart';

const API_BASE = '';

export async function uploadFile(file: File): Promise<UploadResponse> {
  const formData = new FormData();
  formData.append('file', file);

  const response = await axios.post<UploadResponse>(`${API_BASE}/api/upload`, formData, {
    headers: {
      'Content-Type': 'multipart/form-data',
    },
  });

  return response.data;
}

export interface ChartDataParams {
  sessionId: string;
  chartType?: string;
  jurisdiction?: string;
  businessType?: string;
  entity?: string;
  direction?: string;
  collapseMiddleLevels?: boolean;
}

export async function getChartData(params: ChartDataParams): Promise<ChartDataResponse> {
  const searchParams = new URLSearchParams();
  searchParams.append('sessionId', params.sessionId);
  if (params.chartType) searchParams.append('chartType', params.chartType);
  if (params.jurisdiction) searchParams.append('jurisdiction', params.jurisdiction);
  if (params.businessType) searchParams.append('businessType', params.businessType);
  if (params.entity) searchParams.append('entity', params.entity);
  if (params.direction) searchParams.append('direction', params.direction);

  const response = await axios.get<ChartDataResponse>(
    `${API_BASE}/api/chart-data?${searchParams.toString()}`
  );

  return response.data;
}

export async function exportPptx(params: ChartDataParams): Promise<ExportResponse> {
  const response = await axios.post<ExportResponse>(`${API_BASE}/api/export/pptx`, params);
  return response.data;
}

export async function exportPdf(params: ChartDataParams): Promise<ExportResponse> {
  const response = await axios.post<ExportResponse>(`${API_BASE}/api/export/pdf`, params);
  return response.data;
}

export async function getOptions(sessionId: string): Promise<FilterOptions> {
  const response = await axios.get<{ success: boolean; options: FilterOptions }>(
    `${API_BASE}/api/options?sessionId=${sessionId}`
  );
  return response.data.options;
}
