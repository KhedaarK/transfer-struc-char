import React, { useCallback, useState } from 'react';
import { uploadFile } from '../../api/chartApi';
import { useCanvasStore } from '../../stores/canvasStore';

export const FileUpload: React.FC = () => {
  const [isDragging, setIsDragging] = useState(false);
  const { setSessionId, setFilterOptions, setLoading, setError, isLoading } = useCanvasStore();

  const handleFile = useCallback(async (file: File) => {
    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls')) {
      setError('Please upload an Excel file (.xlsx or .xls)');
      return;
    }

    setLoading(true);
    setError(null);

    try {
      const response = await uploadFile(file);
      if (response.success) {
        setSessionId(response.sessionId, response.filename);
        setFilterOptions(response.options);
      } else {
        setError(response.error || 'Upload failed');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Upload failed');
    } finally {
      setLoading(false);
    }
  }, [setSessionId, setFilterOptions, setLoading, setError]);

  const handleDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);

    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  }, [handleFile]);

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  }, []);

  const handleDragLeave = useCallback(() => {
    setIsDragging(false);
  }, []);

  const handleInputChange = useCallback((e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) handleFile(file);
  }, [handleFile]);

  return (
    <div
      onDrop={handleDrop}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      style={{
        border: `2px dashed ${isDragging ? '#2196F3' : '#ddd'}`,
        borderRadius: 8,
        padding: 20,
        textAlign: 'center',
        backgroundColor: isDragging ? 'rgba(33, 150, 243, 0.05)' : '#fafafa',
        transition: 'all 0.2s',
        cursor: isLoading ? 'wait' : 'pointer',
      }}
    >
      <input
        type="file"
        accept=".xlsx,.xls"
        onChange={handleInputChange}
        disabled={isLoading}
        style={{ display: 'none' }}
        id="file-upload-input"
      />
      <label htmlFor="file-upload-input" style={{ cursor: isLoading ? 'wait' : 'pointer' }}>
        <div style={{ marginBottom: 8 }}>
          <svg width="32" height="32" viewBox="0 0 24 24" fill="#666">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-6-6zm-1 2l5 5h-5V4zM6 20V4h5v7h7v9H6z"/>
          </svg>
        </div>
        <div style={{ fontSize: 13, color: '#333', fontWeight: 500 }}>
          {isLoading ? 'Uploading...' : 'Drop XLSX file here'}
        </div>
        <div style={{ fontSize: 11, color: '#888', marginTop: 4 }}>
          or click to browse
        </div>
      </label>
    </div>
  );
};
