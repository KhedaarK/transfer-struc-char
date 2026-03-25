import React, { useCallback, useRef } from 'react';

interface FileUploadProps {
  onUpload: (file: File) => void;
  loading: boolean;
}

const FileUpload: React.FC<FileUploadProps> = ({ onUpload, loading }) => {
  const inputRef = useRef<HTMLInputElement>(null);

  const handleClick = useCallback(() => {
    inputRef.current?.click();
  }, []);

  const handleChange = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      if (file) {
        onUpload(file);
      }
      // Reset input so same file can be uploaded again
      if (inputRef.current) {
        inputRef.current.value = '';
      }
    },
    [onUpload]
  );

  const handleDrop = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      e.preventDefault();
      const file = e.dataTransfer.files?.[0];
      if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
        onUpload(file);
      }
    },
    [onUpload]
  );

  const handleDragOver = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
  }, []);

  return (
    <div style={styles.container}>
      <h3 style={styles.title}>Upload Excel File</h3>
      <div
        style={styles.dropZone}
        onClick={handleClick}
        onDrop={handleDrop}
        onDragOver={handleDragOver}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls"
          onChange={handleChange}
          style={styles.input}
        />
        {loading ? (
          <span style={styles.text}>Uploading...</span>
        ) : (
          <>
            <span style={styles.icon}>📁</span>
            <span style={styles.text}>Click or drag file here</span>
            <span style={styles.hint}>.xlsx or .xls</span>
          </>
        )}
      </div>
    </div>
  );
};

const styles: Record<string, React.CSSProperties> = {
  container: {
    marginBottom: '8px',
  },
  title: {
    fontSize: '13px',
    fontWeight: 600,
    color: '#333',
    marginBottom: '8px',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  dropZone: {
    border: '2px dashed #ccc',
    borderRadius: '8px',
    padding: '24px 16px',
    textAlign: 'center',
    cursor: 'pointer',
    transition: 'all 0.2s',
    background: '#fafafa',
  },
  input: {
    display: 'none',
  },
  icon: {
    display: 'block',
    fontSize: '32px',
    marginBottom: '8px',
  },
  text: {
    display: 'block',
    fontSize: '14px',
    color: '#666',
  },
  hint: {
    display: 'block',
    fontSize: '12px',
    color: '#999',
    marginTop: '4px',
  },
};

export default FileUpload;
