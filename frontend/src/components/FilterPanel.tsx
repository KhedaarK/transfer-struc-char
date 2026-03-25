import React, { useCallback } from 'react';
import type { FilterOptions } from '../types/chart';

interface Filters {
  chartType: string;
  jurisdiction: string;
  businessType: string;
  entity: string;
  direction: string;
}

interface FilterPanelProps {
  options: FilterOptions;
  filters: Filters;
  onChange: (filters: Filters) => void;
}

const FilterPanel: React.FC<FilterPanelProps> = ({ options, filters, onChange }) => {
  const handleChange = useCallback(
    (key: keyof Filters) => (e: React.ChangeEvent<HTMLSelectElement>) => {
      onChange({ ...filters, [key]: e.target.value });
    },
    [filters, onChange]
  );

  return (
    <div style={styles.container}>
      <h3 style={styles.title}>Filters</h3>

      <div style={styles.field}>
        <label style={styles.label}>Chart Type</label>
        <select
          value={filters.chartType}
          onChange={handleChange('chartType')}
          style={styles.select}
        >
          <option value="all">All Entities</option>
          <option value="jurisdiction">By Jurisdiction</option>
          <option value="business">By Business Type</option>
          <option value="entity">Entity Focus</option>
          <option value="combined">Combined Filter</option>
        </select>
      </div>

      {(filters.chartType === 'jurisdiction' || filters.chartType === 'combined') && (
        <div style={styles.field}>
          <label style={styles.label}>Jurisdiction</label>
          <select
            value={filters.jurisdiction}
            onChange={handleChange('jurisdiction')}
            style={styles.select}
          >
            <option value="">Select...</option>
            {options.jurisdictions.map((j) => (
              <option key={j} value={j}>
                {j}
              </option>
            ))}
          </select>
        </div>
      )}

      {(filters.chartType === 'business' || filters.chartType === 'combined') && (
        <div style={styles.field}>
          <label style={styles.label}>Business Type</label>
          <select
            value={filters.businessType}
            onChange={handleChange('businessType')}
            style={styles.select}
          >
            <option value="">Select...</option>
            {options.businessTypes.map((bt) => (
              <option key={bt} value={bt}>
                {bt}
              </option>
            ))}
          </select>
        </div>
      )}

      {filters.chartType === 'entity' && (
        <>
          <div style={styles.field}>
            <label style={styles.label}>Entity</label>
            <select
              value={filters.entity}
              onChange={handleChange('entity')}
              style={styles.select}
            >
              <option value="">Select...</option>
              {options.entities.map((e) => (
                <option key={e} value={e}>
                  {e}
                </option>
              ))}
            </select>
          </div>

          <div style={styles.field}>
            <label style={styles.label}>Direction</label>
            <select
              value={filters.direction}
              onChange={handleChange('direction')}
              style={styles.select}
            >
              <option value="both">Both (Up & Down)</option>
              <option value="up">Up (Parents)</option>
              <option value="down">Down (Children)</option>
            </select>
          </div>
        </>
      )}

      <div style={styles.stats}>
        <span>Total: {options.totalEntities} entities, {options.totalRelationships} relationships</span>
      </div>
    </div>
  );
};

const styles: Record<string, React.CSSProperties> = {
  container: {
    borderTop: '1px solid #eee',
    paddingTop: '16px',
  },
  title: {
    fontSize: '13px',
    fontWeight: 600,
    color: '#333',
    marginBottom: '12px',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  field: {
    marginBottom: '12px',
  },
  label: {
    display: 'block',
    fontSize: '12px',
    color: '#666',
    marginBottom: '4px',
  },
  select: {
    width: '100%',
    padding: '8px',
    fontSize: '13px',
    border: '1px solid #ddd',
    borderRadius: '4px',
    background: 'white',
    cursor: 'pointer',
  },
  stats: {
    fontSize: '11px',
    color: '#888',
    marginTop: '12px',
    padding: '8px',
    background: '#f9f9f9',
    borderRadius: '4px',
  },
};

export default FilterPanel;
