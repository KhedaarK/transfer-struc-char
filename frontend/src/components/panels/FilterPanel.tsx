import React, { useCallback } from 'react';
import { useCanvasStore } from '../../stores/canvasStore';
import { SearchableSelect } from '../SearchableSelect';

export const FilterPanel: React.FC = () => {
  const {
    filterOptions,
    chartType,
    jurisdiction,
    businessType,
    selectedEntity,
    direction,
    setFilters,
    resetFilters,
    collapseMiddleLevels,
    setCollapseMiddleLevels,
    rawEntities,
  } = useCanvasStore();

  const handleChartTypeChange = useCallback((e: React.ChangeEvent<HTMLSelectElement>) => {
    setFilters({
      chartType: e.target.value,
      jurisdiction: '',
      businessType: '',
      selectedEntity: '',
    });
  }, [setFilters]);

  if (!filterOptions) {
    return null;
  }

  const selectStyle: React.CSSProperties = {
    width: '100%',
    padding: '8px 10px',
    border: '1px solid #ddd',
    borderRadius: 6,
    fontSize: 13,
    backgroundColor: '#fff',
    cursor: 'pointer',
  };

  const labelStyle: React.CSSProperties = {
    display: 'block',
    fontSize: 11,
    fontWeight: 600,
    color: '#666',
    marginBottom: 4,
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Chart Type */}
      <div>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4 }}>
          <label style={{ ...labelStyle, marginBottom: 0 }}>Chart Type</label>
          {(chartType !== 'all' || jurisdiction || businessType || selectedEntity || collapseMiddleLevels) && (
            <button
              onClick={resetFilters}
              style={{
                padding: '2px 8px',
                fontSize: 10,
                backgroundColor: '#f5f5f5',
                border: '1px solid #ddd',
                borderRadius: 4,
                cursor: 'pointer',
                color: '#666',
              }}
              title="Reset all filters to default"
            >
              Reset All
            </button>
          )}
        </div>
        <select
          value={chartType}
          onChange={handleChartTypeChange}
          style={selectStyle}
        >
          <option value="all">All Entities</option>
          <option value="jurisdiction">By Jurisdiction</option>
          <option value="business">By Business Type</option>
          <option value="entity">By Entity</option>
          <option value="combined">Combined Filter</option>
        </select>
      </div>

      {/* Jurisdiction filter */}
      {(chartType === 'jurisdiction' || chartType === 'combined') && (
        <div>
          <SearchableSelect
            label="Jurisdiction"
            options={filterOptions.jurisdictions}
            value={jurisdiction}
            onChange={(val) => setFilters({ jurisdiction: val })}
            placeholder="Type to search jurisdictions..."
          />
        </div>
      )}

      {/* Business Type filter */}
      {(chartType === 'business' || chartType === 'combined') && (
        <div>
          <SearchableSelect
            label="Business Type"
            options={filterOptions.businessTypes}
            value={businessType}
            onChange={(val) => setFilters({ businessType: val })}
            placeholder="Type to search business types..."
          />
        </div>
      )}

      {/* Entity filter */}
      {chartType === 'entity' && (
        <>
          <div>
            <SearchableSelect
              label="Entity"
              options={filterOptions.entities}
              value={selectedEntity}
              onChange={(val) => setFilters({ selectedEntity: val })}
              placeholder="Type to search entities..."
            />
          </div>
          <div>
            <label style={labelStyle}>Direction</label>
            <select
              value={direction}
              onChange={(e) => setFilters({ direction: e.target.value })}
              style={selectStyle}
            >
              <option value="both">Both (Up & Down)</option>
              <option value="up">Up (Parents Only)</option>
              <option value="down">Down (Children Only)</option>
            </select>
          </div>
        </>
      )}

      {/* Collapse Middle Levels */}
      {(() => {
        // Check if we have enough levels to collapse (need > 6 levels)
        const levels = [...new Set(rawEntities.map(e => Math.floor(e.level)))];
        const hasEnoughLevels = levels.length > 6;

        if (!hasEnoughLevels) return null;

        return (
          <div style={{
            borderTop: '1px solid #eee',
            paddingTop: 12,
            marginTop: 4,
          }}>
            <label style={{
              display: 'flex',
              alignItems: 'center',
              gap: 8,
              cursor: 'pointer',
            }}>
              <input
                type="checkbox"
                checked={collapseMiddleLevels}
                onChange={(e) => setCollapseMiddleLevels(e.target.checked)}
                style={{
                  width: 16,
                  height: 16,
                  cursor: 'pointer',
                }}
              />
              <span style={{ fontSize: 13, color: '#333' }}>
                Collapse Middle Levels
              </span>
            </label>
            <p style={{
              fontSize: 11,
              color: '#888',
              margin: '4px 0 0 24px',
            }}>
              Show top 3 and bottom 3 levels only
            </p>
          </div>
        );
      })()}

      {/* Stats */}
      <div style={{
        padding: 12,
        backgroundColor: '#f5f5f5',
        borderRadius: 6,
        fontSize: 12,
        color: '#666',
      }}>
        <div style={{ marginBottom: 4 }}>
          <strong>{filterOptions.totalEntities}</strong> total entities
        </div>
        <div>
          <strong>{filterOptions.totalRelationships}</strong> relationships
        </div>
      </div>
    </div>
  );
};
