import React from 'react';
import { useCanvasStore } from '../../stores/canvasStore';

export const DetailPanel: React.FC = () => {
  const {
    entities,
    connections,
    selectedEntityId,
    detailPanelOpen,
    setDetailPanelOpen,
    selectEntity,
  } = useCanvasStore();

  const selectedEntity = entities.find((e) => e.id === selectedEntityId);

  if (!detailPanelOpen || !selectedEntity) {
    return null;
  }

  // Find parent and child relationships
  const parentConnections = connections.filter((c) => c.childId === selectedEntityId);
  const childConnections = connections.filter((c) => c.parentId === selectedEntityId);

  const parentEntities = parentConnections.map((c) => ({
    entity: entities.find((e) => e.id === c.parentId),
    ownership: c.ownership,
  })).filter((p) => p.entity);

  const childEntities = childConnections.map((c) => ({
    entity: entities.find((e) => e.id === c.childId),
    ownership: c.ownership,
  })).filter((c) => c.entity);

  return (
    <div
      style={{
        position: 'absolute',
        top: 0,
        right: 0,
        width: 320,
        height: '100%',
        backgroundColor: '#fff',
        borderLeft: '1px solid #e5e5e5',
        boxShadow: '-4px 0 12px rgba(0, 0, 0, 0.08)',
        display: 'flex',
        flexDirection: 'column',
        zIndex: 100,
      }}
    >
      {/* Header */}
      <div
        style={{
          padding: '16px 20px',
          borderBottom: '1px solid #e5e5e5',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
        }}
      >
        <h2 style={{ margin: 0, fontSize: 14, fontWeight: 600, color: '#333' }}>
          Entity Details
        </h2>
        <button
          onClick={() => setDetailPanelOpen(false)}
          style={{
            background: 'none',
            border: 'none',
            cursor: 'pointer',
            padding: 4,
            color: '#666',
            fontSize: 18,
            lineHeight: 1,
          }}
        >
          ×
        </button>
      </div>

      {/* Content */}
      <div
        style={{
          flex: 1,
          overflow: 'auto',
          padding: 20,
        }}
      >
        {/* Entity info */}
        <div style={{ marginBottom: 24 }}>
          <h3 style={{ margin: '0 0 16px', fontSize: 16, fontWeight: 600, color: '#1a1a2e' }}>
            {selectedEntity.name}
          </h3>

          <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
            <DetailRow label="Code" value={selectedEntity.entityCode} />
            <DetailRow label="Type" value={selectedEntity.type} />
            <DetailRow label="Jurisdiction" value={selectedEntity.jurisdiction} />
            <DetailRow label="Level" value={selectedEntity.level.toString()} />
          </div>
        </div>

        {/* Parent entities */}
        {parentEntities.length > 0 && (
          <div style={{ marginBottom: 24 }}>
            <h4 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#666', textTransform: 'uppercase' }}>
              Parents ({parentEntities.length})
            </h4>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {parentEntities.map(({ entity, ownership }) => (
                <RelationCard
                  key={entity!.id}
                  name={entity!.name}
                  jurisdiction={entity!.jurisdiction}
                  ownership={ownership}
                  onClick={() => selectEntity(entity!.id)}
                />
              ))}
            </div>
          </div>
        )}

        {/* Child entities */}
        {childEntities.length > 0 && (
          <div>
            <h4 style={{ margin: '0 0 12px', fontSize: 12, fontWeight: 600, color: '#666', textTransform: 'uppercase' }}>
              Subsidiaries ({childEntities.length})
            </h4>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {childEntities.map(({ entity, ownership }) => (
                <RelationCard
                  key={entity!.id}
                  name={entity!.name}
                  jurisdiction={entity!.jurisdiction}
                  ownership={ownership}
                  onClick={() => selectEntity(entity!.id)}
                />
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

const DetailRow: React.FC<{ label: string; value: string }> = ({ label, value }) => (
  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13, gap: 12 }}>
    <span style={{ color: '#888', flexShrink: 0 }}>{label}</span>
    <span style={{ color: '#333', fontWeight: 500, textAlign: 'right', wordBreak: 'break-word' }}>
      {value || '—'}
    </span>
  </div>
);

const RelationCard: React.FC<{
  name: string;
  jurisdiction: string;
  ownership: number;
  onClick?: () => void;
}> = ({
  name,
  jurisdiction,
  ownership,
  onClick,
}) => (
  <div
    onClick={onClick}
    style={{
      padding: 12,
      backgroundColor: '#f8f9fa',
      borderRadius: 6,
      border: '1px solid #eee',
      cursor: onClick ? 'pointer' : 'default',
      transition: 'all 0.15s ease',
    }}
    onMouseEnter={(e) => {
      if (onClick) {
        e.currentTarget.style.backgroundColor = '#e3f2fd';
        e.currentTarget.style.borderColor = '#90caf9';
      }
    }}
    onMouseLeave={(e) => {
      e.currentTarget.style.backgroundColor = '#f8f9fa';
      e.currentTarget.style.borderColor = '#eee';
    }}
    title={onClick ? 'Click to view this entity' : undefined}
  >
    <div style={{
      fontSize: 13,
      fontWeight: 500,
      color: onClick ? '#1976d2' : '#333',
      marginBottom: 4,
      display: 'flex',
      alignItems: 'center',
      gap: 4,
    }}>
      {name}
      {onClick && <span style={{ fontSize: 10, opacity: 0.6 }}>→</span>}
    </div>
    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11, color: '#888' }}>
      <span>{jurisdiction}</span>
      <span style={{ fontWeight: 600, color: '#2196F3' }}>{ownership}%</span>
    </div>
  </div>
);
