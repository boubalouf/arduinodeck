import { useState, type CSSProperties } from 'react';
import type { ButtonConfig } from '../../shared/types';
import { actionSummary } from '../lib/actionLabels';
import { ACTION_DRAG_TYPE } from '../lib/actionLibrary';
import { ActionIcon } from './ActionIcon';

interface ButtonGridProps {
  buttons: ButtonConfig[];
  keyMap: string[];
  platform: string;
  selectedId: string | null;
  runningId: string | null;
  onSelect: (id: string) => void;
  onMove: (from: number, to: number) => void;
  onTest: (id: string) => void;
  onDropAction: (index: number, templateId: string) => void;
}

export function ButtonGrid({
  buttons,
  keyMap,
  platform,
  selectedId,
  runningId,
  onSelect,
  onMove,
  onTest,
  onDropAction,
}: ButtonGridProps) {
  const [dragIndex, setDragIndex] = useState<number | null>(null);
  const [overIndex, setOverIndex] = useState<number | null>(null);

  function resetDrag() {
    setDragIndex(null);
    setOverIndex(null);
  }

  return (
    <div className="deck-grid" role="list" aria-label="Grille des 12 boutons">
      {buttons.map((button, index) => (
        <div
          key={button.id}
          role="listitem"
          className={[
            'deck-card',
            button.id === selectedId ? 'selected' : '',
            button.disabled ? 'disabled' : '',
            button.id === runningId ? 'running' : '',
            !button.action ? 'no-action' : '',
            overIndex === index && (dragIndex === null || dragIndex !== index) ? 'drop-target' : '',
            dragIndex === index ? 'dragging' : '',
          ]
            .filter(Boolean)
            .join(' ')}
          tabIndex={0}
          aria-pressed={button.id === selectedId}
          aria-label={`${button.label}, touche ${keyMap[index] ?? ''}`}
          style={{ '--card-bg': button.bgColor } as CSSProperties}
          draggable
          onClick={() => onSelect(button.id)}
          onDoubleClick={() => onTest(button.id)}
          onKeyDown={(event) => {
            if (event.key === 'Enter' || event.key === ' ') {
              event.preventDefault();
              onSelect(button.id);
            }
            if (event.key.toLowerCase() === 't' && (event.ctrlKey || event.metaKey)) {
              event.preventDefault();
              onTest(button.id);
            }
          }}
          onDragStart={(event) => {
            event.dataTransfer.effectAllowed = 'move';
            event.dataTransfer.setData('text/plain', String(index));
            setDragIndex(index);
          }}
          onDragEnd={resetDrag}
          onDragOver={(event) => {
            event.preventDefault();
            event.dataTransfer.dropEffect = event.dataTransfer.types.includes(ACTION_DRAG_TYPE)
              ? 'copy'
              : 'move';
            if (overIndex !== index) setOverIndex(index);
          }}
          onDragLeave={() => setOverIndex((current) => (current === index ? null : current))}
          onDrop={(event) => {
            event.preventDefault();
            const templateId = event.dataTransfer.getData(ACTION_DRAG_TYPE);
            if (templateId) {
              onDropAction(index, templateId);
              resetDrag();
              return;
            }
            const raw = event.dataTransfer.getData('text/plain');
            const from = dragIndex ?? Number(raw);
            if (Number.isInteger(from) && from >= 0 && from < 12) onMove(from, index);
            resetDrag();
          }}
        >
          <div className="card-top">
            <span className="key-pill">{keyMap[index]}</span>
            <span
              className={`card-led ${button.disabled ? 'off' : button.action ? 'on' : 'idle'}`}
              title={button.disabled ? 'Bouton désactivé' : button.action ? 'Action configurée' : 'Aucune action'}
            />
          </div>

          {button.icon && (
            <div className="card-icon">
              <ActionIcon icon={button.icon} size={30} />
            </div>
          )}

          <div className="card-body">
            <span className="card-label">{button.label}</span>
            <span className="card-action">{actionSummary(button.action, platform)}</span>
          </div>

          {button.id === runningId && <span className="card-flash" aria-hidden="true" />}
        </div>
      ))}
    </div>
  );
}
