import { X } from 'lucide-react';
import type { CSSProperties } from 'react';
import { ACTION_DRAG_TYPE, ACTION_LIBRARY, type ActionTemplate } from '../lib/actionLibrary';
import { LibraryGlyph } from '../lib/icons';

interface ActionLibraryProps {
  onClose: () => void;
}

export function ActionLibrary({ onClose }: ActionLibraryProps) {
  const groups = new Map<string, ActionTemplate[]>();
  ACTION_LIBRARY.forEach((template) => {
    const existing = groups.get(template.group);
    if (existing) existing.push(template);
    else groups.set(template.group, [template]);
  });

  return (
    <aside className="panel action-library" aria-label="Bibliothèque d’actions">
      <header className="panel-head">
        <div>
          <span className="eyebrow">Bibliothèque</span>
          <h2>Actions</h2>
        </div>
        <div className="panel-head-right">
          <button type="button" className="icon-button" onClick={onClose} aria-label="Fermer la bibliothèque">
            <X size={16} />
          </button>
        </div>
      </header>

      <div className="panel-body library-body">
        <p className="library-hint">
          Glissez une action sur une carte pour l’affecter. La carte s’ouvre ensuite pour la
          configurer.
        </p>

        {Array.from(groups, ([group, templates]) => (
          <section className="library-group" key={group}>
            <h3>{group}</h3>
            <ul className="library-items">
              {templates.map((template) => (
                <li key={template.id}>
                  <div
                    className="library-item"
                    draggable
                    title={`Glisser « ${template.label} » sur une carte`}
                    onDragStart={(event) => {
                      event.dataTransfer.effectAllowed = 'copy';
                      event.dataTransfer.setData(ACTION_DRAG_TYPE, template.id);
                    }}
                  >
                    <span
                      className="library-item-icon"
                      style={template.bgColor ? ({ background: template.bgColor } as CSSProperties) : undefined}
                    >
                      <LibraryGlyph name={template.icon} size={18} />
                    </span>
                    <span className="library-item-copy">
                      <strong>{template.label}</strong>
                      <small>{template.hint}</small>
                    </span>
                    <span className="library-grab" aria-hidden="true">⠿</span>
                  </div>
                </li>
              ))}
            </ul>
          </section>
        ))}
      </div>

      <footer className="library-foot">12 boutons · F13 → F24</footer>
    </aside>
  );
}
