import { Image as ImageIcon, Search, Smile, Sparkles, Upload, X } from 'lucide-react';
import { useMemo, useState } from 'react';
import type { IconSpec } from '../../shared/types';
import { ICON_LIBRARY, LibraryGlyph, searchIcons } from '../lib/icons';
import { ActionIcon } from './ActionIcon';
import { EmojiPicker } from './EmojiPicker';

type Tab = 'library' | 'emoji' | 'image';

interface IconPickerProps {
  icon: IconSpec | null;
  onClose: () => void;
  onSelect: (icon: IconSpec) => void;
  onPickImage: () => Promise<string | null>;
}

export function IconPicker({ icon, onClose, onSelect, onPickImage }: IconPickerProps) {
  const [tab, setTab] = useState<Tab>('library');
  const [query, setQuery] = useState('');
  const [imageError, setImageError] = useState<string | null>(null);

  const icons = useMemo(() => searchIcons(query), [query]);
  const currentImage = icon?.type === 'image' ? icon.dataUrl : null;

  async function importImage() {
    setImageError(null);
    const dataUrl = await onPickImage();
    if (dataUrl) onSelect({ type: 'image', dataUrl });
  }

  return (
    <div
      className="modal-backdrop"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div className="icon-modal" role="dialog" aria-modal="true" aria-label="Choisir une icône">
        <header className="modal-head">
          <div>
            <span className="eyebrow">Personnalisation</span>
            <h2>Icône du bouton</h2>
          </div>
          <div className="modal-head-right">
            <span className="icon-current">
              <ActionIcon icon={icon} size={22} />
            </span>
            <button type="button" className="icon-button" onClick={onClose} aria-label="Fermer">
              <X size={17} />
            </button>
          </div>
        </header>

        <div className="tab-row" role="tablist">
          <button
            type="button"
            role="tab"
            aria-selected={tab === 'library'}
            className={`tab ${tab === 'library' ? 'active' : ''}`}
            onClick={() => setTab('library')}
          >
            <Sparkles size={15} />
            Bibliothèque
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={tab === 'emoji'}
            className={`tab ${tab === 'emoji' ? 'active' : ''}`}
            onClick={() => setTab('emoji')}
          >
            <Smile size={15} />
            Emoji
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={tab === 'image'}
            className={`tab ${tab === 'image' ? 'active' : ''}`}
            onClick={() => setTab('image')}
          >
            <ImageIcon size={15} />
            Image
          </button>
        </div>

        <div className="icon-modal-body">
          {tab === 'library' && (
            <>
              <div className="search-field">
                <Search size={16} />
                <input
                  type="search"
                  value={query}
                  placeholder="Rechercher une icône…"
                  onChange={(event) => setQuery(event.target.value)}
                />
              </div>
              <div className="icon-grid">
                {icons.map(({ name }) => (
                  <button
                    key={name}
                    type="button"
                    className={`icon-cell ${
                      icon?.type === 'library' && icon.name === name ? 'selected' : ''
                    }`}
                    title={name}
                    onClick={() => onSelect({ type: 'library', name })}
                  >
                    <LibraryGlyph name={name} size={22} />
                  </button>
                ))}
                {icons.length === 0 && <p className="emoji-empty">Aucune icône trouvée.</p>}
              </div>
              <p className="field-hint">{ICON_LIBRARY.length} icônes vectorielles disponibles.</p>
            </>
          )}

          {tab === 'emoji' && <EmojiPicker onSelect={(emoji) => onSelect({ type: 'emoji', value: emoji })} />}

          {tab === 'image' && (
            <div className="image-tab">
              {currentImage ? (
                <img className="image-preview" src={currentImage} alt="Icône importée" />
              ) : (
                <div className="image-preview placeholder">
                  <ImageIcon size={34} />
                </div>
              )}
              <div className="image-tab-copy">
                <h3>Importer une image</h3>
                <p className="field-hint">
                  PNG, JPEG, WebP ou GIF — 1,1 Mo maximum. L’image est enregistrée dans votre
                  configuration locale.
                </p>
                <button type="button" className="btn btn-primary" onClick={importImage}>
                  <Upload size={16} />
                  Choisir un fichier
                </button>
                {imageError && <p className="field-error">{imageError}</p>}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
