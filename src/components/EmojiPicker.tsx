import { Search } from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import { EMOJI_GROUPS, searchEmojis, type EmojiEntry } from '../lib/emoji';

export function EmojiPicker({ onSelect }: { onSelect: (emoji: string) => void }) {
  const [query, setQuery] = useState('');
  const [debounced, setDebounced] = useState('');
  const [groupId, setGroupId] = useState(-1);
  const [selected, setSelected] = useState<EmojiEntry | null>(null);


  useEffect(() => {
    const timer = setTimeout(() => setDebounced(query), 200);
    return () => clearTimeout(timer);
  }, [query]);

  const results = useMemo(() => searchEmojis(debounced, groupId), [debounced, groupId]);

  return (
    <div className="emoji-picker">
      <div className="emoji-main">
        <div className="search-field">
          <Search size={16} />
          <input
            type="search"
            value={query}
            placeholder="Rechercher un emoji (français)…"
            onChange={(event) => setQuery(event.target.value)}
            autoFocus
          />
        </div>

        <div className="emoji-groups" role="tablist" aria-label="Catégories d’emojis">
          {EMOJI_GROUPS.map((group) => (
            <button
              key={group.id}
              type="button"
              role="tab"
              aria-selected={groupId === group.id}
              className={`chip ${groupId === group.id ? 'active' : ''}`}
              onClick={() => setGroupId(group.id)}
            >
              {group.label}
            </button>
          ))}
        </div>

        <div className="emoji-grid" role="listbox" aria-label="Emojis">
          {results.map((emoji) => (
            <button
              key={emoji.unicode}
              type="button"
              role="option"
              aria-selected={selected?.unicode === emoji.unicode}
              title={emoji.label}
              className={`emoji-cell ${selected?.unicode === emoji.unicode ? 'selected' : ''}`}
              onClick={() => setSelected(emoji)}
              onDoubleClick={() => onSelect(emoji.unicode)}
            >
              {emoji.unicode}
            </button>
          ))}
          {results.length === 0 && <p className="emoji-empty">Aucun emoji ne correspond à cette recherche.</p>}
        </div>

        {results.length >= 320 && (
          <p className="field-hint">Affichage limité à 320 résultats — précisez la recherche.</p>
        )}
      </div>

      <aside className="emoji-preview">
        <span className="eyebrow">Aperçu</span>
        <div className="emoji-preview-glyph">{selected ? selected.unicode : '🙂'}</div>
        <p className="emoji-preview-label">{selected ? selected.label : 'Sélectionnez un emoji'}</p>
        <button
          type="button"
          className="btn btn-primary btn-block"
          disabled={!selected}
          onClick={() => selected && onSelect(selected.unicode)}
        >
          Utiliser cet emoji
        </button>
        <p className="field-hint">Le rendu utilise la police emoji native de votre système.</p>
      </aside>
    </div>
  );
}
