import rawEmoji from 'emojibase-data/fr/compact.json?raw';

export interface EmojiEntry {
  unicode: string;
  label: string;
  group: number;
  tags: string[];
  order: number;
}

export const EMOJI_GROUPS: { id: number; label: string }[] = [
  { id: -1, label: 'Tous' },
  { id: 0, label: 'Smileys' },
  { id: 1, label: 'Personnes' },
  { id: 3, label: 'Animaux' },
  { id: 4, label: 'Nourriture' },
  { id: 5, label: 'Voyages' },
  { id: 6, label: 'Activités' },
  { id: 7, label: 'Objets' },
  { id: 8, label: 'Symboles' },
  { id: 9, label: 'Drapeaux' },
];

const normalize = (value: string): string =>
  value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();

let cache: EmojiEntry[] | null = null;

export function allEmojis(): EmojiEntry[] {
  if (cache) return cache;
  const parsed = JSON.parse(rawEmoji) as Partial<EmojiEntry>[];
  cache = parsed
    .filter(
      (entry): entry is EmojiEntry =>
        typeof entry?.unicode === 'string' &&
        typeof entry?.label === 'string' &&
        typeof entry?.group === 'number' &&
        entry.group !== 2 &&
        !entry.label.includes(': peau'),
    )
    .map((entry) => ({ ...entry, tags: Array.isArray(entry.tags) ? entry.tags : [] }));
  return cache;
}

/** Recherche locale (libellés + mots-clés français), triée par pertinence. */
export function searchEmojis(query: string, groupId: number, limit = 320): EmojiEntry[] {
  const base = allEmojis().filter((entry) => groupId < 0 || entry.group === groupId);
  const needle = normalize(query.trim());
  if (!needle) return base.slice(0, limit);

  const scored: { entry: EmojiEntry; score: number }[] = [];
  for (const entry of base) {
    const label = normalize(entry.label);
    let score = -1;
    if (label.startsWith(needle)) score = 0;
    else if (label.includes(needle)) score = 1;
    else if (entry.tags.some((tag) => normalize(tag).includes(needle))) score = 2;

    if (score >= 0) scored.push({ entry, score });
  }

  scored.sort((a, b) => a.score - b.score || a.entry.order - b.entry.order);
  return scored.slice(0, limit).map((item) => item.entry);
}
