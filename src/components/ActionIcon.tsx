import type { IconSpec } from '../../shared/types';
import { LibraryGlyph } from '../lib/icons';

export function ActionIcon({ icon, size = 28 }: { icon: IconSpec | null; size?: number }) {
  if (!icon) return null;

  if (icon.type === 'emoji') {
    return (
      <span className="emoji-glyph" style={{ fontSize: size }} aria-hidden="true">
        {icon.value}
      </span>
    );
  }

  if (icon.type === 'image') {
    return (
      <img
        className="image-glyph"
        src={icon.dataUrl}
        alt=""
        style={{ width: size, height: size }}
        draggable={false}
      />
    );
  }

  return <LibraryGlyph name={icon.name} size={size} />;
}
