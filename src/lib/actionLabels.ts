import { chordLabel } from '../../shared/keys';
import type { ActionConfig } from '../../shared/types';
import { validateUrl } from '../../shared/config';

function baseName(filePath: string): string {
  const parts = filePath.replace(/[\\/]+$/, '').split(/[\\/]/);
  return parts[parts.length - 1] || filePath;
}

export function actionSummary(action: ActionConfig | null, platform: string): string {
  if (!action) return 'Aucune action';

  switch (action.type) {
    case 'media':
      return {
        playpause: 'Lecture / Pause',
        next: 'Piste suivante',
        previous: 'Piste précédente',
      }[action.command];
    case 'volume':
      return {
        up: 'Volume +',
        down: 'Volume −',
        mute: 'Couper le son',
      }[action.command];
    case 'mic':
      return 'Micro on/off';
    case 'shortcut':
      return chordLabel(action.chord, platform);
    case 'app':
      return action.path ? baseName(action.path).replace(/\.(exe|app|lnk)$/i, '') : 'Application non définie';
    case 'url': {
      if (!action.url) return 'Site non défini';
      const parsed = validateUrl(action.url);
      if (!parsed.ok) return 'URL invalide';
      try {
        return new URL(parsed.url).hostname.replace(/^www\./, '');
      } catch {
        return action.url;
      }
    }
    default:
      return 'Action';
  }
}
