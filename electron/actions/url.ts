import { validateUrl } from '../../shared/config';
import type { ActionHandler } from './types';

export const urlHandler: ActionHandler<{ type: 'url'; url: string }> = {
  type: 'url',
  async execute(action, ctx) {
    const result = validateUrl(action.url);
    if (!result.ok) {
      return { ok: false, error: result.error ?? 'URL invalide.' };
    }
    await ctx.system.openUrl(result.url);
    return {
      ok: true,
      osd: {
        icon: '🌐',
        title: 'Site ouvert',
        subtitle: new URL(result.url).hostname,
      },
    };
  },
};
