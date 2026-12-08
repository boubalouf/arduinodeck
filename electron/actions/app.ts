import path from 'node:path';
import type { ActionHandler } from './types';

export const appHandler: ActionHandler<{ type: 'app'; path: string; args: string }> = {
  type: 'app',
  async execute(action, ctx) {
    if (!action.path.trim()) {
      return { ok: false, error: 'Aucune application sélectionnée pour ce bouton.' };
    }

    await ctx.system.launchApp(action.path, action.args);
    const name = path.parse(action.path).name;
    return {
      ok: true,
      osd: { icon: '🚀', title: name || 'Application', subtitle: 'Lancée' },
    };
  },
};
