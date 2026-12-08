import { chordLabel } from '../../shared/keys';
import type { KeyChord } from '../../shared/types';
import type { ActionHandler } from './types';

export const shortcutHandler: ActionHandler<{ type: 'shortcut'; chord: KeyChord }> = {
  type: 'shortcut',
  async execute(action, ctx) {
    await ctx.system.sendShortcut(action.chord);
    return {
      ok: true,
      osd: {
        icon: '⌨️',
        title: chordLabel(action.chord, ctx.system.platform),
        subtitle: 'Raccourci envoyé',
      },
    };
  },
};
