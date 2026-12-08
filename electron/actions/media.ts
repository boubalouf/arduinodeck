import type { MediaCommand } from '../../shared/types';
import type { ActionHandler } from './types';

const LABELS: Record<MediaCommand, { title: string; icon: string }> = {
  playpause: { title: 'Lecture / Pause', icon: '⏯️' },
  next: { title: 'Piste suivante', icon: '⏭️' },
  previous: { title: 'Piste précédente', icon: '⏮️' },
};

export const mediaHandler: ActionHandler<{ type: 'media'; command: MediaCommand }> = {
  type: 'media',
  async execute(action, ctx) {
    await ctx.system.media(action.command);
    const meta = LABELS[action.command];
    return { ok: true, osd: { icon: meta.icon, title: meta.title } };
  },
};
