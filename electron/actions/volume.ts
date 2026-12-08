import type { VolumeCommand } from '../../shared/types';
import type { ActionHandler } from './types';

export const volumeHandler: ActionHandler<{ type: 'volume'; command: VolumeCommand }> = {
  type: 'volume',
  async execute(action, ctx) {
    if (action.command === 'up' || action.command === 'down') {
      const audio = action.command === 'up' ? await ctx.system.volumeUp() : await ctx.system.volumeDown();
      return {
        ok: true,
        audio,
        osd: {
          icon: audio.muted ? '🔇' : action.command === 'up' ? '🔊' : '🔉',
          title: `Volume ${audio.volume} %`,
          subtitle: audio.muted ? 'Son coupé' : undefined,
          progress: audio.volume / 100,
        },
      };
    }

    const audio = await ctx.system.toggleMute();
    return {
      ok: true,
      audio,
      osd: {
        icon: audio.muted ? '🔇' : '🔊',
        title: audio.muted ? 'Son coupé' : 'Son rétabli',
        subtitle: `Volume ${audio.volume} %`,
      },
    };
  },
};
