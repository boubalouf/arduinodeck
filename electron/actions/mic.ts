import type { ActionHandler } from './types';

export const micHandler: ActionHandler<{ type: 'mic'; command: 'toggle' }> = {
  type: 'mic',
  async execute(_action, ctx) {
    const audio = await ctx.system.toggleMic();
    const muted = audio.micMuted;

    if (muted === null) {
      return {
        ok: true,
        audio,
        osd: {
          icon: '🎙️',
          title: 'Microphone basculé',
          subtitle: 'État non lisible sur ce périphérique',
        },
      };
    }

    return {
      ok: true,
      audio,
      osd: {
        icon: muted ? '🔴' : '🎤',
        title: muted ? 'Microphone coupé' : 'Microphone activé',
        subtitle: 'Les applications voient le changement instantanément',
        tone: muted ? 'default' : 'success',
      },
    };
  },
};
