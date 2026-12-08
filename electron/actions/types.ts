import type { ActionConfig, AudioState, OsdPayload } from '../../shared/types';
import type { SystemAdapter } from '../system/types';

export interface ActionContext {
  system: SystemAdapter;
  getAudio: () => AudioState | null;
}

export interface ActionResult {
  ok: boolean;
  error?: string;
  audio?: AudioState;
  osd?: OsdPayload;
}

export interface ActionHandler<T extends ActionConfig = ActionConfig> {
  type: T['type'];
  execute(action: T, ctx: ActionContext): Promise<ActionResult>;
}
