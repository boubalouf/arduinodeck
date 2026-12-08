import type { ActionConfig, ActionType } from '../../shared/types';
import { log } from '../logger';
import type { ActionContext, ActionHandler, ActionResult } from './types';

function withTimeout<T>(promise: Promise<T>, ms: number): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('L’action n’a pas répondu à temps.')), ms);
    promise.then(
      (value) => {
        clearTimeout(timer);
        resolve(value);
      },
      (error) => {
        clearTimeout(timer);
        reject(error);
      },
    );
  });
}

const errorMessage = (error: unknown): string =>
  error instanceof Error ? error.message : String(error);

/**
 * Registre extensible : ajouter une catégorie d'action = enregistrer un
 * ActionHandler supplémentaire, sans toucher au reste de l'application.
 */
export class ActionRegistry {
  private handlers = new Map<ActionType, ActionHandler>();

  register<T extends ActionConfig>(handler: ActionHandler<T>): void {
    this.handlers.set(handler.type, handler as unknown as ActionHandler);
  }

  has(type: string): type is ActionType {
    return this.handlers.has(type as ActionType);
  }

  async execute(action: ActionConfig, ctx: ActionContext): Promise<ActionResult> {
    const handler = this.handlers.get(action.type);
    if (!handler) {
      return { ok: false, error: `Type d’action inconnu : ${(action as { type: string }).type}` };
    }

    try {
      return await withTimeout(handler.execute(action, ctx), 15_000);
    } catch (error) {
      log.error(`Action ${action.type} en échec`, error);
      return { ok: false, error: errorMessage(error) };
    }
  }

  types(): ActionType[] {
    return [...this.handlers.keys()];
  }
}
