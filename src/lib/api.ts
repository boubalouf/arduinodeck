import type { ArduinoDeckApi } from '../../shared/types';

/** Pont exposé par electron/preload.ts. */
export const api: ArduinoDeckApi = window.arduinodeck;
