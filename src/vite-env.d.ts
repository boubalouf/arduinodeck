/// <reference types="vite/client" />

import type { ArduinoDeckApi } from '../shared/types';

declare global {
  interface Window {
    arduinodeck: ArduinoDeckApi;
  }
}
