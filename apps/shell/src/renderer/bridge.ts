import type { TakiBridge } from "../shared/api";

declare global {
  interface Window {
    taki: TakiBridge;
  }
}

export const taki: TakiBridge = window.taki;
