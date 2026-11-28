import type { WorkdeckApi } from '../../shared/api';

declare global {
  interface Window {
    workdeck: WorkdeckApi;
  }
}
