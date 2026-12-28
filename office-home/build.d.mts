import type { APPS } from './apps.mjs';

type App = (typeof APPS)[number];
export declare function manifestOf(app: App): {
  id: string;
  scope: string;
  start_url: string;
  file_handlers: { action: string; accept: Record<string, string[]>; launch_type: string }[];
  icons: { src: string; sizes: string; type: string; purpose: string }[];
};
export declare function editorOf(html: string, app: App): string;
export declare function buildHome(directory: string): Promise<void>;
