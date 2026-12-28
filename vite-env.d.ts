/// <reference types="vite/client" />

interface ImportMetaEnv {
  readonly VITE_LOCAL_MODEL_ID?: string;
  readonly VITE_LOCAL_MODEL_URL?: string;
  readonly VITE_LOCAL_MODEL_LIB_URL?: string;
}

interface ImportMeta {
  readonly env: ImportMetaEnv;
}
