/// <reference types="vite/client" />

declare module "oxc-wasm" {
  export type OxcTransformResult = {
    code?: string;
    map?: string;
    errors?: unknown[];
    diagnostics?: unknown[];
  };

  export function transform(
    filename: string,
    source: string,
    options?: Record<string, unknown>,
  ): OxcTransformResult | Promise<OxcTransformResult>;

  export function transformSync(
    filename: string,
    source: string,
    options?: Record<string, unknown>,
  ): OxcTransformResult;
}
