export type TranspileResult = {
  code: string;
  map?: string;
  diagnostics: string[];
};

type OxcModule = {
  transform?: (filename: string, source: string, options?: Record<string, unknown>) => unknown | Promise<unknown>;
  transformSync?: (filename: string, source: string, options?: Record<string, unknown>) => unknown;
};

export async function transpileTypeScriptMacro(source: string, filename = "macro.ts"): Promise<TranspileResult> {
  const module = (await import("oxc-wasm")) as OxcModule;
  const transform = module.transform ?? module.transformSync;
  if (!transform) {
    throw new Error("oxc-wasm transform API is unavailable");
  }

  const result = await transform(filename, source, {
    sourceType: "module",
    lang: "ts",
    sourcemap: true,
    target: "es2022",
  });

  if (typeof result === "string") {
    return { code: result, diagnostics: [] };
  }
  if (result && typeof result === "object" && "code" in result && typeof result.code === "string") {
    return {
      code: result.code,
      map: "map" in result && typeof result.map === "string" ? result.map : undefined,
      diagnostics: collectDiagnostics(result),
    };
  }
  throw new Error("oxc-wasm returned an unsupported transform result");
}

function collectDiagnostics(result: object): string[] {
  const diagnostics: string[] = [];
  for (const key of ["errors", "diagnostics"]) {
    if (key in result && Array.isArray(result[key as keyof typeof result])) {
      diagnostics.push(...(result[key as keyof typeof result] as unknown[]).map(String));
    }
  }
  return diagnostics;
}
