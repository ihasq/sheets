export async function transform() {
  throw new Error(
    "oxc-wasm transform backend is not installed for this host. TypeScript macros fail closed until a browser-compatible Oxc WASM transform is wired behind this package.",
  );
}

export function transformSync() {
  throw new Error(
    "oxc-wasm transform backend is not installed for this host. TypeScript macros fail closed until a browser-compatible Oxc WASM transform is wired behind this package.",
  );
}
