export function wasmAssetUrl(): URL {
  return new URL('./generated/vsdx_wasm_bg.wasm', import.meta.url);
}
