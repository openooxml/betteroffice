const capabilityChecks = {
  Worker: () => typeof Worker === 'function',
  OffscreenCanvas: () => typeof OffscreenCanvas === 'function',
  'HTMLCanvasElement.prototype.transferControlToOffscreen': () =>
    typeof HTMLCanvasElement === 'function' && typeof HTMLCanvasElement.prototype.transferControlToOffscreen === 'function',
  createImageBitmap: () => typeof createImageBitmap === 'function',
};

export type WorkerRenderCapability = keyof typeof capabilityChecks;

const defaultCapabilities = Object.keys(capabilityChecks) as WorkerRenderCapability[];

export function missingWorkerRenderCapabilities(
  capabilities: readonly WorkerRenderCapability[] = defaultCapabilities,
  { firstOnly = false }: { firstOnly?: boolean } = {},
): readonly WorkerRenderCapability[] {
  const missing: WorkerRenderCapability[] = [];
  for (const capability of capabilities) {
    if (capabilityChecks[capability]()) continue;
    missing.push(capability);
    if (firstOnly) break;
  }
  return missing;
}
