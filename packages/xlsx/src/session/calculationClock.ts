/** @internal */
export function localNowSerial(ms: number): number {
  return (ms - new Date(ms).getTimezoneOffset() * 60_000) / 86_400_000 + 25_569;
}

export function sampleCalculationContext() {
  return { nowSerial: localNowSerial(Date.now()),
    randSeed: globalThis.crypto.getRandomValues(new Uint32Array(1))[0] >>> 0 };
}
