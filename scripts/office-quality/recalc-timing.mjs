export function largeSetRecalcTiming(timing, recalc) {
  if (timing?.channels != null) return { channels: timing.channels, common: timing.timed_by_every_engine };
  const hasMeans = recalc?.commit.mean_ms != null || recalc?.libreoffice.mean_ms != null;
  return { channels: hasMeans ? recalc : undefined, common: recalc?.time?.common };
}
