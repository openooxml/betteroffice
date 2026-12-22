import { FONT_PACK_NAMES, PYPI_DISTRIBUTIONS } from "../../../scripts/python-binding-names.mjs";

/** Covers every PyPI distribution the release publishes. */
export const PYPI_PACKAGES: string[] = [...new Set([
  ...PYPI_DISTRIBUTIONS,
  ...FONT_PACK_NAMES.map((name) => `betteroffice-${name}`),
])];
