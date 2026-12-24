import { describe, expect, test } from "bun:test";
import { bindingName, FONT_PACK_NAMES, REGISTRY } from "../../../../../scripts/python-binding-names.mjs";
import { PYPI_PACKAGES } from "../../../lib/pypi-downloads.ts";

describe("PyPI downloads", () => {
  test("tracks every published distribution exactly once", () => {
    const publishedBindings = REGISTRY.filter(({ publish }) => publish === true).map(({ path }) => bindingName(path));
    const expected = new Set([...FONT_PACK_NAMES, ...publishedBindings].map((name) => `betteroffice-${name}`));

    expect(new Set(PYPI_PACKAGES)).toEqual(expected);
    expect(PYPI_PACKAGES).toHaveLength(expected.size);
  });

  test("excludes the unpublished VSDX binding", () => {
    expect(PYPI_PACKAGES).not.toContain("betteroffice-vsdx");
  });
});
