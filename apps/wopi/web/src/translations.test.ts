import { expect, test } from "bun:test";
import { PptxCommandRefusedError } from "@betteroffice/pptx-react";
import { editorErrorText, loadTranslations, numberLocale, pageStrings } from "./translations";

test("a refused slide command is explained in the host's language", () => {
  const refused = (reason: "bad-target" | "dependency-refused") => new PptxCommandRefusedError("selectObject",
    { seq: 1, status: "refused", reason, committed: false });
  expect(editorErrorText(pageStrings("fr"), refused("bad-target"))).toStartWith("Cet élément ne peut pas être modifié ici.");
  expect(editorErrorText(pageStrings(null), refused("dependency-refused"))).toStartWith("This action could not be applied.");
  expect(editorErrorText(pageStrings(null), new Error("Other"))).toBe("Other");
});

test("an unknown or malformed language keeps the default number format", () => {
  expect(numberLocale("fr-fr")).toBe("fr-FR");
  for (const locale of [null, "xx", "not a locale"]) expect(numberLocale(locale)).toBeUndefined();
});

test("the host's language selects the editor and page texts", async () => {
  const french = await loadTranslations({ locale: "fr-fr", format: "xlsx" });
  expect(french?.xlsx).toMatchObject({ commands: { deleteRows: "Supprimer les lignes" } });
  expect(pageStrings("fr-fr").close).toBe("Fermer");
});

test("English is used without a supported language", async () => {
  for (const locale of [null, "en-us", "xx"]) {
    expect(await loadTranslations({ locale, format: "xlsx" })).toBeUndefined();
    expect(pageStrings(locale).close).toBe("Close");
  }
});
