import type { EditorTranslations } from "../../../../shared/editor-host/Editor";
import { resolveLocale } from "../../../desktop/src/locale";
import type { WopiPageConfig } from "./config";

/** The editor translations for the host's language. English when it has none. */
export async function loadTranslations(
  config: Pick<WopiPageConfig, "locale" | "format">,
): Promise<EditorTranslations | undefined> {
  const code = resolveLocale(config.locale ? [config.locale] : []);
  if (code === "en") return undefined;
  if (config.format === "xlsx") return { xlsx: (await import("@betteroffice/xlsx-i18n")).locales[code] };
  if (config.format === "docx") return { docx: (await import("@betteroffice/docx-i18n")).locales[code] };
  return { pptx: (await import("@betteroffice/pptx-i18n")).locales[code] };
}

/** The host's language when the browser can format its numbers. */
export function numberLocale(locale: string | null): string | undefined {
  try {
    return locale ? Intl.NumberFormat.supportedLocalesOf(locale)[0] : undefined;
  } catch {
    return undefined;
  }
}

const EN = {
  close: "Close",
  saving: "Saving...",
  saved: "Saved",
  saveFailed: "Save failed",
  closed: "Document closed.",
  reopening: "Updating the document...",
  othersBusy: "Another person is typing. Try again in a moment.",
  stale: "The workbook has just changed. Try again.",
  notApplied: "The edit could not be applied. Try again.",
  compositionActive: "Finish typing before saving or closing the document.",
  lockedElsewhere: "This file is being edited elsewhere. You are viewing a live read-only copy.",
  sessionEnded: "This session has ended. Reload the page to continue editing.",
  sessionEndedDownload: "This session has ended. Download your recovered document before reloading the page to continue editing.",
  accessEnded: "This session has ended. Reopen the document from the host to continue editing.",
  accessEndedDownload: "This session has ended. Download your recovered document first. Reopen the document from the host to continue editing.",
  accessExpiring: "Your access is about to expire. Save your work and reopen the document from the host.",
  checkingEdits: "This session has ended. Checking for local edits...",
  preservingEdits: "Preserving local edits before reopening the document...",
  inputNotFinished: "Could not finish pending input. Your document is still open. Retry Close to preserve your edits.",
  closeRefused: "Your document is still open. Retry Close to preserve your local edits.",
  inputMayBeLost: "The editor stopped, so what you typed last may not be saved. Copy it if you need it, then select Close again.",
  downloadToClose: "Download your recovered document to preserve your unsaved edits and finish closing.",
  downloadUnsaved: "Your last edits are not on the host. Download them, then reload the page.",
  unsavable: "This file was opened or changed in another application, so the last edits cannot be saved to it. Download this version to keep them.",
  retryRecovery: "Your document is still open. Retry recovery to preserve your edits.",
  download: "Download recovered document",
  retry: "Retry",
  cutOff: "This page has lost its connection. What you type now is not saved or shared. Copy what you need, then reload the page.",
  notSynced: "Your latest changes could not be saved yet. Keep this page open and try again.",
  saveRefused: "The host refused to save this document. The file may no longer exist, or your access may have changed.",
  saveFailing: "This document cannot be saved at the moment. Your text is still here. Keep this page open: saving is tried again. You can also save now with your own access, or download a copy.",
  saveFailingReadOnly: "This document cannot be saved at the moment. Your text is still here. Keep this page open: saving is tried again. You can also download a copy.",
  saveNow: "Save now",
  downloadCopy: "Download a copy",
  downloadCopyFailed: "Could not download a copy.",
  readOnly: "Read only",
  aCopy: "a copy",
  savedAsCopy: (name: string) => `Your edits were saved as ${name}.`,
  conflict: (name: string) => `The file changed on the host. Your edits were saved as ${name}.`,
  conflictCopy: (name: string) => `Saved as a conflict copy: ${name}`,
  notEditable: "This item cannot be edited here. The document was not changed.",
  slideNotApplied: "This action could not be applied. The document was not changed. Try again.",
  openTooLarge: "This file is too large to open here. Download it and open it in another application.",
  openUnreadable: "This file cannot be opened. It may be damaged, or use something this editor does not support. The file was not changed.",
  openUnsupported: "This type of file cannot be opened here.",
  openTooManyEditors: "Too many people have this file open. Try again later.",
  openUnauthorized: "Your access to this file has ended. Reopen it from the host.",
  openFailed: "The file could not be opened. Try again in a moment.",
};

const FR: typeof EN = {
  close: "Fermer",
  saving: "Enregistrement...",
  saved: "Enregistré",
  saveFailed: "Échec de l'enregistrement",
  closed: "Document fermé.",
  reopening: "Mise à jour du document...",
  othersBusy: "Une autre personne est en train d'écrire. Réessayez dans un instant.",
  stale: "Le classeur vient de changer. Réessayez.",
  notApplied: "La modification n'a pas pu être appliquée. Réessayez.",
  compositionActive: "Terminez votre saisie avant d'enregistrer ou de fermer le document.",
  lockedElsewhere: "Ce fichier est modifié ailleurs. Vous voyez une copie en lecture seule, mise à jour en direct.",
  sessionEnded: "Cette session est terminée. Rechargez la page pour continuer.",
  sessionEndedDownload: "Cette session est terminée. Téléchargez le document récupéré avant de recharger la page pour continuer.",
  accessEnded: "Cette session est terminée. Rouvrez le document depuis votre espace de fichiers pour continuer.",
  accessEndedDownload: "Cette session est terminée. Téléchargez d'abord le document récupéré, puis rouvrez-le depuis votre espace de fichiers pour continuer.",
  accessExpiring: "Votre accès va bientôt expirer. Enregistrez votre travail et rouvrez le document depuis votre espace de fichiers.",
  checkingEdits: "Cette session est terminée. Recherche de modifications locales...",
  preservingEdits: "Sauvegarde de vos modifications avant de rouvrir le document...",
  inputNotFinished: "La saisie en cours n'a pas pu être terminée. Le document est toujours ouvert. Cliquez à nouveau sur Fermer pour garder vos modifications.",
  closeRefused: "Le document est toujours ouvert. Cliquez à nouveau sur Fermer pour garder vos modifications.",
  inputMayBeLost: "L'éditeur s'est arrêté : votre dernière saisie n'est peut-être pas enregistrée. Copiez-la si besoin, puis cliquez à nouveau sur Fermer.",
  downloadToClose: "Téléchargez le document récupéré pour garder vos modifications non enregistrées et terminer la fermeture.",
  downloadUnsaved: "Vos dernières modifications ne sont pas enregistrées dans votre espace de fichiers. Téléchargez-les, puis rechargez la page.",
  unsavable: "Ce fichier a été ouvert ou modifié dans une autre application : les dernières modifications ne peuvent pas y être enregistrées. Téléchargez cette version pour les garder.",
  retryRecovery: "Le document est toujours ouvert. Réessayez la récupération pour garder vos modifications.",
  download: "Télécharger le document récupéré",
  retry: "Réessayer",
  cutOff: "Cette page a perdu sa connexion. Ce que vous écrivez maintenant n'est ni enregistré ni partagé. Copiez ce dont vous avez besoin, puis rechargez la page.",
  notSynced: "Vos dernières modifications n'ont pas encore pu être enregistrées. Gardez cette page ouverte et réessayez.",
  saveRefused: "L'enregistrement du document a été refusé. Le fichier n'existe peut-être plus, ou votre accès a changé.",
  saveFailing: "Ce document ne peut pas être enregistré pour le moment. Votre texte est toujours là. Gardez cette page ouverte : l'enregistrement sera retenté. Vous pouvez aussi enregistrer maintenant avec votre propre accès, ou télécharger une copie.",
  saveFailingReadOnly: "Ce document ne peut pas être enregistré pour le moment. Votre texte est toujours là. Gardez cette page ouverte : l'enregistrement sera retenté. Vous pouvez aussi télécharger une copie.",
  saveNow: "Enregistrer maintenant",
  downloadCopy: "Télécharger une copie",
  downloadCopyFailed: "La copie n'a pas pu être téléchargée.",
  readOnly: "Lecture seule",
  aCopy: "une copie",
  savedAsCopy: (name) => `Vos modifications ont été enregistrées sous ${name}.`,
  conflict: (name) => `Le fichier a changé entre-temps. Vos modifications ont été enregistrées sous ${name}.`,
  conflictCopy: (name) => `Enregistré comme copie : ${name}`,
  notEditable: "Cet élément ne peut pas être modifié ici. Le document n'a pas été modifié.",
  slideNotApplied: "Cette action n'a pas pu être appliquée. Le document n'a pas été modifié. Réessayez.",
  openTooLarge: "Ce fichier est trop volumineux pour être ouvert ici. Téléchargez-le et ouvrez-le dans une autre application.",
  openUnreadable: "Ce fichier ne peut pas être ouvert. Il est peut-être endommagé, ou utilise un élément que cet éditeur ne prend pas en charge. Le fichier n'a pas été modifié.",
  openUnsupported: "Ce type de fichier ne peut pas être ouvert ici.",
  openTooManyEditors: "Trop de personnes ont ouvert ce fichier. Réessayez plus tard.",
  openUnauthorized: "Votre accès à ce fichier est terminé. Rouvrez-le depuis votre espace de fichiers.",
  openFailed: "Le fichier n'a pas pu être ouvert. Réessayez dans un instant.",
};

export type PageStrings = typeof EN;

/** Why the server did not open a file, from the kind of its error. */
export function openFailureText(text: PageStrings, reason: string): string {
  switch (reason) {
    case "tooLarge": return text.openTooLarge;
    case "unreadable": return text.openUnreadable;
    case "unsupportedFormat": return text.openUnsupported;
    case "tooManyEditors": return text.openTooManyEditors;
    case "unauthorized": return text.openUnauthorized;
    default: return text.openFailed;
  }
}

/** The text for an error the editor reports. A refused slide command names its reason. */
export function editorErrorText(text: PageStrings, error: Error): string {
  const refusal = error as { code?: unknown; outcome?: { reason?: unknown } };
  if (refusal.code !== "command-refused") return error.message;
  const reason = refusal.outcome?.reason;
  return reason === "bad-target" || reason === "unsupported" || reason === "read-only"
    ? text.notEditable : text.slideNotApplied;
}

/** The texts of the page around the editor. */
export function pageStrings(locale: string | null): PageStrings {
  return resolveLocale(locale ? [locale] : []) === "fr" ? FR : EN;
}
