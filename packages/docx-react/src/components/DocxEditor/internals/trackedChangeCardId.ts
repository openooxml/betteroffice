export function trackedChangeRevisionId(cardId: string): string {
  return cardId.slice('tc-'.length, cardId.lastIndexOf('-'));
}
