export function numberedDocumentIdentity(format: string, count: number, n: number) {
  const number = String(n).padStart(Math.max(4, String(count).length), '0');
  return { name: `${format.toUpperCase()} ${number}`, id: `${format.toLowerCase()}-${number}` };
}
