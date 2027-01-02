export function testPicture() {
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  return {
    contentType: 'image/png' as const,
    bytes: Uint8Array.from(atob(png), (c) => c.charCodeAt(0)),
    altText: 'Pixel',
    width: 48,
  };
}
