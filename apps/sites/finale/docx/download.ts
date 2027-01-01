export function download(bytes: Uint8Array, name: string) {
  const link = document.createElement("a");
  link.download = name;
  const url = URL.createObjectURL(new Blob([bytes.slice()]));
  try {
    link.href = url;
    link.click();
  } finally {
    window.setTimeout(() => URL.revokeObjectURL(url), 10000);
  }
}
