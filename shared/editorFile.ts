/** Bytes as a view, a Blob as it is, and nothing for `null`. Not `instanceof`: a buffer can come from another window. */
export const editorFile = (file?: Uint8Array | ArrayBuffer | Blob | null) => !file ? undefined
  : (file as Blob).arrayBuffer || ArrayBuffer.isView(file) ? file as Uint8Array | Blob : new Uint8Array(file as ArrayBuffer);
