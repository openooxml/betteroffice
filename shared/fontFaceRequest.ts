/** A font face that text needs and the editor does not have. */
export interface FontFaceRequest {
  family: string;
  bold: boolean;
  italic: boolean;
}

/** Returns the requested face's bytes, or null to fall back to the editor's own faces. */
export type FontFaceLoader = (request: FontFaceRequest) => Promise<ArrayBuffer | null>;
