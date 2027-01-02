/** A drawn slide as another thread gets it, for `readSentSlide`, and the names of its pictures. */
export interface SentSlide {
  sent: Uint8Array<ArrayBuffer>;
  pictures: readonly string[];
}
