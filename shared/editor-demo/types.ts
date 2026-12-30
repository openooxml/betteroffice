export type SaveFile = () => Promise<Uint8Array>;

export interface DemoStageProps<EditorProps> {
  /** `id` keys the editor; without bytes it mounts empty. */
  file: { id: number; name: string; bytes?: Uint8Array };
  /** Called with the editor's save once the file is on screen, and with null when it closes. */
  onReady?: (save: SaveFile | null) => void;
  onError?: (message: string) => void;
  onOpen?: (file: File) => void;
  /** Editor props of the host page; they win over the stage's own. */
  editor?: Partial<EditorProps>;
}
