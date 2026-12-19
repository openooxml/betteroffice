import type { OutlineCommand } from './glyphCache';

const stems = new WeakMap<Path2D, number>();

export function rememberStem(path: Path2D, commands: OutlineCommand[], upem: number): void {
  let longest = upem / 4;
  for (let i = 1; i < commands.length; i++) {
    const start = commands[i - 1];
    const end = commands[i];
    if (start.t === 'Z' || end.t !== 'L' || start.x !== end.x) continue;
    const length = Math.abs(start.y - end.y);
    if (length > longest) {
      stems.set(path, start.x);
      longest = length;
    }
  }
}

export function stemEdge(path: Path2D): number | undefined {
  return stems.get(path);
}
