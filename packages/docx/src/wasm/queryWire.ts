// The messages of the query engine as Hyperfly envelopes. queryWire.json is written by the test of
// crates/docx-layout/src/query_wire.rs from the Rust types.
import { pooledReader, pooledWriter, type PooledSchema } from 'hyperfly/pooled';
import type { DisplayListPagesUpdate } from '../layout/render/displayListQueries';
import wire from './queryWire.json';

type Message = 'update' | 'hit' | 'move' | 'rects';

const schemas = wire as unknown as Record<Message, PooledSchema>;
const unbounded = 2 ** 52;
const limits = {
  maxItems: unbounded, maxTotalItems: unbounded, maxByteLength: unbounded, maxTotalBytes: unbounded,
  maxByteAmplification: 2 ** 20, maxDepth: 128,
};
const once = <T>(make: () => T): (() => T) => {
  let made: T | undefined;
  return () => made ??= make();
};
const updates = once(() => pooledWriter(schemas.update, { limits, nullAsAbsent: true }));
const answers = {
  hit: once(() => pooledReader(schemas.hit, { limits })),
  move: once(() => pooledReader(schemas.move, { limits })),
  rects: once(() => pooledReader(schemas.rects, { limits })),
};

/** An update read from JSON text may leave out any list. */
export function writePagesUpdate(
  { total, contractVersion, keep, reuse = [], replace = [], shift = [] }: DisplayListPagesUpdate
): Uint8Array {
  return updates().write({
    total,
    contractVersion,
    keep,
    reuse: reuse.map(([index, from]) => ({ index, from })),
    replace: replace.map(([index, page]) => ({ index, page })),
    shift: shift.map(([index, from, runs, anchors]) => ({
      index,
      from,
      runs: runs.map((step) => step.map(([start, count, mask, delta]) => ({ start, count, mask, delta }))),
      anchors: anchors?.map((step) => step.map(([area, note, start, end]) => ({ area, note, start, end }))) ?? [],
    })),
  });
}

export function readAnswer<T>(kind: keyof typeof answers, bytes: Uint8Array): T {
  return answers[kind]()(bytes) as T;
}
