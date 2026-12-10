# Node relay example

A collaboration relay in ~350 lines of `node:http` + `node:crypto`, with no dependencies, plus the
one piece the reference relays in `apps/relay` and `apps/wopi` do not cover: how a room gets its
**opening state** when the document arrives at runtime instead of at build time.

Read [Hosting collaboration for your own documents](../../apps/docs/content/docs/collaboration-hosting.mdx)
first — this example implements the pattern that page describes.

```sh
node server.mjs            # http://127.0.0.1:8788
node --test relay.test.mjs # 7 tests, no browser, no network
```

## What it is, and what it is not

The relay is dumb on purpose: it routes Yjs sync and awareness frames to the other peers in a room
and never interprets them, because the CRDT does that work. Its whole job is to know which sockets
share a room and to keep that mapping small.

It is **not** production infrastructure, and it is not a replacement for `apps/relay`:

- Rooms live in one process's memory. Restart and they are gone — which is safe, because a room's
  opening state is derived from the saved document, not from the relay.
- There is no persistence, no checkpointing, no authentication beyond the `authorize` hook, and no
  quotas. `apps/relay` (Cloudflare Durable Objects) checkpoints retained frames and survives restarts.
- Frames are relayed verbatim, without sequencing or retention. A peer that reconnects gets the room
  as it is going forward, plus whatever the editors re-derive through their own state vectors.

## The wire contract

| Direction | What |
| --- | --- |
| `GET /rooms/:id/opening` | `{ seed }` — pass it as `initialUpdate`; `{ claim }` — you are first, build and publish it; `{ wait: true }` — someone else is building it, poll |
| `POST /rooms/:id/opening` | body is the encoded state; `x-claim-token` from the claim must match |
| `ws://…/rooms/:id` | the collaboration socket: binary frames are document and awareness updates, text frames are relay control (`welcome`, `peers`) |
| `GET /healthz` | room and peer counts |

The control frames are what the samples' status pills read:

```json
{ "type": "welcome", "peerId": "9f2…", "hasOpeningState": true }
{ "type": "peers", "count": 2 }
```

Client side, point `createRoomTransport` at `ws://127.0.0.1:8788/rooms/<documentId>`, or implement
`CollaborationTransport` yourself — see the [collaboration guide](../../apps/docs/content/docs/collaboration.mdx).

## Why the opening state is the hard part

Two peers that open the same `.docx` independently produce two unrelated Yrs id spaces. Merging
those two replicas does not reconcile them; it duplicates the document. So a room needs exactly one
canonical starting state, and the first visitor is the only one who can build it:

1. `GET /rooms/:id/opening` returns a claim (with a TTL) to the first visitor.
2. That visitor opens the file, encodes its replica, and `POST`s the bytes back.
3. Everyone else receives those bytes as `initialUpdate` and therefore starts in the same id space.
4. When the last peer leaves, the room — and its claim — is discarded. The next visitor rebuilds from
   whatever the last save wrote, which is the only state that is still true.

Step 2 differs per format, and this is the part that is easy to get wrong:

```js
// docx parses in a worker, so the replica handed to onReplica is worker-hosted:
// its synchronous encoder throws, and the state comes from `async`.
const state = replica.async ? await replica.async.encodeStateAsUpdate() : replica.encodeStateAsUpdate();
```

A sync replica (xlsx and pptx in-thread) returns a `Uint8Array` directly. Handle both shapes in one
helper or the first visitor publishes nothing and every later visitor waits for a seed that never
arrives.

## Limits

Matched to `shared/collaboration-limits.ts` so a full collaboration frame is accepted, not truncated:
16 MiB per frame and per message (fragmented messages are reassembled and capped), 64 MiB per
opening state, 16 peers per room, a 12 MiB socket backlog before a peer is dropped, and a 30 s
heartbeat that removes a peer which missed a round.

## Running it in front of real documents

Keep the relay generic and put your own rules in the `authorize` hook — the sample calls it once per
upgrade and accepts any well-formed room id. Before real traffic, also add authentication, per-room
and per-user connection limits, a retention policy for long-lived documents, and persistence if a
restart must not drop a room. Saving stays your application's job: a relay's retained state is not a
saved Office file, so write the document from the editor's own save path (or a server-side replica,
as `apps/wopi` does), and treat the relay as transport only.
