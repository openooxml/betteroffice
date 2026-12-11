# Node relay example

A dependency-free Node collaboration relay that shows how a room gets its **opening state** when
the document arrives at runtime. Read [Hosting collaboration for your own documents](../../apps/docs/content/docs/collaboration-hosting.mdx)
for the full pattern.

From the repository root with Node 20 or later:

```sh
node examples/node-relay/server.mjs
node --test examples/node-relay/relay.test.mjs
```

The example listens on `127.0.0.1:8788` by default. Set `PORT` to use another port.

## This is an example

Rooms live in one process. The relay checks message framing and broadcasts Yjs sync and awareness
messages to peers in the same room. Editors synchronize through Yjs state vectors, and your
application saves the Office file.

Before using it in production, add:

- Authentication and per-room authorization on the WebSocket upgrade and both opening-state
  endpoints. The default `authorize(roomId, request)` hook accepts every valid room ID.
- TLS and WebSocket origin checks. Serve or proxy the relay under the editor's origin so the
  browser can send `x-claim-token` without a cross-origin preflight.
- Persistence for room state that must survive a restart and an application save path for the file.
- Limits tuned to your deployment, including per-user quotas and connection, upload, and retention
  budgets.

## The wire contract

| Direction | What |
| --- | --- |
| `GET /room/:id/opening` | `{ seed }` contains base64 opening state. `{ claim }` lets the caller publish it. `{ wait: true }` tells the caller to poll while another visitor holds a claim. |
| `POST /room/:id/opening` | Send raw encoded state bytes with the current claim in `x-claim-token`. |
| `ws://…/room/:id` | Send binary collaboration messages. The relay sends binary collaboration messages and text control frames (`welcome`, `peers`). |
| `GET /healthz` | Aggregate room and peer counts. |

Room IDs are 1–96 ASCII letters, digits, underscores, dots, or hyphens. Standalone `.` and `..`
are invalid.

The control frames are what the samples' status pills read:

```json
{ "type": "welcome", "peerId": "9f2…", "hasOpeningState": true }
{ "type": "peers", "count": 2 }
```

The socket path matches `createRoomTransport`, the editor-host helper inside this repository.
Your app can also implement `CollaborationTransport` directly. See the [collaboration guide](../../apps/docs/content/docs/collaboration.mdx).

## Why the opening state is the hard part

Two peers that open the same Office file independently produce two unrelated Yrs ID spaces.
Merging those replicas duplicates the document. So a room needs one canonical starting state, and
the first visitor is the only one who can build it.

1. `GET /room/:id/opening` returns a claim to the first visitor. Claims expire after 25 seconds.
2. That visitor opens the file, encodes its replica, and publishes the bytes before the claim
   expires. The relay cannot validate the seed's bytes. The host must authorize the publisher for
   the room.
3. Other visitors decode the base64 seed to a `Uint8Array` and pass it as `initialUpdate`. Connect
   once the opening state is published. If the socket closes with code `1013` and asks you to
   refetch, repeat the opening-state request before connecting again.
4. The seed remains available for a 30-second idle grace period after publication or after the
   last peer leaves. Once it expires, the next visitor rebuilds from the saved file.

Step 2 differs per format. A worker-hosted replica uses the async encoder. A synchronous replica
returns a `Uint8Array` directly.

```js
const state = replica.async
  ? await replica.async.encodeStateAsUpdate()
  : replica.encodeStateAsUpdate();
```

For step 3, decode the seed before passing it to the editor:

```js
const initialUpdate = Uint8Array.from(atob(seed), (character) => character.charCodeAt(0));
```

## Limits

The 16 MiB collaboration and 32 KiB awareness limits match the reference relay. Each binary frame
and assembled message can carry up to 16 MiB, with up to 256 fragments per message. Awareness
payloads total at most 32 KiB per message. Each peer starts with 30 awareness tokens and refills
30 per second, including when a message combines a document update and awareness.

The example allows 16 peers per room, 128 rooms, and 128 WebSocket connections across rooms.
Opening state is capped at 64 MiB per upload, with 128 MiB each for in-flight uploads and retained
seeds across the process. A socket's write queue is capped at two maximum-size wire frames.
The relay drops slow peers and uses a 30-second heartbeat.
