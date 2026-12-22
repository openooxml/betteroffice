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
| `GET /room/:id/opening` | `{ seed, generation }` contains base64 opening state and an opaque generation string. `{ claim }` lets the caller publish the seed. `{ wait: true }` tells the caller to poll while another visitor holds a claim. |
| `POST /room/:id/opening` | Send raw encoded state bytes with the current claim in `x-claim-token` and the body size in `Content-Length`. A missing length returns HTTP 411. |
| `ws://…/room/:id?generation=<value>` | Use the generation returned with the seed. Send binary collaboration messages. The relay sends binary collaboration messages and text control frames (`welcome`, `peers`). |
| `GET /healthz` | Aggregate room and peer counts. |

Room IDs are 1–96 ASCII letters, digits, underscores, dots, or hyphens. Standalone `.` and `..`
are invalid.

The control frames are what the samples' status pills read:

```json
{ "type": "welcome", "peerId": "9f2…", "hasOpeningState": true }
{ "type": "peers", "count": 2 }
```

Pass the socket URL with its generation through your app's `CollaborationTransport`. See the
[collaboration guide](../../apps/docs/content/docs/collaboration.mdx).

## Why the opening state is the hard part

Two DOCX peers that open the same file independently can create separate Yrs identities for the
same story. During a merge, one copy of the story can win, losing an edit made to the other copy.
XLSX, PPTX, and VSDX bootstrap shared identities when they import the same file. Use one canonical
starting state for every format.

1. `GET /room/:id/opening` returns a claim to the first visitor. Claims expire after 25 seconds.
2. That visitor opens the file, encodes its replica, and publishes the bytes before the claim
   expires. The relay cannot validate the seed's bytes. The host must authorize the publisher for
   the room.
3. Every visitor fetches the published opening state and uses its generation in the WebSocket URL.
   The publisher can reuse its replica if the returned seed matches the bytes it published.
   Otherwise, open the editor with the decoded base64 seed as `initialUpdate`. With a missing or
   stale generation or an unavailable seed, the socket closes with code `1013` and a reason asking
   the visitor to refetch. Use the new opening state before reconnecting.
4. The relay drops the opening state as soon as the last peer leaves. A published seed waits up
   to 30 seconds for its first peer. When the seed is dropped, the next visitor rebuilds it from
   the saved file.

Step 2 differs per format. The DOCX and XLSX worker adapters expose the async encoder under
`replica.async`. An async PPTX replica returns a promise directly from its encoder.

```js
const state = replica.async
  ? await replica.async.encodeStateAsUpdate()
  : await replica.encodeStateAsUpdate();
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
seeds across the process. Each claim permits one upload at a time. An upload reserves its declared
size until it completes, disconnects, reaches the 15-second upload deadline, or its claim expires.
Incomplete messages share a 128 MiB buffer budget across the relay. The relay closes the sender
with `1009` if that budget is exceeded or `1008` if message assembly takes longer than 10 seconds.
A socket's write queue is capped at two maximum-size wire frames. The relay drops slow peers and
uses a 30-second heartbeat.
