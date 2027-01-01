/**
 * Cloudflare serves static files up to 25 MiB. The export splits larger engine files into
 * `<name>.part0`, `<name>.part1`, ...; this joins them again. Everything else is a plain static file.
 */
export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const asset = (suffix) => env.ASSETS.fetch(new Request(new URL(`${url.pathname}.${suffix}`, url)));
    const manifest = await asset("parts");
    if (manifest.status === 404) return env.ASSETS.fetch(request);
    const count = manifest.ok ? Number(await manifest.text()) : 0;
    if (!Number.isSafeInteger(count) || count < 1) return new Response("Invalid part count", { status: 502 });
    const parts = await Promise.all(Array.from({ length: count }, (_, index) => asset(`part${index}`))).catch(() => null);
    if (!parts || parts.some((response) => response.status !== 200 || !response.body)) {
      return new Response("Could not read a file part", { status: 502 });
    }

    const { readable, writable } = new TransformStream();
    const join = async () => {
      for (const response of parts) await response.body.pipeTo(writable, { preventClose: true });
      await writable.close();
    };
    join().catch((cause) => writable.abort(cause));
    return new Response(readable, {
      headers: {
        "content-type": "application/wasm",
        "cache-control": "public, max-age=31536000, immutable",
        "x-content-type-options": "nosniff",
      },
    });
  },
};
