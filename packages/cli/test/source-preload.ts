import { plugin } from 'bun';
import http from 'node:http';
import https from 'node:https';
import { syncBuiltinESMExports } from 'node:module';
import net from 'node:net';
import { resolve } from 'node:path';

const agents = resolve(import.meta.dir, '../../agents/src');
plugin({
  name: 'betteroffice-cli-source',
  setup(build) {
    build.onResolve({ filter: /^@betteroffice\/agents(?:\/render)?$/ }, ({ path }) => {
      if (process.env.BETTEROFFICE_CLI_TEST_NO_AGENTS) throw new Error('The CLI loaded agents during startup.');
      return { path: resolve(agents, path.endsWith('/render') ? 'render.ts' : 'index.ts') };
    });
  },
});

if (process.env.BETTEROFFICE_CLI_TEST_OFFLINE) {
  function offline(): never { throw new Error('The CLI attempted a network request.'); }
  globalThis.fetch = Object.assign(offline, { preconnect: offline });
  net.connect = net.createConnection = offline;
  http.request = http.get = offline;
  https.request = https.get = offline;
  syncBuiltinESMExports();
}
