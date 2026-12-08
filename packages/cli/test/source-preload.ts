import { plugin } from 'bun';
import http from 'node:http';
import https from 'node:https';
import { syncBuiltinESMExports } from 'node:module';
import net from 'node:net';
import { resolve } from 'node:path';
import tls from 'node:tls';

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
  let attempts = 0;
  const report = process.stderr.write.bind(process.stderr);
  process.on('exit', () => report(`\nBETTEROFFICE_CLI_TEST_NETWORK_ATTEMPTS=${attempts}\n`));
  function offline(): never {
    attempts++;
    throw new Error('The CLI attempted a network request.');
  }
  globalThis.fetch = Object.assign(offline, { preconnect: offline });
  Reflect.set(Bun, 'connect', offline);
  net.connect = net.createConnection = offline;
  net.Socket.prototype.connect = offline;
  tls.connect = offline;
  http.request = http.get = offline;
  https.request = https.get = offline;
  syncBuiltinESMExports();
}
