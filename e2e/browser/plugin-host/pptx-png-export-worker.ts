import { startSessionWorker } from '../../../packages/pptx/src/session/workerStart';
import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import type { SessionScope } from '@betteroffice/shared/office-session/transport';

self.addEventListener('message', (event: MessageEvent) => {
  const probe = event.ports[0]!;
  const scope = self as unknown as SessionScope;
  const closeBitmap = ImageBitmap.prototype.close;
  let closed = 0;
  let requests = 0;
  ImageBitmap.prototype.close = function () {
    if (this.width === 288 && this.height === 288) closed++;
    closeBitmap.call(this);
  };
  startSessionWorker({
    postMessage(message, transfer) {
      if (isHostMessage(message) && message.kind === 'event' && message.name === 'svg-decode' && ++requests === 2) {
        probe.postMessage(closed);
      }
      scope.postMessage(message, transfer);
    },
    addEventListener: scope.addEventListener.bind(scope),
    removeEventListener: scope.removeEventListener.bind(scope),
    close: () => scope.close?.(),
  });
}, { once: true });
