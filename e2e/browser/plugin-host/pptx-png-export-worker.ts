import { startSessionWorker } from '../../../packages/pptx/src/session/workerStart';
import type { SessionScope } from '../../../shared/office-session/transport';

self.addEventListener('message', (event: MessageEvent) => {
  const probe = event.ports[0]!;
  const scope = self as unknown as SessionScope;
  const closeBitmap = ImageBitmap.prototype.close;
  let closed = 0;
  ImageBitmap.prototype.close = function () {
    if (this.width === 288 && this.height === 288) closed++;
    closeBitmap.call(this);
  };
  startSessionWorker({
    postMessage: scope.postMessage.bind(scope),
    addEventListener: scope.addEventListener.bind(scope),
    removeEventListener: scope.removeEventListener.bind(scope),
    close: () => probe.postMessage(closed),
  });
}, { once: true });
