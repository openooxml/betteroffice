import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { type ActScopeLog, logTestStart, openSummaryLine } from './react-act-scope';
import { formatDomNode } from './test-dom-format';

const inspectCustom = Symbol.for('nodejs.util.inspect.custom');
const installDomFormatter = () => {
  const prototype = globalThis.Node?.prototype;
  if (!prototype) return;
  try {
    Object.defineProperty(prototype, inspectCustom, {
      value(this: Node) { return formatDomNode(this); },
      enumerable: false,
      configurable: true,
      writable: true,
    });
  } catch {}
};

const register = GlobalRegistrator.register.bind(GlobalRegistrator);
GlobalRegistrator.register = (...args: Parameters<typeof register>) => {
  const result = register(...args);
  installDomFormatter();
  return result;
};
installDomFormatter();

// React flushes passive effects, unmount cleanups included, in scheduler macrotasks; they need the DOM globals to run.
const unregister = GlobalRegistrator.unregister.bind(GlobalRegistrator);
GlobalRegistrator.unregister = async () => {
  for (let turn = 0; turn < 3; turn++) await new Promise(resolve => setTimeout(resolve, 0));
  return unregister();
};

const ACT_SCOPE_LOG = Symbol.for('betteroffice.test.actScopeLog');
const writeStderr = (line: string) => {
  process.stderr.write(`${line}\n`);
};
const actScopeLog = (): ActScopeLog => {
  const existing: unknown = Reflect.get(process, ACT_SCOPE_LOG);
  if (typeof existing === 'object' && existing !== null) return existing as ActScopeLog;
  const log: ActScopeLog = { started: 0, open: 0 };
  Reflect.set(process, ACT_SCOPE_LOG, log);
  try {
    process.on('exit', () => {
      try {
        const line = openSummaryLine(log);
        if (line) writeStderr(line);
      } catch {}
    });
  } catch {}
  return log;
};
try {
  const { beforeEach }: typeof import('bun:test') = require('bun:test');
  beforeEach(() => {
    try {
      logTestStart(actScopeLog(), require.cache, writeStderr);
    } catch {}
    try {
      const testingLibrary = require.cache[require.resolve('@testing-library/dom')]?.exports as
        | typeof import('@testing-library/dom')
        | undefined;
      testingLibrary?.configure({ asyncUtilTimeout: 2500 });
    } catch {}
  });
} catch {}
