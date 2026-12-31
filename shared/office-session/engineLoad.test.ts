import { expect, it } from 'bun:test';
import { createSessionClient } from './client';
import { isEngineLoadError, markEngineLoadError, withEngineLoadReason } from './engineLoad';
import { createSessionHost } from './host';
import { createInProcessPair } from './testing/inProcessTransport';
import { SessionFailure } from './types';

type Methods = { open(): string; edit(): string };

it('a reply tells a failed engine load from a failed file without showing hosts the mark', async () => {
  const pair = createInProcessPair();
  createSessionHost<Methods, {}, undefined>(pair.host, {
    policies: { open: { lane: 'interactive' }, edit: { lane: 'interactive' } }, context: undefined,
    handlers: {
      open: () => { throw markEngineLoadError(new TypeError('Load failed')); },
      edit: () => { throw Object.assign(new Error('Refused'), { code: 'refused' }); },
    },
  });
  const client = createSessionClient<Methods, {}>(pair.client, { methods: { open: true, edit: true } });
  const failed = await client.call.open().catch((error: unknown) => error);
  expect(failed).toMatchObject({ name: 'TypeError', message: 'Load failed' });
  expect(isEngineLoadError(failed)).toBe(true);
  expect(failed).not.toHaveProperty('code');
  expect(Object.keys(failed as Error)).toEqual(['name']);
  expect(isEngineLoadError(Object.assign(new Error('Editor failed'), { cause: failed }))).toBe(true);
  const refused = await client.call.edit().catch((error: unknown) => error);
  expect(refused).toHaveProperty('code', 'refused');
  expect(isEngineLoadError(refused)).toBe(false);
  await client.dispose();
});

it('gives the error of a host the reason of a failed engine load and leaves every code as it is', () => {
  const cause = markEngineLoadError(new SessionFailure('silence', 'Session received no message'));
  const outer = Object.assign(new Error('Editor failed'), { cause, code: 'editor-failed' });
  expect(withEngineLoadReason(outer)).toBe(outer);
  expect(outer).toMatchObject({ code: 'editor-failed', reason: 'engine-load-failed' });
  expect(cause.code).toBe('silence');
  expect(cause).not.toHaveProperty('reason');
  const other = Object.assign(new Error('Editor failed'), { cause: new SessionFailure('crash', 'Session worker crashed') });
  expect(withEngineLoadReason(other)).not.toHaveProperty('reason');
  expect(withEngineLoadReason(Object.assign(new Error('Editor failed'), { cause, reason: 'own' })).reason).toBe('own');
  const frozen = Object.freeze(Object.assign(new Error('Editor failed'), { cause }));
  expect(withEngineLoadReason(frozen)).toBe(frozen);
});

it('marks what cannot carry a mark without throwing', () => {
  const frozen = Object.freeze(new Error('Load failed'));
  expect(markEngineLoadError(frozen)).toBe(frozen);
  expect(markEngineLoadError('Load failed')).toBe('Load failed');
  expect(isEngineLoadError('Load failed')).toBe(false);
  const twice = new Error('Load failed');
  expect(isEngineLoadError(markEngineLoadError(markEngineLoadError(twice)))).toBe(true);
});
