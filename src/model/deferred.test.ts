import { describe, expect, it } from 'vitest';
import { deferred } from './deferred.js';

describe('deferred', () => {
  it('settles its promise with the value passed to resolve', async () => {
    const pending = deferred<string>();
    pending.resolve('done');
    await expect(pending.promise).resolves.toBe('done');
  });
  it('rejects its promise with the error passed to reject', async () => {
    const pending = deferred<string>();
    pending.reject(new Error('stopped'));
    await expect(pending.promise).rejects.toThrow('stopped');
  });
});
