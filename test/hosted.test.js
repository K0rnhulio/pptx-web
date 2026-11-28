import assert from 'node:assert/strict';
import test from 'node:test';

import { coverProgress, pickCovers } from '../src/hosted.js';

test('uses one cover for both screens when only one is uploaded', () => {
  assert.equal(pickCovers({}), null);
  assert.equal(pickCovers(undefined), null);
  assert.deepEqual(pickCovers({ desktop: 'd' }), { desktop: 'd', mobile: 'd' });
  assert.deepEqual(pickCovers({ mobile: 'm' }), { desktop: 'm', mobile: 'm' });
  assert.deepEqual(pickCovers({ desktop: 'd', mobile: 'm' }), { desktop: 'd', mobile: 'm' });
});

test('cover animation progress follows the scroll position', () => {
  assert.equal(coverProgress(0, 800), 0);
  assert.equal(coverProgress(400, 800), 0.5);
  assert.equal(coverProgress(5000, 800), 1);
  assert.equal(coverProgress(-20, 800), 0);
  assert.equal(coverProgress(10, 0), 1);
});
