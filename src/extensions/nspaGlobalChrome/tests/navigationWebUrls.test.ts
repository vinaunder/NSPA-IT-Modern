/// <reference types="mocha" />

import { assert } from 'chai';

import { navigationWebUrls } from '../IGlobalChromeConfig';

/** Where the NSPA Global Chrome looks for the Global Navigation list. Run with "gulp test". */
describe('navigationWebUrls', () => {
  it('uses only the configured site', () => {
    assert.deepEqual(navigationWebUrls('/sites/NSPAModern', '/sites/other'), ['/sites/NSPAModern']);
  });

  it('without configuration: the site collection root, then the farm root', () => {
    assert.deepEqual(navigationWebUrls('', '/sites/NSPAModern'), ['/sites/NSPAModern', '/']);
    assert.deepEqual(navigationWebUrls(undefined, '/sites/NSPAModern'), ['/sites/NSPAModern', '/']);
  });

  it('looks in "/" once when the site collection is the root', () => {
    assert.deepEqual(navigationWebUrls('', '/'), ['/']);
    assert.deepEqual(navigationWebUrls('', ''), ['/']);
  });

  it('normalises slashes and blanks', () => {
    assert.deepEqual(navigationWebUrls(' sites/NSPAModern/ ', '/'), ['/sites/NSPAModern']);
    assert.deepEqual(navigationWebUrls('   ', '/sites/NSPAModern/'), ['/sites/NSPAModern', '/']);
  });
});
