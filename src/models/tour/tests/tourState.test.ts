/// <reference types="mocha" />

import { assert } from 'chai';

import { completionFilter, isLastStep, moveStep, seenStorageKey, shouldOpenTour, tourKey } from '../tourState';

/** Unit tests of the NSPA Welcome tour rules. Run with "gulp test". */
describe('tourState', () => {

  describe('tourKey', () => {
    it('prefixes the version', () => {
      assert.equal(tourKey('1'), 'tour-v1');
      assert.equal(tourKey('2026.1'), 'tour-v2026.1');
    });

    it('uses version 1 when it is empty', () => {
      assert.equal(tourKey(''), 'tour-v1');
      assert.equal(tourKey(undefined), 'tour-v1');
      assert.equal(tourKey('  '), 'tour-v1');
    });

    it('keeps the key on one word', () => {
      assert.equal(tourKey(' new home '), 'tour-vnew-home');
    });
  });

  describe('seenStorageKey', () => {
    it('depends on the site, the user and the version', () => {
      assert.equal(seenStorageKey('{ABC-1}', 'i:0#.w|NSPA\\Jdoe', '2'), 'nspa-tour:abc-1:i:0#.w|nspa\\jdoe:tour-v2');
      assert.notEqual(seenStorageKey('a', 'u', '1'), seenStorageKey('a', 'u', '2'));
      assert.notEqual(seenStorageKey('a', 'u', '1'), seenStorageKey('a', 'v', '1'));
    });
  });

  describe('shouldOpenTour', () => {
    const base = { stepCount: 3, isEditMode: false, seenInBrowser: false, seenOnServer: false };

    it('opens for a user who has not seen this version', () => {
      assert.isTrue(shouldOpenTour(base));
    });

    it('does not open in edit mode', () => {
      assert.isFalse(shouldOpenTour({ ...base, isEditMode: true }));
    });

    it('does not open without steps', () => {
      assert.isFalse(shouldOpenTour({ ...base, stepCount: 0 }));
    });

    it('does not open when the browser or the server says it was seen', () => {
      assert.isFalse(shouldOpenTour({ ...base, seenInBrowser: true }));
      assert.isFalse(shouldOpenTour({ ...base, seenOnServer: true }));
    });

    it('does not open while the server answer is unknown', () => {
      assert.isFalse(shouldOpenTour({ ...base, seenOnServer: undefined }));
    });
  });

  describe('moveStep / isLastStep', () => {
    it('moves forward and back', () => {
      assert.equal(moveStep(0, 1, 3), 1);
      assert.equal(moveStep(2, -1, 3), 1);
    });

    it('stays within the steps', () => {
      assert.equal(moveStep(2, 1, 3), 2);
      assert.equal(moveStep(0, -1, 3), 0);
      assert.equal(moveStep(5, 0, 3), 2);
      assert.equal(moveStep(1, 1, 0), 0);
    });

    it('knows the last step', () => {
      assert.isFalse(isLastStep(0, 3));
      assert.isTrue(isLastStep(2, 3));
      assert.isTrue(isLastStep(0, 1));
      assert.isTrue(isLastStep(0, 0));
    });
  });

  describe('completionFilter', () => {
    it('filters on the tour key and the author', () => {
      assert.equal(completionFilter('tour-v1', 12), "Title eq 'tour-v1' and AuthorId eq 12");
    });

    it('escapes quotes in the key', () => {
      assert.equal(completionFilter("tour-v1'x", 3), "Title eq 'tour-v1''x' and AuthorId eq 3");
    });
  });
});
