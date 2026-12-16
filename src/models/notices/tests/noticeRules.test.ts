/// <reference types="mocha" />

import { assert } from 'chai';

import { ISiteNotice, SITE_NOTICES_LIST } from '../SiteNotice';
import { canDismiss, dismissKey, isActive, pruneDismissed, visibleNotices } from '../noticeRules';

/** Unit tests of the site notices (NSPA Global Chrome). Run with "gulp test". */

const NOW: Date = new Date('2026-12-20T10:00:00Z');

function notice(id: number, extra: any): ISiteNotice {
  return { id, message: `Notice ${id}`, type: 'Information', dismissible: false, modified: '2026-12-19T08:00:00Z', ...extra };
}

function ids(items: ISiteNotice[]): number[] { return items.map((n: ISiteNotice) => n.id); }

describe('site notices', () => {

  describe('isActive', () => {
    it('shows a notice without dates', () => {
      assert.isTrue(isActive(notice(1, {}), NOW));
    });

    it('waits for "Show from"', () => {
      assert.isFalse(isActive(notice(1, { showFrom: '2026-12-20T10:00:01Z' }), NOW));
      assert.isTrue(isActive(notice(1, { showFrom: '2026-12-20T10:00:00Z' }), NOW));
    });

    it('stops after "Show until"', () => {
      assert.isFalse(isActive(notice(1, { showUntil: '2026-12-20T09:59:59Z' }), NOW));
      assert.isTrue(isActive(notice(1, { showUntil: '2026-12-20T10:00:00Z' }), NOW));
    });

    it('shows inside the window only', () => {
      const n: ISiteNotice = notice(1, { showFrom: '2026-12-19T00:00:00Z', showUntil: '2026-12-21T00:00:00Z' });
      assert.isTrue(isActive(n, NOW));
      assert.isFalse(isActive(n, new Date('2026-12-22T00:00:00Z')));
    });

    it('ignores notices without a message', () => {
      assert.isFalse(isActive(notice(1, { message: '  ' }), NOW));
    });
  });

  describe('canDismiss / dismissKey', () => {
    it('lets users close dismissible notices, never Critical ones', () => {
      assert.isTrue(canDismiss(notice(1, { dismissible: true, type: 'Maintenance' })));
      assert.isFalse(canDismiss(notice(1, { dismissible: false })));
      assert.isFalse(canDismiss(notice(1, { dismissible: true, type: 'Critical' })));
    });

    it('changes the key when the notice is edited', () => {
      assert.notEqual(dismissKey(notice(1, {})), dismissKey(notice(1, { modified: '2026-12-20T08:00:00Z' })));
    });
  });

  describe('visibleNotices', () => {
    it('shows the most severe first, then the latest', () => {
      const items: ISiteNotice[] = [
        notice(1, { type: 'Information', showFrom: '2026-12-19T00:00:00Z' }),
        notice(2, { type: 'Maintenance', showFrom: '2026-12-18T00:00:00Z' }),
        notice(3, { type: 'Critical' }),
        notice(4, { type: 'Maintenance', showFrom: '2026-12-19T12:00:00Z' })
      ];
      assert.deepEqual(ids(visibleNotices(items, NOW, [])), [3, 4, 2]);
    });

    it('shows at most the given number', () => {
      const items: ISiteNotice[] = [notice(1, {}), notice(2, {}), notice(3, {}), notice(4, {})];
      assert.equal(visibleNotices(items, NOW, [], 2).length, 2);
    });

    it('hides notices the user closed, until they are edited', () => {
      const n: ISiteNotice = notice(1, { dismissible: true });
      assert.deepEqual(ids(visibleNotices([n], NOW, [dismissKey(n)])), []);
      const edited: ISiteNotice = { ...n, modified: '2026-12-20T09:00:00Z' };
      assert.deepEqual(ids(visibleNotices([edited], NOW, [dismissKey(n)])), [1]);
    });

    it('keeps Critical and non-dismissible notices even if a key was stored', () => {
      const critical: ISiteNotice = notice(1, { dismissible: true, type: 'Critical' });
      assert.deepEqual(ids(visibleNotices([critical], NOW, [dismissKey(critical)])), [1]);
    });

    it('leaves out inactive notices', () => {
      assert.deepEqual(ids(visibleNotices([notice(1, { showUntil: '2026-12-01T00:00:00Z' })], NOW, [])), []);
      assert.deepEqual(visibleNotices(undefined, NOW, undefined), []);
    });
  });

  describe('pruneDismissed', () => {
    it('keeps only keys of notices that still exist', () => {
      const n: ISiteNotice = notice(1, {});
      assert.deepEqual(pruneDismissed([dismissKey(n), '99:old'], [n]), [dismissKey(n)]);
    });
  });

  describe('SITE_NOTICES_LIST.fromItem', () => {
    it('maps a list item', () => {
      const n: ISiteNotice = SITE_NOTICES_LIST.fromItem({
        Id: 7, Title: 'Planned maintenance on Saturday 08:00-12:00', Modified: '2026-12-19T08:00:00Z',
        NspaNoticeType: 'Maintenance', NspaShowFrom: '2026-12-18T00:00:00Z', NspaShowUntil: null,
        NspaLink: { Url: '/SitePages/Maintenance.aspx', Description: 'Details' }, NspaDismissible: true
      }, undefined);
      assert.equal(n.type, 'Maintenance');
      assert.equal(n.linkText, 'Details');
      assert.isUndefined(n.showUntil);
      assert.isTrue(n.dismissible);
    });

    it('treats an unknown type as Information', () => {
      assert.equal(SITE_NOTICES_LIST.fromItem({ Id: 1, Title: 'x', NspaNoticeType: 'Other' }, undefined).type, 'Information');
    });
  });
});
