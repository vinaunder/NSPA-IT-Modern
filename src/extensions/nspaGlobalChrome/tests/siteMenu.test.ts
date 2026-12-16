/// <reference types="mocha" />

import { assert } from 'chai';

import { toMenuNodes, IMenuNode } from '../../../models/navigation/MenuNode';
import { menuWebUrl } from '../IGlobalChromeConfig';

/** Site menu of the NSPA Global Chrome (SharePoint global navigation). Run with "gulp test". */
describe('toMenuNodes', () => {
  it('maps two levels and keeps the order', () => {
    const nodes: IMenuNode[] = toMenuNodes([
      { Title: 'About Us', Url: '/SitePages/About.aspx', Children: [{ Title: 'NSPO', Url: '/SitePages/NSPO.aspx' }] },
      { Title: 'Join Us', Url: '/SitePages/Join.aspx', Children: [] }
    ]);
    assert.deepEqual(nodes, [
      { title: 'About Us', url: '/SitePages/About.aspx', children: [{ title: 'NSPO', url: '/SitePages/NSPO.aspx', children: [] }] },
      { title: 'Join Us', url: '/SitePages/Join.aspx', children: [] }
    ]);
  });

  it('maps the MenuState shape (SimpleUrl, Nodes) and drops hidden nodes', () => {
    const nodes: IMenuNode[] = toMenuNodes([
      { Title: 'Newsroom', SimpleUrl: '/SitePages/Newsroom.aspx', Nodes: [
        { Title: 'News', SimpleUrl: '/SitePages/News.aspx', Nodes: [] },
        { Title: 'Draft', SimpleUrl: '/SitePages/Draft.aspx', IsHidden: true, Nodes: [] }
      ] }
    ]);
    assert.deepEqual(nodes, [
      { title: 'Newsroom', url: '/SitePages/Newsroom.aspx', children: [{ title: 'News', url: '/SitePages/News.aspx', children: [] }] }
    ]);
  });

  it('heading-only nodes get no link; nodes without title are dropped', () => {
    const nodes: IMenuNode[] = toMenuNodes([
      { Title: 'Our Business', Url: 'http://linkless.header/', Children: { results: [{ Title: ' ', Url: '/x' }] } },
      { Title: 'Hash', Url: '#' }
    ]);
    assert.equal(nodes[0].url, '');
    assert.equal(nodes[0].children.length, 0);
    assert.equal(nodes[1].url, '');
  });
});

describe('menuWebUrl', () => {
  it('defaults to the root of the site collection', () => {
    assert.equal(menuWebUrl('', 'https://intranet', '/sites/NSPAModern'), 'https://intranet/sites/NSPAModern');
    assert.equal(menuWebUrl(undefined, 'https://intranet', '/'), 'https://intranet');
  });

  it('uses the configured site', () => {
    assert.equal(menuWebUrl('/sites/hub/', 'https://intranet', '/sites/a'), 'https://intranet/sites/hub');
    assert.equal(menuWebUrl('https://other/sites/hub', 'https://intranet', '/sites/a'), 'https://other/sites/hub');
  });
});
