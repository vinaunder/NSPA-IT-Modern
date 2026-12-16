/// <reference types="mocha" />

import { assert } from 'chai';

import { searchResultsUrl } from '../IGlobalChromeConfig';

/** Where the search box of the NSPA Global Chrome sends the search. Run with "gulp test". */
describe('searchResultsUrl', () => {
  it('without a results page: SharePoint results page of the site collection', () => {
    assert.equal(searchResultsUrl('travel policy', '', '/sites/NSPAModern'),
      '/sites/NSPAModern/_layouts/15/osssearchresults.aspx?k=travel%20policy');
    assert.equal(searchResultsUrl('x', undefined, '/'), '/_layouts/15/osssearchresults.aspx?k=x');
  });

  it('uses the configured results page', () => {
    assert.equal(searchResultsUrl('tenders', '/sites/search/SitePages/Results.aspx', '/sites/NSPAModern'),
      '/sites/search/SitePages/Results.aspx?k=tenders');
  });

  it('keeps the query string of the results page and drops its hash', () => {
    assert.equal(searchResultsUrl('a&b', 'https://intranet/SitePages/Results.aspx?tab=docs#top', '/'),
      'https://intranet/SitePages/Results.aspx?tab=docs&k=a%26b');
  });

  it('trims the text', () => {
    assert.equal(searchResultsUrl('  bid  ', '/r.aspx', '/'), '/r.aspx?k=bid');
  });
});
