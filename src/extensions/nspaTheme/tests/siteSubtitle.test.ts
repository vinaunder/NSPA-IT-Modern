/// <reference types="mocha" />

import { assert } from 'chai';

import { DEFAULT_SITE_SUBTITLE, cssString, siteSubtitleText } from '../siteSubtitle';

/** Unit tests of the line under the site title (site description). Run with "gulp test". */
describe('siteSubtitle', () => {

  describe('siteSubtitleText', () => {
    it('uses the site description', () => {
      assert.equal(siteSubtitleText('Procurement Directorate', undefined), 'Procurement Directorate');
    });

    it('falls back to the agency name without a description', () => {
      assert.equal(siteSubtitleText('', undefined), DEFAULT_SITE_SUBTITLE);
      assert.equal(siteSubtitleText(undefined, undefined), DEFAULT_SITE_SUBTITLE);
      assert.equal(siteSubtitleText('   ', undefined), DEFAULT_SITE_SUBTITLE);
    });

    it('uses the siteSubtitle property as fallback when set', () => {
      assert.equal(siteSubtitleText('', 'NSPA Intranet'), 'NSPA Intranet');
    });

    it('shows no line when the fallback is an empty string', () => {
      assert.equal(siteSubtitleText('', ''), '');
    });

    it('prefers the description over the fallback', () => {
      assert.equal(siteSubtitleText('Logistics', 'NSPA Intranet'), 'Logistics');
    });

    it('keeps a single line: line breaks and repeated spaces become one space', () => {
      assert.equal(siteSubtitleText('  Support\r\nand   Procurement \n', undefined), 'Support and Procurement');
    });
  });

  describe('cssString', () => {
    it('quotes the text', () => {
      assert.equal(cssString('NATO Support and Procurement Agency'), '"NATO Support and Procurement Agency"');
    });

    it('escapes double quotes and backslashes', () => {
      assert.equal(cssString('The "JIT" team \\ NSPA'), '"The \\"JIT\\" team \\\\ NSPA"');
    });

    it('returns an empty CSS string for an empty text', () => {
      assert.equal(cssString(''), '""');
    });
  });
});
