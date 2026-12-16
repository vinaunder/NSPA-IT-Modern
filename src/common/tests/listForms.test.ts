/// <reference types="mocha" />

import { assert } from 'chai';

import { IContentTypeInfo } from '../SpRestService';
import {
  IListFormContext, buildFormUrl, cleanUrl, displayFormUrl, editFormUrl, formUrlsFromContentTypes, newFormUrl
} from '../listForms';

/**
 * Unit tests of src/common/listForms.ts: which custom form a list uses (content types written by
 * NSPA Blazor Load) and the URL opened by the List Forms Command Set and the NSPA grids.
 * Run with "gulp test".
 */

const WEB: string = 'http://nspaluspsedev1/sites/NSPAModern';
const LIST_ID: string = '9ae3079e-8d46-4eb5-a128-41a7aae41d97';
const LIST_PARAM: string = 'ListId=9ae3079e-8d46-4eb5-a128-41a7aae41d97';
const SOURCE: string = 'http://nspaluspsedev1/sites/NSPAModern/Lists/jitrequests/AllItems.aspx';
const SOURCE_PARAM: string = 'Source=' + encodeURIComponent(SOURCE);

function ct(id: string, forms: { New?: string; Edit?: string; Display?: string }): IContentTypeInfo {
  return { Id: id, Name: id, NewFormUrl: forms.New || '', EditFormUrl: forms.Edit || '', DisplayFormUrl: forms.Display || '' };
}

const ITEM_CT: string = '0x0100DB7349EB884047A880470E1595262F84';
const FOLDER_CT: string = '0x0120008CF8D5748A3EBE408838C37401332EE7';

describe('listForms', () => {

  describe('cleanUrl', () => {
    it('returns an empty string for undefined, null and blanks', () => {
      assert.equal(cleanUrl(undefined), '');
      assert.equal(cleanUrl(null), '');
      assert.equal(cleanUrl('   '), '');
    });

    it('trims the value', () => {
      assert.equal(cleanUrl('  /sites/x/SitePages/New.aspx  '), '/sites/x/SitePages/New.aspx');
    });
  });

  describe('formUrlsFromContentTypes', () => {
    it('returns {} without content types', () => {
      assert.deepEqual(formUrlsFromContentTypes(undefined), {});
      assert.deepEqual(formUrlsFromContentTypes([]), {});
    });

    it('returns {} when no content type has a custom form', () => {
      assert.deepEqual(formUrlsFromContentTypes([ct(ITEM_CT, {}), ct(FOLDER_CT, {})]), {});
    });

    it('reads the three URLs of the item content type', () => {
      const urls = formUrlsFromContentTypes([ct(ITEM_CT, {
        New: '/sites/NSPAModern/SitePages/Jit-Request.aspx',
        Edit: '/sites/NSPAModern/SitePages/JIT-Edit.aspx',
        Display: '/sites/NSPAModern/SitePages/Jit-Display.aspx'
      })]);
      assert.equal(urls.newUrl, '/sites/NSPAModern/SitePages/Jit-Request.aspx');
      assert.equal(urls.editUrl, '/sites/NSPAModern/SitePages/JIT-Edit.aspx');
      assert.equal(urls.displayUrl, '/sites/NSPAModern/SitePages/Jit-Display.aspx');
    });

    it('ignores folder content types (0x0120…), even with URLs', () => {
      const urls = formUrlsFromContentTypes([
        ct(FOLDER_CT, { New: '/folder-new.aspx' }),
        ct(ITEM_CT, { New: '/item-new.aspx' })
      ]);
      assert.equal(urls.newUrl, '/item-new.aspx');
    });

    it('uses the first item content type that has a URL', () => {
      const urls = formUrlsFromContentTypes([
        ct('0x0100AAAA', {}),
        ct('0x0100BBBB', { Edit: '/b-edit.aspx' }),
        ct('0x0100CCCC', { Edit: '/c-edit.aspx' })
      ]);
      assert.equal(urls.editUrl, '/b-edit.aspx');
    });

    it('keeps the forms that are not set empty (partial configuration)', () => {
      const urls = formUrlsFromContentTypes([ct(ITEM_CT, { New: '/new.aspx' })]);
      assert.equal(urls.newUrl, '/new.aspx');
      assert.equal(urls.editUrl, '');
      assert.equal(urls.displayUrl, '');
    });

    it('treats blank URLs as not set and trims the others', () => {
      const urls = formUrlsFromContentTypes([
        ct('0x0100AAAA', { New: '   ' }),
        ct(ITEM_CT, { Display: '  /display.aspx ' })
      ]);
      assert.equal(urls.displayUrl, '/display.aspx');
      assert.equal(urls.newUrl, '');
    });
  });

  describe('buildFormUrl', () => {
    it('resolves a server-relative URL against the host of the web', () => {
      const url = buildFormUrl('/sites/NSPAModern/SitePages/JIT-Edit.aspx', WEB, LIST_ID, 5, SOURCE);
      assert.equal(url, `http://nspaluspsedev1/sites/NSPAModern/SitePages/JIT-Edit.aspx?${LIST_PARAM}&ItemId=5&${SOURCE_PARAM}`);
    });

    it('resolves a web-relative URL against the web', () => {
      const url = buildFormUrl('SitePages/Jit-Request.aspx', WEB, LIST_ID, undefined, SOURCE);
      assert.equal(url, `${WEB}/SitePages/Jit-Request.aspx?${LIST_PARAM}&${SOURCE_PARAM}`);
    });

    it('resolves a ~site/ URL against the web', () => {
      const url = buildFormUrl('~site/SitePages/Jit-Request.aspx', WEB, LIST_ID, undefined, SOURCE);
      assert.equal(url.indexOf(`${WEB}/SitePages/Jit-Request.aspx?`), 0);
    });

    it('keeps an absolute URL (external Blazor app) as it is', () => {
      const url = buildFormUrl('https://blazor-app/jit/edit', WEB, LIST_ID, 7, SOURCE);
      assert.equal(url.indexOf('https://blazor-app/jit/edit?ListId='), 0);
    });

    it('appends with & when the form URL already has a query string', () => {
      const url = buildFormUrl('/sites/NSPAModern/SitePages/Form.aspx?mode=edit', WEB, LIST_ID, 3, SOURCE);
      assert.equal(url, `http://nspaluspsedev1/sites/NSPAModern/SitePages/Form.aspx?mode=edit&${LIST_PARAM}&ItemId=3&${SOURCE_PARAM}`);
    });

    it('sends the list GUID as ListId, without braces', () => {
      const url = buildFormUrl('/x.aspx', WEB, LIST_ID, undefined, SOURCE);
      assert.isTrue(url.indexOf(`?${LIST_PARAM}&`) > 0);
    });

    it('removes the braces when the list id has them', () => {
      const url = buildFormUrl('/x.aspx', WEB, `{${LIST_ID}}`, undefined, SOURCE);
      assert.isTrue(url.indexOf(`?${LIST_PARAM}&`) > 0);
      assert.equal(url.indexOf('%7B'), -1);
    });

    it('sends the item as ItemId, never List or ID', () => {
      const url = buildFormUrl('/edit.aspx', WEB, LIST_ID, 9, SOURCE);
      assert.isTrue(url.indexOf('&ItemId=9&') > 0);
      assert.equal(url.indexOf('List='), -1);
      assert.equal(url.indexOf('&ID='), -1);
      assert.equal(url.indexOf('?ID='), -1);
    });

    it('adds no ItemId for the new form', () => {
      const url = buildFormUrl('/new.aspx', WEB, LIST_ID, undefined, SOURCE);
      assert.equal(url.indexOf('ItemId='), -1);
    });

    it('accepts the item id as a string', () => {
      assert.isTrue(buildFormUrl('/edit.aspx', WEB, LIST_ID, '12', SOURCE).indexOf('&ItemId=12&') > 0);
    });

    it('encodes the Source parameter', () => {
      const url = buildFormUrl('/edit.aspx', WEB, LIST_ID, 1, 'http://host/a b?x=1&y=2');
      assert.isTrue(url.indexOf('Source=http%3A%2F%2Fhost%2Fa%20b%3Fx%3D1%26y%3D2') > 0);
    });

    it('uses the current page as Source by default', () => {
      const url = buildFormUrl('/edit.aspx', WEB, LIST_ID, 1);
      assert.isTrue(url.indexOf('Source=' + encodeURIComponent(window.location.href)) > 0);
    });

    it('trims the form URL', () => {
      const url = buildFormUrl('  /edit.aspx  ', WEB, LIST_ID, 1, SOURCE);
      assert.equal(url.indexOf('http://nspaluspsedev1/edit.aspx?'), 0);
    });
  });

  describe('grid forms (newFormUrl / editFormUrl / displayFormUrl)', () => {
    const listUrl: string = '/sites/NSPAModern/Lists/jitrequests';
    const custom: IListFormContext = {
      isLibrary: false,
      listUrl,
      webUrl: WEB,
      listId: LIST_ID,
      formUrls: {
        newUrl: '/sites/NSPAModern/SitePages/Jit-Request.aspx',
        editUrl: '/sites/NSPAModern/SitePages/JIT-Edit.aspx',
        displayUrl: '/sites/NSPAModern/SitePages/Jit-Display.aspx'
      }
    };
    const native: IListFormContext = { isLibrary: false, listUrl, webUrl: WEB, listId: LIST_ID, formUrls: {} };

    it('New opens the custom new form with ListId, without ItemId', () => {
      assert.equal(newFormUrl(custom, SOURCE),
        `http://nspaluspsedev1/sites/NSPAModern/SitePages/Jit-Request.aspx?${LIST_PARAM}&${SOURCE_PARAM}`);
    });

    it('Edit opens the custom edit form with ListId and ItemId', () => {
      assert.equal(editFormUrl(42, custom, SOURCE),
        `http://nspaluspsedev1/sites/NSPAModern/SitePages/JIT-Edit.aspx?${LIST_PARAM}&ItemId=42&${SOURCE_PARAM}`);
    });

    it('Display opens the custom display form with ListId and ItemId', () => {
      assert.equal(displayFormUrl(42, custom, SOURCE),
        `http://nspaluspsedev1/sites/NSPAModern/SitePages/Jit-Display.aspx?${LIST_PARAM}&ItemId=42&${SOURCE_PARAM}`);
    });

    it('falls back to SharePoint forms (which need ID) when the list has no custom forms', () => {
      assert.equal(newFormUrl(native, SOURCE), `${listUrl}/NewForm.aspx?${SOURCE_PARAM}`);
      assert.equal(editFormUrl(42, native, SOURCE), `${listUrl}/EditForm.aspx?ID=42&${SOURCE_PARAM}`);
      assert.equal(displayFormUrl(42, native, SOURCE), `${listUrl}/DispForm.aspx?ID=42`);
    });

    it('falls back form by form (only New configured)', () => {
      const onlyNew: IListFormContext = { ...native, formUrls: { newUrl: '/sites/NSPAModern/SitePages/Jit-Request.aspx' } };
      assert.equal(newFormUrl(onlyNew, SOURCE).indexOf('http://nspaluspsedev1/sites/NSPAModern/SitePages/Jit-Request.aspx?'), 0);
      assert.equal(editFormUrl(42, onlyNew, SOURCE), `${listUrl}/EditForm.aspx?ID=42&${SOURCE_PARAM}`);
      assert.equal(displayFormUrl(42, onlyNew, SOURCE), `${listUrl}/DispForm.aspx?ID=42`);
    });

    it('treats blank custom URLs as not set', () => {
      const blank: IListFormContext = { ...native, formUrls: { newUrl: '  ', editUrl: '', displayUrl: undefined } };
      assert.equal(newFormUrl(blank, SOURCE), `${listUrl}/NewForm.aspx?${SOURCE_PARAM}`);
    });

    it('uses SharePoint forms before formUrls are loaded (undefined)', () => {
      const loading: IListFormContext = { isLibrary: false, listUrl, webUrl: WEB, listId: LIST_ID };
      assert.equal(displayFormUrl(1, loading), `${listUrl}/DispForm.aspx?ID=1`);
    });

    it('library properties use Forms/DispForm.aspx, or the custom display form', () => {
      const libUrl: string = '/sites/NSPAModern/Shared Documents';
      assert.equal(displayFormUrl(3, { isLibrary: true, listUrl: libUrl, formUrls: {} }), `${libUrl}/Forms/DispForm.aspx?ID=3`);
      const lib: IListFormContext = { isLibrary: true, listUrl: libUrl, webUrl: WEB, listId: LIST_ID,
        formUrls: { displayUrl: '/sites/NSPAModern/SitePages/Doc-Display.aspx' } };
      assert.equal(displayFormUrl(3, lib, SOURCE).indexOf('http://nspaluspsedev1/sites/NSPAModern/SitePages/Doc-Display.aspx?'), 0);
    });

    it('returns undefined without a list (sample data) and without custom forms', () => {
      const mock: IListFormContext = { isLibrary: false };
      assert.isUndefined(newFormUrl(mock, SOURCE));
      assert.isUndefined(editFormUrl(1, mock, SOURCE));
      assert.isUndefined(displayFormUrl(1, mock, SOURCE));
    });

    it('needs the web URL and list id to use a custom form', () => {
      const noWeb: IListFormContext = { ...custom, webUrl: undefined };
      assert.equal(newFormUrl(noWeb, SOURCE), `${listUrl}/NewForm.aspx?${SOURCE_PARAM}`);
      const noList: IListFormContext = { ...custom, listId: undefined };
      assert.equal(editFormUrl(1, noList, SOURCE), `${listUrl}/EditForm.aspx?ID=1&${SOURCE_PARAM}`);
    });
  });
});
