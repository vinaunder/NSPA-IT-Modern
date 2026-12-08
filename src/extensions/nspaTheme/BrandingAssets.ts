/**
 * Classic master page and brand files that the NSPA Theme customizer uploads to the site collection's
 * master page gallery (_catalogs/masterpage/nspa), the same set scripts/Deploy-NspaMasterPage.ps1 deploys.
 * The sources stay in sharepoint/masterpage and src/assets/brand; the inline loaders (tools/webpack) embed
 * them as text / base64, bypassing the project's CSS loaders.
 */

/* tslint:disable:no-require-imports */
const MASTER_PAGE: string = require('!!../../../tools/webpack/text-loader!../../../sharepoint/masterpage/NspaMinimal.master');
const MASTER_CSS: string = require('!!../../../tools/webpack/text-loader!../../../sharepoint/masterpage/nspa-masterpage.css');
const NAVIGATION_JS: string = require('!!../../../tools/webpack/text-loader!../../../sharepoint/masterpage/nspa-navigation.js');
const LOGO_BASE64: string = require('!!../../../tools/webpack/base64-loader!../../assets/brand/nspa-logo.png');
/* tslint:enable:no-require-imports */

export const MASTER_PAGE_FILE: string = 'NspaMinimal.master';
export const LOGO_FILE: string = 'nspa-logo.png';

export interface IBrandingFile {
  name: string;
  content: Blob;
}

/** base64 → bytes (IE11 has atob and Uint8Array). */
function decodeBase64(base64: string): Uint8Array {
  const binary: string = atob(base64);
  const bytes: Uint8Array = new Uint8Array(binary.length);
  for (let i: number = 0; i < binary.length; i++) { bytes[i] = binary.charCodeAt(i); }
  return bytes;
}

/**
 * Files for one site collection, with {{SiteUrl}} replaced by its server-relative URL ('' for the root
 * site collection). The master page is uploaded last, once the files it references exist; .master and
 * .css get a UTF-8 BOM, as SharePoint expects for master pages.
 */
export function brandingFiles(siteServerRelativeUrl: string): IBrandingFile[] {
  const site: string = siteServerRelativeUrl.replace(/\/$/, '');
  const text: (value: string, type: string, bom: boolean) => Blob = (value: string, type: string, bom: boolean) =>
    new Blob([`${bom ? '﻿' : ''}${value.replace(/\{\{SiteUrl\}\}/g, site)}`], { type });
  return [
    { name: 'nspa-masterpage.css', content: text(MASTER_CSS, 'text/css', true) },
    { name: 'nspa-navigation.js', content: text(NAVIGATION_JS, 'application/javascript', false) },
    { name: LOGO_FILE, content: new Blob([decodeBase64(LOGO_BASE64)], { type: 'image/png' }) },
    { name: MASTER_PAGE_FILE, content: text(MASTER_PAGE, 'text/plain', true) }
  ];
}
