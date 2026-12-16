import { Log } from '@microsoft/sp-core-library';
import { ApplicationCustomizerContext } from '@microsoft/sp-application-base';
import { SPPermission } from '@microsoft/sp-page-context';

import { SpRestService } from './SpRestService';

const LOG_SOURCE: string = 'NspaSiteCustomizer';

/** Web feature of the package (config/package-solution.json) that activates the customizers where the app is added. */
export const NSPA_FEATURE_ID: string = '16c00b2e-c6dc-4992-9cb6-1656aa415add';

/** Marker added to the properties of the site collection copy (never set in elements.xml). */
export interface ISiteScopeProperties {
  siteScope?: boolean;
}

interface IRegistry { [componentId: string]: any; }

function registry(): IRegistry {
  const w: any = window as any;
  return w.__nspaCustomizers || (w.__nspaCustomizers = {});
}

/**
 * One instance per customizer and page: on the root web the customizer is registered twice (the web feature
 * of the app and the site collection copy), and subsites that still have the app added run it twice as well.
 * The first instance wins; the others render nothing.
 */
export function claimCustomizer(componentId: string, owner: any): boolean {
  const r: IRegistry = registry();
  if (r[componentId] && r[componentId] !== owner) { return false; }
  r[componentId] = owner;
  return true;
}

export function releaseCustomizer(componentId: string, owner: any): void {
  const r: IRegistry = registry();
  if (r[componentId] === owner) { delete r[componentId]; }
}

function storage(store: Storage, key: string, value?: string): string {
  try {
    if (value === undefined) { return store.getItem(key); }
    store.setItem(key, value);
  } catch (e) { /* private mode / storage disabled */ }
  return value;
}

/**
 * Spreads a customizer from the root web (where the app was added) to the whole site collection, so every
 * subsite, including the ones created later, gets it without adding the app there:
 *  - instance from the app's web feature (no siteScope): keeps a site collection registration with the same
 *    properties + siteScope: true (added, or updated when the package changes the properties);
 *  - site collection copy (siteScope: true): once per session, removes itself when the app's feature is no
 *    longer active on the root web (the app was removed).
 * Only on the root web and only for users who can manage it; everyone else costs nothing. Never throws.
 */
export function syncSiteCustomizer(context: ApplicationCustomizerContext, componentId: string, title: string,
  properties: ISiteScopeProperties): void {
  const web: any = context.pageContext.web;
  const site: any = context.pageContext.site;
  const isRootWeb: boolean = web.serverRelativeUrl.replace(/\/$/, '') === site.serverRelativeUrl.replace(/\/$/, '');
  if (!isRootWeb || !web.permissions || !web.permissions.hasPermission(SPPermission.manageWeb)) { return; }

  const rest: SpRestService = new SpRestService(context.spHttpClient, web.absoluteUrl);
  const p: ISiteScopeProperties = properties || {};
  const warn: (e: Error) => void = (e: Error) => {
    Log.warn(LOG_SOURCE, `${title}: site collection registration not updated: ${e.message}`);
    console.warn(`[NspaSiteCustomizer] ${title}: site collection registration not updated: ${e.message}`); // tslint:disable-line:no-console
  };

  if (p.siteScope === true) {
    const checkKey: string = `nspa-site-check:${site.id}:${componentId}`;
    if (storage(sessionStorage, checkKey) === '1') { return; }
    storage(sessionStorage, checkKey, '1');
    rest.isRootWebFeatureActive(NSPA_FEATURE_ID)
      .then((active: boolean) => active ? 0 : rest.removeSiteCustomizer(componentId))
      .then((removed: number) => {
        if (removed) { Log.info(LOG_SOURCE, `${title} removed from the site collection (the app is no longer added to the root site).`); }
      })
      .catch(warn);
    return;
  }

  const copy: any = {};
  Object.keys(p).forEach((key: string) => { copy[key] = (p as any)[key]; });
  copy.siteScope = true;
  const wanted: string = JSON.stringify(copy);
  const cacheKey: string = `nspa-site-ca:${site.id}:${componentId}`;
  if (storage(localStorage, cacheKey) === wanted) { return; }
  rest.ensureSiteCustomizer(componentId, title, wanted)
    .then((changed: boolean) => {
      storage(localStorage, cacheKey, wanted);
      if (changed) { Log.info(LOG_SOURCE, `${title} registered for the whole site collection.`); }
    })
    .catch(warn);
}
