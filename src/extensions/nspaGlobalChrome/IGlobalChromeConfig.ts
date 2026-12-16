import { INavLink, NAVIGATION_LIST, toNavLinks } from '../../models/navigation/NavigationLink';
import { navigationMock } from '../../mocks/navigation.mock';

export { INavLink };

export interface IAdvisoryConfig {
  enabled: boolean;
  /** Bold label before the message (desktop only), e.g. "Governance notice". */
  label?: string;
  message: string;
  linkText: string;
  /** Shorter link text for mobile, e.g. "Read". */
  mobileLinkText?: string;
  url: string;
}

/** Search box of the top band (Figma: Search Box 9:206 of the institutional header). */
export interface ISearchConfig {
  enabled: boolean;
  /** Placeholder, e.g. "Search the intranet". */
  placeholder?: string;
  /**
   * Page that shows the results, e.g. a page with the NSPA Search results web part
   * ("/sites/search/SitePages/Results.aspx"). The text is sent as ?k=. Empty: SharePoint's own
   * results page of the current site collection (/_layouts/15/osssearchresults.aspx).
   */
  resultsUrl?: string;
}

/**
 * Site menu under the header (Figma Mega menu 9:317): the SharePoint global navigation of the root site of
 * the site collection (Site settings > Navigation > Global Navigation, structural or managed), so every
 * subsite shows the same menu.
 */
export interface IMenuConfig {
  enabled: boolean;
  /**
   * Other site whose global navigation is shown (server-relative or absolute), e.g. "/sites/NSPAModern".
   * Empty (default): the root site of the current site collection.
   */
  webUrl?: string;
}

/** Site notices at the top of every page (NSPA Site Notices list, src/models/notices). */
export interface INoticesConfig {
  enabled: boolean;
  /** Web-relative URL of the list, in the same site as the Global Navigation list. Default: "Lists/NspaSiteNotices". */
  listUrl?: string;
  /** Most notices shown at once (most severe first). Default 3. */
  max?: number;
}

export interface IFooterConfig {
  organisation: string;
  location: string;
  office: string;
  links: INavLink[];
  note?: string;
}

/**
 * Shape of ClientSideComponentProperties for the Application Customizer.
 * Every key is optional: missing values fall back to DEFAULT_CONFIG.
 */
export interface IGlobalChromeConfig {
  /**
   * Server-relative URL of the site that holds the Global Navigation list.
   * Default (empty): the root of the current site collection, then the root site of the farm ("/").
   */
  navigationWebUrl?: string;
  /** Web-relative URL of the list. Default: "Lists/GlobalNavigation". */
  navigationListUrl?: string;
  networkLabel?: string;
  homeUrl?: string;
  links?: INavLink[];
  advisory?: IAdvisoryConfig;
  search?: ISearchConfig;
  menu?: IMenuConfig;
  notices?: INoticesConfig;
  footer?: IFooterConfig;
}

/** Defaults taken from the Figma design (Intranet Home 9:113). Replace URLs per farm. */
export const DEFAULT_CONFIG: IGlobalChromeConfig = {
  networkLabel: 'NSPA NETWORK',
  homeUrl: '/',
  // '' = look in the root of the current site collection, then in "/" (navigationWebUrls)
  navigationWebUrl: '',
  navigationListUrl: NAVIGATION_LIST.url,
  // Fallback while the Global Navigation list does not exist (src/mocks/navigation.mock.ts)
  links: toNavLinks(navigationMock(), 'Global navigation'),
  advisory: {
    enabled: true,
    label: 'Governance notice',
    message: 'Integrity & Gift Policy Reminder',
    linkText: 'View policy',
    mobileLinkText: 'Read',
    url: '/sites/governance/SitePages/Integrity-and-gift-policy.aspx'
  },
  search: {
    enabled: true,
    placeholder: 'Search the intranet',
    resultsUrl: ''
  },
  menu: {
    enabled: true,
    webUrl: ''
  },
  notices: {
    enabled: true,
    listUrl: 'Lists/NspaSiteNotices',
    max: 3
  },
  footer: {
    organisation: 'NATO Support and Procurement Agency',
    location: 'Capellen, Luxembourg',
    office: 'Corporate Communications Office',
    links: toNavLinks(navigationMock(), 'Footer'),
    note: 'Design reference · not a live portal'
  }
};

/**
 * Sites where the Global Navigation list is looked for, in order: the configured one only, or else the root of
 * the current site collection and then the root site of the farm (once if they are the same).
 */
export function navigationWebUrls(configured: string, siteCollectionUrl: string): string[] {
  const clean: (url: string) => string = (url: string) => {
    const value: string = (url || '').trim().replace(/\/+$/, '');
    return value ? (value.charAt(0) === '/' ? value : '/' + value) : '/';
  };
  if ((configured || '').trim()) { return [clean(configured)]; }
  const site: string = clean(siteCollectionUrl);
  return site === '/' ? ['/'] : [site, '/'];
}

export function mergeConfig(props: IGlobalChromeConfig): IGlobalChromeConfig {
  const p: IGlobalChromeConfig = props || {};
  return {
    navigationWebUrl: p.navigationWebUrl || DEFAULT_CONFIG.navigationWebUrl,
    navigationListUrl: p.navigationListUrl || DEFAULT_CONFIG.navigationListUrl,
    networkLabel: p.networkLabel || DEFAULT_CONFIG.networkLabel,
    homeUrl: p.homeUrl || DEFAULT_CONFIG.homeUrl,
    links: p.links && p.links.length ? p.links : DEFAULT_CONFIG.links,
    advisory: p.advisory || DEFAULT_CONFIG.advisory,
    // Keys left out keep their default (e.g. only resultsUrl configured)
    search: { ...DEFAULT_CONFIG.search, ...(p.search || {}) },
    menu: { ...DEFAULT_CONFIG.menu, ...(p.menu || {}) },
    notices: { ...DEFAULT_CONFIG.notices, ...(p.notices || {}) },
    footer: p.footer || DEFAULT_CONFIG.footer
  };
}

/**
 * URL that runs a search: the configured results page, or SharePoint's results page of the site collection,
 * with the text as ?k= (the parameter SharePoint and the NSPA Search results web part read).
 */
export function searchResultsUrl(query: string, resultsUrl: string, siteCollectionUrl: string): string {
  const site: string = (siteCollectionUrl || '').replace(/\/+$/, '');
  const page: string = (resultsUrl || '').trim() || `${site}/_layouts/15/osssearchresults.aspx`;
  const base: string = page.split('#')[0];
  return `${base}${base.indexOf('?') >= 0 ? '&' : '?'}k=${encodeURIComponent(query.trim())}`;
}

/** Absolute URL of the site whose global navigation feeds the menu: the configured one, or the site collection root. */
export function menuWebUrl(configured: string, origin: string, siteCollectionUrl: string): string {
  const value: string = (configured || '').trim() || siteCollectionUrl || '/';
  const url: string = /^https?:\/\//i.test(value) ? value : origin + (value.charAt(0) === '/' ? value : '/' + value);
  return url.replace(/\/+$/, '');
}
