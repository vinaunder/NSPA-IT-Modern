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
  /** Server-relative URL of the site that holds the Global Navigation list. Default: "/". */
  navigationWebUrl?: string;
  /** Web-relative URL of the list. Default: "Lists/GlobalNavigation". */
  navigationListUrl?: string;
  networkLabel?: string;
  homeUrl?: string;
  links?: INavLink[];
  advisory?: IAdvisoryConfig;
  footer?: IFooterConfig;
}

/** Defaults taken from the Figma design (Intranet Home 9:113). Replace URLs per farm. */
export const DEFAULT_CONFIG: IGlobalChromeConfig = {
  networkLabel: 'NSPA NETWORK',
  homeUrl: '/',
  navigationWebUrl: '/',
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
  footer: {
    organisation: 'NATO Support and Procurement Agency',
    location: 'Capellen, Luxembourg',
    office: 'Corporate Communications Office',
    links: toNavLinks(navigationMock(), 'Footer'),
    note: 'Design reference · not a live portal'
  }
};

export function mergeConfig(props: IGlobalChromeConfig): IGlobalChromeConfig {
  const p: IGlobalChromeConfig = props || {};
  return {
    navigationWebUrl: p.navigationWebUrl || DEFAULT_CONFIG.navigationWebUrl,
    navigationListUrl: p.navigationListUrl || DEFAULT_CONFIG.navigationListUrl,
    networkLabel: p.networkLabel || DEFAULT_CONFIG.networkLabel,
    homeUrl: p.homeUrl || DEFAULT_CONFIG.homeUrl,
    links: p.links && p.links.length ? p.links : DEFAULT_CONFIG.links,
    advisory: p.advisory || DEFAULT_CONFIG.advisory,
    footer: p.footer || DEFAULT_CONFIG.footer
  };
}
