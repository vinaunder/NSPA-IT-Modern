import { ISitePageInfo } from '../common/SpRestService';

/** The three services of NSPA / Template · Branch · 1440 (Service cards 59:719), as pages for the local workbench. */
export function servicePagesMock(): ISitePageInfo[] {
  return [
    {
      title: 'Sourcing requests',
      description: 'Find the requirements for submitting a new procurement request.',
      url: '/SitePages/Sourcing-requests.aspx'
    },
    {
      title: 'Supplier onboarding',
      description: 'Find registration steps and the documents suppliers need.',
      url: '/SitePages/Supplier-onboarding.aspx'
    },
    {
      title: 'Procurement tools',
      description: 'Find the portals used for notices, tenders and submissions.',
      url: '/SitePages/Procurement-tools.aspx'
    }
  ];
}

/** Link texts of the same cards (one per line, as typed in the property pane). */
export const SERVICE_LINK_TEXTS_MOCK: string = 'View sourcing guidance\nView onboarding steps\nExplore tools';
