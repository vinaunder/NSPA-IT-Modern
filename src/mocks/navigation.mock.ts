import { INavigationItem, NavigationArea } from '../models/navigation/NavigationLink';

const G: NavigationArea = 'Global navigation';

/**
 * Navigation from the Figma design (Intranet Home 9:113). Used as the fallback while
 * the Global Navigation list does not exist. URLs are placeholders until the farm URLs are known.
 */
export function navigationMock(): INavigationItem[] {
  return [
    { id: 1, title: 'Procurement', url: '/sites/procurement', area: G, order: 1 },
    { id: 2, title: 'Support Partnerships', url: '/sites/support-partnerships', area: G, order: 2 },
    { id: 3, title: 'CEPS', url: '/sites/ceps', area: G, order: 3 },
    { id: 4, title: 'NAMP', url: '/sites/namp', area: G, order: 4 },
    { id: 5, title: 'Departments', url: '#', area: G, order: 5 },
    { id: 6, title: 'Procurement Office', url: '/sites/procurement', area: G, parent: 'Departments', order: 6 },
    { id: 7, title: 'Corporate Communications', url: '/sites/communications', area: G, parent: 'Departments', order: 7 },
    { id: 8, title: 'Human Resources', url: '/sites/hr', area: G, parent: 'Departments', order: 8 },
    { id: 9, title: 'Finance', url: '/sites/finance', area: G, parent: 'Departments', order: 9 },
    { id: 10, title: 'Sitemap', url: '/SitePages/Sitemap.aspx', area: 'Footer', order: 10 },
    { id: 11, title: 'Terms of Use', url: '/SitePages/Terms-of-use.aspx', area: 'Footer', order: 11 },
    { id: 12, title: 'Accessibility', url: '/SitePages/Accessibility.aspx', area: 'Footer', order: 12 }
  ];
}
