import { ISitePageInfo } from '../common/SpRestService';

/** Pages of NSPA / Template · Branch · 1440 (Branch navigation 59:776), used in the local workbench. */
export function branchPagesMock(): ISitePageInfo[] {
  return [
    { title: 'Overview', url: '/SitePages/Home.aspx', description: '' },
    { title: 'Services and tools', url: '/SitePages/Services-and-tools.aspx', description: '' },
    { title: 'Documents and guidance', url: '/SitePages/Documents-and-guidance.aspx', description: '' },
    { title: 'Contact the branch', url: '/SitePages/Contact-the-branch.aspx', description: '' }
  ];
}
