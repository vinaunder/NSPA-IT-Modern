import { IMenuNode } from '../models/navigation/MenuNode';

function node(title: string, url: string, children?: IMenuNode[]): IMenuNode {
  return { title, url, children: children || [] };
}

/**
 * Site menu from the Figma design (Mega menu · expanded 9:257). Shown in the local workbench, where there is
 * no SharePoint global navigation. URLs are placeholders.
 */
export function topNavigationMock(): IMenuNode[] {
  return [
    node('About Us', '/SitePages/About-us.aspx', [
      node('NSPO', '/SitePages/NSPO.aspx'),
      node('NSPA', '/SitePages/NSPA.aspx'),
      node('Acquisition', '/SitePages/Acquisition.aspx'),
      node('Life Cycle Management', '/SitePages/Life-cycle-management.aspx'),
      node('Support to Operations', '/SitePages/Support-to-operations.aspx'),
      node('CEPS', '/sites/ceps'),
      node('NAMP', '/sites/namp')
    ]),
    node('Our Business', '', [
      node('Catalogue of Capabilities', '/SitePages/Catalogue-of-capabilities.aspx'),
      node('Procurement', '/sites/procurement'),
      node('ePortal', '/SitePages/ePortal.aspx'),
      node('Support Partnerships', '/sites/support-partnerships')
    ]),
    node('Opportunities', '/sites/procurement/SitePages/Opportunities.aspx', [
      node('FBO', '/sites/procurement/SitePages/Opportunities.aspx?type=FBO'),
      node('NPO', '/sites/procurement/SitePages/Opportunities.aspx?type=NPO'),
      node('RFP', '/sites/procurement/SitePages/Opportunities.aspx?type=RFP'),
      node('Vendor Registration / Source File', '/SitePages/Vendor-registration.aspx')
    ]),
    node('Newsroom', '/SitePages/Newsroom.aspx', [
      node('News', '/SitePages/News.aspx'),
      node('Publications', '/SitePages/Publications.aspx'),
      node('Events', '/SitePages/Events.aspx')
    ]),
    node('Join Us', '/SitePages/Join-us.aspx', [
      node('Vacancies', '/SitePages/Vacancies.aspx'),
      node('Recruitment', '/SitePages/Recruitment.aspx')
    ])
  ];
}
