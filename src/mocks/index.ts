import { opportunitiesMock } from './opportunities.mock';
import { celebrationsMock } from './celebrations.mock';
import { documentsMock } from './documents.mock';
import { supplierStepsMock } from './supplierSteps.mock';
import { faqMock } from './faq.mock';
import { highlightsMock } from './highlights.mock';
import { kpisMock } from './kpis.mock';
import { locationsMock } from './locations.mock';
import { navigationMock } from './navigation.mock';
import { libraryDocumentsMock } from './libraryDocuments.mock';
import { issuesMock } from './issues.mock';
import { newsMock } from './news.mock';
import { eventsMock } from './events.mock';
import { quickLinksMock } from './quickLinks.mock';
import { heroMock } from './hero.mock';
import { discussionsMock, discussionRepliesMock } from './discussions.mock';
import { listItemsMock } from './listItems.mock';
import { tourStepsMock } from './tourSteps.mock';

/**
 * Mock data by list key (IListSchema.key). Used whenever a web part has no list
 * selected, so every component can be tested in the workbench without SharePoint lists.
 */
export const MOCKS: { [listKey: string]: () => any[] } = {
  opportunities: opportunitiesMock,
  celebrations: celebrationsMock,
  documents: documentsMock,
  supplierSteps: supplierStepsMock,
  faq: faqMock,
  highlights: highlightsMock,
  kpis: kpisMock,
  locations: locationsMock,
  navigation: navigationMock,
  libraryDocuments: libraryDocumentsMock,
  listItems: listItemsMock,
  tourSteps: tourStepsMock,
  issues: issuesMock,
  news: newsMock,
  newsPages: newsMock,
  events: eventsMock,
  quickLinks: quickLinksMock,
  hero: heroMock,
  discussions: discussionsMock,
  discussionReplies: discussionRepliesMock
};
