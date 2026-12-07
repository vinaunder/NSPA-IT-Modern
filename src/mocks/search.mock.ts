import { ISearchOptions, ISearchPage, ISearchResult, modifiedSince, parseHighlights } from '../models/search/SearchResult';

function daysAgo(days: number): string {
  const d: Date = new Date();
  d.setDate(d.getDate() - days);
  return d.toISOString();
}

function result(n: number, title: string, typeLabel: string, summary: string, location: string[], modified: string): ISearchResult {
  return {
    key: `mock-${n}`, title, url: '#', typeLabel, kind: typeLabel === 'PAGE' || typeLabel === 'SITE' ? 'page' : 'doc',
    summary: parseHighlights(summary), location, modified
  };
}

/** Illustrative results: the first three are the Figma file's (NSPA / SharePoint Search Results 36:155). */
function allResults(): ISearchResult[] {
  return [
    result(1, 'Supplier onboarding guide.pdf', 'PDF', 'A step-by-step guide to registering a <c0>supplier</c0> profile and '
      + 'submitting the required documentation.', ['Procurement', 'Supplier guidance'], daysAgo(3)),
    result(2, 'Supplier registration checklist.docx', 'WORD', 'Use this checklist to prepare business records, points of '
      + 'contact and compliance declarations.', ['Procurement', 'Templates'], daysAgo(6)),
    result(3, 'Supplier onboarding hub', 'PAGE', 'Start here for registration, eligibility guidance, frequently asked '
      + 'questions and support contacts.', ['Intranet', 'Procurement & Operations'], daysAgo(11)),
    result(4, 'Supplier Industry Day presentation.pdf', 'PDF', 'Slides from the <c0>supplier</c0> Industry Day, including the '
      + 'procurement calendar.', ['Procurement', 'Events'], daysAgo(20)),
    result(5, 'Eligibility rules for suppliers.docx', 'WORD', 'Which companies can register and the nationality rules '
      + 'that apply <ddd/>', ['Procurement', 'Supplier guidance'], daysAgo(25)),
    result(6, 'Procurement & Operations', 'SITE', 'Team site of the procurement and operations directorate.',
      [], daysAgo(2)),
    result(7, 'Source file registration FAQ', 'PAGE', 'Answers to the most common questions about the NSPA source file.',
      ['Intranet', 'Procurement & Operations'], daysAgo(40)),
    result(8, 'Supplier code of conduct.pdf', 'PDF', 'Ethical standards expected from every <c0>supplier</c0> working with the Agency.',
      ['Procurement', 'Policies'], daysAgo(55)),
    result(9, 'Onboarding call agenda.docx', 'WORD', 'Agenda template for the first call with a newly registered company.',
      ['Procurement', 'Templates'], daysAgo(70)),
    result(10, 'Supplier support contacts', 'PAGE', 'Who to contact for registration, invoicing and eBid questions.',
      ['Intranet', 'Help'], daysAgo(90)),
    result(11, 'Small business participation.pdf', 'PDF', 'How small and medium-sized enterprises can take part in NSPA tenders.',
      ['Procurement', 'Supplier guidance'], daysAgo(120)),
    result(12, 'Supplier onboarding survey results.docx', 'WORD', 'Feedback from suppliers registered in the last year.',
      ['Procurement', 'Reports'], daysAgo(150))
  ];
}

const TYPES: { [option: string]: string[] } = { pdf: ['PDF'], word: ['WORD'], page: ['PAGE'] };
const SCOPES: { [scope: string]: string[] } = { files: ['PDF', 'WORD'], sites: ['SITE'], pages: ['PAGE'] };

/** Applies the tabs, refiners, sort and paging to the sample results (the text itself is not matched). */
export function mockSearch(o: ISearchOptions): ISearchPage {
  const since: Date = modifiedSince(o.modified, new Date());
  const matches: ISearchResult[] = allResults().filter((r: ISearchResult) =>
    (!SCOPES[o.scope] || SCOPES[o.scope].indexOf(r.typeLabel) >= 0)
    && (!TYPES[o.fileType] || TYPES[o.fileType].indexOf(r.typeLabel) >= 0)
    && (!since || new Date(r.modified) >= since));
  if (o.sort === 'newest') {
    matches.sort((a: ISearchResult, b: ISearchResult) => new Date(b.modified).getTime() - new Date(a.modified).getTime());
  }
  return { totalRows: matches.length, results: matches.slice(o.page * o.pageSize, (o.page + 1) * o.pageSize) };
}
