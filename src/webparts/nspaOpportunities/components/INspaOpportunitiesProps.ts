import { OpportunityService, DefaultView } from './OpportunityService';

export type OpportunitiesLayout = 'tracker' | 'cards';
export type OpportunityColumn = 'type' | 'owner' | 'closingDate' | 'status' | 'category';

export interface INspaOpportunitiesProps {
  service: OpportunityService;
  layout: OpportunitiesLayout;
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  /** Server-relative URL of the source list, used for "+ New" / "Export". */
  listUrl?: string;
  visibleColumns: OpportunityColumn[];
  defaultView: DefaultView;
  pageSize: number;
  accentColor?: string;
  brandFont: 'inter' | 'segoe';
  showFilterBar: boolean;
  showFiltersPane: boolean;
  showAudienceLabels: boolean;
  disclaimer?: string;
}
