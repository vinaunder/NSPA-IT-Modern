import { OpportunityService, DefaultView } from './OpportunityService';
import { GridService } from '../../../common/grid/GridService';

export type OpportunitiesLayout = 'tracker' | 'cards';

export interface INspaOpportunitiesProps {
  service: OpportunityService;
  /** Columns of the list (resolves the picked internal names to their type and title). */
  columns: GridService;
  layout: OpportunitiesLayout;
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  /** Server-relative URL of the source list, used for "+ New" / "Export". */
  listUrl?: string;
  /** Internal names of the tracker columns, in display order (property pane "Visible columns"). */
  viewFields: string[];
  defaultView: DefaultView;
  pageSize: number;
  accentColor?: string;
  brandFont: 'inter' | 'segoe';
  showFilterBar: boolean;
  showFiltersPane: boolean;
  showAudienceLabels: boolean;
  disclaimer?: string;
}
