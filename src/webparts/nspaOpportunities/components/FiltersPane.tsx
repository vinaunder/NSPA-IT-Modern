import * as React from 'react';
import { Checkbox } from 'office-ui-fabric-react/lib/Checkbox';
import { Dropdown, IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import styles from './NspaOpportunities.module.scss';
import { IOpportunityFilters } from './OpportunityService';
import { OpportunityType, OpportunityStatus } from '../../../models/opportunities/Opportunity';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import * as strings from 'NspaOpportunitiesWebPartStrings';

export interface IFiltersPaneProps {
  filters: IOpportunityFilters;
  onApply: (filters: IOpportunityFilters) => void;
}

export interface IFiltersPaneState {
  draft: IOpportunityFilters;
}

const TYPES: OpportunityType[] = ['RFP', 'FBO', 'NPO'];
const STATUSES: OpportunityStatus[] = ['Active', 'Pending', 'Closed', 'Overdue'];

function toggle<T>(list: T[], value: T, checked: boolean): T[] {
  const rest: T[] = list.filter((v: T) => v !== value);
  return checked ? rest.concat([value]) : rest;
}

/**
 * Figma: NSPA / Filters Pane (9:896). Changes are staged in a draft and only
 * queried on "Apply filters" so each change does not hit the list.
 */
export class FiltersPane extends React.Component<IFiltersPaneProps, IFiltersPaneState> {
  constructor(props: IFiltersPaneProps) {
    super(props);
    this.state = { draft: props.filters };
  }

  public componentWillReceiveProps(next: IFiltersPaneProps): void {
    if (next.filters !== this.props.filters) {
      this.setState({ draft: next.filters });
    }
  }

  public render(): React.ReactElement<IFiltersPaneProps> {
    const d: IOpportunityFilters = this.state.draft;
    const closingOptions: IDropdownOption[] = [
      { key: 0, text: strings.AnyDate },
      { key: 7, text: strings.Next7Days },
      { key: 30, text: strings.Next30Days },
      { key: 90, text: strings.Next90Days }
    ];
    return (
      <aside className={styles.filtersPane} aria-labelledby='nspa-filters-title'>
        <div className={styles.paneTitleRow}>
          <h3 id='nspa-filters-title' className={styles.paneTitle}>{strings.Filters}</h3>
          <button type='button' className={styles.textButton}
            onClick={() => this.setState({ draft: { types: [], statuses: [] } })}>{strings.ClearAll}</button>
        </div>

        <fieldset className={styles.paneGroup}>
          <legend className={styles.paneLabel}>{strings.Type}</legend>
          <div className={styles.paneInput}>
            {TYPES.map((t: OpportunityType) =>
              <Checkbox key={t} label={t} className={styles.inlineCheck} checked={d.types.indexOf(t) >= 0}
                onChange={(e: any, checked: boolean) => this._update({ types: toggle(d.types, t, checked) })} />)}
          </div>
        </fieldset>

        <div className={styles.paneGroup}>
          <Dropdown label={strings.ClosingDate} className={styles.paneDropdown}
            options={closingOptions} selectedKey={d.closingWithinDays || 0}
            onChanged={(o: IDropdownOption) => this._update({ closingWithinDays: (o.key as number) || undefined })} />
        </div>

        <fieldset className={styles.paneGroup}>
          <legend className={styles.paneLabel}>{strings.Status}</legend>
          <div className={styles.paneInput}>
            {STATUSES.map((s: OpportunityStatus) =>
              <Checkbox key={s} label={s} className={styles.inlineCheck} checked={d.statuses.indexOf(s) >= 0}
                onChange={(e: any, checked: boolean) => this._update({ statuses: toggle(d.statuses, s, checked) })} />)}
          </div>
        </fieldset>

        <div className={styles.paneGroup}>
          <label className={styles.paneLabel} htmlFor='nspa-filter-category'>{strings.Category}</label>
          <input id='nspa-filter-category' className={styles.paneTextInput} type='text'
            value={d.category || ''} placeholder={strings.CategoryPlaceholder}
            onChange={(e: React.FormEvent<HTMLInputElement>) => this._update({ category: e.currentTarget.value })} />
        </div>

        <ActionButton size='small' variant='subtle' onClick={() => this.props.onApply(this.state.draft)}>
          {strings.ApplyFilters}
        </ActionButton>
      </aside>
    );
  }

  private _update(change: Partial<IOpportunityFilters>): void {
    const draft: IOpportunityFilters = { ...this.state.draft, ...change } as IOpportunityFilters;
    this.setState({ draft });
  }
}
