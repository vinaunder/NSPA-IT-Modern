import * as React from 'react';
import { Checkbox } from 'office-ui-fabric-react/lib/Checkbox';
import * as strings from 'NspaCommonStrings';

import styles from './ListGrid.module.scss';
import { IGridField, IGridFilters } from '../../common/grid/GridService';
import { ActionButton } from '../ActionButton/ActionButton';

export interface IGridFiltersPaneProps {
  /** Choice / Boolean columns among the visible ones. */
  fields: IGridField[];
  filters: IGridFilters;
  /** Label of the keyword box ("Name contains" / "Title contains"). */
  keywordLabel: string;
  onApply: (filters: IGridFilters) => void;
}

export interface IGridFiltersPaneState {
  draft: IGridFilters;
}

let paneCount: number = 0;

/** Choices of a filter column: its CHOICE values, or Yes / No for Boolean ('1' / '0'). */
export function filterOptions(field: IGridField): Array<{ key: string; text: string }> {
  if (field.type === 'Boolean') {
    return [{ key: '1', text: strings.GridYes }, { key: '0', text: strings.GridNo }];
  }
  return (field.choices || []).map((c: string) => ({ key: c, text: c }));
}

/**
 * Figma: NSPA / Filters Pane (9:896), generic version: one group per Choice/Boolean column shown
 * in the grid plus a keyword box. Changes are staged and only queried on "Apply filters".
 */
export class GridFiltersPane extends React.Component<IGridFiltersPaneProps, IGridFiltersPaneState> {
  private _id: string = `nspa-grid-filters-${++paneCount}`;

  constructor(props: IGridFiltersPaneProps) {
    super(props);
    this.state = { draft: props.filters };
  }

  public componentWillReceiveProps(next: IGridFiltersPaneProps): void {
    if (next.filters !== this.props.filters) { this.setState({ draft: next.filters }); }
  }

  public render(): React.ReactElement<IGridFiltersPaneProps> {
    const d: IGridFilters = this.state.draft;
    return (
      <aside className={styles.filtersPane} aria-labelledby={`${this._id}-title`}>
        <div className={styles.paneTitleRow}>
          <h3 id={`${this._id}-title`} className={styles.paneTitle}>{strings.GridFilters}</h3>
          <button type='button' className={styles.textButton}
            onClick={() => this.setState({ draft: { values: {} } })}>{strings.GridClearAll}</button>
        </div>

        <div className={styles.paneGroup}>
          <label className={styles.paneLabel} htmlFor={`${this._id}-keyword`}>{this.props.keywordLabel}</label>
          <input id={`${this._id}-keyword`} className={styles.paneTextInput} type='text' value={d.keyword || ''}
            onChange={(e: React.FormEvent<HTMLInputElement>) => this._update({ ...d, keyword: e.currentTarget.value })}
            onKeyDown={(e: React.KeyboardEvent<HTMLInputElement>) => { if (e.keyCode === 13) { this.props.onApply(this.state.draft); } }} />
        </div>

        {this.props.fields.map((f: IGridField) => {
          const selected: string[] = d.values[f.name] || [];
          return (
            <fieldset key={f.name} className={styles.paneGroup}>
              <legend className={styles.paneLabel}>{f.title}</legend>
              <div className={styles.paneInput}>
                {filterOptions(f).map((o: { key: string; text: string }) =>
                  <Checkbox key={o.key} label={o.text} className={styles.inlineCheck} checked={selected.indexOf(o.key) >= 0}
                    onChange={(e: any, checked: boolean) => this._toggle(f.name, o.key, checked)} />)}
              </div>
            </fieldset>
          );
        })}

        <ActionButton size='small' variant='subtle' onClick={() => this.props.onApply(this.state.draft)}>
          {strings.GridApplyFilters}
        </ActionButton>
      </aside>
    );
  }

  private _toggle(field: string, value: string, checked: boolean): void {
    const d: IGridFilters = this.state.draft;
    const rest: string[] = (d.values[field] || []).filter((v: string) => v !== value);
    const values: { [field: string]: string[] } = { ...d.values };
    values[field] = checked ? rest.concat([value]) : rest;
    this._update({ ...d, values });
  }

  private _update(draft: IGridFilters): void {
    this.setState({ draft });
  }
}
