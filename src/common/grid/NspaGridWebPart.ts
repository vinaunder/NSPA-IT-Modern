import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  IPropertyPaneField, IPropertyPaneDropdownOption, PropertyPaneDropdown, PropertyPaneLabel, PropertyPaneSlider, PropertyPaneToggle
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaCommonStrings';

import { NspaListWebPart, IListWebPartProps } from '../NspaListWebPart';
import { GridService, IGridField, IGridFilters, IGridMock, isSortable } from './GridService';
import { ColumnPicker } from './ColumnPicker';
import { ListGrid, IListGridProps } from '../../components/ListGrid/ListGrid';

/** Properties shared by every grid web part. */
export interface IGridWebPartProps extends IListWebPartProps {
  /** Internal names of the visible columns, in display order. Empty = the web part's defaults. */
  viewFields: string[];
  /** Internal name of the sort column. Empty = Modified, newest first. */
  sortField: string;
  sortDesc: boolean;
  /** Items per page. */
  count: number;
  showFilterBar: boolean;
  showFiltersPane: boolean;
  /** "+ New" / "Upload" / "Edit in grid view". */
  showActions: boolean;
}

/**
 * Base for web parts that show a list or library in the NSPA grid (PnP ListView + FilterBar +
 * Pagination, Figma 9:1032). Once a list is picked, the property pane loads its columns so the
 * editor chooses which ones the grid shows (the view fields), their order and the sort.
 * The model (schema) is still used by the "create list" setup and the sample data.
 */
export abstract class NspaGridWebPart<P extends IGridWebPartProps, T> extends NspaListWebPart<P, T> {
  protected gridService: GridService;
  protected columnPicker: ColumnPicker;

  /** Library (Upload, file links) or list (New form, display form links). */
  protected abstract get isLibrary(): boolean;

  /** Columns shown before the editor picks any (those missing in the list are skipped). */
  protected abstract get defaultViewFields(): string[];

  /** Columns and rows shown without a list. */
  protected abstract gridMock(): IGridMock;

  /** Heading above the grid. */
  protected renderHeading(): React.ReactNode { return undefined; }

  /** Filters applied when the grid opens, built from the resolved columns. */
  protected initialFilters(fields: IGridField[]): IGridFilters { return undefined; }

  /** Changes when a setting used by initialFilters changes (the grid then reopens). */
  protected get initialFiltersKey(): string { return ''; }

  protected onInit(): Promise<void> {
    this.columnPicker = new ColumnPicker({
      properties: this.properties,
      defaultViewFields: this.defaultViewFields,
      refreshPane: () => this.context.propertyPane.refresh()
    });
    return super.onInit();
  }

  protected refreshRepository(): void {
    super.refreshRepository();
    // A new service means a new list: the grid and the column picker reload
    if (!this.gridService || this.gridService.listId !== this.properties.listId) {
      this.gridService = new GridService(this.rest, this.properties.listId, this.isLibrary, this.gridMock());
    }
  }

  protected renderContent(): void {
    const p: P = this.properties;
    const element: React.ReactElement<IListGridProps> = React.createElement(ListGrid, {
      service: this.gridService,
      viewFields: p.viewFields || [],
      defaultViewFields: this.defaultViewFields,
      sort: p.sortField ? { field: p.sortField, descending: !!p.sortDesc } : undefined,
      pageSize: p.count || 10,
      showFilterBar: p.showFilterBar !== false,
      showFiltersPane: !!p.showFiltersPane,
      showCommands: p.showActions !== false,
      canAdd: this.canAddItems(),
      initialFilters: (fields: IGridField[]) => this.initialFilters(fields),
      initialFiltersKey: this.initialFiltersKey,
      heading: this.renderHeading(),
      webUrl: this.context.pageContext.web.absoluteUrl
    });
    ReactDom.render(element, this.domElement);
  }

  protected onPropertyPaneConfigurationStart(): void {
    this.columnPicker.load(this.gridService);
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'listId' && oldValue !== newValue) {
      // Columns of the previous list mean nothing in the new one
      this.properties.viewFields = [];
      this.properties.sortField = '';
      this.columnPicker.load(this.gridService);
    }
    this.columnPicker.onFieldChanged(propertyPath);
  }

  /** Data source group: list picker, visible columns + order, sort, page size. */
  protected gridSourceFields(listLabel: string): IPropertyPaneField<any>[] {
    const fields: IPropertyPaneField<any>[] = this.listSourceFields(listLabel, true).concat(this.columnPicker.fields());
    const columns: IGridField[] = this.columnPicker.columns;
    if (columns) {
      const sortOptions: IPropertyPaneDropdownOption[] = [{ key: '', text: strings.GridSortDefault }].concat(
        columns.filter(isSortable).map((c: IGridField) => ({ key: c.name, text: c.title })));
      fields.push(
        PropertyPaneDropdown('sortField', { label: strings.GridSortLabel, options: sortOptions }),
        PropertyPaneToggle('sortDesc', { label: strings.GridSortDescLabel, disabled: !this.properties.sortField })
      );
    }
    fields.push(
      PropertyPaneSlider('count', { label: strings.GridPageSizeLabel, min: 5, max: 50, step: 5 }),
      PropertyPaneLabel('gridIndexHint', { text: strings.GridIndexHint })
    );
    return fields;
  }

  /** Display group: filter bar, filters pane, commands. */
  protected gridDisplayFields(): IPropertyPaneField<any>[] {
    return [
      PropertyPaneToggle('showFilterBar', { label: strings.GridShowFilterBar }),
      PropertyPaneToggle('showFiltersPane', { label: strings.GridShowFiltersPane }),
      PropertyPaneToggle('showActions', { label: strings.GridShowCommands })
    ];
  }
}
