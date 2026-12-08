import * as React from 'react';
import { IPropertyPaneField, PropertyPaneLabel } from '@microsoft/sp-webpart-base';
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { PropertyFieldOrder } from '@pnp/spfx-property-controls/lib/PropertyFieldOrder';
import * as strings from 'NspaCommonStrings';

import { GridService, IGridField } from './GridService';

/** What the picker needs from its web part. */
export interface IColumnPickerHost {
  /** Web part properties; the picked internal names are stored in `viewFields`. */
  properties: { viewFields?: string[] };
  /** Columns shown before the editor picks any. */
  defaultViewFields: string[];
  /** Re-renders the property pane (this.context.propertyPane.refresh). */
  refreshPane: () => void;
}

/**
 * "Visible columns" + "Column order" for the property pane (the Figma PropertyFieldColumnPicker, 9:1378):
 * reads the columns of the selected list once per list and offers them in PnP PropertyFieldMultiSelect,
 * with PnP PropertyFieldOrder to reorder the picked ones. Used by every grid web part.
 */
export class ColumnPicker {
  private _columns: IGridField[];
  private _service: GridService;
  private _error: boolean;

  constructor(private _host: IColumnPickerHost) { }

  /** Columns of the current list (undefined while loading). */
  public get columns(): IGridField[] { return this._columns; }

  /** Loads the columns of the service's list (no-op when already loaded for it). */
  public load(service: GridService): void {
    if (!service || this._service === service) { return; }
    this._service = service;
    this._columns = undefined;
    this._error = false;
    service.getAvailableFields()
      .then((columns: IGridField[]) => {
        if (this._service !== service) { return; }
        this._columns = columns;
        // Show the defaults as picked, so the multi-select matches what the grid shows
        const p: { viewFields?: string[] } = this._host.properties;
        if (!p.viewFields || !p.viewFields.length) {
          p.viewFields = service.pickFields(columns, [], this._host.defaultViewFields).map((c: IGridField) => c.name);
        }
        this._host.refreshPane();
      })
      .catch(() => {
        if (this._service !== service) { return; }
        this._error = true;
        this._host.refreshPane();
      });
  }

  /** Call from onPropertyPaneFieldChanged: keeps the pickers in step with the stored value. */
  public onFieldChanged(propertyPath: string): void {
    // The multi-select and the order control read the current value when the pane is built
    if (propertyPath === 'viewFields') { this._host.refreshPane(); }
  }

  public fields(): IPropertyPaneField<any>[] {
    const columns: IGridField[] = this._columns;
    if (!columns) {
      return [PropertyPaneLabel('gridColumnsState', { text: this._error ? strings.GridColumnsError : strings.GridColumnsLoading })];
    }
    const viewFields: string[] = this._host.properties.viewFields || [];
    const titleOf: (name: string) => string = (name: string) => {
      const column: IGridField = columns.filter((c: IGridField) => c.name === name)[0];
      return column ? column.title : name;
    };
    const fields: IPropertyPaneField<any>[] = [
      PropertyFieldMultiSelect('viewFields', {
        key: 'viewFields',
        label: strings.GridColumnsLabel,
        options: columns.map((c: IGridField) => ({ key: c.name, text: `${c.title} (${c.name})` })),
        selectedKeys: viewFields
      }),
      PropertyPaneLabel('viewFieldsHelp', { text: strings.GridColumnsHelp })
    ];
    if (viewFields.length > 1) {
      fields.push(PropertyFieldOrder('viewFields', {
        key: 'viewFieldsOrder',
        label: strings.GridColumnOrderLabel,
        items: viewFields.slice(),
        onRenderItem: (name: string) => React.createElement('span', {}, titleOf(name)),
        properties: this._host.properties,
        // The control calls this before it stores the new order, then reports the change to SPFx,
        // which calls onPropertyPaneFieldChanged with the stored value: nothing to do here
        onPropertyChange: () => undefined
      }));
    }
    return fields;
  }
}
