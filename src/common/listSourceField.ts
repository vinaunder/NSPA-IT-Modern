import { IPropertyPaneField, PropertyPaneLabel, IWebPartContext } from '@microsoft/sp-webpart-base';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';
import * as strings from 'NspaCommonStrings';

import { SpRestService } from './SpRestService';
import { listPickerFilter } from './listPickerFilter';
import { isListSelected } from './ListRepository';
import { IListSchema, IFieldDefinition } from '../models/ListSchema';

export interface IListSourceFieldOptions {
  /** Web part property that stores the list ID, e.g. "listId". */
  targetProperty: string;
  label: string;
  schema: IListSchema<any>;
  rest: SpRestService;
  context: IWebPartContext;
  properties: any;
  onPropertyChange: (propertyPath: string, oldValue: any, newValue: any) => void;
  key: string;
  /** Any list of the base template is accepted (grids pick their own columns): no column check. */
  anyList?: boolean;
}

/** "NspaStepState (Choice)*, NspaSortOrder (Number)*" — * marks the columns the picker requires. */
export function describeColumns(schema: IListSchema<any>): string {
  return schema.fields
    .map((f: IFieldDefinition) => `${f.name} (${f.type})${schema.requiredFields.indexOf(f.name) >= 0 ? '*' : ''}`)
    .join(', ');
}

/**
 * Property pane fields to connect a web part to a list:
 *  - PnP list picker filtered by the model's base template (empty option = mock data);
 *  - validation: a list without the model's required columns is rejected and the
 *    previous selection is kept;
 *  - a note with the columns the model expects.
 */
export function listSourceFields(o: IListSourceFieldOptions): IPropertyPaneField<any>[] {
  const fields: IPropertyPaneField<any>[] = [
    PropertyFieldListPicker(o.targetProperty, {
      label: o.label,
      selectedList: o.properties[o.targetProperty],
      includeHidden: false,
      baseTemplate: o.schema.baseTemplate,
      // Several templates (schema.pickerTemplates): OData filter, which takes precedence over baseTemplate
      filter: listPickerFilter(o.schema.pickerTemplates),
      orderBy: PropertyFieldListPickerOrderBy.Title,
      onPropertyChange: o.onPropertyChange,
      properties: o.properties,
      context: o.context,
      key: o.key,
      onGetErrorMessage: o.anyList ? undefined : (value: string) => validateList(o.rest, o.schema, value),
      deferredValidationTime: 200
    }),
    PropertyPaneLabel(`${o.key}Mock`, { text: isListSelected(o.properties[o.targetProperty]) ? '' : strings.NoListSelected })
  ];
  if (o.schema.fields.length && !o.anyList) {
    fields.push(PropertyPaneLabel(`${o.key}Columns`, { text: `${strings.ExpectedColumns} ${describeColumns(o.schema)}` }));
  }
  return fields;
}

/** '' when the list can be used; otherwise the message shown under the picker. */
export function validateList(rest: SpRestService, schema: IListSchema<any>, listId: string): Promise<string> {
  if (!isListSelected(listId) || !schema.requiredFields.length) { return Promise.resolve(''); }
  return rest.missingFields(listId, schema.requiredFields)
    .then((missing: string[]) => missing.length ? `${strings.ListMissingFields} ${missing.join(', ')}` : '')
    .catch(() => strings.ListNotAccessible);
}
