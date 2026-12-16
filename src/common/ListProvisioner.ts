import { SpRestService, IListInfo } from './SpRestService';
import { IListSchema, IFieldDefinition } from '../models/ListSchema';

function escapeXml(value: string): string {
  return (value || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Field schema XML for a model column (same output as scripts/Provision-NspaLists.ps1). */
export function fieldSchemaXml(f: IFieldDefinition): string {
  const attrs: string = `Name="${f.name}" StaticName="${f.name}" DisplayName="${escapeXml(f.displayName)}" `
    + `Required="${f.required ? 'TRUE' : 'FALSE'}"`
    + (f.description ? ` Description="${escapeXml(f.description)}"` : '');
  switch (f.type) {
    case 'Note': return `<Field Type="Note" ${attrs} NumLines="6" RichText="FALSE" />`;
    case 'Number': return `<Field Type="Number" ${attrs} />`;
    case 'Boolean': return `<Field Type="Boolean" ${attrs}><Default>0</Default></Field>`;
    case 'DateTime': return `<Field Type="DateTime" ${attrs} Format="${f.includeTime ? 'DateTime' : 'DateOnly'}" />`;
    case 'User': return `<Field Type="User" ${attrs} UserSelectionMode="PeopleOnly" />`;
    case 'URL': return `<Field Type="URL" ${attrs} Format="${f.picture ? 'Image' : 'Hyperlink'}" />`;
    case 'Choice': {
      const choices: string = (f.choices || []).map((c: string) => `<CHOICE>${escapeXml(c)}</CHOICE>`).join('');
      return `<Field Type="Choice" ${attrs} Format="Dropdown"><CHOICES>${choices}</CHOICES></Field>`;
    }
    default: return `<Field Type="Text" ${attrs} MaxLength="255" />`;
  }
}

/** "Lists/SupplierRegistrationSteps" → "SupplierRegistrationSteps" */
export function listUrlName(schema: IListSchema<any>): string {
  const parts: string[] = schema.url.split('/');
  return parts[parts.length - 1];
}

/** Server-relative URL where the model's list is expected in a web, e.g. /sites/x/Lists/FAQ */
export function expectedListUrl(webServerRelativeUrl: string, schema: IListSchema<any>): string {
  return `${webServerRelativeUrl.replace(/\/$/, '')}/${schema.url}`;
}

/**
 * Creates the list described by a model in the current web: the list, every column
 * (added to the default view) and the indexes. Columns run one after another so the
 * progress callback can report each step.
 */
export class ListProvisioner {
  constructor(private _rest: SpRestService) { }

  public provision(schema: IListSchema<any>, onProgress?: (step: string) => void): Promise<IListInfo> {
    const report: (step: string) => void = onProgress || (() => undefined);
    report(schema.title);
    return this._rest.createList(listUrlName(schema), schema.title, schema.baseTemplate, `NSPA · ${schema.key}`)
      .then((list: IListInfo) => schema.fields.reduce(
        (chain: Promise<void>, f: IFieldDefinition) => chain.then(() => {
          report(f.name);
          return this._rest.createFieldAsXml(list.Id, fieldSchemaXml(f))
            .then(() => f.indexed ? this._rest.setFieldIndexed(list.Id, f.name) : undefined);
        }),
        Promise.resolve()).then(() => list));
  }
}
