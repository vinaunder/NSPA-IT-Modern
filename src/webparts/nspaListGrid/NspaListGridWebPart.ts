import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaListGridWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './components/NspaListGrid.module.scss';
import { NspaGridWebPart, IGridWebPartProps } from '../../common/grid/NspaGridWebPart';
import { IGridMock } from '../../common/grid/GridService';
import { IListSchema } from '../../models/ListSchema';
import { IListItem, LIST_ITEMS } from '../../models/listItems/ListItem';
import { listItemsMock } from '../../mocks/listItems.mock';

export interface INspaListGridWebPartProps extends IGridWebPartProps {
  title: string;
}

/**
 * The list counterpart of NSPA Document library, on the "PnP ListView + FilterBar + Pagination"
 * grid (Figma 9:1032). Any custom, contacts or task list of the site (LIST_ITEMS.pickerTemplates);
 * the editor picks the columns, sort, page size, filters and commands ("+ New", "Edit in grid view")
 * in the property pane.
 */
export default class NspaListGridWebPart extends NspaGridWebPart<INspaListGridWebPartProps, IListItem> {
  protected get schema(): IListSchema<IListItem> { return LIST_ITEMS; }

  protected get isLibrary(): boolean { return false; }

  /** Columns every list has; the editor adds the list's own columns. */
  protected get defaultViewFields(): string[] {
    return ['Title', 'Author', 'Modified'];
  }

  protected gridMock(): IGridMock {
    return {
      fields: [
        { name: 'Title', title: strings.ColumnTitle, type: 'Text' },
        { name: 'Author', title: strings.ColumnAuthor, type: 'User' },
        { name: 'Modified', title: strings.ColumnModified, type: 'DateTime' }
      ],
      rows: listItemsMock().map((i: IListItem) => ({
        Id: i.id,
        Title: i.title,
        Author: i.author ? { Title: i.author } : undefined,
        Modified: i.modified
      }))
    };
  }

  protected renderHeading(): React.ReactNode {
    return this.properties.title ? React.createElement('h2', { className: styles.title }, this.properties.title) : undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: common.DataSourceGroupName,
          groupFields: this.gridSourceFields(strings.ListLabel)
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            ...this.gridDisplayFields()
          ]
        }]
      }]
    };
  }
}
