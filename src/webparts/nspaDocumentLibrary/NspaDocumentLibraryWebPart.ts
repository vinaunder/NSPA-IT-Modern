import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaDocumentLibraryWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './components/NspaDocumentLibrary.module.scss';
import { NspaGridWebPart, IGridWebPartProps } from '../../common/grid/NspaGridWebPart';
import { IGridMock } from '../../common/grid/GridService';
import { IListSchema } from '../../models/ListSchema';
import { ILibraryDocument, LIBRARY_DOCUMENTS, LIBRARY_DOCUMENT_FIELDS } from '../../models/libraryDocuments/LibraryDocument';
import { libraryDocumentsMock } from '../../mocks/libraryDocuments.mock';

export interface INspaDocumentLibraryWebPartProps extends IGridWebPartProps {
  title: string;
}

/**
 * Figma: NSPA / Library / Document Library (9:542) on the "PnP ListView + FilterBar + Pagination"
 * grid (9:1032). Any document library of the site; the editor picks the columns in the property pane.
 */
export default class NspaDocumentLibraryWebPart extends NspaGridWebPart<INspaDocumentLibraryWebPartProps, ILibraryDocument> {
  protected get schema(): IListSchema<ILibraryDocument> { return LIBRARY_DOCUMENTS; }

  protected get isLibrary(): boolean { return true; }

  /** Name, version, check-out state and classification, as in the Figma library view. */
  protected get defaultViewFields(): string[] {
    return ['FileLeafRef', '_UIVersionString', 'CheckoutUser', LIBRARY_DOCUMENT_FIELDS.classification];
  }

  protected gridMock(): IGridMock {
    return {
      fields: [
        { name: 'FileLeafRef', title: strings.ColumnName, type: 'File' },
        { name: '_UIVersionString', title: strings.ColumnVersion, type: 'Text' },
        { name: 'CheckoutUser', title: strings.ColumnCheckout, type: 'User' },
        { name: LIBRARY_DOCUMENT_FIELDS.classification, title: strings.ColumnClassification, type: 'Text' },
        { name: 'Modified', title: strings.ColumnModified, type: 'DateTime' }
      ],
      rows: libraryDocumentsMock().map((d: ILibraryDocument) => {
        const row: any = {
          Id: d.id,
          FileLeafRef: d.name,
          FileRef: d.url,
          File_x0020_Type: d.fileType,
          OData__UIVersionString: d.version,
          CheckoutUser: d.checkedOutBy ? { Title: d.checkedOutBy } : undefined,
          Modified: d.modified
        };
        row[LIBRARY_DOCUMENT_FIELDS.classification] = d.classification;
        return row;
      })
    };
  }

  protected renderHeading(): React.ReactNode {
    return this.properties.title ? React.createElement('h2', { className: styles.title }, this.properties.title) : undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.1');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: common.DataSourceGroupName,
          groupFields: this.gridSourceFields(strings.LibraryLabel)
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
