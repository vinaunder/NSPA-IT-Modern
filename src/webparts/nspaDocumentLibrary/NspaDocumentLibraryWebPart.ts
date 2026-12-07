import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaDocumentLibraryWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaDocumentLibrary from './components/NspaDocumentLibrary';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions, ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { ILibraryDocument, LIBRARY_DOCUMENTS } from '../../models/libraryDocuments/LibraryDocument';

export interface INspaDocumentLibraryWebPartProps extends IListWebPartProps {
  title: string;
  count: number;
  showActions: boolean;
}

/** Latest files of the "Controlled Documents" library, or src/mocks/libraryDocuments.mock.ts. */
export default class NspaDocumentLibraryWebPart extends NspaListWebPart<INspaDocumentLibraryWebPartProps, ILibraryDocument> {
  protected get schema(): IListSchema<ILibraryDocument> { return LIBRARY_DOCUMENTS; }

  protected queryOptions(): IQueryOptions { return { top: this.properties.count || 5 }; }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const p: INspaDocumentLibraryWebPartProps = this.properties;
    const repository: ListRepository<ILibraryDocument> = this.repository;
    this.renderWithItems((items: ILibraryDocument[]) => React.createElement(NspaDocumentLibrary, {
      title: p.title,
      documents: items,
      showActions: p.showActions !== false,
      listId: repository.listId,
      webUrl: this.context.pageContext.web.absoluteUrl,
      getListUrl: () => repository.getListUrl()
    }));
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
          groupFields: [
            ...this.listSourceFields(strings.LibraryLabel),
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 30, step: 1 })
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneToggle('showActions', { label: strings.ShowActionsLabel })
          ]
        }]
      }]
    };
  }
}
