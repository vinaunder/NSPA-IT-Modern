import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaDocumentCardsWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaDocumentCards, { INspaDocumentCardsProps } from './components/NspaDocumentCards';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { IDocument, DOCUMENTS_LIBRARY } from '../../models/documents/Document';

export interface INspaDocumentCardsWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  count: number;
}

/** Latest files of the selected library, or src/mocks/documents.mock.ts. */
export default class NspaDocumentCardsWebPart extends NspaListWebPart<INspaDocumentCardsWebPartProps, IDocument> {
  protected get schema(): IListSchema<IDocument> { return DOCUMENTS_LIBRARY; }

  protected queryOptions(): IQueryOptions { return { top: this.properties.count || 2 }; }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const element: React.ReactElement<INspaDocumentCardsProps> = React.createElement(NspaDocumentCards, {
      eyebrow: this.properties.eyebrow,
      title: this.properties.title,
      linkText: this.properties.linkText,
      linkUrl: this.properties.linkUrl,
      isSample: this.repository.isMock,
      loadDocuments: this.loadItems
    });
    ReactDom.render(element, this.domElement);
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
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 8, step: 1 })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('linkText', { label: strings.LinkTextLabel }),
            PropertyPaneTextField('linkUrl', { label: strings.LinkUrlLabel })
          ]
        }]
      }]
    };
  }
}
