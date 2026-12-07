import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneLabel } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaCelebrationsWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaCelebrations, { INspaCelebrationsProps } from './components/NspaCelebrations';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { ICelebration, CELEBRATIONS_LIST } from '../../models/celebrations/Celebration';

export interface INspaCelebrationsWebPartProps extends IListWebPartProps {
  title: string;
}

/**
 * Entries come from the "Celebrations" list (published only — consent), or
 * src/mocks/celebrations.mock.ts. The list's permissions decide who sees them.
 */
export default class NspaCelebrationsWebPart extends NspaListWebPart<INspaCelebrationsWebPartProps, ICelebration> {
  protected get schema(): IListSchema<ICelebration> { return CELEBRATIONS_LIST; }

  protected queryOptions(): IQueryOptions { return { top: 50 }; }

  protected renderContent(): void {
    const element: React.ReactElement<INspaCelebrationsProps> = React.createElement(NspaCelebrations, {
      title: this.properties.title,
      isSample: this.repository.isMock,
      instanceId: `nspa-cel-${this.instanceId}`,
      loadItems: this.loadItems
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
            ...this.listSourceFields(strings.ListLabel),
            PropertyPaneLabel('consent', { text: strings.ConsentNote })
          ]
        }, {
          groupName: strings.SourceGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel })
          ]
        }]
      }]
    };
  }
}
