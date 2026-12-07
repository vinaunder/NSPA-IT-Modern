import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaQuickLinksWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaQuickLinks from './components/NspaQuickLinks';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { IQuickLink, QUICK_LINKS_LIST } from '../../models/quickLinks/QuickLink';

export interface INspaQuickLinksWebPartProps extends IListWebPartProps {
  title: string;
  count: number;
}

/** Links of the "Quick Links" list, or src/mocks/quickLinks.mock.ts. */
export default class NspaQuickLinksWebPart extends NspaListWebPart<INspaQuickLinksWebPartProps, IQuickLink> {
  protected get schema(): IListSchema<IQuickLink> { return QUICK_LINKS_LIST; }

  protected queryOptions(): IQueryOptions { return { top: this.properties.count || 8 }; }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const p: INspaQuickLinksWebPartProps = this.properties;
    this.renderWithItems((items: IQuickLink[]) => React.createElement(NspaQuickLinks, {
      title: p.title,
      links: items.slice(0, p.count || 8)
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
            ...this.listSourceFields(strings.ListLabel),
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 24, step: 1 })
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [PropertyPaneTextField('title', { label: strings.TitleLabel })]
        }]
      }]
    };
  }
}
