import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaNewsWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaNews from './components/NspaNews';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions, ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { INewsItem, NEWS_LIST, newsVisibleFilter } from '../../models/news/NewsItem';

export interface INspaNewsWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  count: number;
}

/** Published, non-expired items of the "Announcements" list, or src/mocks/news.mock.ts. */
export default class NspaNewsWebPart extends NspaListWebPart<INspaNewsWebPartProps, INewsItem> {
  protected get schema(): IListSchema<INewsItem> { return NEWS_LIST; }

  protected queryOptions(): IQueryOptions {
    return { top: this.properties.count || 3, filter: newsVisibleFilter(new Date()) };
  }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const p: INspaNewsWebPartProps = this.properties;
    const repository: ListRepository<INewsItem> = this.repository;
    this.renderWithItems((items: INewsItem[]) => React.createElement(NspaNews, {
      eyebrow: p.eyebrow,
      title: p.title,
      linkText: p.linkText,
      linkUrl: p.linkUrl,
      items: items.slice(0, p.count || 3),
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
            ...this.listSourceFields(strings.ListLabel),
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 12, step: 1 }),
            PropertyPaneLabel('newsVisibility', { text: strings.VisibilityNote })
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
