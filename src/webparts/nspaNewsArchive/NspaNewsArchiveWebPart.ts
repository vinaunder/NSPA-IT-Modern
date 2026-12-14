import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaNewsArchiveWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaNewsArchive from './components/NspaNewsArchive';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { INewsItem, NEWS_PAGES_LIST } from '../../models/news/NewsItem';

export interface INspaNewsArchiveWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  pageSize: number;
}

/**
 * Every news post of a Site Pages library (or src/mocks/news.mock.ts), newest first, with a search on
 * title + summary and pages. All posts are read once (server pages of 500) and filtered in the browser:
 * see src/models/news/newsArchive.ts.
 */
export default class NspaNewsArchiveWebPart extends NspaListWebPart<INspaNewsArchiveWebPartProps, INewsItem> {
  protected get schema(): IListSchema<INewsItem> { return NEWS_PAGES_LIST; }

  /** Whole archive instead of the first page. */
  protected refreshRepository(): void {
    super.refreshRepository();
    const repository: ListRepository<INewsItem> = this.repository;
    this.loadItems = () => repository.getAll();
  }

  protected renderContent(): void {
    const p: INspaNewsArchiveWebPartProps = this.properties;
    this.renderWithItems((items: INewsItem[]) => React.createElement(NspaNewsArchive, {
      eyebrow: p.eyebrow,
      title: p.title,
      pageSize: p.pageSize || 12,
      items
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
            PropertyPaneSlider('pageSize', { label: strings.PageSizeLabel, min: 3, max: 48, step: 3 }),
            PropertyPaneLabel('archiveVisibility', { text: strings.VisibilityNote })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel })
          ]
        }]
      }]
    };
  }
}
