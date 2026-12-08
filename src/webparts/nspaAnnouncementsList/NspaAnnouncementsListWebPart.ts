import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaAnnouncementsListWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaAnnouncementsList from './components/NspaAnnouncementsList';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions, ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { INewsItem, NEWS_LIST, NEWS_FIELDS } from '../../models/news/NewsItem';

export interface INspaAnnouncementsListWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  description: string;
  count: number;
  showNewButton: boolean;
}

/**
 * Figma: NSPA / Announcements List (36:167). Reads the same Announcements list as "NSPA News & announcements".
 * Loads the items already published; "Published" / "Archived" (expired) are split client-side.
 */
export default class NspaAnnouncementsListWebPart extends NspaListWebPart<INspaAnnouncementsListWebPartProps, INewsItem> {
  protected get schema(): IListSchema<INewsItem> { return NEWS_LIST; }

  protected queryOptions(): IQueryOptions {
    return {
      top: this.properties.count || 30,
      filter: `${NEWS_FIELDS.publishDate} le datetime'${new Date().toISOString()}'`
    };
  }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const p: INspaAnnouncementsListWebPartProps = this.properties;
    const repository: ListRepository<INewsItem> = this.repository;
    this.renderWithItems((items: INewsItem[]) => React.createElement(NspaAnnouncementsList, {
      eyebrow: p.eyebrow,
      title: p.title,
      description: p.description,
      showNewButton: p.showNewButton !== false,
      // Mock data ignores the query: drop items "published" in the future here too
      announcements: items.filter((n: INewsItem) => !n.published || new Date(n.published) <= new Date()),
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
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 5, max: 100, step: 5 })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('description', { label: strings.DescriptionLabel, multiline: true }),
            PropertyPaneToggle('showNewButton', { label: strings.ShowNewButtonLabel })
          ]
        }]
      }]
    };
  }
}
