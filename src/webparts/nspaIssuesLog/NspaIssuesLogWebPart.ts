import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaIssuesLogWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaIssuesLog from './components/NspaIssuesLog';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions, ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { IIssue, ISSUES_LIST, ISSUE_FIELDS } from '../../models/issues/Issue';

export interface INspaIssuesLogWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  count: number;
  hideClosed: boolean;
}

/** Latest issues of the "Issues Log" list, or src/mocks/issues.mock.ts. */
export default class NspaIssuesLogWebPart extends NspaListWebPart<INspaIssuesLogWebPartProps, IIssue> {
  protected get schema(): IListSchema<IIssue> { return ISSUES_LIST; }

  // NspaStatus is indexed, so the filter stays under the list view threshold
  protected queryOptions(): IQueryOptions {
    return {
      top: this.properties.count || 5,
      filter: this.properties.hideClosed ? `${ISSUE_FIELDS.status} ne 'Closed'` : undefined
    };
  }

  protected get queryProperties(): string[] { return ['count', 'hideClosed']; }

  protected renderContent(): void {
    const p: INspaIssuesLogWebPartProps = this.properties;
    const repository: ListRepository<IIssue> = this.repository;
    this.renderWithItems((items: IIssue[]) => React.createElement(NspaIssuesLog, {
      eyebrow: p.eyebrow,
      title: p.title,
      linkText: p.linkText,
      linkUrl: p.linkUrl,
      // Mock data is not filtered by the server
      issues: items.filter((i: IIssue) => !p.hideClosed || i.status !== 'Closed').slice(0, p.count || 5),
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
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 30, step: 1 }),
            PropertyPaneToggle('hideClosed', { label: strings.HideClosedLabel })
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
