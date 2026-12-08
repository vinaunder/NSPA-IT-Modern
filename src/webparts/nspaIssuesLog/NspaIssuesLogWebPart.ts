import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaIssuesLogWebPartStrings';
import * as common from 'NspaCommonStrings';

import { NspaGridWebPart, IGridWebPartProps } from '../../common/grid/NspaGridWebPart';
import { GridService, IGridField, IGridFilters, IGridMock } from '../../common/grid/GridService';
import { SectionHeading } from '../../components/SectionHeading/SectionHeading';
import { IListSchema } from '../../models/ListSchema';
import { IIssue, ISSUES_LIST, ISSUE_FIELDS, ISSUE_PRIORITIES, ISSUE_STATUSES } from '../../models/issues/Issue';
import { issuesMock } from '../../mocks/issues.mock';

export interface INspaIssuesLogWebPartProps extends IGridWebPartProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  hideClosed: boolean;
}

const F: typeof ISSUE_FIELDS = ISSUE_FIELDS;

/**
 * Figma: NSPA / Issues log (9:846), heading "Issues log · Open issues →" (9:1891), on the
 * "PnP ListView + FilterBar + Pagination" grid (9:1032). Any custom list; columns picked in the property pane.
 */
export default class NspaIssuesLogWebPart extends NspaGridWebPart<INspaIssuesLogWebPartProps, IIssue> {
  private _listUrl: string;

  protected get schema(): IListSchema<IIssue> { return ISSUES_LIST; }

  protected get isLibrary(): boolean { return false; }

  protected get defaultViewFields(): string[] {
    return [F.reference, 'Title', F.owner, 'Modified', F.priority, F.status];
  }

  protected gridMock(): IGridMock {
    return {
      fields: [
        { name: 'Title', title: strings.ColumnTitle, type: 'Text' },
        { name: F.reference, title: strings.ColumnReference, type: 'Text' },
        { name: F.owner, title: strings.ColumnOwner, type: 'User' },
        { name: 'Modified', title: strings.ColumnUpdated, type: 'DateTime' },
        { name: F.priority, title: strings.ColumnPriority, type: 'Choice', choices: ISSUE_PRIORITIES },
        { name: F.status, title: strings.ColumnStatus, type: 'Choice', choices: ISSUE_STATUSES }
      ],
      rows: issuesMock().map((i: IIssue) => {
        const row: any = { Id: i.id, Title: i.title, Modified: i.updated };
        row[F.reference] = i.reference;
        row[F.owner] = i.owner ? { Title: i.owner } : undefined;
        row[F.priority] = i.priority;
        row[F.status] = i.status;
        return row;
      })
    };
  }

  /** "Hide closed issues": the grid opens filtered on every status but Closed (a removable chip). */
  protected initialFilters(fields: IGridField[]): IGridFilters {
    const status: IGridField = fields.filter((f: IGridField) => f.name === F.status)[0];
    if (!this.properties.hideClosed || !status || !status.choices) { return undefined; }
    const values: { [field: string]: string[] } = {};
    values[F.status] = status.choices.filter((c: string) => c !== 'Closed');
    return { values };
  }

  protected get initialFiltersKey(): string { return String(!!this.properties.hideClosed); }

  protected refreshRepository(): void {
    const previous: GridService = this.gridService;
    super.refreshRepository();
    const service: GridService = this.gridService;
    if (service === previous) { return; }
    this._listUrl = undefined;
    service.getListUrl()
      .then((url: string) => {
        if (url && this.gridService === service) { this._listUrl = url; if (this.isConfigured) { this.render(); } }
      })
      .catch(() => { /* the grid shows the load error */ });
  }

  protected renderHeading(): React.ReactNode {
    const p: INspaIssuesLogWebPartProps = this.properties;
    if (!p.title) { return undefined; }
    return React.createElement(SectionHeading, {
      eyebrow: p.eyebrow, title: p.title, linkText: p.linkText, linkUrl: p.linkUrl || this._listUrl
    });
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
          groupFields: [
            ...this.gridSourceFields(strings.ListLabel),
            PropertyPaneToggle('hideClosed', { label: strings.HideClosedLabel })
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: this.gridDisplayFields()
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
