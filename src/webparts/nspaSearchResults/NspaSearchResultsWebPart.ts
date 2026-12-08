import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, Environment, EnvironmentType } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaSearchResultsWebPartStrings';

import NspaSearchResults, { INspaSearchResultsProps } from './components/NspaSearchResults';
import { SpRestService, ISearchResponse } from '../../common/SpRestService';
import { ISearchOptions, ISearchPage, buildSearchRequest, fromSearchRow } from '../../models/search/SearchResult';
import { mockSearch } from '../../mocks/search.mock';

export interface INspaSearchResultsWebPartProps {
  eyebrow: string;
  title: string;
  description: string;
  pageSize: number;
  thisSiteOnly: boolean;
  useSampleData: boolean;
}

/**
 * Figma: NSPA / SharePoint Search Results (36:155). Uses the SharePoint Search REST API of the farm
 * (/_api/search/query); sample results in the local workbench or when "Use sample results" is on.
 */
export default class NspaSearchResultsWebPart extends BaseClientSideWebPart<INspaSearchResultsWebPartProps> {
  private _rest: SpRestService;

  protected onInit(): Promise<void> {
    this._rest = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return Promise.resolve();
  }

  public render(): void {
    const p: INspaSearchResultsWebPartProps = this.properties;
    const isSample: boolean = this._isSample;
    const siteUrl: string = p.thisSiteOnly ? this.context.pageContext.web.absoluteUrl : undefined;
    const element: React.ReactElement<INspaSearchResultsProps> = React.createElement(NspaSearchResults, {
      eyebrow: p.eyebrow,
      title: p.title,
      description: p.description,
      pageSize: p.pageSize || 10,
      // Sample mode starts with the Figma query so the results are visible at once
      initialQuery: this._queryFromUrl() || (isSample ? 'supplier onboarding' : ''),
      isSample,
      search: (o: ISearchOptions) => isSample ? Promise.resolve(mockSearch(o)) : this._search({ ...o, siteUrl })
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: strings.SearchGroupName,
          groupFields: [
            PropertyPaneSlider('pageSize', { label: strings.PageSizeLabel, min: 3, max: 50, step: 1 }),
            PropertyPaneToggle('thisSiteOnly', { label: strings.ThisSiteOnlyLabel }),
            PropertyPaneToggle('useSampleData', { label: strings.UseSampleDataLabel }),
            PropertyPaneLabel('queryNote', { text: strings.QueryParameterNote })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('description', { label: strings.DescriptionLabel, multiline: true })
          ]
        }]
      }]
    };
  }

  /** The local workbench has no search service. */
  private get _isSample(): boolean {
    return this.properties.useSampleData || Environment.type === EnvironmentType.Local;
  }

  private _search(o: ISearchOptions): Promise<ISearchPage> {
    return this._rest.search(buildSearchRequest(o, new Date())).then((response: ISearchResponse) => ({
      totalRows: response.totalRows,
      results: response.rows.map(fromSearchRow)
    }));
  }

  /** ?k= (SharePoint search pages) or ?q= */
  private _queryFromUrl(): string {
    const match: RegExpMatchArray = window.location.search.match(/[?&](?:k|q)=([^&#]*)/);
    if (!match) { return ''; }
    try { return decodeURIComponent(match[1].replace(/\+/g, ' ')); } catch (e) { return ''; }
  }
}
