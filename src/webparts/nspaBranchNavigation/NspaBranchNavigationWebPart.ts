import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaBranchNavigationWebPartStrings';

import NspaBranchNavigation, { INspaBranchNavigationProps, IBranchPageLink } from './components/NspaBranchNavigation';
import { SpRestService, ISitePageInfo } from '../../common/SpRestService';
import { PagePicker, normalizePagePath } from '../../common/PagePicker';
import { branchPagesMock } from '../../mocks/branchPages.mock';

export interface INspaBranchNavigationWebPartProps {
  title: string;
  /** Server-relative URLs of the picked Site Pages, in display order. */
  pages: string[];
}

/**
 * "In this branch": links to the Site Pages the editor picks and orders (src/common/PagePicker).
 * The page being viewed is highlighted. In the local workbench the Figma pages are used.
 */
export default class NspaBranchNavigationWebPart extends BaseClientSideWebPart<INspaBranchNavigationWebPartProps> {
  private _picker: PagePicker;

  protected onInit(): Promise<void> {
    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._picker = new PagePicker(rest, {
      properties: this.properties,
      mockPages: branchPagesMock,
      onLoaded: () => {
        this.render();
        if (this.context.propertyPane.isPropertyPaneOpen()) { this.context.propertyPane.refresh(); }
      }
    });
    this._picker.load();
    return Promise.resolve();
  }

  public render(): void {
    const links: IBranchPageLink[] = this._links();
    const message: string = this._picker.status() || (links.length ? undefined : strings.NoPagesEdit);
    // Nothing picked: nothing on the published page, a hint in edit mode
    if (this._picker.isLoaded && !this._picker.hasError && !links.length && this.displayMode !== DisplayMode.Edit) {
      ReactDom.unmountComponentAtNode(this.domElement);
      return;
    }
    const element: React.ReactElement<INspaBranchNavigationProps> = React.createElement(NspaBranchNavigation, {
      title: this.properties.title,
      pages: links,
      message
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.render();
  }

  protected onPropertyPaneConfigurationStart(): void {
    this._picker.onPaneOpened();
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    // The order control reads the picked pages when the pane is built
    if (propertyPath === 'pages') { this.context.propertyPane.refresh(); }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: strings.PagesGroupName,
          groupFields: this._picker.fields()
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [PropertyPaneTextField('title', { label: strings.TitleLabel })]
        }]
      }]
    };
  }

  private _links(): IBranchPageLink[] {
    const here: string = normalizePagePath(window.location.pathname);
    const links: IBranchPageLink[] = this._picker.picked().map((page: ISitePageInfo): IBranchPageLink => ({
      title: page.title,
      url: page.url,
      current: normalizePagePath(page.url) === here
    }));
    // The workbench is not one of the pages: show the first one as current, as in the Figma
    if (PagePicker.isLocal && links.length && !links.some((l: IBranchPageLink) => l.current)) { links[0].current = true; }
    return links;
  }
}
