import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaServicesWebPartStrings';

import NspaServices, { INspaServicesProps, IServiceItem } from './components/NspaServices';
import { SpRestService, ISitePageInfo } from '../../common/SpRestService';
import { PagePicker } from '../../common/PagePicker';
import { servicePagesMock, SERVICE_LINK_TEXTS_MOCK } from '../../mocks/services.mock';

export interface INspaServicesWebPartProps {
  title: string;
  /** Server-relative URLs of the picked Site Pages, in display order. */
  pages: string[];
  /** Link text of every card, e.g. "View page". */
  linkText: string;
  /** Optional link text per card, one line per picked page (empty line = linkText). */
  linkTexts: string;
}

/**
 * Services and tools: one card per Site Page the editor picks and orders (src/common/PagePicker) —
 * page title, page description and a link to the page. In the local workbench the Figma services are used.
 */
export default class NspaServicesWebPart extends BaseClientSideWebPart<INspaServicesWebPartProps> {
  private _picker: PagePicker;

  protected onInit(): Promise<void> {
    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._picker = new PagePicker(rest, {
      properties: this.properties,
      mockPages: servicePagesMock,
      onLoaded: () => {
        this.render();
        if (this.context.propertyPane.isPropertyPaneOpen()) { this.context.propertyPane.refresh(); }
      }
    });
    this._picker.load();
    return Promise.resolve();
  }

  public render(): void {
    const services: IServiceItem[] = this._services();
    const message: string = this._picker.status() || (services.length ? undefined : strings.NoPagesEdit);
    // Nothing picked: nothing on the published page, a hint in edit mode
    if (this._picker.isLoaded && !this._picker.hasError && !services.length && this.displayMode !== DisplayMode.Edit) {
      ReactDom.unmountComponentAtNode(this.domElement);
      return;
    }
    const element: React.ReactElement<INspaServicesProps> = React.createElement(NspaServices, {
      title: this.properties.title,
      services,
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
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('linkText', { label: strings.LinkTextLabel }),
            PropertyPaneTextField('linkTexts', {
              label: strings.LinkTextsLabel,
              description: strings.LinkTextsHelp,
              multiline: true,
              rows: 4
            })
          ]
        }]
      }]
    };
  }

  /** One card per picked page; the page description is the card text. */
  private _services(): IServiceItem[] {
    const p: INspaServicesWebPartProps = this.properties;
    // Local workbench with nothing picked: the Figma link texts
    const perCard: string = p.linkTexts || (PagePicker.isLocal && !(p.pages || []).length ? SERVICE_LINK_TEXTS_MOCK : '');
    const lines: string[] = perCard.split(/\r?\n/);
    const fallback: string = (p.linkText || '').trim() || strings.DefaultLinkText;
    return this._picker.picked().map((page: ISitePageInfo, index: number): IServiceItem => ({
      title: page.title,
      description: page.description,
      linkText: (lines[index] || '').trim() || fallback,
      url: page.url
    }));
  }
}
