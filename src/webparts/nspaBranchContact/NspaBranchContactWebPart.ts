import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaBranchContactWebPartStrings';

import NspaBranchContact, { INspaBranchContactProps } from './components/NspaBranchContact';

export interface INspaBranchContactWebPartProps {
  title: string;
  description: string;
  buttonText: string;
  buttonUrl: string;
}

/** Contact the branch: heading, guidance and a button, all typed in the property pane. */
export default class NspaBranchContactWebPart extends BaseClientSideWebPart<INspaBranchContactWebPartProps> {
  public render(): void {
    const p: INspaBranchContactWebPartProps = this.properties;
    const element: React.ReactElement<INspaBranchContactProps> = React.createElement(NspaBranchContact, {
      title: p.title,
      description: p.description,
      buttonText: p.buttonText,
      buttonUrl: (p.buttonUrl || '').trim(),
      hint: this.displayMode === DisplayMode.Edit && p.buttonText && !(p.buttonUrl || '').trim() ? strings.NoButtonUrl : undefined
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.render();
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
          groupName: strings.ContentGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('description', { label: strings.DescriptionLabel, multiline: true, rows: 4 }),
            PropertyPaneTextField('buttonText', { label: strings.ButtonTextLabel }),
            PropertyPaneTextField('buttonUrl', { label: strings.ButtonUrlLabel, description: strings.ButtonUrlHelp })
          ]
        }]
      }]
    };
  }
}
