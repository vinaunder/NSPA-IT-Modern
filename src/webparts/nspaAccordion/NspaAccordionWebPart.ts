import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaAccordionWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaAccordion from './components/NspaAccordion';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { IFaqItem, FAQ_LIST } from '../../models/faq/FaqItem';

export interface INspaAccordionWebPartProps extends IListWebPartProps {
  title: string;
  allowMultiple: boolean;
  openFirst: boolean;
}

/** Questions come from the "FAQ" list, or src/mocks/faq.mock.ts. */
export default class NspaAccordionWebPart extends NspaListWebPart<INspaAccordionWebPartProps, IFaqItem> {
  protected get schema(): IListSchema<IFaqItem> { return FAQ_LIST; }

  protected renderContent(): void {
    const p: INspaAccordionWebPartProps = this.properties;
    this.renderWithItems((items: IFaqItem[]) => React.createElement(NspaAccordion, {
      title: p.title,
      items,
      allowMultiple: !!p.allowMultiple,
      initiallyOpen: p.openFirst !== false ? 0 : -1,
      instanceId: `nspa-acc-${this.instanceId}`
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
          groupFields: this.listSourceFields(strings.ListLabel)
        }, {
          groupName: strings.ContentGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneToggle('allowMultiple', { label: strings.AllowMultipleLabel }),
            PropertyPaneToggle('openFirst', { label: strings.OpenFirstLabel })
          ]
        }]
      }]
    };
  }
}
