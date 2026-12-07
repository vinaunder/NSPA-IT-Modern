import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaSupplierProgressWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaSupplierProgress from './components/NspaSupplierProgress';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { ISupplierStep, SUPPLIER_STEPS_LIST } from '../../models/supplierSteps/SupplierStep';

export interface INspaSupplierProgressWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  nextAction: string;
}

/** Steps come from the "Supplier Registration Steps" list, or src/mocks/supplierSteps.mock.ts. */
export default class NspaSupplierProgressWebPart extends NspaListWebPart<INspaSupplierProgressWebPartProps, ISupplierStep> {
  protected get schema(): IListSchema<ISupplierStep> { return SUPPLIER_STEPS_LIST; }

  protected renderContent(): void {
    const p: INspaSupplierProgressWebPartProps = this.properties;
    this.renderWithItems((steps: ISupplierStep[]) => React.createElement(NspaSupplierProgress, {
      eyebrow: p.eyebrow,
      title: p.title,
      linkText: p.linkText,
      linkUrl: p.linkUrl,
      steps,
      nextAction: p.nextAction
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
            PropertyPaneTextField('nextAction', { label: strings.NextActionLabel, multiline: true })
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
