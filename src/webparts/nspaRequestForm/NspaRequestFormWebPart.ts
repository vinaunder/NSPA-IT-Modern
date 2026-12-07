import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaRequestFormWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaRequestForm, { INspaRequestFormProps } from './components/NspaRequestForm';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { ISupplierRequest, SUPPLIER_REQUESTS_LIST } from '../../models/supplierRequests/SupplierRequest';
import { SUPPLIER_REQUEST_CATEGORIES } from '../../mocks/supplierRequests.mock';

export interface INspaRequestFormWebPartProps extends IListWebPartProps {
  title: string;
  termSet: string;
  categories: string;
  showBreadcrumb: boolean;
}

/** Writes new items to the "Supplier Requests" list. Without a list it runs in mock mode (no writes). */
export default class NspaRequestFormWebPart extends NspaListWebPart<INspaRequestFormWebPartProps, ISupplierRequest> {
  protected get schema(): IListSchema<ISupplierRequest> { return SUPPLIER_REQUESTS_LIST; }

  protected renderContent(): void {
    const p: INspaRequestFormWebPartProps = this.properties;
    const categories: string[] = p.categories
      ? p.categories.split(',').map((c: string) => c.trim()).filter((c: string) => !!c)
      : SUPPLIER_REQUEST_CATEGORIES;
    const element: React.ReactElement<INspaRequestFormProps> = React.createElement(NspaRequestForm, {
      context: this.context,
      repository: this.repository,
      title: p.title || strings.DefaultTitle,
      termSet: p.termSet,
      categories,
      showBreadcrumb: p.showBreadcrumb !== false
    });
    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: common.DataSourceGroupName,
          groupFields: this.listSourceFields(strings.ListLabel)
        }, {
          groupName: strings.FieldsGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('termSet', { label: strings.TermSetLabel, description: strings.TermSetHelp }),
            PropertyPaneTextField('categories', { label: strings.CategoriesLabel, multiline: true }),
            PropertyPaneToggle('showBreadcrumb', { label: strings.ShowBreadcrumbLabel })
          ]
        }]
      }]
    };
  }
}
