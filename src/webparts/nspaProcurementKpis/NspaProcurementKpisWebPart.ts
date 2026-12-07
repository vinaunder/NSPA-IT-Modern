import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaProcurementKpisWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaProcurementKpis from './components/NspaProcurementKpis';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { IKpi, KPIS_LIST } from '../../models/kpis/Kpi';

export interface INspaProcurementKpisWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
}

/** Charts come from the "Procurement KPIs" list (one item per chart), or src/mocks/kpis.mock.ts. */
export default class NspaProcurementKpisWebPart extends NspaListWebPart<INspaProcurementKpisWebPartProps, IKpi> {
  protected get schema(): IListSchema<IKpi> { return KPIS_LIST; }

  protected renderContent(): void {
    const p: INspaProcurementKpisWebPartProps = this.properties;
    this.renderWithItems((kpis: IKpi[]) => React.createElement(NspaProcurementKpis, {
      eyebrow: p.eyebrow,
      title: p.title,
      kpis,
      instanceId: `nspa-kpi-${this.instanceId}`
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
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel })
          ]
        }]
      }]
    };
  }
}
