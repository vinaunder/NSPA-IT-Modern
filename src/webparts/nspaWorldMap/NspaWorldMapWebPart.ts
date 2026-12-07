import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaWorldMapWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaWorldMap from './components/NspaWorldMap';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { ILocation, LOCATIONS_LIST } from '../../models/locations/Location';

export interface INspaWorldMapWebPartProps extends IListWebPartProps {
  title: string;
}

/** Locations come from the "NSPA Locations" list, or src/mocks/locations.mock.ts. */
export default class NspaWorldMapWebPart extends NspaListWebPart<INspaWorldMapWebPartProps, ILocation> {
  protected get schema(): IListSchema<ILocation> { return LOCATIONS_LIST; }

  protected renderContent(): void {
    this.renderWithItems((locations: ILocation[]) => React.createElement(NspaWorldMap, {
      title: this.properties.title,
      locations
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
            PropertyPaneTextField('title', { label: strings.TitleLabel })
          ]
        }]
      }]
    };
  }
}
