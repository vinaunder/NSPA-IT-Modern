import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneToggle, PropertyPaneLabel } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaHeroWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaHero from './components/NspaHero';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { IHeroItem, HERO_LIST } from '../../models/hero/HeroItem';

export interface INspaHeroWebPartProps extends IListWebPartProps {
  showTiles: boolean;
}

/** Main feature + two tiles from the "Hero" list, or src/mocks/hero.mock.ts. */
export default class NspaHeroWebPart extends NspaListWebPart<INspaHeroWebPartProps, IHeroItem> {
  protected get schema(): IListSchema<IHeroItem> { return HERO_LIST; }

  protected queryOptions(): IQueryOptions { return { top: 3 }; }

  protected renderContent(): void {
    this.renderWithItems((items: IHeroItem[]) => React.createElement(NspaHero, {
      feature: items[0],
      tiles: this.properties.showTiles !== false ? items.slice(1, 3) : []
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
            PropertyPaneLabel('heroItems', { text: strings.ItemsNote })
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [PropertyPaneToggle('showTiles', { label: strings.ShowTilesLabel })]
        }]
      }]
    };
  }
}
