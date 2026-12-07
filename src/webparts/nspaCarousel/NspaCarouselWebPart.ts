import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneSlider } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaCarouselWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaCarousel from './components/NspaCarousel';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListSchema } from '../../models/ListSchema';
import { IHighlight, HIGHLIGHTS_LIST } from '../../models/highlights/Highlight';

export interface INspaCarouselWebPartProps extends IListWebPartProps {
  label: string;
  autoplay: boolean;
  intervalSeconds: number;
}

/** Slides come from the "Highlights" list, or src/mocks/highlights.mock.ts. */
export default class NspaCarouselWebPart extends NspaListWebPart<INspaCarouselWebPartProps, IHighlight> {
  protected get schema(): IListSchema<IHighlight> { return HIGHLIGHTS_LIST; }

  protected renderContent(): void {
    const p: INspaCarouselWebPartProps = this.properties;
    this.renderWithItems((slides: IHighlight[]) => React.createElement(NspaCarousel, {
      label: p.label || strings.DefaultLabel,
      slides,
      autoplay: !!p.autoplay,
      intervalSeconds: p.intervalSeconds || 8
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
            PropertyPaneTextField('label', { label: strings.LabelLabel })
          ]
        }, {
          groupName: strings.BehaviourGroupName,
          groupFields: [
            PropertyPaneToggle('autoplay', { label: strings.AutoplayLabel }),
            PropertyPaneSlider('intervalSeconds', { label: strings.IntervalLabel, min: 4, max: 20, step: 1, disabled: !this.properties.autoplay })
          ]
        }]
      }]
    };
  }
}
