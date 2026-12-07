import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaEventsWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaEvents from './components/NspaEvents';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import { IEventItem, EVENTS_LIST, upcomingEventsFilter } from '../../models/events/EventItem';

export interface INspaEventsWebPartProps extends IListWebPartProps {
  title: string;
  count: number;
  timeZoneLabel: string;
  showAddToCalendar: boolean;
}

/** Upcoming events of a calendar list (template 106), or src/mocks/events.mock.ts. */
export default class NspaEventsWebPart extends NspaListWebPart<INspaEventsWebPartProps, IEventItem> {
  protected get schema(): IListSchema<IEventItem> { return EVENTS_LIST; }

  protected queryOptions(): IQueryOptions {
    return { top: this.properties.count || 2, filter: upcomingEventsFilter(new Date()) };
  }

  protected get queryProperties(): string[] { return ['count']; }

  protected renderContent(): void {
    const p: INspaEventsWebPartProps = this.properties;
    const listId: string = this.repository.isMock ? undefined : this.repository.listId;
    const webUrl: string = this.context.pageContext.web.absoluteUrl;
    this.renderWithItems((items: IEventItem[]) => React.createElement(NspaEvents, {
      title: p.title,
      events: items.slice(0, p.count || 2),
      timeZoneLabel: p.timeZoneLabel,
      showAddToCalendar: p.showAddToCalendar !== false,
      // Server-generated .ics for the item (also handles recurrence); mock mode builds one in the browser
      icsUrl: listId
        ? (id: number) => `${webUrl}/_vti_bin/owssvr.dll?CS=109&Cmd=Display&List=${encodeURIComponent(`{${listId}}`)}`
          + `&CacheControl=1&ID=${id}&Using=event.ics`
        : undefined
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
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 1, max: 10, step: 1 }),
            PropertyPaneLabel('eventsRecurrence', { text: strings.RecurrenceNote })
          ]
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('timeZoneLabel', { label: strings.TimeZoneLabel }),
            PropertyPaneToggle('showAddToCalendar', { label: strings.ShowAddToCalendarLabel })
          ]
        }]
      }]
    };
  }
}
