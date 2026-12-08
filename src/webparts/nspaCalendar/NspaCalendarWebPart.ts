import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import * as strings from 'NspaCalendarWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaCalendar, { INspaCalendarProps } from './components/NspaCalendar';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { ListRepository } from '../../common/ListRepository';
import { IListSchema } from '../../models/ListSchema';
import {
  IEventItem, IEventDraft, EVENTS_LIST, eventsInRangeFilter, toEventItemBody, eventFromDraft
} from '../../models/events/EventItem';

export interface INspaCalendarWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  description: string;
  showNewButton: boolean;
  showLegend: boolean;
}

/**
 * Figma: NSPA / Calendar (36:150). Month / week view of a calendar list (template 106), or
 * src/mocks/events.mock.ts. Each period shown is loaded on its own (EventDate / EndDate filter).
 */
export default class NspaCalendarWebPart extends NspaListWebPart<INspaCalendarWebPartProps, IEventItem> {
  private _loaders: { repository: ListRepository<IEventItem>; load: (start: Date, end: Date) => Promise<IEventItem[]> };
  /** Mock mode: events created on this page (not saved). */
  private _mockAdded: IEventItem[] = [];

  protected get schema(): IListSchema<IEventItem> { return EVENTS_LIST; }

  protected renderContent(): void {
    const p: INspaCalendarWebPartProps = this.properties;
    const repository: ListRepository<IEventItem> = this.repository;
    const webUrl: string = this.context.pageContext.web.absoluteUrl;
    const element: React.ReactElement<INspaCalendarProps> = React.createElement(NspaCalendar, {
      eyebrow: p.eyebrow,
      title: p.title,
      description: p.description,
      showNewButton: p.showNewButton !== false,
      showLegend: p.showLegend !== false,
      isMock: repository.isMock,
      // A new repository (other list) gives a new function, and the calendar reloads
      loadRange: this._loadRange(repository),
      getListUrl: () => repository.getListUrl(),
      canAdd: this.canAddItems(),
      createEvent: (draft: IEventDraft) => this._createEvent(repository, draft),
      // Server-generated .ics (also handles recurrence); mock mode builds one in the browser
      icsUrl: repository.isMock ? undefined : (id: number) => `${webUrl}/_vti_bin/owssvr.dll?CS=109&Cmd=Display`
        + `&List=${encodeURIComponent(`{${repository.listId}}`)}&CacheControl=1&ID=${id}&Using=event.ics`
    });
    ReactDom.render(element, this.domElement);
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
            PropertyPaneLabel('calendarNote', { text: strings.RecurrenceNote })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('description', { label: strings.DescriptionLabel, multiline: true }),
            PropertyPaneToggle('showNewButton', { label: strings.ShowNewButtonLabel }),
            PropertyPaneToggle('showLegend', { label: strings.ShowLegendLabel })
          ]
        }]
      }]
    };
  }

  /** Same function while the repository is the same, so re-renders do not reload the period. */
  private _loadRange(repository: ListRepository<IEventItem>): (start: Date, end: Date) => Promise<IEventItem[]> {
    if (!this._loaders || this._loaders.repository !== repository) {
      this._loaders = {
        repository,
        load: (start: Date, end: Date) => repository.getItems({ filter: eventsInRangeFilter(start, end), top: 500 })
          .then((items: IEventItem[]) => repository.isMock ? items.concat(this._mockAdded) : items)
      };
    }
    return this._loaders.load;
  }

  /** Saves to the calendar list, or (mock mode) keeps the event on this page. */
  private _createEvent(repository: ListRepository<IEventItem>, draft: IEventDraft): Promise<void> {
    if (repository.isMock) {
      this._mockAdded.push(eventFromDraft(draft, new Date().getTime()));
      return Promise.resolve();
    }
    return repository.addItem(toEventItemBody(draft));
  }
}
