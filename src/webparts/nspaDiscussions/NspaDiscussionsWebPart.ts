import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-webpart-base';
import * as strings from 'NspaDiscussionsWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaDiscussions from './components/NspaDiscussions';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IQueryOptions, ListRepository, createMapContext } from '../../common/ListRepository';
import { textToHtml } from '../../common/format';
import { IListSchema } from '../../models/ListSchema';
import {
  IDiscussion, IDiscussionReply, IDiscussionDraft, DISCUSSIONS_LIST, DISCUSSION_REPLIES_LIST, repliesFilter, discussionFromDraft
} from '../../models/discussions/Discussion';
import { MOCK_CURRENT_USER_ID } from '../../mocks/discussions.mock';

export interface INspaDiscussionsWebPartProps extends IListWebPartProps {
  eyebrow: string;
  title: string;
  description: string;
  count: number;
  showNewButton: boolean;
}

/**
 * Figma: NSPA / Discussion List (36:161). Topics of a discussion board (template 108), or
 * src/mocks/discussions.mock.ts. Tabs and sorting work on the loaded topics (client-side).
 * A topic opens in a side panel with its replies; "New discussion" posts from a side panel.
 */
export default class NspaDiscussionsWebPart extends NspaListWebPart<INspaDiscussionsWebPartProps, IDiscussion> {
  private _replies: ListRepository<IDiscussionReply>;
  /** Mock mode: topics posted on this page (not saved). */
  private _mockAdded: IDiscussion[] = [];
  /** Mock mode: replies posted on this page (not saved). */
  private _mockReplies: IDiscussionReply[] = [];

  protected get schema(): IListSchema<IDiscussion> { return DISCUSSIONS_LIST; }

  protected queryOptions(): IQueryOptions { return { top: this.properties.count || 20 }; }

  protected get queryProperties(): string[] { return ['count']; }

  protected refreshRepository(): void {
    super.refreshRepository();
    const repository: ListRepository<IDiscussion> = this.repository;
    const load: () => Promise<IDiscussion[]> = this.loadItems;
    this.loadItems = () => load().then((items: IDiscussion[]) => repository.isMock ? this._withMockReplies(this._mockAdded.concat(items)) : items);
    this._replies = new ListRepository<IDiscussionReply>(this.rest, DISCUSSION_REPLIES_LIST, this.properties.listId,
      createMapContext(this.context.pageContext.web.absoluteUrl));
  }

  protected renderContent(): void {
    const p: INspaDiscussionsWebPartProps = this.properties;
    const repository: ListRepository<IDiscussion> = this.repository;
    const replies: ListRepository<IDiscussionReply> = this._replies;
    this.renderWithItems((items: IDiscussion[]) => React.createElement(NspaDiscussions, {
      eyebrow: p.eyebrow,
      title: p.title,
      description: p.description,
      showNewButton: p.showNewButton !== false,
      discussions: items,
      currentUserId: this._currentUserId(),
      isMock: repository.isMock,
      canAdd: this.canAddItems(),
      createDiscussion: (draft: IDiscussionDraft) => this._create(repository, draft),
      // Mock replies ignore the filter: keep only this topic's
      loadReplies: (d: IDiscussion) => replies.getItems({ filter: repliesFilter(d.id), top: 200 })
        .then((all: IDiscussionReply[]) => (repository.isMock ? all.concat(this._mockReplies) : all)
          .filter((r: IDiscussionReply) => r.parentId === d.id)),
      reply: (d: IDiscussion, body: string) => this._reply(repository, d, body),
      getListUrl: () => repository.getListUrl()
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
            PropertyPaneSlider('count', { label: strings.CountLabel, min: 5, max: 100, step: 5 })
          ]
        }, {
          groupName: strings.HeadingGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('description', { label: strings.DescriptionLabel, multiline: true }),
            PropertyPaneToggle('showNewButton', { label: strings.ShowNewButtonLabel })
          ]
        }]
      }]
    };
  }

  /** Posts the discussion (JSOM) or, in mock mode, keeps it on this page; then reloads the topics. */
  private _create(repository: ListRepository<IDiscussion>, draft: IDiscussionDraft): Promise<void> {
    const saved: Promise<void> = repository.isMock
      ? Promise.resolve().then(() => {
        this._mockAdded.unshift(discussionFromDraft(draft, new Date().getTime(), this.context.pageContext.user.displayName,
          MOCK_CURRENT_USER_ID));
      })
      : this.rest.createDiscussion(repository.listId, draft.title, textToHtml(draft.body), draft.isQuestion);
    return saved.then(() => {
      this.refreshRepository();
      this.render();
    });
  }

  /** Posts the reply (JSOM) or, in mock mode, keeps it on this page; then reloads the topics. */
  private _reply(repository: ListRepository<IDiscussion>, d: IDiscussion, body: string): Promise<void> {
    const saved: Promise<void> = repository.isMock
      ? Promise.resolve().then(() => {
        this._mockReplies.push({
          id: new Date().getTime(), parentId: d.id, author: this.context.pageContext.user.displayName,
          created: new Date().toISOString(), body
        });
      })
      : this.rest.createDiscussionReply(repository.listId, d.id, textToHtml(body));
    return saved.then(() => {
      this.refreshRepository();
      this.render();
    });
  }

  /** Mock mode: reply count and last activity include the replies posted on this page. */
  private _withMockReplies(items: IDiscussion[]): IDiscussion[] {
    return items.map((d: IDiscussion) => {
      const mine: IDiscussionReply[] = this._mockReplies.filter((r: IDiscussionReply) => r.parentId === d.id);
      if (!mine.length) { return d; }
      const last: IDiscussionReply = mine[mine.length - 1];
      return { ...d, replies: d.replies + mine.length, lastUpdated: last.created, lastReplyBy: last.author };
    });
  }

  /** Site user id of the current user (legacy page context; available on SharePoint 2019 / SE). */
  private _currentUserId(): number {
    if (this.repository.isMock) { return MOCK_CURRENT_USER_ID; }
    const legacy: any = (this.context.pageContext as any).legacyPageContext;
    return legacy && typeof legacy.userId === 'number' ? legacy.userId : -1;
  }
}
