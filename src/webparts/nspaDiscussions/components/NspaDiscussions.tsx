import * as React from 'react';
import * as strings from 'NspaDiscussionsWebPartStrings';

import styles from './NspaDiscussions.module.scss';
import { PanelHeader } from '../../../components/PanelHeader/PanelHeader';
import { ViewTabs, IViewTab } from '../../../components/ViewTabs/ViewTabs';
import { SelectButton, ISelectOption } from '../../../components/SelectButton/SelectButton';
import { Pill, PillTone } from '../../../components/Pill/Pill';
import { Icon } from '../../../components/Icon/Icon';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { SidePanel, DetailList, DetailRow } from '../../../components/SidePanel/SidePanel';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import { DiscussionForm } from './DiscussionForm';
import { ReplyForm } from './ReplyForm';
import { formatDate, formatActivity, format } from '../../../common/format';
import {
  IDiscussion, IDiscussionReply, IDiscussionDraft, DiscussionStatus, discussionStatus
} from '../../../models/discussions/Discussion';

export interface INspaDiscussionsProps {
  eyebrow: string;
  title: string;
  description: string;
  showNewButton: boolean;
  discussions: IDiscussion[];
  /** User id for "My topics". */
  currentUserId: number;
  isMock: boolean;
  /** Show "New discussion" (mock mode, or the user can add items). */
  canAdd: boolean;
  /** Creates a discussion; the web part reloads the topics afterwards. */
  createDiscussion: (draft: IDiscussionDraft) => Promise<void>;
  /** Replies to a discussion, oldest first (side panel). */
  loadReplies: (discussion: IDiscussion) => Promise<IDiscussionReply[]>;
  /** Posts a reply; the web part reloads the topics afterwards. */
  reply: (discussion: IDiscussion, body: string) => Promise<void>;
  /** Server-relative URL of the board (undefined in mock mode). */
  getListUrl: () => Promise<string>;
}

export type DiscussionsTab = 'all' | 'mine' | 'unanswered';
export type DiscussionsSort = 'activity' | 'newest' | 'replies';

export interface INspaDiscussionsState {
  listUrl?: string;
  /** Topic shown in the side panel, and its replies (undefined while loading). */
  selected?: IDiscussion;
  replies?: IDiscussionReply[];
  repliesError?: string;
  creating?: boolean;
  tab: DiscussionsTab;
  sort: DiscussionsSort;
}

const STATUS_TONE: { [status: string]: PillTone } = {
  Pinned: 'info',
  Answered: 'success',
  Open: 'closed',
  Unanswered: 'pending'
};

const STATUS_TEXT: { [status: string]: string } = {
  Pinned: strings.StatusPinned,
  Answered: strings.StatusAnswered,
  Open: strings.StatusOpen,
  Unanswered: strings.StatusUnanswered
};

function time(value: string): number {
  const t: number = new Date(value).getTime();
  return isNaN(t) ? 0 : t;
}

/** Figma: NSPA / Discussion List (36:161). */
export default class NspaDiscussions extends React.Component<INspaDiscussionsProps, INspaDiscussionsState> {
  private _id: string = `nspaTopics${Math.floor(Math.random() * 1e9)}`;

  constructor(props: INspaDiscussionsProps) {
    super(props);
    this.state = { tab: 'all', sort: 'activity' };
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
  }

  /** After a reload (new reply / topic) the open panel shows the updated topic (reply count, last activity). */
  public componentWillReceiveProps(next: INspaDiscussionsProps): void {
    const selected: IDiscussion = this.state.selected;
    if (!selected || next.discussions === this.props.discussions) { return; }
    const updated: IDiscussion[] = next.discussions.filter((d: IDiscussion) => d.id === selected.id);
    if (updated.length) { this.setState({ selected: updated[0] }); }
  }

  public render(): React.ReactElement<INspaDiscussionsProps> {
    const p: INspaDiscussionsProps = this.props;
    const tabs: IViewTab[] = [
      { key: 'all', text: strings.TabAll },
      { key: 'mine', text: strings.TabMine },
      { key: 'unanswered', text: strings.TabUnanswered }
    ];
    const sorts: ISelectOption[] = [
      { key: 'activity', text: strings.SortActivity },
      { key: 'newest', text: strings.SortNewest },
      { key: 'replies', text: strings.SortReplies }
    ];
    const topics: IDiscussion[] = this._visibleTopics();

    return (
      <section className={styles.nspaDiscussions}>
        <PanelHeader eyebrow={p.eyebrow} title={p.title} description={p.description}
          actionText={p.showNewButton && p.canAdd ? strings.NewDiscussion : undefined}
          onAction={() => this.setState({ creating: true })} />

        <div className={styles.viewControls}>
          <ViewTabs tabs={tabs} selectedKey={this.state.tab} label={strings.ViewsLabel} controls={this._id}
            onChange={(key: string) => this.setState({ tab: key as DiscussionsTab })} />
          <SelectButton options={sorts} selectedKey={this.state.sort} label={strings.SortLabel}
            onChange={(key: string) => this.setState({ sort: key as DiscussionsSort })} />
        </div>

        <div id={this._id} role='tabpanel'>
          {topics.length
            ? <table className={styles.table}>
                <thead>
                  <tr>
                    <th scope='col' className={styles.topicCol}>{strings.ColTopic}</th>
                    <th scope='col' className={styles.repliesCol}>{strings.ColReplies}</th>
                    <th scope='col' className={styles.activityCol}>{strings.ColActivity}</th>
                    <th scope='col' className={styles.statusCol}>{strings.ColStatus}</th>
                  </tr>
                </thead>
                <tbody>{topics.map((d: IDiscussion) => this._renderRow(d))}</tbody>
              </table>
            : <p className={styles.empty}>{strings.NoTopics}</p>}
        </div>

        <p className={styles.footer} aria-live='polite'>
          {topics.length === p.discussions.length
            ? format(strings.ShowingAll, topics.length)
            : format(strings.ShowingSome, topics.length, p.discussions.length)}
        </p>
        {this._renderDetails()}
        <SidePanel isOpen={!!this.state.creating} title={strings.NewDiscussion} onDismiss={() => this.setState({ creating: false })}>
          {this.state.creating &&
            <DiscussionForm isMock={p.isMock} onSave={(d: IDiscussionDraft) => this._create(d)}
              onCancel={() => this.setState({ creating: false })} />}
        </SidePanel>
      </section>
    );
  }

  private _open(d: IDiscussion): void {
    this.setState({ selected: d, replies: undefined, repliesError: undefined });
    this.props.loadReplies(d)
      .then((replies: IDiscussionReply[]) => {
        if (this._isSelected(d)) { this.setState({ replies }); }
      })
      .catch((e: Error) => {
        if (this._isSelected(d)) { this.setState({ replies: [], repliesError: e.message }); }
      });
  }

  private _isSelected(d: IDiscussion): boolean {
    return !!this.state.selected && this.state.selected.id === d.id;
  }

  /** Posts the reply, then reloads the replies (the web part reloads the topics). */
  private _reply(d: IDiscussion, body: string): Promise<void> {
    return this.props.reply(d, body).then(() => {
      if (!this._isSelected(d)) { return; }
      return this.props.loadReplies(d).then((replies: IDiscussionReply[]) => {
        if (this._isSelected(d)) { this.setState({ replies, repliesError: undefined }); }
      });
    });
  }

  private _create(draft: IDiscussionDraft): Promise<void> {
    return this.props.createDiscussion(draft).then(() => this.setState({ creating: false, tab: 'all', sort: 'activity' }));
  }

  /** Side panel: first post, details and replies of the selected topic. */
  private _renderDetails(): JSX.Element {
    const d: IDiscussion = this.state.selected;
    const status: DiscussionStatus = d ? discussionStatus(d) : undefined;
    const replies: IDiscussionReply[] = this.state.replies;
    const threadUrl: string = d && d.url !== '#' ? d.url : undefined;
    return (
      <SidePanel isOpen={!!d} title={d ? d.title : ''} onDismiss={() => this.setState({ selected: undefined })}
        eyebrow={d &&
          <span className={styles.panelBadges}>
            <Pill tone={STATUS_TONE[status]} className={styles.status}>
              {status === 'Pinned' && <Icon name='pin' />}
              <span>{STATUS_TEXT[status]}</span>
            </Pill>
            {d.isQuestion && <Pill tone='info' className={styles.status}><span>{strings.Question}</span></Pill>}
          </span>}>
        {d &&
          <div>
            <DetailList>
              <DetailRow label={strings.StartedBy}>{`${d.author} · ${formatDate(d.created)}`}</DetailRow>
              <DetailRow label={strings.ColActivity}>
                {[formatActivity(d.lastUpdated, strings.Today), d.lastReplyBy].filter((x: string) => !!x).join(' · ')}
              </DetailRow>
              <DetailRow label={strings.ColReplies}>{d.replies}</DetailRow>
            </DetailList>
            {d.excerpt && <p className={styles.post}>{d.excerpt}</p>}

            <h3 className={styles.repliesTitle}>{strings.ColReplies}</h3>
            {this.state.repliesError && <p className={styles.panelNote}>{`${strings.RepliesError} ${this.state.repliesError}`}</p>}
            {!replies && <Spinner size={SpinnerSize.small} label={strings.LoadingReplies} />}
            {replies && !replies.length && !this.state.repliesError && <p className={styles.panelNote}>{strings.NoReplies}</p>}
            {replies && replies.length > 0 &&
              <ol className={styles.replyList}>
                {replies.map((r: IDiscussionReply) =>
                  <li key={r.id} className={styles.reply}>
                    <p className={styles.replyMeta}>
                      <strong>{r.author}</strong>{` · ${formatActivity(r.created, strings.Today)}`}
                      {r.id === d.bestAnswerId && <Pill tone='success' className={styles.status}><span>{strings.BestAnswer}</span></Pill>}
                    </p>
                    <p className={styles.replyBody}>{r.body}</p>
                  </li>)}
              </ol>}
            {replies && replies.length < d.replies && <p className={styles.panelNote}>{strings.NestedRepliesNote}</p>}

            {this.props.canAdd &&
              <div className={styles.replyBox}>
                <h3 className={styles.repliesTitle}>{strings.ReplyTitle}</h3>
                <ReplyForm key={d.id} isMock={this.props.isMock} onSave={(body: string) => this._reply(d, body)} />
              </div>}

            {threadUrl &&
              <div className={styles.panelActions}>
                <ActionButton variant='subtle' href={threadUrl}>{strings.ReplyInSharePoint}</ActionButton>
              </div>}
          </div>}
      </SidePanel>
    );
  }

  private _visibleTopics(): IDiscussion[] {
    const tab: DiscussionsTab = this.state.tab;
    const topics: IDiscussion[] = this.props.discussions.filter((d: IDiscussion) =>
      tab === 'mine' ? d.authorId === this.props.currentUserId
        : tab === 'unanswered' ? !d.isAnswered && d.replies === 0
          : true);
    const sort: DiscussionsSort = this.state.sort;
    return topics.sort((a: IDiscussion, b: IDiscussion) => {
      // Pinned topics stay on top in every order
      if (a.pinned !== b.pinned) { return a.pinned ? -1 : 1; }
      if (sort === 'replies') { return b.replies - a.replies; }
      if (sort === 'newest') { return time(b.created) - time(a.created); }
      return time(b.lastUpdated) - time(a.lastUpdated);
    });
  }

  private _renderRow(d: IDiscussion): JSX.Element {
    const status: DiscussionStatus = discussionStatus(d);
    return (
      <tr key={d.id}>
        <td className={styles.topicCol}>
          <button type='button' className={styles.title} onClick={() => this._open(d)}>{d.title}</button>
          <span className={styles.meta}>{`${d.author} · ${formatDate(d.created)}`}</span>
        </td>
        <td className={styles.repliesCol}>
          <span className={styles.replies}>
            <Icon name='reply' />
            <span>{d.replies}</span>
            <span className={styles.srOnly}>{d.replies === 1 ? strings.Reply : strings.Replies}</span>
          </span>
        </td>
        <td className={styles.activityCol}>
          <span className={styles.activity}>{formatActivity(d.lastUpdated, strings.Today)}</span>
          <span className={styles.meta}>{d.lastReplyBy || d.author}</span>
        </td>
        <td className={styles.statusCol}>
          <Pill tone={STATUS_TONE[status]} className={styles.status}>
            {status === 'Pinned' && <Icon name='pin' />}
            <span>{STATUS_TEXT[status]}</span>
          </Pill>
        </td>
      </tr>
    );
  }
}
