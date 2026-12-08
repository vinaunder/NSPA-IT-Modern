import * as React from 'react';
import * as strings from 'NspaAnnouncementsListWebPartStrings';

import styles from './NspaAnnouncementsList.module.scss';
import { PanelHeader } from '../../../components/PanelHeader/PanelHeader';
import { ViewTabs } from '../../../components/ViewTabs/ViewTabs';
import { SelectButton } from '../../../components/SelectButton/SelectButton';
import { Pill } from '../../../components/Pill/Pill';
import { Icon } from '../../../components/Icon/Icon';
import { css, formatDate, format } from '../../../common/format';
import { INewsItem } from '../../../models/news/NewsItem';

export interface INspaAnnouncementsListProps {
  eyebrow: string;
  title: string;
  description: string;
  showNewButton: boolean;
  announcements: INewsItem[];
  /** Server-relative URL of the list (undefined in mock mode). */
  getListUrl: () => Promise<string>;
}

export type AnnouncementsTab = 'published' | 'archived';

export interface INspaAnnouncementsListState {
  listUrl?: string;
  tab: AnnouncementsTab;
  sort: string;
}

function time(value: string): number {
  const t: number = value ? new Date(value).getTime() : 0;
  return isNaN(t) ? 0 : t;
}

/** Figma: NSPA / Announcements List (36:167). */
export default class NspaAnnouncementsList extends React.Component<INspaAnnouncementsListProps, INspaAnnouncementsListState> {
  private _id: string = `nspaAnnouncements${Math.floor(Math.random() * 1e9)}`;

  constructor(props: INspaAnnouncementsListProps) {
    super(props);
    this.state = { tab: 'published', sort: 'newest' };
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
  }

  public render(): React.ReactElement<INspaAnnouncementsListProps> {
    const p: INspaAnnouncementsListProps = this.props;
    const listUrl: string = this.state.listUrl;
    const archived: boolean = this.state.tab === 'archived';
    const items: INewsItem[] = this._visibleItems();

    return (
      <section className={styles.nspaAnnouncementsList}>
        <PanelHeader eyebrow={p.eyebrow} title={p.title} description={p.description}
          actionText={p.showNewButton ? strings.NewAnnouncement : undefined}
          actionUrl={listUrl ? `${listUrl}/NewForm.aspx` : undefined} />

        <div className={styles.viewControls}>
          <ViewTabs label={strings.ViewsLabel} controls={this._id} selectedKey={this.state.tab}
            tabs={[{ key: 'published', text: strings.TabPublished }, { key: 'archived', text: strings.TabArchived }]}
            onChange={(key: string) => this.setState({ tab: key as AnnouncementsTab })} />
          <SelectButton label={strings.SortLabel} selectedKey={this.state.sort}
            options={[{ key: 'newest', text: strings.SortNewest }, { key: 'oldest', text: strings.SortOldest }]}
            onChange={(key: string) => this.setState({ sort: key })} />
        </div>

        <div id={this._id} role='tabpanel'>
          {items.length
            ? <ul className={styles.list}>{items.map((n: INewsItem) => this._renderItem(n, archived))}</ul>
            : <p className={styles.empty}>{archived ? strings.NoArchived : strings.NoPublished}</p>}
        </div>

        <p className={styles.footer} aria-live='polite'>
          {format(archived ? strings.ShowingArchived : strings.ShowingPublished, items.length)}
        </p>
      </section>
    );
  }

  private _visibleItems(): INewsItem[] {
    const now: number = new Date().getTime();
    const archived: boolean = this.state.tab === 'archived';
    const direction: number = this.state.sort === 'oldest' ? 1 : -1;
    return this.props.announcements
      .filter((n: INewsItem) => (!!n.expires && time(n.expires) < now) === archived)
      .sort((a: INewsItem, b: INewsItem) => {
        // Pinned announcements lead the Published tab
        if (!archived && !!a.pinned !== !!b.pinned) { return a.pinned ? -1 : 1; }
        return direction * (time(a.published) - time(b.published));
      });
  }

  private _renderItem(n: INewsItem, archived: boolean): JSX.Element {
    const pinned: boolean = !archived && !!n.pinned;
    const meta: string = [n.source, formatDate(n.published)].filter((x: string) => !!x).join(' · ');
    const url: string = n.url && n.url !== '#' ? n.url : undefined;
    return (
      <li key={n.id} className={css(styles.item, pinned && styles.pinned)}>
        <div className={styles.details}>
          {(pinned || n.category) &&
            <div className={styles.labels}>
              {pinned && <Pill tone='info' className={styles.pin}><Icon name='pin' /><span>{strings.Pinned}</span></Pill>}
              {n.category && <span className={styles.category}>{n.category}</span>}
            </div>}
          <h3 className={styles.title}>
            {url ? <a href={url}>{n.title}</a> : n.title}
          </h3>
          {n.summary && <p className={styles.summary}>{n.summary}</p>}
          {meta && <p className={styles.meta}>{meta}</p>}
        </div>
        {url &&
          // Same destination as the title link: hidden from the keyboard and screen readers
          <a className={styles.open} href={url} tabIndex={-1} aria-hidden={true} title={format(strings.Open, n.title)}>
            <Icon name='chevron-right' />
          </a>}
      </li>
    );
  }
}
