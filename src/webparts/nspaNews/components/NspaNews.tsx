import * as React from 'react';

import styles from './NspaNews.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { formatDate } from '../../../common/format';
import { INewsItem } from '../../../models/news/NewsItem';

export interface INspaNewsProps {
  eyebrow: string;
  title: string;
  linkText: string;
  /** Empty = the list itself. */
  linkUrl: string;
  items: INewsItem[];
  getListUrl: () => Promise<string>;
}

export interface INspaNewsState {
  listUrl?: string;
}

/** Figma: Newsroom section (9:118) with NSPA / OOTB / News card (9:481). */
export default class NspaNews extends React.Component<INspaNewsProps, INspaNewsState> {
  constructor(props: INspaNewsProps) {
    super(props);
    this.state = {};
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
  }

  public render(): React.ReactElement<INspaNewsProps> {
    return (
      <section className={styles.nspaNews}>
        {this.props.title &&
          <SectionHeading eyebrow={this.props.eyebrow} title={this.props.title}
            linkText={this.props.linkText} linkUrl={this.props.linkUrl || this.state.listUrl} />}
        <ul className={styles.grid}>
          {this.props.items.map((n: INewsItem) => <li className={styles.cell} key={n.id}>{this._renderCard(n)}</li>)}
        </ul>
      </section>
    );
  }

  private _renderCard(n: INewsItem): JSX.Element {
    const eyebrow: string = [n.category, n.audience].filter((x: string) => !!x).join(' · ');
    const meta: string = [formatDate(n.published).toUpperCase(), n.source].filter((x: string) => !!x).join('  /  ');
    // Background image instead of object-fit (IE11). The title already names the article.
    const media: JSX.Element = n.imageUrl
      ? <div className={styles.media} style={{ backgroundImage: `url("${n.imageUrl.replace(/"/g, '%22')}")` }}
          role={n.imageAlt ? 'img' : undefined} aria-label={n.imageAlt || undefined} aria-hidden={n.imageAlt ? undefined : true} />
      : <div className={styles.mediaFallback} aria-hidden='true' />;
    const copy: JSX.Element = (
      <div className={styles.copy}>
        {eyebrow && <p className={styles.eyebrow}>{eyebrow}</p>}
        <h3 className={styles.title}>{n.title}</h3>
        <p className={styles.meta}>{meta}</p>
      </div>
    );
    return n.url
      ? <a className={styles.card} href={n.url}>{media}{copy}</a>
      : <article className={styles.card}>{media}{copy}</article>;
  }
}
