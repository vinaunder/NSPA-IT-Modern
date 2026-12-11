import * as React from 'react';

import styles from './NewsCard.module.scss';
import { formatDate } from '../../common/format';
import { INewsItem } from '../../models/news/NewsItem';

export interface INewsCardProps {
  item: INewsItem;
  /** Shows the summary (page description) under the title. */
  showSummary?: boolean;
  /** Heading level of the title (h3 by default). */
  headingLevel?: 2 | 3 | 4;
}

/** Figma: NSPA / OOTB / News card (9:481). A link to the article when it has a URL. */
export class NewsCard extends React.Component<INewsCardProps, {}> {
  public render(): React.ReactElement<INewsCardProps> {
    const n: INewsItem = this.props.item;
    const eyebrow: string = [n.category, n.audience].filter((x: string) => !!x).join(' · ');
    const meta: string = [formatDate(n.published).toUpperCase(), n.source].filter((x: string) => !!x).join('  /  ');
    const Heading: string = `h${this.props.headingLevel || 3}`;
    // Background image instead of object-fit (IE11). The title already names the article.
    const media: JSX.Element = n.imageUrl
      ? <div className={styles.media} style={{ backgroundImage: `url("${n.imageUrl.replace(/"/g, '%22')}")` }}
          role={n.imageAlt ? 'img' : undefined} aria-label={n.imageAlt || undefined} aria-hidden={n.imageAlt ? undefined : true} />
      : <div className={styles.mediaFallback} aria-hidden='true' />;
    const copy: JSX.Element = (
      <div className={styles.copy}>
        {eyebrow && <p className={styles.eyebrow}>{eyebrow}</p>}
        {React.createElement(Heading, { className: styles.title }, n.title)}
        {this.props.showSummary && n.summary && <p className={styles.summary}>{n.summary}</p>}
        <p className={styles.meta}>{meta}</p>
      </div>
    );
    return n.url
      ? <a className={styles.card} href={n.url}>{media}{copy}</a>
      : <article className={styles.card}>{media}{copy}</article>;
  }
}
