import * as React from 'react';

import styles from './NspaNews.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { NewsCard } from '../../../components/NewsCard/NewsCard';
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
          {this.props.items.map((n: INewsItem) => <li className={styles.cell} key={n.id}><NewsCard item={n} /></li>)}
        </ul>
      </section>
    );
  }
}
