import * as React from 'react';
import {
  DocumentCard,
  DocumentCardPreview,
  DocumentCardTitle,
  DocumentCardActivity,
  IDocumentCardPreviewProps
} from 'office-ui-fabric-react/lib/DocumentCard';
import { ImageFit } from 'office-ui-fabric-react/lib/Image';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaDocumentCardsWebPartStrings';

import styles from './NspaDocumentCards.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { Pill } from '../../../components/Pill/Pill';
import { formatDate } from '../../../common/format';

import { IDocument } from '../../../models/documents/Document';

export interface INspaDocumentCardsProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  isSample: boolean;
  loadDocuments: () => Promise<IDocument[]>;
}

export interface INspaDocumentCardsState {
  documents: IDocument[];
  loading: boolean;
  error?: string;
}

export function formatSize(bytes: number): string {
  if (!bytes) { return ''; }
  if (bytes < 1024 * 1024) { return `${Math.round(bytes / 1024)} KB`; }
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/** Figma: Fluent UI DocumentCard (9:1025) — Publication / Policy. */
export default class NspaDocumentCards extends React.Component<INspaDocumentCardsProps, INspaDocumentCardsState> {
  constructor(props: INspaDocumentCardsProps) {
    super(props);
    this.state = { documents: [], loading: true };
  }

  public componentDidMount(): void { this._load(this.props); }

  public componentWillReceiveProps(next: INspaDocumentCardsProps): void {
    if (next.loadDocuments !== this.props.loadDocuments) { this._load(next); }
  }

  public render(): React.ReactElement<INspaDocumentCardsProps> {
    const s: INspaDocumentCardsState = this.state;
    return (
      <section className={styles.nspaDocumentCards}>
        {this.props.title &&
          <SectionHeading eyebrow={this.props.eyebrow} title={this.props.title} linkText={this.props.linkText} linkUrl={this.props.linkUrl} />}
        {this.props.isSample && <p className={styles.note}>{strings.SampleDataNote}</p>}
        {s.loading && <Spinner size={SpinnerSize.medium} label={strings.Loading} />}
        {s.error && <MessageBar messageBarType={MessageBarType.error}>{`${strings.LoadError} ${s.error}`}</MessageBar>}
        {!s.loading && !s.error && !s.documents.length && <p className={styles.note}>{strings.Empty}</p>}
        <div className={styles.grid}>
          {s.documents.map((d: IDocument) => this._renderCard(d))}
        </div>
      </section>
    );
  }

  private _renderCard(d: IDocument): JSX.Element {
    const preview: IDocumentCardPreviewProps = {
      previewImages: [{
        name: d.title,
        url: d.url,
        previewImageSrc: d.previewUrl,
        imageFit: ImageFit.cover,
        height: 88
      }]
    };
    const fileInfo: string = [d.fileType.toUpperCase(), formatSize(d.sizeBytes)].filter((x: string) => !!x).join(' · ');
    return (
      <div className={styles.cardWrapper} key={d.id}>
        <DocumentCard className={styles.card} onClickHref={d.url}>
          {d.previewUrl ? <DocumentCardPreview {...preview} /> : <div className={styles.previewFallback} aria-hidden='true' />}
          <div className={styles.content}>
            <Pill tone='info'>{fileInfo}</Pill>
            <DocumentCardTitle title={d.title} shouldTruncate={false} />
            <DocumentCardActivity
              activity={`${strings.Updated} ${formatDate(d.modified)} · ${d.author}`}
              people={[{ name: d.author, profileImageSrc: d.authorPhoto }]} />
          </div>
        </DocumentCard>
      </div>
    );
  }

  private _load(props: INspaDocumentCardsProps): void {
    this.setState({ loading: true, error: undefined });
    props.loadDocuments()
      .then((documents: IDocument[]) => this.setState({ documents, loading: false }))
      .catch((e: Error) => this.setState({ loading: false, error: e.message }));
  }
}
