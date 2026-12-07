import * as React from 'react';
import * as strings from 'NspaDocumentLibraryWebPartStrings';

import styles from './NspaDocumentLibrary.module.scss';
import { FileTypeIcon } from '../../../components/FileTypeIcon/FileTypeIcon';
import { ILibraryDocument } from '../../../models/libraryDocuments/LibraryDocument';
import { isListSelected } from '../../../common/ListRepository';

export interface INspaDocumentLibraryProps {
  title: string;
  documents: ILibraryDocument[];
  showActions: boolean;
  listId: string;
  webUrl: string;
  /** Server-relative URL of the library (undefined in mock mode). */
  getListUrl: () => Promise<string>;
}

export interface INspaDocumentLibraryState {
  listUrl?: string;
}

/** Figma: NSPA / Library / Document Library (9:542). */
export default class NspaDocumentLibrary extends React.Component<INspaDocumentLibraryProps, INspaDocumentLibraryState> {
  constructor(props: INspaDocumentLibraryProps) {
    super(props);
    this.state = {};
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
  }

  public render(): React.ReactElement<INspaDocumentLibraryProps> {
    return (
      <section className={styles.nspaDocumentLibrary}>
        <div className={styles.header}>
          {this.props.title && <h2 className={styles.title}>{this.props.title}</h2>}
          {this.props.showActions && this._renderActions()}
        </div>
        <table className={styles.table}>
          <thead>
            <tr>
              <th scope='col' className={styles.nameColumn}>{strings.ColumnName}</th>
              <th scope='col' className={styles.versionColumn}>{strings.ColumnVersion}</th>
              <th scope='col' className={styles.checkoutColumn}>{strings.ColumnCheckout}</th>
              <th scope='col' className={styles.classificationColumn}>{strings.ColumnClassification}</th>
            </tr>
          </thead>
          <tbody>
            {this.props.documents.map((d: ILibraryDocument) => (
              <tr key={d.id}>
                <td className={styles.nameColumn}>
                  <a className={styles.name} href={d.url}>
                    <FileTypeIcon fileType={d.fileType} />
                    <span>{d.name}</span>
                  </a>
                </td>
                <td className={styles.versionColumn}>{d.version}</td>
                <td className={styles.checkoutColumn}>
                  {d.checkedOutBy
                    ? <span title={`${strings.CheckedOutBy} ${d.checkedOutBy}`}>{strings.CheckedOut}</span>
                    : strings.CheckedIn}
                </td>
                <td className={styles.classificationColumn}>{d.classification}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </section>
    );
  }

  /** "+ New  ↑ Upload  ⌄ All documents" — links to the library pages (hidden in mock mode). */
  private _renderActions(): JSX.Element {
    const listUrl: string = this.state.listUrl;
    if (!listUrl || !isListSelected(this.props.listId)) { return undefined; }
    const upload: string = `${this.props.webUrl}/_layouts/15/Upload.aspx?List=${encodeURIComponent(`{${this.props.listId}}`)}`;
    return (
      <ul className={styles.actions}>
        <li><a href={listUrl}><span aria-hidden='true'>+ </span>{strings.New}</a></li>
        <li><a href={upload}><span aria-hidden='true'>↑ </span>{strings.Upload}</a></li>
        <li><a href={`${listUrl}/Forms/AllItems.aspx`}><span aria-hidden='true'>⌄ </span>{strings.AllDocuments}</a></li>
      </ul>
    );
  }
}
