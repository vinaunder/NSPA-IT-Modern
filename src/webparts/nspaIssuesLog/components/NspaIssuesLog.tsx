import * as React from 'react';
import * as strings from 'NspaIssuesLogWebPartStrings';

import styles from './NspaIssuesLog.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { StatusBadge } from '../../../components/Pill/Pill';
import { FileTypeIcon } from '../../../components/FileTypeIcon/FileTypeIcon';
import { formatDate } from '../../../common/format';
import { IIssue } from '../../../models/issues/Issue';

export interface INspaIssuesLogProps {
  eyebrow: string;
  title: string;
  linkText: string;
  /** Empty = the list itself. */
  linkUrl: string;
  issues: IIssue[];
  /** Server-relative URL of the list (undefined in mock mode). */
  getListUrl: () => Promise<string>;
}

export interface INspaIssuesLogState {
  listUrl?: string;
}

/** Figma: NSPA / Issues log (9:846), heading "Issues log · Open issues →" (9:1891). */
export default class NspaIssuesLog extends React.Component<INspaIssuesLogProps, INspaIssuesLogState> {
  constructor(props: INspaIssuesLogProps) {
    super(props);
    this.state = {};
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
  }

  public render(): React.ReactElement<INspaIssuesLogProps> {
    const listUrl: string = this.state.listUrl;
    return (
      <section className={styles.nspaIssuesLog}>
        {this.props.title &&
          <SectionHeading eyebrow={this.props.eyebrow} title={this.props.title}
            linkText={this.props.linkText} linkUrl={this.props.linkUrl || listUrl} />}
        <table className={styles.table}>
          <thead>
            <tr>
              <th scope='col'>{strings.ColumnIssue}</th>
              <th scope='col' className={styles.ownerColumn}>{strings.ColumnOwner}</th>
              <th scope='col' className={styles.updatedColumn}>{strings.ColumnUpdated}</th>
              <th scope='col' className={styles.statusColumn}>{strings.ColumnStatus}</th>
            </tr>
          </thead>
          <tbody>
            {this.props.issues.map((i: IIssue) => {
              const label: string = `${i.reference} · ${i.title}`;
              return (
                <tr key={i.id}>
                  <td>
                    <span className={styles.issue}>
                      <FileTypeIcon />
                      {listUrl
                        ? <a href={`${listUrl}/DispForm.aspx?ID=${i.id}`}>{label}</a>
                        : <span>{label}</span>}
                    </span>
                  </td>
                  <td className={styles.ownerColumn}>{i.owner || strings.NoOwner}</td>
                  <td className={styles.updatedColumn}>{formatDate(i.updated)}</td>
                  <td className={styles.statusColumn}>
                    <span className={styles.status}>
                      <StatusBadge status={i.status} />
                      {i.priority && <span className={styles.priority}>{`${i.priority} ${strings.Priority}`}</span>}
                    </span>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </section>
    );
  }
}
