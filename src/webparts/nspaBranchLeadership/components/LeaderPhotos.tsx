import * as React from 'react';
import { DefaultButton } from 'office-ui-fabric-react/lib/Button';
import * as strings from 'NspaBranchLeadershipWebPartStrings';

import styles from './LeaderPhotos.module.scss';

export interface ILeaderPhotoPerson {
  login: string;
  name: string;
}

export interface ILeaderPhotosProps {
  people: ILeaderPhotoPerson[];
  /** Uploaded photo URL by login. */
  photos: { [login: string]: string };
  /** Uploads the file and returns its URL; rejects with a message to show. */
  upload: (file: File, person: ILeaderPhotoPerson) => Promise<string>;
  onChange: (photos: { [login: string]: string }) => void;
  /** Shown instead of the people (e.g. uploads are not possible in the local workbench). */
  note?: string;
}

export interface ILeaderPhotosState {
  photos: { [login: string]: string };
  /** Login being uploaded. */
  busy?: string;
  error?: string;
}

/**
 * Property pane field: one row per picked leader with the photo in use and "Upload photo" / "Remove".
 * An uploaded photo replaces the User Profile picture on the web part.
 */
export class LeaderPhotos extends React.Component<ILeaderPhotosProps, ILeaderPhotosState> {
  private _inputs: { [login: string]: HTMLInputElement } = {};

  constructor(props: ILeaderPhotosProps) {
    super(props);
    this.state = { photos: props.photos || {} };
  }

  public componentWillReceiveProps(next: ILeaderPhotosProps): void {
    if (next.photos !== this.props.photos) { this.setState({ photos: next.photos || {} }); }
  }

  public render(): React.ReactElement<ILeaderPhotosProps> {
    const p: ILeaderPhotosProps = this.props;
    return (
      <div className={styles.field}>
        <p className={styles.label}>{strings.PhotosLabel}</p>
        {p.note && <p className={styles.help}>{p.note}</p>}
        {!p.note && !p.people.length && <p className={styles.help}>{strings.PhotosNoPeople}</p>}
        {!p.note && p.people.map((person: ILeaderPhotoPerson) => this._renderRow(person))}
        {!p.note && !!p.people.length && <p className={styles.help}>{strings.PhotosHelp}</p>}
        {this.state.error && <p className={styles.error} role='alert'>{this.state.error}</p>}
      </div>
    );
  }

  private _renderRow(person: ILeaderPhotoPerson): JSX.Element {
    const url: string = this.state.photos[person.login];
    const busy: boolean = this.state.busy === person.login;
    return (
      <div className={styles.row} key={person.login}>
        {url
          ? <div className={styles.preview} style={{ backgroundImage: `url("${url}")` }} role='presentation' />
          : <div className={styles.empty}>{strings.PhotosProfile}</div>}
        <div className={styles.person}>
          <span className={styles.name}>{person.name}</span>
          <div className={styles.actions}>
            <input type='file' accept='image/jpeg,image/png,image/gif' className={styles.input} tabIndex={-1} aria-hidden='true'
              ref={(input: HTMLInputElement) => { this._inputs[person.login] = input; }}
              onChange={(e: React.FormEvent<HTMLInputElement>) => this._onFile(person, e.currentTarget)} />
            <DefaultButton text={busy ? strings.PhotosUploading : strings.PhotosUpload} disabled={!!this.state.busy}
              ariaLabel={`${strings.PhotosUpload}: ${person.name}`}
              onClick={() => this._inputs[person.login] && this._inputs[person.login].click()} />
            {url && <DefaultButton text={strings.PhotosRemove} disabled={!!this.state.busy}
              ariaLabel={`${strings.PhotosRemove}: ${person.name}`}
              onClick={() => this._set(person.login, undefined)} />}
          </div>
        </div>
      </div>
    );
  }

  private _onFile(person: ILeaderPhotoPerson, input: HTMLInputElement): void {
    const file: File = input.files && input.files[0];
    input.value = ''; // the same file can be picked again
    if (!file) { return; }
    this.setState({ busy: person.login, error: undefined });
    this.props.upload(file, person)
      .then((url: string) => {
        this.setState({ busy: undefined });
        this._set(person.login, url);
      })
      .catch((e: Error) => this.setState({ busy: undefined, error: e.message }));
  }

  private _set(login: string, url: string): void {
    const photos: { [login: string]: string } = {};
    Object.keys(this.state.photos).forEach((key: string) => { photos[key] = this.state.photos[key]; });
    if (url) { photos[login] = url; } else { delete photos[login]; }
    this.setState({ photos });
    this.props.onChange(photos);
  }
}
