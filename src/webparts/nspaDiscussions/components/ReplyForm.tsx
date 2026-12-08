import * as React from 'react';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaDiscussionsWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './DiscussionForm.module.scss';
import { ActionButton } from '../../../components/ActionButton/ActionButton';

export interface IReplyFormProps {
  isMock: boolean;
  onSave: (body: string) => Promise<void>;
}

export interface IReplyFormState {
  body: string;
  submitted: boolean;
  saving: boolean;
  error?: string;
  /** "Reply posted" confirmation (announced to screen readers). */
  posted: boolean;
}

/** "Reply" box at the end of the discussion side panel. */
export class ReplyForm extends React.Component<IReplyFormProps, IReplyFormState> {
  constructor(props: IReplyFormProps) {
    super(props);
    this.state = { body: '', submitted: false, saving: false, posted: false };
  }

  public render(): React.ReactElement<IReplyFormProps> {
    const s: IReplyFormState = this.state;
    return (
      <form className={styles.form} noValidate={true} onSubmit={(e: React.FormEvent<HTMLFormElement>) => this._onSubmit(e)}>
        <TextField label={strings.YourReply} required={true} multiline={true} rows={4} value={s.body}
          errorMessage={s.submitted && !s.body.trim() ? common.Required : undefined}
          onChanged={(v: string) => this.setState({ body: v, posted: false })} />
        {s.error && <MessageBar messageBarType={MessageBarType.error}>{`${common.SaveError} ${s.error}`}</MessageBar>}
        {this.props.isMock && <p className={styles.hint}>{common.MockSaveNote}</p>}
        <div className={styles.buttons}>
          <ActionButton type='submit' disabled={s.saving}>{s.saving ? common.Saving : strings.PostReply}</ActionButton>
        </div>
        <p className={styles.hint} role='status'>{s.posted ? strings.ReplyPosted : ''}</p>
      </form>
    );
  }

  private _onSubmit(e: React.FormEvent<HTMLFormElement>): void {
    e.preventDefault();
    const body: string = this.state.body.trim();
    this.setState({ submitted: true, posted: false });
    if (!body) { return; }
    this.setState({ saving: true, error: undefined });
    this.props.onSave(body)
      .then(() => this.setState({ body: '', submitted: false, saving: false, posted: true }))
      .catch((err: Error) => this.setState({ saving: false, error: err.message }));
  }
}
