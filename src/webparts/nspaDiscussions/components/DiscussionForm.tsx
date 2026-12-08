import * as React from 'react';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { Toggle } from 'office-ui-fabric-react/lib/Toggle';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaDiscussionsWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './DiscussionForm.module.scss';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import { IDiscussionDraft } from '../../../models/discussions/Discussion';

export interface IDiscussionFormProps {
  isMock: boolean;
  onSave: (draft: IDiscussionDraft) => Promise<void>;
  onCancel: () => void;
}

export interface IDiscussionFormState {
  title: string;
  body: string;
  isQuestion: boolean;
  submitted: boolean;
  saving: boolean;
  error?: string;
}

/** "New discussion" form shown in the side panel (subject, message, question). */
export class DiscussionForm extends React.Component<IDiscussionFormProps, IDiscussionFormState> {
  constructor(props: IDiscussionFormProps) {
    super(props);
    this.state = { title: '', body: '', isQuestion: false, submitted: false, saving: false };
  }

  public render(): React.ReactElement<IDiscussionFormProps> {
    const s: IDiscussionFormState = this.state;
    return (
      <form className={styles.form} noValidate={true} onSubmit={(e: React.FormEvent<HTMLFormElement>) => this._onSubmit(e)}>
        <TextField label={strings.FieldSubject} required={true} value={s.title}
          errorMessage={s.submitted && !s.title.trim() ? common.Required : undefined}
          onChanged={(v: string) => this.setState({ title: v })} />
        <TextField label={strings.FieldBody} required={true} multiline={true} rows={8} value={s.body}
          errorMessage={s.submitted && !s.body.trim() ? common.Required : undefined}
          onChanged={(v: string) => this.setState({ body: v })} />
        <Toggle label={strings.FieldQuestion} checked={s.isQuestion} onText={strings.Yes} offText={strings.No}
          onChanged={(checked: boolean) => this.setState({ isQuestion: checked })} />
        <p className={styles.hint}>{strings.QuestionHint}</p>

        {s.error && <MessageBar messageBarType={MessageBarType.error}>{`${common.SaveError} ${s.error}`}</MessageBar>}
        {this.props.isMock && <p className={styles.hint}>{common.MockSaveNote}</p>}

        <div className={styles.buttons}>
          <ActionButton type='submit' disabled={s.saving}>{s.saving ? common.Saving : strings.Post}</ActionButton>
          <ActionButton variant='subtle' onClick={this.props.onCancel} disabled={s.saving}>{common.Cancel}</ActionButton>
        </div>
      </form>
    );
  }

  private _onSubmit(e: React.FormEvent<HTMLFormElement>): void {
    e.preventDefault();
    const s: IDiscussionFormState = this.state;
    this.setState({ submitted: true });
    if (!s.title.trim() || !s.body.trim()) { return; }
    this.setState({ saving: true, error: undefined });
    this.props.onSave({ title: s.title.trim(), body: s.body.trim(), isQuestion: s.isQuestion })
      .catch((err: Error) => this.setState({ saving: false, error: err.message }));
  }
}
