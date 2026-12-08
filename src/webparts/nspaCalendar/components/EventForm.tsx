import * as React from 'react';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { Dropdown, IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { Toggle } from 'office-ui-fabric-react/lib/Toggle';
import { DatePicker, DayOfWeek, IDatePickerStrings } from 'office-ui-fabric-react/lib/DatePicker';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCalendarWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './EventForm.module.scss';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import { formatDate } from '../../../common/format';
import { IEventDraft, EVENT_CATEGORIES } from '../../../models/events/EventItem';

export interface IEventFormProps {
  /** Day the event starts on (the selected day, or today). */
  initialDate: Date;
  isMock: boolean;
  onSave: (draft: IEventDraft) => Promise<void>;
  onCancel: () => void;
}

export interface IEventFormState {
  title: string;
  category: string;
  allDay: boolean;
  startDate: Date;
  startTime: string;
  endDate: Date;
  endTime: string;
  location: string;
  description: string;
  /** Validation shown after the first save attempt. */
  submitted: boolean;
  saving: boolean;
  error?: string;
}

/** "00:00" … "23:30" */
const TIMES: IDropdownOption[] = [];
for (let m: number = 0; m < 24 * 60; m += 30) {
  const hh: string = `${Math.floor(m / 60) < 10 ? '0' : ''}${Math.floor(m / 60)}`;
  const text: string = `${hh}:${m % 60 === 0 ? '00' : '30'}`;
  TIMES.push({ key: text, text });
}

const MONTHS: string[] = strings.Months.split(',');
const DAYS_MON_FIRST: string[] = strings.WeekDaysLong.split(',');
const DAYS: string[] = [DAYS_MON_FIRST[6]].concat(DAYS_MON_FIRST.slice(0, 6)); // Fabric wants Sunday first

const DATE_STRINGS: IDatePickerStrings = {
  months: MONTHS,
  shortMonths: MONTHS.map((m: string) => m.substring(0, 3)),
  days: DAYS,
  shortDays: DAYS.map((d: string) => d.charAt(0)),
  goToToday: strings.GoToToday,
  isRequiredErrorMessage: common.Required
};

function at(date: Date, time: string): Date {
  const parts: string[] = time.split(':');
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), +parts[0], +parts[1]);
}

/** "New event" form shown in the side panel. Writes the built-in calendar columns + NspaEventCategory. */
export class EventForm extends React.Component<IEventFormProps, IEventFormState> {
  constructor(props: IEventFormProps) {
    super(props);
    this.state = {
      title: '', category: EVENT_CATEGORIES[0], allDay: false,
      startDate: props.initialDate, startTime: '09:00', endDate: props.initialDate, endTime: '10:00',
      location: '', description: '', submitted: false, saving: false
    };
  }

  public render(): React.ReactElement<IEventFormProps> {
    const s: IEventFormState = this.state;
    const titleError: string = s.submitted && !s.title.trim() ? common.Required : undefined;
    const endError: string = s.submitted && this._endBeforeStart() ? strings.EndBeforeStart : undefined;
    const categories: IDropdownOption[] = [{ key: '', text: strings.NoCategory }]
      .concat(EVENT_CATEGORIES.map((c: string) => ({ key: c, text: c })));

    return (
      <form className={styles.form} noValidate={true} onSubmit={(e: React.FormEvent<HTMLFormElement>) => this._onSubmit(e)}>
        <TextField label={strings.FieldTitle} required={true} value={s.title} errorMessage={titleError}
          onChanged={(v: string) => this.setState({ title: v })} />
        <Dropdown label={strings.FieldCategory} options={categories} selectedKey={s.category}
          onChanged={(o: IDropdownOption) => this.setState({ category: String(o.key) })} />
        <Toggle label={strings.AllDay} checked={s.allDay} onText={strings.Yes} offText={strings.No}
          onChanged={(checked: boolean) => this.setState({ allDay: checked })} />

        <div className={styles.dateRow}>
          <div className={styles.date}>
            <DatePicker label={strings.FieldStart} isRequired={true} value={s.startDate} strings={DATE_STRINGS}
              firstDayOfWeek={DayOfWeek.Monday} formatDate={formatDate}
              onSelectDate={(d: Date) => this._setStart(d)} />
          </div>
          {!s.allDay &&
            <div className={styles.time}>
              <Dropdown label={strings.FieldStartTime} options={TIMES} selectedKey={s.startTime}
                onChanged={(o: IDropdownOption) => this.setState({ startTime: String(o.key) })} />
            </div>}
        </div>
        <div className={styles.dateRow}>
          <div className={styles.date}>
            <DatePicker label={strings.FieldEnd} isRequired={true} value={s.endDate} strings={DATE_STRINGS}
              firstDayOfWeek={DayOfWeek.Monday} formatDate={formatDate}
              onSelectDate={(d: Date) => d && this.setState({ endDate: d })} />
          </div>
          {!s.allDay &&
            <div className={styles.time}>
              <Dropdown label={strings.FieldEndTime} options={TIMES} selectedKey={s.endTime}
                onChanged={(o: IDropdownOption) => this.setState({ endTime: String(o.key) })} />
            </div>}
        </div>
        {endError && <p className={styles.error} role='alert'>{endError}</p>}

        <TextField label={strings.FieldLocation} value={s.location} onChanged={(v: string) => this.setState({ location: v })} />
        <TextField label={strings.FieldDescription} multiline={true} rows={5} value={s.description}
          onChanged={(v: string) => this.setState({ description: v })} />

        {s.error && <MessageBar messageBarType={MessageBarType.error}>{`${common.SaveError} ${s.error}`}</MessageBar>}
        {this.props.isMock && <p className={styles.note}>{common.MockSaveNote}</p>}

        <div className={styles.buttons}>
          <ActionButton type='submit' disabled={s.saving}>{s.saving ? common.Saving : common.Save}</ActionButton>
          <ActionButton variant='subtle' onClick={this.props.onCancel} disabled={s.saving}>{common.Cancel}</ActionButton>
        </div>
      </form>
    );
  }

  /** Moving the start keeps the end on or after it. */
  private _setStart(d: Date): void {
    if (!d) { return; }
    this.setState({ startDate: d, endDate: this.state.endDate < d ? d : this.state.endDate });
  }

  private _draft(): IEventDraft {
    const s: IEventFormState = this.state;
    return {
      title: s.title.trim(),
      category: s.category,
      allDay: s.allDay,
      start: s.allDay ? at(s.startDate, '00:00') : at(s.startDate, s.startTime),
      end: s.allDay ? at(s.endDate, '00:00') : at(s.endDate, s.endTime),
      location: s.location.trim(),
      description: s.description.trim()
    };
  }

  private _endBeforeStart(): boolean {
    const d: IEventDraft = this._draft();
    return this.state.allDay ? d.end < d.start : d.end <= d.start;
  }

  private _onSubmit(e: React.FormEvent<HTMLFormElement>): void {
    e.preventDefault();
    this.setState({ submitted: true });
    if (!this.state.title.trim() || this._endBeforeStart()) { return; }
    this.setState({ saving: true, error: undefined });
    this.props.onSave(this._draft())
      .catch((err: Error) => this.setState({ saving: false, error: err.message }));
  }
}
