import * as React from 'react';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import * as strings from 'NspaCalendarWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './NspaCalendar.module.scss';
import { PanelHeader } from '../../../components/PanelHeader/PanelHeader';
import { SelectButton } from '../../../components/SelectButton/SelectButton';
import { Icon } from '../../../components/Icon/Icon';
import { SidePanel, DetailList, DetailRow } from '../../../components/SidePanel/SidePanel';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import { EventForm } from './EventForm';
import { downloadIcs } from '../../../common/ics';
import { css, format, addDays, formatDate } from '../../../common/format';
import { IEventItem, IEventDraft, EVENT_CATEGORIES } from '../../../models/events/EventItem';

export interface INspaCalendarProps {
  eyebrow: string;
  title: string;
  description: string;
  showNewButton: boolean;
  showLegend: boolean;
  isMock: boolean;
  /** Events overlapping [start, end). A new function reloads the period. */
  loadRange: (start: Date, end: Date) => Promise<IEventItem[]>;
  /** Show "New event" (mock mode, or the user can add items). */
  canAdd: boolean;
  /** Saves a new event (mock mode: kept on the page only). The calendar reloads afterwards. */
  createEvent: (draft: IEventDraft) => Promise<void>;
  /** .ics of a saved event (owssvr.dll); undefined in mock mode (built in the browser). */
  icsUrl?: (id: number) => string;
  /** Server-relative URL of the list (undefined in mock mode). */
  getListUrl: () => Promise<string>;
}

export type CalendarView = 'month' | 'week';

export interface INspaCalendarState {
  view: CalendarView;
  /** Any day inside the period shown. */
  cursor: Date;
  events?: IEventItem[];
  error?: string;
  listUrl?: string;
  /** Event shown in the side panel. */
  selected?: IEventItem;
  /** Day of the "New event" form (undefined = form closed). */
  newEventDate?: Date;
}

interface IDay {
  date: Date;
  inPeriod: boolean;
  weekend: boolean;
  today: boolean;
  events: IEventItem[];
}

const MONTHS: string[] = strings.Months.split(',');
const DAYS_SHORT: string[] = strings.WeekDaysShort.split(',');
const DAYS_LONG: string[] = strings.WeekDaysLong.split(',');
const MAX_CHIPS: number = 3;

/** Figma chip colours by category: Briefing = bluewash, Deadline = pending, Agency update = success. */
const CATEGORY_CLASS: string[] = [styles.briefing, styles.deadline, styles.update];

function startOfDay(d: Date): Date { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }

function sameDay(a: Date, b: Date): boolean {
  return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

/** Monday on or before `d`. */
function startOfWeek(d: Date): Date { return addDays(startOfDay(d), -((d.getDay() + 6) % 7)); }

/**
 * Event date → local Date. All-day events are returned by SharePoint as UTC midnight of the
 * calendar day, so only their date part is used.
 */
function eventDate(value: string, allDay: boolean): Date {
  if (!value) { return undefined; }
  const m: RegExpMatchArray = allDay ? value.match(/^(\d{4})-(\d{2})-(\d{2})/) : null;
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date(value);
}

function pad(n: number): string { return n < 10 ? `0${n}` : `${n}`; }

function timeOf(d: Date): string { return `${pad(d.getHours())}:${pad(d.getMinutes())}`; }

/** Figma: NSPA / Calendar (36:150). */
export default class NspaCalendar extends React.Component<INspaCalendarProps, INspaCalendarState> {
  private _request: number = 0;

  constructor(props: INspaCalendarProps) {
    super(props);
    this.state = { view: 'month', cursor: startOfDay(new Date()) };
  }

  public componentDidMount(): void {
    this.props.getListUrl()
      .then((listUrl: string) => this.setState({ listUrl }))
      .catch(() => undefined);
    this._load(this.props, this.state);
  }

  public componentWillReceiveProps(next: INspaCalendarProps): void {
    if (next.loadRange !== this.props.loadRange) {
      this._load(next, this.state);
      next.getListUrl().then((listUrl: string) => this.setState({ listUrl })).catch(() => undefined);
    }
  }

  public componentWillUnmount(): void { this._request++; }

  public render(): React.ReactElement<INspaCalendarProps> {
    const p: INspaCalendarProps = this.props;
    const s: INspaCalendarState = this.state;
    const isMonth: boolean = s.view === 'month';
    const weeks: IDay[][] = this._weeks();

    return (
      <section className={styles.nspaCalendar}>
        <PanelHeader divider={true} eyebrow={p.eyebrow} title={p.title} description={p.description}
          actionText={p.showNewButton && p.canAdd ? strings.NewEvent : undefined}
          onAction={() => this._openNew()} />

        <div className={styles.navigation}>
          <h3 className={styles.period} aria-live='polite'>{this._periodLabel(weeks)}</h3>
          <div className={styles.controls}>
            <button type='button' className={styles.control} onClick={() => this._go(0)}>{strings.Today}</button>
            <button type='button' className={styles.control} onClick={() => this._go(-1)}
              aria-label={isMonth ? strings.PreviousMonth : strings.PreviousWeek} title={isMonth ? strings.PreviousMonth : strings.PreviousWeek}>
              <Icon name='chevron-left' />
            </button>
            <button type='button' className={styles.control} onClick={() => this._go(1)}
              aria-label={isMonth ? strings.NextMonth : strings.NextWeek} title={isMonth ? strings.NextMonth : strings.NextWeek}>
              <Icon name='chevron-right' />
            </button>
            <SelectButton label={strings.ViewLabel} selectedKey={s.view}
              options={[{ key: 'month', text: strings.ViewMonth }, { key: 'week', text: strings.ViewWeek }]}
              onChange={(key: string) => this._setPeriod(key as CalendarView, s.cursor)} />
          </div>
        </div>

        {s.error && <div className={styles.message}><MessageBar messageBarType={MessageBarType.error}>{`${strings.LoadError} ${s.error}`}</MessageBar></div>}

        <table className={css(styles.grid, !isMonth && styles.week)} aria-busy={!s.events && !s.error}>
          <caption className={styles.srOnly}>{this._periodLabel(weeks)}</caption>
          <thead>
            <tr>{DAYS_SHORT.map((d: string, i: number) =>
              <th key={d} scope='col'><span aria-hidden={true}>{d}</span><span className={styles.srOnly}>{DAYS_LONG[i]}</span></th>)}</tr>
          </thead>
          <tbody>
            {weeks.map((week: IDay[]) =>
              <tr key={week[0].date.getTime()}>{week.map((day: IDay) => this._renderCell(day))}</tr>)}
          </tbody>
        </table>

        {this._renderAgenda(weeks)}

        {p.showLegend &&
          <div className={styles.legend}>
            <span className={styles.legendTitle}>{strings.Categories}</span>
            {EVENT_CATEGORIES.map((c: string, i: number) => <span key={c} className={css(styles.chip, CATEGORY_CLASS[i])}>{c}</span>)}
          </div>}

        {p.isMock && <p className={styles.note}>{common.MockDataNote}</p>}

        {this._renderDetails()}
        <SidePanel isOpen={!!s.newEventDate} title={strings.NewEvent} onDismiss={() => this.setState({ newEventDate: undefined })}>
          {s.newEventDate &&
            <EventForm initialDate={s.newEventDate} isMock={p.isMock} onSave={(d: IEventDraft) => this._save(d)}
              onCancel={() => this.setState({ newEventDate: undefined })} />}
        </SidePanel>
      </section>
    );
  }

  private _renderCell(day: IDay): JSX.Element {
    const extra: number = day.events.length - MAX_CHIPS;
    const visible: IEventItem[] = this.state.view === 'month' && extra > 0 ? day.events.slice(0, MAX_CHIPS - 1) : day.events;
    const hidden: number = day.events.length - visible.length;
    return (
      <td key={day.date.getTime()} className={css(styles.cell, (!day.inPeriod || day.weekend) && styles.muted)}>
        <span className={css(styles.date, !day.inPeriod && styles.outside, day.today && styles.today)}>
          {day.date.getDate()}
          {day.today && <span className={styles.srOnly}>{` (${strings.TodayLabel})`}</span>}
        </span>
        {visible.map((e: IEventItem) => this._renderChip(e))}
        {hidden > 0 &&
          <button type='button' className={styles.more} onClick={() => this._setPeriod('week', day.date)}>
            {format(strings.More, hidden)}
          </button>}
      </td>
    );
  }

  private _renderChip(e: IEventItem): JSX.Element {
    const index: number = EVENT_CATEGORIES.indexOf(e.category);
    const className: string = css(styles.chip, styles.event, index >= 0 ? CATEGORY_CLASS[index] : styles.other);
    const details: string = [this._timeLabel(e), e.location].filter((x: string) => !!x).join(' · ');
    const content: JSX.Element[] = [
      <span key='t'>{e.title}</span>,
      <span key='d' className={styles.srOnly}>{details ? `, ${details}` : ''}</span>
    ];
    return (
      <button key={e.id} type='button' className={className} title={details} onClick={() => this.setState({ selected: e })}>
        {content}
      </button>
    );
  }

  /** Side panel with the selected event. */
  private _renderDetails(): JSX.Element {
    const e: IEventItem = this.state.selected;
    const listUrl: string = this.state.listUrl;
    const index: number = e ? EVENT_CATEGORIES.indexOf(e.category) : -1;
    return (
      <SidePanel isOpen={!!e} title={e ? e.title : ''} onDismiss={() => this.setState({ selected: undefined })}
        eyebrow={e && e.category ? <span className={css(styles.chip, index >= 0 ? CATEGORY_CLASS[index] : styles.other)}>{e.category}</span> : undefined}>
        {e &&
          <div>
            <DetailList>
              <DetailRow label={strings.When}>{this._whenLabel(e)}</DetailRow>
              {e.location && <DetailRow label={strings.Where}>{e.location}</DetailRow>}
            </DetailList>
            {e.description && <p className={styles.description}>{e.description}</p>}
            <div className={styles.panelActions}>
              {this.props.icsUrl
                ? <ActionButton href={this.props.icsUrl(e.id)}>{strings.AddToCalendar}</ActionButton>
                : <ActionButton onClick={() => this._downloadIcs(e)}>{strings.AddToCalendar}</ActionButton>}
              {listUrl && <ActionButton variant='subtle' href={`${listUrl}/DispForm.aspx?ID=${e.id}`}>{common.OpenInSharePoint}</ActionButton>}
              {listUrl && this.props.canAdd &&
                <ActionButton variant='subtle' href={`${listUrl}/EditForm.aspx?ID=${e.id}`}>{common.EditInSharePoint}</ActionButton>}
            </div>
          </div>}
      </SidePanel>
    );
  }

  /** "Tue 17 Jun 2026 · 09:30–10:30", "5 Jun 2026 · All day", or a date range. */
  private _whenLabel(e: IEventItem): string {
    const start: Date = eventDate(e.start, e.allDay);
    const end: Date = eventDate(e.end, e.allDay) || start;
    const day: (d: Date) => string = (d: Date) => `${DAYS_SHORT[(d.getDay() + 6) % 7]} ${formatDate(d)}`;
    if (!sameDay(start, end)) {
      return e.allDay ? `${day(start)} – ${day(end)}` : `${day(start)} ${timeOf(start)} – ${day(end)} ${timeOf(end)}`;
    }
    return `${day(start)} · ${this._timeLabel(e)}`;
  }

  private _downloadIcs(e: IEventItem): void {
    downloadIcs({
      id: e.id, title: e.title, start: eventDate(e.start, e.allDay), end: eventDate(e.end, e.allDay),
      location: e.location, description: e.description
    });
  }

  /** "New event": on the selected day when it is in the period shown, else today (or the period's first day). */
  private _openNew(): void {
    const today: Date = startOfDay(new Date());
    const weeks: IDay[][] = this._weeks();
    const inPeriod: boolean = weeks.some((w: IDay[]) => w.some((d: IDay) => d.inPeriod && sameDay(d.date, today)));
    const c: Date = this.state.cursor;
    const first: Date = this.state.view === 'month' ? new Date(c.getFullYear(), c.getMonth(), 1) : startOfWeek(c);
    this.setState({ newEventDate: inPeriod ? today : first });
  }

  private _save(draft: IEventDraft): Promise<void> {
    return this.props.createEvent(draft).then(() => {
      // Show the period of the new event
      this._setPeriod(this.state.view, startOfDay(draft.start));
      this.setState({ newEventDate: undefined });
    });
  }

  /** Small screens: the days with events, as a list (the 7-column grid is hidden). */
  private _renderAgenda(weeks: IDay[][]): JSX.Element {
    const days: IDay[] = [];
    weeks.forEach((w: IDay[]) => w.forEach((d: IDay) => { if (d.inPeriod && d.events.length) { days.push(d); } }));
    return (
      <div className={styles.agenda}>
        {days.length
          ? <ul>
              {days.map((d: IDay) =>
                <li key={d.date.getTime()} className={styles.agendaDay}>
                  <span className={css(styles.date, d.today && styles.today)}>
                    {`${DAYS_SHORT[(d.date.getDay() + 6) % 7]} ${d.date.getDate()}`}
                  </span>
                  <div className={styles.agendaEvents}>{d.events.map((e: IEventItem) => this._renderChip(e))}</div>
                </li>)}
            </ul>
          : this.state.events && <p className={styles.empty}>{strings.NoEvents}</p>}
      </div>
    );
  }

  private _timeLabel(e: IEventItem): string {
    if (e.allDay) { return strings.AllDay; }
    const start: Date = eventDate(e.start, false);
    const end: Date = eventDate(e.end, false);
    if (!start || isNaN(start.getTime())) { return ''; }
    return end && !isNaN(end.getTime()) && end > start ? `${timeOf(start)}–${timeOf(end)}` : timeOf(start);
  }

  private _periodLabel(weeks: IDay[][]): string {
    const c: Date = this.state.cursor;
    if (this.state.view === 'month') { return `${MONTHS[c.getMonth()]} ${c.getFullYear()}`; }
    const first: Date = weeks[0][0].date;
    const last: Date = weeks[0][6].date;
    const start: string = first.getMonth() === last.getMonth() ? `${first.getDate()}` : `${first.getDate()} ${MONTHS[first.getMonth()]}`;
    return `${start} – ${last.getDate()} ${MONTHS[last.getMonth()]} ${last.getFullYear()}`;
  }

  /** The weeks on screen (Monday first) with their events. */
  private _weeks(): IDay[][] {
    const c: Date = this.state.cursor;
    const month: boolean = this.state.view === 'month';
    const first: Date = month ? startOfWeek(new Date(c.getFullYear(), c.getMonth(), 1)) : startOfWeek(c);
    const count: number = month ? Math.ceil((this._daysBefore(c) + this._daysInMonth(c)) / 7) : 1;
    const today: Date = new Date();
    const events: IEventItem[] = this.state.events || [];
    const weeks: IDay[][] = [];
    for (let w: number = 0; w < count; w++) {
      const week: IDay[] = [];
      for (let i: number = 0; i < 7; i++) {
        const date: Date = addDays(first, w * 7 + i);
        const next: Date = addDays(date, 1);
        week.push({
          date,
          inPeriod: !month || date.getMonth() === c.getMonth(),
          weekend: i >= 5,
          today: sameDay(date, today),
          events: events.filter((e: IEventItem) => {
            const start: Date = eventDate(e.start, e.allDay);
            const end: Date = eventDate(e.end, e.allDay) || start;
            return start && start < next && end >= date;
          })
        });
      }
      weeks.push(week);
    }
    return weeks;
  }

  private _daysBefore(c: Date): number { return (new Date(c.getFullYear(), c.getMonth(), 1).getDay() + 6) % 7; }

  private _daysInMonth(c: Date): number { return new Date(c.getFullYear(), c.getMonth() + 1, 0).getDate(); }

  /** -1 / +1 = previous / next period, 0 = today. */
  private _go(step: number): void {
    const c: Date = this.state.cursor;
    let next: Date;
    if (step === 0) {
      next = startOfDay(new Date());
    } else if (this.state.view === 'month') {
      next = new Date(c.getFullYear(), c.getMonth() + step, 1);
    } else {
      next = addDays(c, step * 7);
    }
    this._setPeriod(this.state.view, next);
  }

  private _setPeriod(view: CalendarView, cursor: Date): void {
    const state: INspaCalendarState = { ...this.state, view, cursor };
    this.setState({ view, cursor, events: undefined, error: undefined });
    this._load(this.props, state);
  }

  private _load(props: INspaCalendarProps, state: INspaCalendarState): void {
    const request: number = ++this._request;
    const c: Date = state.cursor;
    const start: Date = state.view === 'month' ? startOfWeek(new Date(c.getFullYear(), c.getMonth(), 1)) : startOfWeek(c);
    const end: Date = addDays(start, state.view === 'month' ? 42 : 7);
    props.loadRange(start, end)
      .then((events: IEventItem[]) => { if (request === this._request) { this.setState({ events }); } })
      .catch((e: Error) => { if (request === this._request) { this.setState({ events: [], error: e.message }); } });
  }
}
