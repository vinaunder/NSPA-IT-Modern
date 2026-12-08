import * as React from 'react';
import * as strings from 'NspaEventsWebPartStrings';

import styles from './NspaEvents.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { IEventItem } from '../../../models/events/EventItem';
import { downloadIcs } from '../../../common/ics';

function pad(n: number): string { return n < 10 ? `0${n}` : `${n}`; }

const MONTHS: string[] = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

export interface INspaEventsProps {
  title: string;
  events: IEventItem[];
  timeZoneLabel: string;
  showAddToCalendar: boolean;
  /** .ics URL per item; undefined in mock mode (the file is built in the browser). */
  icsUrl?: (id: number) => string;
}

/** Figma: NSPA / OOTB / Event card (9:501), "Upcoming Industry Days" column (9:1651). */
export default class NspaEvents extends React.Component<INspaEventsProps, {}> {
  public render(): React.ReactElement<INspaEventsProps> {
    return (
      <section className={styles.nspaEvents}>
        {this.props.title && <SectionHeading title={this.props.title} level={3} />}
        <ul className={styles.list}>
          {this.props.events.map((e: IEventItem) => <li className={styles.cell} key={e.id}>{this._renderCard(e)}</li>)}
        </ul>
      </section>
    );
  }

  private _renderCard(e: IEventItem): JSX.Element {
    const start: Date = new Date(e.start);
    const time: string = e.allDay
      ? strings.AllDay
      : [`${pad(start.getHours())}:${pad(start.getMinutes())}`, this.props.timeZoneLabel].filter((x: string) => !!x).join(' ');
    const details: string = [time, e.location].filter((x: string) => !!x).join('  ·  ');
    return (
      <div className={styles.card}>
        <p className={styles.dateBadge}>
          <span className={styles.day}>{pad(start.getDate())}</span>
          <span className={styles.month}>{MONTHS[start.getMonth()]}</span>
        </p>
        <div className={styles.details}>
          <h4 className={styles.title}>{e.title}</h4>
          <p className={styles.when}>{details}</p>
          {this.props.showAddToCalendar && this._renderAddToCalendar(e)}
        </div>
      </div>
    );
  }

  private _renderAddToCalendar(e: IEventItem): JSX.Element {
    const label: string = `${strings.AddToCalendarFor} ${e.title}`;
    const text: JSX.Element[] = [<span key='t'>{strings.AddToCalendar}</span>, <span key='a' aria-hidden='true'>{'  →'}</span>];
    if (this.props.icsUrl) {
      return <a className={styles.calendarLink} href={this.props.icsUrl(e.id)} aria-label={label}>{text}</a>;
    }
    return <button type='button' className={styles.calendarLink} aria-label={label} onClick={() => this._download(e)}>{text}</button>;
  }

  /** Mock mode: the .ics is built in the browser. */
  private _download(e: IEventItem): void {
    downloadIcs({ id: e.id, title: e.title, start: new Date(e.start), end: e.end ? new Date(e.end) : undefined, location: e.location });
  }
}
