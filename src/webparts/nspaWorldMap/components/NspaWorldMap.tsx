import * as React from 'react';
import * as strings from 'NspaWorldMapWebPartStrings';
import styles from './NspaWorldMap.module.scss';
import { Pill } from '../../../components/Pill/Pill';
import { css } from '../../../common/format';
import { ILocation, MAP_WIDTH, MAP_HEIGHT } from '../../../models/locations/Location';

const mapImage: string = require('../assets/nato-north-atlantic.svg');

export const NATO_MEMBERS: string[] = [
  'Albania', 'Belgium', 'Bulgaria', 'Canada', 'Croatia', 'Czechia', 'Denmark', 'Estonia', 'Finland', 'France', 'Germany',
  'Greece', 'Hungary', 'Iceland', 'Italy', 'Latvia', 'Lithuania', 'Luxembourg', 'Montenegro', 'Netherlands', 'North Macedonia',
  'Norway', 'Poland', 'Portugal', 'Romania', 'Slovakia', 'Slovenia', 'Spain', 'Sweden', 'Türkiye', 'United Kingdom', 'United States'
];

export interface INspaWorldMapProps {
  title: string;
  locations: ILocation[];
}

export interface INspaWorldMapState {
  selected: string;
}

/**
 * Figma: NSPA / SPFx / WorldMap (9:1182). Natural Earth artwork (public domain),
 * keyboard-operable location markers and a full text alternative.
 */
export default class NspaWorldMap extends React.Component<INspaWorldMapProps, INspaWorldMapState> {
  constructor(props: INspaWorldMapProps) {
    super(props);
    this.state = { selected: props.locations.length ? props.locations[0].key : undefined };
  }

  public render(): React.ReactElement<INspaWorldMapProps> {
    const selected: ILocation = this.props.locations.filter((l: ILocation) => l.key === this.state.selected)[0];
    return (
      <section className={styles.nspaWorldMap}>
        <div className={styles.card}>
          <div className={styles.header}>
            <h2 className={styles.title}>{this.props.title || strings.DefaultTitle.replace('{0}', String(NATO_MEMBERS.length))}</h2>
            <Pill tone='info'>{strings.MemberCountries}</Pill>
            <Pill tone='success'>{strings.NspaLocations}</Pill>
          </div>

          <div className={styles.stage}>
            <div className={styles.mapFrame}>
              <img className={styles.map} src={mapImage} width={968} height={320} alt='' role='presentation' />
              {this.props.locations.map((l: ILocation) =>
                <button key={l.key} type='button'
                  className={css(styles.marker, l.key === this.state.selected && styles.markerSelected)}
                  style={{ left: `${l.x / MAP_WIDTH * 100}%`, top: `${l.y / MAP_HEIGHT * 100}%` }}
                  aria-pressed={l.key === this.state.selected} aria-label={l.description}
                  onClick={() => this.setState({ selected: l.key })} />)}
            </div>
          </div>

          <p className={styles.locations}>
            <span className={styles.locationsLabel}>{strings.PublicLocations}</span>
            {this.props.locations.map((l: ILocation) =>
              <span key={l.key}>
                {'   ·   '}
                <button type='button' className={css(styles.locationButton, l.key === this.state.selected && styles.locationSelected)}
                  aria-pressed={l.key === this.state.selected} onClick={() => this.setState({ selected: l.key })}>
                  {l.label}
                </button>
              </span>)}
          </p>

          <p className={styles.selection} aria-live='polite'>
            {selected ? `${strings.Selected}: ${selected.description}` : ''}
          </p>

          <p className={styles.alternative}>
            {`${strings.TextAlternative} · ${NATO_MEMBERS.join(', ')}.`}
          </p>
        </div>
      </section>
    );
  }
}
