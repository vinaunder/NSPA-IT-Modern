import * as React from 'react';
import * as strings from 'NspaCarouselWebPartStrings';
import styles from './NspaCarousel.module.scss';

import { IHighlight } from '../../../models/highlights/Highlight';

export interface INspaCarouselProps {
  slides: IHighlight[];
  /** Off by default (Figma: "No autoplay by default"). */
  autoplay: boolean;
  intervalSeconds: number;
  label: string;
}

export interface INspaCarouselState {
  index: number;
  playing: boolean;
}

function pad(n: number): string { return n < 10 ? `0${n}` : String(n); }

/**
 * Figma: NSPA / SPFx / Carousel (9:1199). Previous / next, slide position and a
 * pause control whenever autoplay is enabled. Rotation stops on hover and focus.
 */
export default class NspaCarousel extends React.Component<INspaCarouselProps, INspaCarouselState> {
  private _timer: number;
  private _paused: boolean = false;

  constructor(props: INspaCarouselProps) {
    super(props);
    this.state = { index: 0, playing: props.autoplay };
  }

  public componentDidMount(): void { this._schedule(); }
  public componentWillUnmount(): void { window.clearInterval(this._timer); }

  public componentWillReceiveProps(next: INspaCarouselProps): void {
    if (next.autoplay !== this.props.autoplay) { this.setState({ playing: next.autoplay }); }
    if (this.state.index >= next.slides.length) { this.setState({ index: 0 }); }
  }

  public componentDidUpdate(prev: INspaCarouselProps, prevState: INspaCarouselState): void {
    if (prevState.playing !== this.state.playing || prev.intervalSeconds !== this.props.intervalSeconds) { this._schedule(); }
  }

  public render(): React.ReactElement<INspaCarouselProps> {
    const slides: IHighlight[] = this.props.slides;
    if (!slides.length) { return null; }
    const slide: IHighlight = slides[this.state.index];
    const count: number = slides.length;
    return (
      <section className={styles.nspaCarousel} aria-roledescription='carousel' aria-label={this.props.label}
        onMouseEnter={() => { this._paused = true; }} onMouseLeave={() => { this._paused = false; }}
        onFocus={() => { this._paused = true; }} onBlur={() => { this._paused = false; }}>
        <div className={styles.card}>
          <div className={styles.slide} role='group' aria-roledescription='slide'
            aria-label={`${pad(this.state.index + 1)} / ${pad(count)}`}
            aria-live={this.state.playing ? 'off' : 'polite'}>
            {slide.imageUrl
              ? <img className={styles.image} src={slide.imageUrl} alt={slide.imageAlt || ''} role={slide.imageAlt ? undefined : 'presentation'} />
              : <div className={styles.imageFallback} aria-hidden='true' />}
            <h3 className={styles.title}>
              {slide.linkUrl ? <a href={slide.linkUrl}>{slide.title}</a> : slide.title}
            </h3>
          </div>
          <div className={styles.controls}>
            <button type='button' className={styles.control} onClick={() => this._go(-1)} disabled={count < 2}>
              {`← ${strings.Previous}`}
            </button>
            <span className={styles.position}>{`${pad(this.state.index + 1)} / ${pad(count)}`}</span>
            {this.props.autoplay &&
              <button type='button' className={styles.control} aria-pressed={!this.state.playing}
                onClick={() => this.setState({ playing: !this.state.playing })}>
                {this.state.playing ? strings.Pause : strings.Play}
              </button>}
            <button type='button' className={styles.control} onClick={() => this._go(1)} disabled={count < 2}>
              {`${strings.Next} →`}
            </button>
          </div>
        </div>
      </section>
    );
  }

  private _go(delta: number): void {
    const count: number = this.props.slides.length;
    this.setState({ index: (this.state.index + delta + count) % count });
  }

  private _schedule(): void {
    window.clearInterval(this._timer);
    if (this.state.playing && this.props.slides.length > 1) {
      this._timer = window.setInterval(() => { if (!this._paused) { this._go(1); } }, Math.max(this.props.intervalSeconds, 3) * 1000);
    }
  }
}
