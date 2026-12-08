import * as React from 'react';

import styles from './NspaHero.module.scss';
import { IHeroItem } from '../../../models/hero/HeroItem';

export interface INspaHeroProps {
  feature?: IHeroItem;
  tiles: IHeroItem[];
}

/** CSS url() value; quotes escaped so a list value cannot break out of the declaration. */
function cssUrl(url: string): string {
  return `url("${(url || '').replace(/["\\\n\r]/g, (c: string) => encodeURIComponent(c))}")`;
}

/** "Featured / Agency overview" → "Featured  /  Agency overview" (Figma spacing; uppercase via CSS). */
function eyebrowText(value: string): string {
  return (value || '').replace(/\s*\/\s*/g, '  /  ');
}

/** Media is a background image (IE11 has no object-fit). Alt text from the picture column, if any. */
function mediaProps(item: IHeroItem): React.HTMLAttributes<HTMLDivElement> {
  return item.imageAlt
    ? { role: 'img', 'aria-label': item.imageAlt } as React.HTMLAttributes<HTMLDivElement>
    : { 'aria-hidden': true } as React.HTMLAttributes<HTMLDivElement>;
}

/** Figma: NSPA / OOTB / Hero (9:351 desktop, 9:368 mobile). */
export default class NspaHero extends React.Component<INspaHeroProps, {}> {
  public render(): React.ReactElement<INspaHeroProps> {
    const f: IHeroItem = this.props.feature;
    if (!f) { return null; }
    return (
      <section className={styles.nspaHero}>
        <div className={styles.feature}>
          <div className={styles.copy}>
            {f.eyebrow && <p className={styles.eyebrow}>{eyebrowText(f.eyebrow)}</p>}
            <h2 className={styles.title}>{f.title}</h2>
            {f.description && <p className={styles.description}>{f.description}</p>}
            {f.url && f.linkText &&
              <a className={styles.featureLink} href={f.url}>{f.linkText}<span aria-hidden='true'>{'  →'}</span></a>}
          </div>
          <div className={styles.media} style={{ backgroundImage: cssUrl(f.imageUrl) }} {...mediaProps(f)} />
        </div>
        {this.props.tiles.length > 0 &&
          <ul className={styles.tiles}>
            {this.props.tiles.map((t: IHeroItem, index: number) => (
              <li className={styles.tileCell} key={index}>{this._renderTile(t)}</li>
            ))}
          </ul>}
      </section>
    );
  }

  private _renderTile(t: IHeroItem): JSX.Element {
    // Figma gradient: rgba(6,20,38,0.23) → rgba(6,20,38,0.95), over the image
    const style: React.CSSProperties = {
      backgroundImage: `linear-gradient(to bottom, rgba(6, 20, 38, 0.23), rgba(6, 20, 38, 0.95)), ${cssUrl(t.imageUrl)}`
    };
    const caption: JSX.Element = (
      <span className={styles.caption}>
        {t.eyebrow && <span className={styles.tileEyebrow}>{eyebrowText(t.eyebrow)}</span>}
        <span className={styles.tileTitle}>{t.title}</span>
      </span>
    );
    return t.url
      ? <a className={styles.tile} href={t.url} style={style}>{caption}</a>
      : <div className={styles.tile} style={style}>{caption}</div>;
  }
}
