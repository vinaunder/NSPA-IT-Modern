import * as React from 'react';
import styles from './GlobalChrome.module.scss';

export interface IHeaderLayerProps {
  /** Search box, drawn on the right of the header row (Figma 9:206). */
  search?: React.ReactNode;
  /** Site menu, drawn right under the header (Figma 9:317). */
  menu?: React.ReactNode;
}

/**
 * Draws the search box and the site menu over SharePoint's site header (desktop).
 *
 * SPFx cannot render inside the header, so this layer lives in the Top placeholder, right above it, with a
 * height of 0: the search box is moved down into the header row and the menu under it (nspa-modern.css
 * moves the command bar down to make room for the menu, html.nspa-has-menu). The Top placeholder does not
 * scroll: the page scrolls in a region under it, header included. So the layer follows that scroll
 * (translateY) inside a clip that starts where the placeholder ends, and goes away with the header.
 * The scroll region is found without SharePoint selectors: the element whose scroll event arrives and
 * whose top is the bottom of the placeholder.
 *
 * Mobile: nothing is moved; search and menu take their own rows above the header.
 */
export class HeaderLayer extends React.Component<IHeaderLayerProps, {}> {
  private _clip: HTMLDivElement;
  private _move: HTMLDivElement;
  private _scroller: Element;
  private _frame: number = 0;

  public componentDidMount(): void {
    document.addEventListener('scroll', this._onScroll, true); // capture: scroll events do not bubble
    window.addEventListener('resize', this._onScroll);
  }

  public componentWillUnmount(): void {
    document.removeEventListener('scroll', this._onScroll, true);
    window.removeEventListener('resize', this._onScroll);
    if (this._frame) { window.cancelAnimationFrame(this._frame); }
  }

  public render(): React.ReactElement<IHeaderLayerProps> {
    if (!this.props.search && !this.props.menu) { return null; }
    return (
      <div className={styles.headerLayer}>
        <div className={styles.headerClip} ref={(clip: HTMLDivElement) => { this._clip = clip; }}>
          <div className={styles.headerMove} ref={(move: HTMLDivElement) => { this._move = move; }}>
            {this.props.search && <div className={styles.headerSearch}><div className={styles.inner}>{this.props.search}</div></div>}
            {this.props.menu && <div className={styles.headerMenu}>{this.props.menu}</div>}
          </div>
        </div>
      </div>
    );
  }

  private _onScroll = (e?: Event): void => {
    const target: EventTarget = e && e.type === 'scroll' ? e.target : undefined;
    if (target && target !== document && target !== this._scroller && this._isPageScroller(target as Element)) {
      this._scroller = target as Element;
    }
    if (!this._frame) {
      this._frame = window.requestAnimationFrame(() => { this._frame = 0; this._follow(); });
    }
  }

  /** The page's scroll region starts right under the placeholder and is most of the window high. */
  private _isPageScroller(el: Element): boolean {
    if (!this._clip || !el.getBoundingClientRect) { return false; }
    const top: number = el.getBoundingClientRect().top;
    const placeholderBottom: number = this._clip.getBoundingClientRect().top;
    return Math.abs(top - placeholderBottom) <= 2 && el.clientHeight > window.innerHeight / 2;
  }

  private _follow(): void {
    if (!this._move) { return; }
    const desktop: boolean = window.innerWidth > 640; // $nspa-bp-mobile
    const offset: number = desktop && this._scroller ? this._scroller.scrollTop : 0;
    const transform: string = offset ? 'translateY(' + (-offset) + 'px)' : '';
    this._move.style.transform = transform;
    (this._move.style as any).msTransform = transform; // tslint:disable-line:no-any
  }
}
