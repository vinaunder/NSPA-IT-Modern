import * as React from 'react';
import styles from './NspaAccordion.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { css } from '../../../common/format';

import { IFaqItem } from '../../../models/faq/FaqItem';

export interface INspaAccordionProps {
  title: string;
  items: IFaqItem[];
  /** Allow several sections open at once. */
  allowMultiple: boolean;
  /** Index opened initially (−1 for none). */
  initiallyOpen: number;
  instanceId: string;
}

export interface INspaAccordionState {
  open: number[];
}

/**
 * Figma: NSPA / SPFx / AccessibleAccordion (9:1212).
 * Native <button> headers toggle with Enter/Space, expose aria-expanded and keep focus.
 */
export default class NspaAccordion extends React.Component<INspaAccordionProps, INspaAccordionState> {
  constructor(props: INspaAccordionProps) {
    super(props);
    this.state = { open: props.initiallyOpen >= 0 ? [props.initiallyOpen] : [] };
  }

  public render(): React.ReactElement<INspaAccordionProps> {
    return (
      <section className={styles.nspaAccordion}>
        {this.props.title && <SectionHeading title={this.props.title} />}
        <div className={styles.card}>
          {this.props.items.map((item: IFaqItem, i: number) => this._renderItem(item, i))}
        </div>
      </section>
    );
  }

  private _renderItem(item: IFaqItem, i: number): JSX.Element {
    const expanded: boolean = this.state.open.indexOf(i) >= 0;
    const headerId: string = `${this.props.instanceId}-h${i}`;
    const panelId: string = `${this.props.instanceId}-p${i}`;
    return (
      <div key={i} className={css(styles.item, expanded && styles.expanded)}>
        <h3 className={styles.header}>
          <button type='button' id={headerId} className={styles.trigger}
            aria-expanded={expanded} aria-controls={panelId} onClick={() => this._toggle(i)}>
            <span className={styles.icon} aria-hidden='true'>{expanded ? '−' : '+'}</span>
            {item.question}
          </button>
        </h3>
        <div id={panelId} role='region' aria-labelledby={headerId} className={styles.panel} hidden={!expanded}>
          {item.answer}
        </div>
      </div>
    );
  }

  private _toggle(i: number): void {
    const isOpen: boolean = this.state.open.indexOf(i) >= 0;
    if (isOpen) {
      this.setState({ open: this.state.open.filter((x: number) => x !== i) });
    } else {
      this.setState({ open: this.props.allowMultiple ? this.state.open.concat([i]) : [i] });
    }
  }
}
