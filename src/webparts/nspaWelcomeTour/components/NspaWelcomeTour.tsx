import * as React from 'react';
import { Modal } from 'office-ui-fabric-react/lib/Modal';
import * as strings from 'NspaWelcomeTourWebPartStrings';
import * as common from 'NspaCommonStrings';

import styles from './NspaWelcomeTour.module.scss';
import { ActionButton } from '../../../components/ActionButton/ActionButton';
import { format, css } from '../../../common/format';
import { ITourStep } from '../../../models/tour/TourStep';
import { isLastStep, moveStep } from '../../../models/tour/tourState';

export interface INspaWelcomeTourProps {
  steps: ITourStep[];
  /** Dialog title, e.g. "Welcome to the NSPA intranet". */
  title: string;
  isEditMode: boolean;
  /** Shows a "Take the intranet tour" button on the page, to open the tour again. */
  showLaunchButton: boolean;
  /** Tour version, shown to editors. */
  version: string;
  /** Resolves true when the tour must open by itself (view mode, not seen yet). */
  shouldOpen: () => Promise<boolean>;
  /** The tour opened by itself was finished, skipped or closed. */
  onSeen: () => void;
}

export interface INspaWelcomeTourState {
  isOpen: boolean;
  step: number;
  /** Opened by itself (first visit): closing it records the user as having seen it. */
  isFirstVisit: boolean;
}

/**
 * Welcome tour (no Figma frame: NSPA tokens, Action buttons 9:338): a dialog with one step at a time
 * (image, title, text), "Step x of y", Back / Next / Finish and Skip tour. Office UI Fabric Modal:
 * focus trap, Esc closes, the title names the dialog. It opens by itself once per user; editors get a
 * placeholder with Preview, which never records anything.
 */
export default class NspaWelcomeTour extends React.Component<INspaWelcomeTourProps, INspaWelcomeTourState> {
  private _id: string = `nspaTour${Math.floor(Math.random() * 1e9)}`;
  private _unmounted: boolean = false;

  constructor(props: INspaWelcomeTourProps) {
    super(props);
    this.state = { isOpen: false, step: 0, isFirstVisit: false };
  }

  public componentDidMount(): void {
    if (this.props.isEditMode || !this.props.steps.length) { return; }
    this.props.shouldOpen().then((open: boolean) => {
      if (open && !this._unmounted) { this.setState({ isOpen: true, step: 0, isFirstVisit: true }); }
    });
  }

  public componentWillUnmount(): void {
    this._unmounted = true;
  }

  public render(): React.ReactElement<INspaWelcomeTourProps> {
    const p: INspaWelcomeTourProps = this.props;
    return (
      <div className={styles.nspaWelcomeTour}>
        {p.isEditMode && this._renderEditorPlaceholder()}
        {!p.isEditMode && p.showLaunchButton && p.steps.length > 0 &&
          <ActionButton variant='subtle' size='small' onClick={() => this._open()}>{strings.LaunchButton}</ActionButton>}
        {this.state.isOpen && this._renderDialog()}
      </div>
    );
  }

  private _renderEditorPlaceholder(): JSX.Element {
    const count: number = this.props.steps.length;
    return (
      <div className={styles.placeholder}>
        <p className={styles.placeholderTitle}>{strings.PlaceholderTitle}</p>
        <p className={styles.placeholderText}>
          {count ? format(strings.PlaceholderText, count, this.props.version || '1') : strings.NoSteps}
        </p>
        {count > 0 && <ActionButton size='small' onClick={() => this._open()}>{strings.Preview}</ActionButton>}
      </div>
    );
  }

  private _renderDialog(): JSX.Element {
    const steps: ITourStep[] = this.props.steps;
    const index: number = moveStep(this.state.step, 0, steps.length);
    const step: ITourStep = steps[index];
    const last: boolean = isLastStep(index, steps.length);
    const titleId: string = `${this._id}-title`;
    return (
      <Modal isOpen={true} isBlocking={false} onDismiss={() => this._close()} containerClassName={styles.dialog}
        titleAriaId={titleId}>
        <div className={styles.header}>
          <p className={styles.dialogTitle}>{this.props.title || strings.DefaultTitle}</p>
          <button type='button' className={styles.close} aria-label={common.Close} title={common.Close}
            onClick={() => this._close()}>×</button>
        </div>

        {step.imageUrl &&
          <div className={styles.media} style={{ backgroundImage: `url("${step.imageUrl.replace(/"/g, '%22')}")` }}
            role={step.imageAlt ? 'img' : undefined} aria-label={step.imageAlt || undefined}
            aria-hidden={step.imageAlt ? undefined : true} />}

        <div className={styles.body} aria-live='polite'>
          <p className={styles.counter}>{format(strings.StepOf, index + 1, steps.length)}</p>
          <h2 id={titleId} className={styles.stepTitle}>{step.title}</h2>
          <p className={styles.text}>{step.body}</p>
        </div>

        <div className={styles.footer}>
          <ol className={styles.dots} aria-hidden='true'>
            {steps.map((s: ITourStep, i: number) =>
              <li key={s.id} className={css(styles.dot, i === index && styles.dotCurrent, i < index && styles.dotDone)} />)}
          </ol>
          <div className={styles.buttons}>
            {!last && <button type='button' className={styles.skip} onClick={() => this._close()}>{strings.Skip}</button>}
            {index > 0 && <ActionButton variant='subtle' onClick={() => this._go(-1)}>{strings.Back}</ActionButton>}
            {last
              ? <ActionButton onClick={() => this._close()}>{strings.Finish}</ActionButton>
              : <ActionButton onClick={() => this._go(1)}>{strings.Next}</ActionButton>}
          </div>
        </div>
      </Modal>
    );
  }

  private _open(): void {
    this.setState({ isOpen: true, step: 0, isFirstVisit: false });
  }

  private _go(delta: number): void {
    this.setState({ step: moveStep(this.state.step, delta, this.props.steps.length) });
  }

  /** Finish, Skip, × or Esc: the first-visit tour is recorded as seen (it does not open by itself again). */
  private _close(): void {
    if (this.state.isFirstVisit) { this.props.onSeen(); }
    this.setState({ isOpen: false, isFirstVisit: false });
  }
}
