import * as React from 'react';
import * as strings from 'NspaSupplierProgressWebPartStrings';
import styles from './NspaSupplierProgress.module.scss';
import { SectionHeading } from '../../../components/SectionHeading/SectionHeading';
import { Pill, PillTone } from '../../../components/Pill/Pill';

import { ISupplierStep } from '../../../models/supplierSteps/SupplierStep';

export interface INspaSupplierProgressProps {
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  steps: ISupplierStep[];
  nextAction: string;
}

const TONE: { [state: string]: PillTone } = { complete: 'success', current: 'info', upcoming: 'closed' };

function pad(n: number): string { return n < 10 ? `0${n}` : String(n); }

/**
 * Figma: NSPA / SPFx / ProgressStepsIndicator (9:1124). Completed, current and
 * upcoming phases are always written out — progress is never eligibility approval.
 */
export default class NspaSupplierProgress extends React.Component<INspaSupplierProgressProps, {}> {
  public render(): React.ReactElement<INspaSupplierProgressProps> {
    const p: INspaSupplierProgressProps = this.props;
    return (
      <section className={styles.nspaSupplierProgress}>
        {p.title && <SectionHeading eyebrow={p.eyebrow} title={p.title} linkText={p.linkText} linkUrl={p.linkUrl} />}
        <div className={styles.card}>
          <ol className={styles.steps} aria-label={strings.StepsLabel}>
            {p.steps.map((step: ISupplierStep, i: number) =>
              <li key={i} className={styles.step} aria-current={step.state === 'current' ? 'step' : undefined}>
                <Pill tone={TONE[step.state] || 'closed'}>{this._label(step, i)}</Pill>
                <span className={styles.stepTitle}>{step.title}</span>
              </li>)}
          </ol>
          {p.nextAction && <p className={styles.nextAction}>{p.nextAction}</p>}
        </div>
      </section>
    );
  }

  private _label(step: ISupplierStep, index: number): string {
    switch (step.state) {
      case 'complete': return `✓ ${strings.Complete}`;
      case 'current': return `${pad(index + 1)}  ${strings.Current}`;
      default: return `${pad(index + 1)}  ${strings.Upcoming}`;
    }
  }
}
