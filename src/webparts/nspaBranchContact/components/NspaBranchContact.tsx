import * as React from 'react';
import * as strings from 'NspaBranchContactWebPartStrings';

import styles from './NspaBranchContact.module.scss';
import { SidebarCard } from '../../../components/SidebarCard/SidebarCard';
import { ActionButton } from '../../../components/ActionButton/ActionButton';

export interface INspaBranchContactProps {
  title: string;
  description: string;
  buttonText: string;
  /** Page, form or mailto: link; no button without it. */
  buttonUrl: string;
  /** Edit mode note, e.g. when the button has no link yet. */
  hint?: string;
}

/** Figma: Branch contact (59:786) of NSPA / Template · Branch · 1440 — text, divider and NSPA / Action button (9:338). */
export default class NspaBranchContact extends React.Component<INspaBranchContactProps, {}> {
  public render(): React.ReactElement<INspaBranchContactProps> {
    const p: INspaBranchContactProps = this.props;
    const hasButton: boolean = !!(p.buttonUrl && p.buttonText);
    return (
      <SidebarCard title={p.title} ariaLabel={p.title ? undefined : strings.PropertyPaneDescription}>
        {p.description && <p className={styles.description}>{p.description}</p>}
        {p.description && hasButton && <div className={styles.divider} role='presentation' />}
        {hasButton && <div><ActionButton href={p.buttonUrl}>{p.buttonText}</ActionButton></div>}
        {p.hint && <p className={styles.hint}>{p.hint}</p>}
      </SidebarCard>
    );
  }
}
