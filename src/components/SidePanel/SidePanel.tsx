import * as React from 'react';
import { Panel, PanelType } from 'office-ui-fabric-react/lib/Panel';
import * as common from 'NspaCommonStrings';
import styles from './SidePanel.module.scss';

export interface ISidePanelProps {
  isOpen: boolean;
  /** Panel heading (also its accessible name). */
  title: string;
  onDismiss: () => void;
  /** Small line above the title, e.g. the category. */
  eyebrow?: React.ReactNode;
}

/**
 * Side panel for item details and "New …" forms (Office UI Fabric Panel: focus trap,
 * Esc / click outside to close, focus returns to the opener; the heading names the dialog).
 * No Figma frame: built from the NSPA tokens.
 */
export class SidePanel extends React.Component<ISidePanelProps, {}> {
  public render(): React.ReactElement<ISidePanelProps> {
    return (
      <Panel isOpen={this.props.isOpen} type={PanelType.medium} isLightDismiss={true} onDismiss={this.props.onDismiss}
        closeButtonAriaLabel={common.Close} className={styles.panel}
        headerText={this.props.title} headerClassName={styles.title}>
        {this.props.eyebrow && <div className={styles.eyebrow}>{this.props.eyebrow}</div>}
        <div className={styles.body}>{this.props.children}</div>
      </Panel>
    );
  }
}

export interface IDetailRowProps {
  label: string;
}

/** "When / Where / Started by" row of a details panel. */
export class DetailRow extends React.Component<IDetailRowProps, {}> {
  public render(): React.ReactElement<IDetailRowProps> {
    return (
      <div className={styles.row}>
        <dt className={styles.label}>{this.props.label}</dt>
        <dd className={styles.value}>{this.props.children}</dd>
      </div>
    );
  }
}

/** Wrapper for DetailRow items. */
export class DetailList extends React.Component<{}, {}> {
  public render(): React.ReactElement<{}> {
    return <dl className={styles.details}>{this.props.children}</dl>;
  }
}
