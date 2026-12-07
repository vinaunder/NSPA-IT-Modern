import * as React from 'react';
import styles from './SectionHeading.module.scss';

export interface ISectionHeadingProps {
  /** e.g. "01 / NEWSROOM". Optional. */
  eyebrow?: string;
  title: string;
  linkText?: string;
  linkUrl?: string;
  /** Heading level for the title; web parts default to h2. */
  level?: 2 | 3;
}

/** Figma: Editorial heading (9:1591). */
export class SectionHeading extends React.Component<ISectionHeadingProps, {}> {
  public render(): React.ReactElement<ISectionHeadingProps> {
    const title: JSX.Element = this.props.level === 3
      ? <h3 className={styles.title}>{this.props.title}</h3>
      : <h2 className={styles.title}>{this.props.title}</h2>;
    return (
      <div className={styles.heading}>
        <div className={styles.text}>
          {this.props.eyebrow && <p className={styles.eyebrow}>{this.props.eyebrow.replace(/\s*\/\s*/g, '  /  ')}</p>}
          {title}
        </div>
        {this.props.linkText && this.props.linkUrl &&
          <a className={styles.link} href={this.props.linkUrl}>{`${this.props.linkText}  →`}</a>}
      </div>
    );
  }
}
