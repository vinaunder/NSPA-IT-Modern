import * as React from 'react';
import styles from './ActionButton.module.scss';
import { css } from '../../common/format';

export interface IActionButtonProps {
  href?: string;
  onClick?: () => void;
  size?: 'regular' | 'small';
  variant?: 'primary' | 'subtle';
  disabled?: boolean;
  type?: 'button' | 'submit';
}

/** Figma: NSPA / Action button (9:338). Renders a link when `href` is set. */
export class ActionButton extends React.Component<IActionButtonProps, {}> {
  public render(): React.ReactElement<IActionButtonProps> {
    const className: string = css(
      styles.button,
      this.props.size === 'small' && styles.small,
      this.props.variant === 'subtle' && styles.subtle
    );
    if (this.props.href) {
      return <a className={className} href={this.props.href}>{this.props.children}</a>;
    }
    return (
      <button type={this.props.type || 'button'} className={className}
        onClick={this.props.onClick} disabled={this.props.disabled}>
        {this.props.children}
      </button>
    );
  }
}
