import * as React from 'react';
import styles from './Icon.module.scss';

export type IconName = 'chevron-left' | 'chevron-right' | 'chevron-down' | 'search' | 'filter' | 'doc' | 'page' | 'reply' | 'pin';

const ICONS: { [name: string]: string } = {
  'chevron-left': require('./assets/chevron-left.svg'),
  'chevron-right': require('./assets/chevron-right.svg'),
  'chevron-down': require('./assets/chevron-down.svg'),
  search: require('./assets/search.svg'),
  filter: require('./assets/filter.svg'),
  doc: require('./assets/doc.svg'),
  page: require('./assets/page.svg'),
  reply: require('./assets/reply.svg'),
  pin: require('./assets/pin.svg')
};

/** Native sizes of the Figma exports (the SVG root width/height). */
const SIZES: { [name: string]: number } = {
  'chevron-left': 14, 'chevron-right': 14, 'chevron-down': 12, search: 16, filter: 14, doc: 18, page: 18, reply: 14, pin: 12
};

export interface IIconProps {
  name: IconName;
}

/** Decorative icon exported from the Figma file (pages NSPA 05–08). The text next to it carries the meaning. */
export class Icon extends React.Component<IIconProps, {}> {
  public render(): React.ReactElement<IIconProps> {
    const size: number = SIZES[this.props.name];
    return <img className={styles.icon} src={ICONS[this.props.name]} alt='' role='presentation' width={size} height={size} />;
  }
}
