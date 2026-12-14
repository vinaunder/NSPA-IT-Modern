import * as React from 'react';
import * as strings from 'NspaBranchLeadershipWebPartStrings';

import styles from './NspaBranchLeadership.module.scss';
import { SidebarCard } from '../../../components/SidebarCard/SidebarCard';

export interface IBranchLeader {
  name: string;
  role: string;
  /** Portrait URL; none = initials. */
  photoUrl?: string;
  email?: string;
}

export interface INspaBranchLeadershipProps {
  title: string;
  leaders: IBranchLeader[];
  /** Shown instead of the people (loading, nobody picked in edit mode). */
  message?: string;
}

function initialsOf(name: string): string {
  return (name || '').split(/\s+/).filter((part: string) => !!part).slice(0, 2)
    .map((part: string) => part.charAt(0).toUpperCase()).join('');
}

/** Figma: Branch leadership (59:828) of NSPA / Template · Branch · 1440 — 80 px portrait, name and role. */
export default class NspaBranchLeadership extends React.Component<INspaBranchLeadershipProps, {}> {
  public render(): React.ReactElement<INspaBranchLeadershipProps> {
    return (
      <SidebarCard title={this.props.title} ariaLabel={this.props.title ? undefined : strings.PropertyPaneDescription}>
        {this.props.message
          ? <p className={styles.message}>{this.props.message}</p>
          : <ul className={styles.list}>
            {this.props.leaders.map((leader: IBranchLeader, index: number) => (
              <li className={styles.profile} key={index}>
                {leader.photoUrl
                  // Background image: object-fit is not supported by IE11. The name is next to it, so no alt text.
                  ? <div className={styles.portrait} style={{ backgroundImage: `url("${leader.photoUrl}")` }} role='presentation' />
                  : <div className={styles.initials} aria-hidden='true'>{initialsOf(leader.name)}</div>}
                <div className={styles.details}>
                  <p className={styles.name}>
                    {leader.email ? <a className={styles.nameLink} href={`mailto:${leader.email}`}>{leader.name}</a> : leader.name}
                  </p>
                  {leader.role && <p className={styles.role}>{leader.role}</p>}
                </div>
              </li>
            ))}
          </ul>}
      </SidebarCard>
    );
  }
}
