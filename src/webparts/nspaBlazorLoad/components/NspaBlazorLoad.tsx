import * as React from 'react';

import styles from './NspaBlazorLoad.module.scss';

export interface INspaBlazorLoadProps {
  /** Connected list or library ('' = none); the Blazor components will use it later. */
  listId: string;
}

/** Placeholder: the Blazor components will be loaded here. */
export default class NspaBlazorLoad extends React.Component<INspaBlazorLoadProps, {}> {
  public render(): React.ReactElement<INspaBlazorLoadProps> {
    return (
      <div className={styles.nspaBlazorLoad}>
        load blazor
      </div>
    );
  }
}
