import * as React from 'react';
import styles from './FileTypeIcon.module.scss';

const PDF_ICON: string = require('./assets/filetype-pdf.svg');
const FILE_ICON: string = require('./assets/filetype-file.svg');

export interface IFileTypeIconProps {
  /** File extension, e.g. "pdf" or "docx". Empty = generic item. */
  fileType?: string;
}

/** Figma: FileTypeIcon / PDF and FileTypeIcon / File (16 px, decorative: the name is next to it). */
export class FileTypeIcon extends React.Component<IFileTypeIconProps, {}> {
  public render(): React.ReactElement<IFileTypeIconProps> {
    const isPdf: boolean = (this.props.fileType || '').toLowerCase() === 'pdf';
    return <img className={styles.icon} src={isPdf ? PDF_ICON : FILE_ICON} alt='' role='presentation' width={16} height={16} />;
  }
}
