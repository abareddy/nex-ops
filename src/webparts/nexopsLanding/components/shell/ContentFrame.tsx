import * as React from 'react';
import styles from '../NexopsLanding.module.scss';

export interface IContentFrameProps {
  url          : string;
  title?       : string;
  onOpenInTab? : () => void;
}

const ContentFrame: React.FC<IContentFrameProps> = ({ url, title, onOpenInTab }) => (
  <div className={styles.contentFrame}>
    <iframe
      src={url}
      title={title || 'Content'}
      className={styles.contentIframe}
      frameBorder={0}
    />
    {onOpenInTab && (
      <div className={styles.contentFrameBar}>
        <button type="button" className={styles.contentFrameOpenBtn} onClick={onOpenInTab}>
          Open in new tab
        </button>
      </div>
    )}
  </div>
);

export default ContentFrame;
