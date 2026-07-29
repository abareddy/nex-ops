import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from '../NexopsLanding.module.scss';
import ContentHub from '../ContentHub';

export interface INewsUpdatesViewProps {
  context: WebPartContext;
  selectedDataCenter: string;
  onBack: () => void;
}

const NewsUpdatesView: React.FC<INewsUpdatesViewProps> = ({ context, onBack }) => (
  <div className={styles.nuPage}>
    <button type="button" className={styles.underConstructionBack} onClick={onBack}>
      ← Back to Site Overview
    </button>

    <div className={styles.chBanner}>
      <span className={styles.chBannerIcon} aria-hidden="true">📝</span>
      <div className={styles.chBannerText}>
        <h2 className={styles.chBannerTitle}>Content Hub</h2>
        <p className={styles.chBannerSubtitle}>Add, edit, or remove Announcements, Events, and News from one place.</p>
      </div>
    </div>

    <ContentHub context={context} />
  </div>
);

export default NewsUpdatesView;
