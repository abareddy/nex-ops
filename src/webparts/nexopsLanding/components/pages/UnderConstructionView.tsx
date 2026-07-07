import * as React from 'react';
import styles from '../NexopsLanding.module.scss';

export interface IUnderConstructionViewProps {
  onBack: () => void;
  pageLabel?: string;
}

const UnderConstructionView: React.FC<IUnderConstructionViewProps> = ({
  onBack,
  pageLabel = 'NexOps',
}) => (
  <div className={styles.underConstruction}>
    <div className={styles.underConstructionCard}>
      <div className={styles.underConstructionHeader}>
        <button type="button" className={styles.underConstructionBack} onClick={onBack}>
          ← Back to Site Overview
        </button>
      </div>
      <div className={styles.underConstructionBody}>
        <h2 className={styles.underConstructionTitle}>NexOps</h2>
        <p className={styles.underConstructionText}>
          This page is under construction. Content for{' '}
          <strong>{pageLabel}</strong> will be available soon.
        </p>
        <div className={styles.underConstructionIcon}>
          <svg width="48" height="48" viewBox="0 0 24 24" fill="#22294F" aria-hidden="true">
            <path d="M12 12c2.21 0 4-1.79 4-4s-1.79-4-4-4-4 1.79-4 4 1.79 4 4 4zm0 2c-2.67 0-8 1.34-8 4v2h16v-2c0-2.66-5.33-4-8-4z" />
          </svg>
        </div>
      </div>
    </div>
  </div>
);

export default UnderConstructionView;
