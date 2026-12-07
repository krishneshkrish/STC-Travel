import * as React from 'react';
import styles from './wireframe.module.scss';

export const LoadingScreen: React.FC = () => {
  return (
    <div className={styles.loadingScreen}>
      Identifying user...
    </div>
  );
};
