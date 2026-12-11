import * as React from 'react';
import styles from './Common.module.scss';

export interface ICardProps {
  title?: string;
  boxed: boolean;
  headerLink?: { text: string; url: string };
  children?: React.ReactNode;
}

/** Rahmen mit Titel für alle Webparts; «boxed» schaltet Kartenhintergrund und Rand ein. */
export const Card: React.FC<ICardProps> = ({ title, boxed, headerLink, children }) => (
  <section className={`${styles.card} ${boxed ? styles.cardBoxed : ''}`} aria-label={title || undefined}>
    {(title || headerLink) && (
      <div className={styles.header}>
        {title ? <h2 className={styles.title}>{title}</h2> : <span />}
        {headerLink && (
          <a className={styles.headerLink} href={headerLink.url} target="_blank" rel="noopener noreferrer">
            {headerLink.text}
          </a>
        )}
      </div>
    )}
    {children}
  </section>
);

export const Loading: React.FC<{ label: string }> = ({ label }) => (
  <div role="status" aria-label={label}>
    <div className={styles.shimmer} style={{ width: '80%' }} />
    <div className={styles.shimmer} style={{ width: '60%' }} />
    <div className={styles.shimmer} style={{ width: '70%' }} />
  </div>
);
