import * as React from 'react';
import styles from './Common.module.scss';

export interface IAvatarProps {
  name: string;
  /** UPN oder E-Mail für das Profilbild aus SharePoint */
  account?: string;
  webUrl: string;
  size?: number;
}

const COLORS = ['#0F6CBD', '#8764B8', '#038387', '#CA5010', '#4F6BED', '#986F0B', '#C239B3', '#498205'];

function initials(name: string): string {
  const parts = name.replace(/\(.*?\)/g, '').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) {
    return '?';
  }
  const first = parts[0].charAt(0);
  const last = parts.length > 1 ? parts[parts.length - 1].charAt(0) : '';
  return (first + last).toUpperCase();
}

function colorFor(name: string): string {
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    hash = (hash * 31 + name.charCodeAt(i)) | 0;
  }
  return COLORS[Math.abs(hash) % COLORS.length];
}

/**
 * Zeigt das Profilbild über userphoto.aspx (keine zusätzlichen Graph-Rechte nötig)
 * und fällt auf Initialen zurück, wenn kein Bild vorhanden ist.
 */
export const Avatar: React.FC<IAvatarProps> = ({ name, account, webUrl, size = 40 }) => {
  const [failed, setFailed] = React.useState(false);
  const src = account
    ? `${webUrl}/_layouts/15/userphoto.aspx?size=M&accountname=${encodeURIComponent(account)}`
    : undefined;
  const style: React.CSSProperties = { width: size, height: size, fontSize: Math.round(size * 0.36) };

  if (src && !failed) {
    return (
      <img
        className={styles.avatar}
        style={style}
        src={src}
        alt=""
        onError={() => setFailed(true)}
        onLoad={(e) => {
          // userphoto.aspx liefert ohne Bild ein graues Platzhalterbild mit 1–2 px Breite
          if ((e.currentTarget as HTMLImageElement).naturalWidth < 8) {
            setFailed(true);
          }
        }}
      />
    );
  }
  return (
    <span className={styles.avatar} style={{ ...style, background: colorFor(name) }} aria-hidden="true">
      {initials(name)}
    </span>
  );
};
