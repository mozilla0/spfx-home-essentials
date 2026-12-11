import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import * as strings from 'HeroWelcomeWebPartStrings';
import styles from './HeroWelcome.module.scss';
import common from '../../../common/Common.module.scss';
import { formatLongDate } from '../../../common/dates';

export type HeroStyle = 'section' | 'accent' | 'card';
export type SearchScope = 'tenant' | 'site' | 'custom';

export interface IHeroWelcomeProps {
  greeting: string;
  subtitle: string;
  showDate: boolean;
  showSearch: boolean;
  searchScope: SearchScope;
  customSearchUrl: string;
  searchPlaceholder: string;
  links: string;
  heroStyle: HeroStyle;
  firstName: string;
  locale: string;
  webUrl: string;
}

interface IQuickLink {
  title: string;
  url: string;
  icon: string;
  external: boolean;
}

/** Nur http(s) und relative Pfade zulassen – keine javascript:-Links aus der Konfiguration. */
function isSafeUrl(url: string): boolean {
  return /^https?:\/\//i.test(url) || (url.startsWith('/') && !url.startsWith('//'));
}

export function parseLinks(raw: string, webUrl: string): IQuickLink[] {
  const origin = new URL(webUrl).origin;
  return (raw || '')
    .split(/\r?\n/)
    .map((line) => line.split('|').map((part) => part.trim()))
    .filter((parts) => parts.length >= 2 && parts[0] && isSafeUrl(parts[1]))
    .slice(0, 8)
    .map(([title, url, icon]) => ({
      title,
      url,
      icon: icon || 'Link',
      external: /^https?:\/\//i.test(url) && !url.toLowerCase().startsWith(origin.toLowerCase())
    }));
}

function timeOfDayGreeting(now: Date): string {
  const hour = now.getHours();
  if (hour >= 5 && hour < 11) {
    return strings.GreetingMorning;
  }
  if (hour >= 11 && hour < 17) {
    return strings.GreetingDay;
  }
  return strings.GreetingEvening;
}

function buildSearchUrl(props: IHeroWelcomeProps, query: string): string | undefined {
  const q = encodeURIComponent(query);
  switch (props.searchScope) {
    case 'site':
      return `${props.webUrl}/_layouts/15/search.aspx/siteall?q=${q}`;
    case 'custom': {
      const target = (props.customSearchUrl || '').trim();
      if (!target || !isSafeUrl(target)) {
        return undefined;
      }
      return target.indexOf('{query}') >= 0 ? target.replace('{query}', q) : `${target}${q}`;
    }
    default:
      return `${new URL(props.webUrl).origin}/_layouts/15/search.aspx/?q=${q}`;
  }
}

const HeroWelcome: React.FC<IHeroWelcomeProps> = (props) => {
  const [query, setQuery] = React.useState('');
  const inputId = React.useMemo(() => `hx-search-${Math.random().toString(36).slice(2, 9)}`, []);
  const now = new Date();
  const links = parseLinks(props.links, props.webUrl);

  const greeting = (props.greeting || '').trim()
    ? props.greeting.replace('{firstName}', props.firstName)
    : `${timeOfDayGreeting(now)}${props.firstName ? `, ${props.firstName}` : ''}`;

  const onSubmit = (event: React.FormEvent): void => {
    event.preventDefault();
    const trimmed = query.trim();
    if (!trimmed) {
      return;
    }
    const url = buildSearchUrl(props, trimmed);
    if (url) {
      window.location.href = url;
    }
  };

  return (
    <section className={`${styles.hero} ${props.heroStyle === 'accent' ? styles.accent : props.heroStyle === 'card' ? styles.card : ''}`} aria-label={greeting}>
      <div className={styles.text}>
        {props.showDate && <p className={styles.eyebrow}>{formatLongDate(now, props.locale)}</p>}
        <h2 className={styles.greeting}>{greeting}</h2>
        {props.subtitle && <p className={styles.subtitle}>{props.subtitle}</p>}
        {props.showSearch && (
          <form className={styles.search} role="search" onSubmit={onSubmit}>
            <label htmlFor={inputId} className={common.visuallyHidden}>
              {strings.SearchLabel}
            </label>
            <Icon iconName="Search" className={styles.searchIcon} aria-hidden="true" />
            <input
              id={inputId}
              type="search"
              value={query}
              placeholder={props.searchPlaceholder || strings.SearchPlaceholderDefault}
              onChange={(e) => setQuery(e.target.value)}
            />
            <button type="submit" className={styles.searchButton}>
              {strings.SearchButton}
            </button>
          </form>
        )}
      </div>
      {links.length > 0 && (
        <nav className={styles.links} aria-label={strings.LinksNavLabel}>
          <ul>
            {links.map((link) => (
              <li key={`${link.title}-${link.url}`}>
                <a
                  href={link.url}
                  target={link.external ? '_blank' : undefined}
                  rel={link.external ? 'noopener noreferrer' : undefined}
                >
                  <Icon iconName={link.icon} className={styles.linkIcon} aria-hidden="true" />
                  <span>{link.title}</span>
                </a>
              </li>
            ))}
          </ul>
        </nav>
      )}
    </section>
  );
};

export default HeroWelcome;
