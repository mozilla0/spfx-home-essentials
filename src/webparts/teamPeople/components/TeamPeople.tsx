import * as React from 'react';
import type { MSGraphClientV3 } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';
import * as strings from 'TeamPeopleWebPartStrings';
import common from '../../../common/Common.module.scss';
import styles from './TeamPeople.module.scss';
import { Card, Loading } from '../../../common/Card';
import { Avatar } from '../../../common/Avatar';
import { GraphError } from '../../../common/graph';
import { daysBetween, formatShortDate, relativeDayLabel } from '../../../common/dates';
import {
  type IBirthday,
  type INewJoiner,
  type IPerson,
  type JoinDateField,
  type PeopleSource,
  loadBirthdays,
  loadNewJoiners,
  teamsChatUrl
} from '../services/TeamService';

export interface ITeamPeopleProps {
  title: string;
  boxed: boolean;
  source: PeopleSource;
  groupId: string;
  showNewJoiners: boolean;
  joinDateField: JoinDateField;
  newJoinerDays: number;
  showUpcomingStarts: boolean;
  showBirthdays: boolean;
  birthdayDays: number;
  maxUsers: number;
  maxItems: number;
  locale: string;
  webUrl: string;
  getClient: () => Promise<MSGraphClientV3>;
}

interface IState<T> {
  loading: boolean;
  error?: string;
  items: T[];
}

const dayLabels = { today: strings.Today, tomorrow: strings.Tomorrow, yesterday: strings.Yesterday };

function errorText(error: unknown): string {
  if (error instanceof Error && error.message === 'INVALID_GROUP') {
    return strings.ErrorGroup;
  }
  return error instanceof GraphError && (error.status === 401 || error.status === 403)
    ? strings.ErrorPermission
    : strings.ErrorGeneric;
}

const PersonRow: React.FC<{
  person: IPerson;
  meta: string;
  webUrl: string;
  action: React.ReactNode;
}> = ({ person, meta, webUrl, action }) => (
  <li className={common.row}>
    <Avatar name={person.displayName} account={person.account} webUrl={webUrl} size={40} />
    <span className={common.rowMain}>
      <span className={common.rowTitle}>{person.displayName}</span>
      <span className={common.rowMeta}>{meta}</span>
    </span>
    {action}
  </li>
);

const TeamPeople: React.FC<ITeamPeopleProps> = (props) => {
  const [joiners, setJoiners] = React.useState<IState<INewJoiner>>({ loading: true, items: [] });
  const [birthdays, setBirthdays] = React.useState<IState<IBirthday>>({ loading: true, items: [] });
  const now = new Date();

  React.useEffect(() => {
    let cancelled = false;
    props
      .getClient()
      .then((client) => {
        if (props.showNewJoiners) {
          setJoiners({ loading: true, items: [] });
          loadNewJoiners(
            client,
            props.source,
            props.groupId,
            props.joinDateField,
            props.newJoinerDays,
            props.showUpcomingStarts ? 30 : 0,
            props.maxItems
          )
            .then((items) => !cancelled && setJoiners({ loading: false, items }))
            .catch((e) => !cancelled && setJoiners({ loading: false, items: [], error: errorText(e) }));
        }
        if (props.showBirthdays) {
          setBirthdays({ loading: true, items: [] });
          loadBirthdays(client, props.source, props.groupId, props.birthdayDays, props.maxUsers, props.maxItems)
            .then((items) => !cancelled && setBirthdays({ loading: false, items }))
            .catch((e) => !cancelled && setBirthdays({ loading: false, items: [], error: errorText(e) }));
        }
      })
      .catch(() => {
        if (!cancelled) {
          setJoiners({ loading: false, items: [], error: strings.ErrorGeneric });
          setBirthdays({ loading: false, items: [], error: strings.ErrorGeneric });
        }
      });
    return () => {
      cancelled = true;
    };
  }, [
    props.source,
    props.groupId,
    props.showNewJoiners,
    props.joinDateField,
    props.newJoinerDays,
    props.showUpcomingStarts,
    props.showBirthdays,
    props.birthdayDays,
    props.maxUsers,
    props.maxItems
  ]);

  const roleOf = (p: IPerson): string => [p.jobTitle, p.department].filter(Boolean).join(' · ');

  return (
    <Card title={props.title} boxed={props.boxed}>
      {props.showNewJoiners && (
        <div className={styles.block}>
          <p className={common.sectionLabel}>{strings.NewJoiners}</p>
          {joiners.loading && <Loading label={strings.Loading} />}
          {joiners.error && <p className={common.error}>{joiners.error}</p>}
          {!joiners.loading && !joiners.error && joiners.items.length === 0 && (
            <p className={common.message}>{strings.NoNewJoiners}</p>
          )}
          <ul className={common.list}>
            {joiners.items.map((p) => {
              const when = p.upcoming
                ? `${strings.StartsOn} ${formatShortDate(p.date, props.locale)}`
                : `${strings.SinceDate} ${formatShortDate(p.date, props.locale)}`;
              return (
                <PersonRow
                  key={p.id}
                  person={p}
                  webUrl={props.webUrl}
                  meta={[roleOf(p), when].filter(Boolean).join(' · ')}
                  action={
                    p.account ? (
                      <a
                        className={`${common.button} ${common.buttonSecondary} ${styles.iconButton}`}
                        href={teamsChatUrl(p.account, strings.WelcomeMessage)}
                        target="_blank"
                        rel="noopener noreferrer"
                        aria-label={`${strings.SayHello}: ${p.displayName}`}
                        title={strings.SayHello}
                      >
                        <Icon iconName="Chat" aria-hidden="true" />
                      </a>
                    ) : undefined
                  }
                />
              );
            })}
          </ul>
        </div>
      )}

      {props.showBirthdays && (
        <div className={styles.block}>
          <p className={common.sectionLabel}>{strings.Birthdays}</p>
          {birthdays.loading && <Loading label={strings.Loading} />}
          {birthdays.error && <p className={common.error}>{birthdays.error}</p>}
          {!birthdays.loading && !birthdays.error && birthdays.items.length === 0 && (
            <p className={common.message}>{strings.NoBirthdays}</p>
          )}
          <ul className={common.list}>
            {birthdays.items.map((p) => {
              const isToday = daysBetween(now, p.date) === 0;
              return (
                <PersonRow
                  key={p.id}
                  person={p}
                  webUrl={props.webUrl}
                  meta={[relativeDayLabel(p.date, now, props.locale, dayLabels), roleOf(p)].filter(Boolean).join(' · ')}
                  action={
                    p.account ? (
                      <a
                        className={`${common.button} ${isToday ? '' : common.buttonSecondary}`}
                        href={teamsChatUrl(p.account, strings.BirthdayMessage)}
                        target="_blank"
                        rel="noopener noreferrer"
                        aria-label={`${strings.Congratulate}: ${p.displayName}`}
                      >
                        {strings.Congratulate}
                      </a>
                    ) : undefined
                  }
                />
              );
            })}
          </ul>
        </div>
      )}
    </Card>
  );
};

export default TeamPeople;
