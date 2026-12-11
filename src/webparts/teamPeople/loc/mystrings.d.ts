declare interface ITeamPeopleWebPartStrings {
  PropertyPaneDescription: string;
  GroupGeneral: string;
  GroupNewJoiners: string;
  GroupBirthdays: string;
  TitleLabel: string;
  BoxedLabel: string;
  SourceLabel: string;
  SourceTenant: string;
  SourceGroup: string;
  GroupIdLabel: string;
  GroupIdDescription: string;
  MaxItemsLabel: string;
  ShowNewJoinersLabel: string;
  JoinDateFieldLabel: string;
  JoinDateHire: string;
  JoinDateCreated: string;
  NewJoinerDaysLabel: string;
  ShowUpcomingStartsLabel: string;
  ShowBirthdaysLabel: string;
  BirthdayDaysLabel: string;
  MaxUsersLabel: string;
  NewJoiners: string;
  Birthdays: string;
  NoNewJoiners: string;
  NoBirthdays: string;
  StartsOn: string;
  SinceDate: string;
  SayHello: string;
  Congratulate: string;
  WelcomeMessage: string;
  BirthdayMessage: string;
  Today: string;
  Tomorrow: string;
  Yesterday: string;
  Loading: string;
  ErrorPermission: string;
  ErrorGroup: string;
  ErrorGeneric: string;
}

declare module 'TeamPeopleWebPartStrings' {
  const strings: ITeamPeopleWebPartStrings;
  export = strings;
}
