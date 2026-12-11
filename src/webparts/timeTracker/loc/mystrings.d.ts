declare interface ITimeTrackerWebPartStrings {
  PropertyPaneDescription: string;
  GroupGeneral: string;
  GroupConnection: string;
  GroupApp: string;
  TitleLabel: string;
  BoxedLabel: string;
  ShowEntriesLabel: string;
  ApiUrlLabel: string;
  ApiUrlDescription: string;
  AuthModeLabel: string;
  AuthAad: string;
  AuthNone: string;
  ResourceLabel: string;
  ResourceDescription: string;
  AppNameLabel: string;
  AppUrlLabel: string;
  ErrorHttps: string;
  DefaultAppName: string;
  OpenIn: string;
  DemoNotice: string;
  Project: string;
  Task: string;
  NoTask: string;
  Description: string;
  DescriptionPlaceholder: string;
  Start: string;
  Stop: string;
  Today: string;
  Loading: string;
  ErrorAuth: string;
  ErrorConflict: string;
  ErrorGeneric: string;
}

declare module 'TimeTrackerWebPartStrings' {
  const strings: ITimeTrackerWebPartStrings;
  export = strings;
}
