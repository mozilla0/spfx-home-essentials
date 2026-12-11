declare interface IMyDayWebPartStrings {
  PropertyPaneDescription: string;
  GroupGeneral: string;
  GroupCalendar: string;
  GroupTasks: string;
  TitleLabel: string;
  BoxedLabel: string;
  ShowCalendarLabel: string;
  DaysAheadLabel: string;
  MaxEventsLabel: string;
  ShowTasksLabel: string;
  IncludePlannerLabel: string;
  IncludeTodoLabel: string;
  MaxTasksLabel: string;
  Calendar: string;
  CalendarToday: string;
  Tasks: string;
  OpenCalendar: string;
  OpenTasks: string;
  Today: string;
  Tomorrow: string;
  Yesterday: string;
  AllDay: string;
  OnlineMeeting: string;
  NoSubject: string;
  Join: string;
  Overdue: string;
  DueToday: string;
  DuePrefix: string;
  NoEvents: string;
  NoTasks: string;
  Loading: string;
  ErrorPermission: string;
  ErrorGeneric: string;
}

declare module 'MyDayWebPartStrings' {
  const strings: IMyDayWebPartStrings;
  export = strings;
}
