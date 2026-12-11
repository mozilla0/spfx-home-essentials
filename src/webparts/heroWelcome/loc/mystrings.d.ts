declare interface IHeroWelcomeWebPartStrings {
  PropertyPaneDescription: string;
  GroupContent: string;
  GroupSearch: string;
  GroupLinks: string;
  GreetingLabel: string;
  GreetingDescription: string;
  SubtitleLabel: string;
  ShowDateLabel: string;
  StyleLabel: string;
  StyleSection: string;
  StyleAccent: string;
  StyleCard: string;
  ShowSearchLabel: string;
  SearchScopeLabel: string;
  ScopeTenant: string;
  ScopeSite: string;
  ScopeCustom: string;
  CustomSearchUrlLabel: string;
  CustomSearchUrlDescription: string;
  SearchPlaceholderLabel: string;
  SearchPlaceholderDefault: string;
  SearchLabel: string;
  SearchButton: string;
  LinksLabel: string;
  LinksDescription: string;
  LinksNavLabel: string;
  GreetingMorning: string;
  GreetingDay: string;
  GreetingEvening: string;
}

declare module 'HeroWelcomeWebPartStrings' {
  const strings: IHeroWelcomeWebPartStrings;
  export = strings;
}
