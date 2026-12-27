declare interface ITimeEntryWebPartStrings {
  PropertyPaneDescription: string;
  ListLabel: string;
  DefaultList: string;
  ProjectsUrlLabel: string;
  ListNotFound: string;
}

declare module 'TimeEntryWebPartStrings' {
  const strings: ITimeEntryWebPartStrings;
  export = strings;
}
