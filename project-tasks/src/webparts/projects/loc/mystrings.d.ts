declare interface IProjectsWebPartStrings {
  PropertyPaneDescription: string;
  ListLabel: string;
  DefaultList: string;
  TasksUrlLabel: string;
  TimeEntryUrlLabel: string;
  ListNotFound: string;
}

declare module 'ProjectsWebPartStrings' {
  const strings: IProjectsWebPartStrings;
  export = strings;
}
