declare interface IProjectTasksWebPartStrings {
  PropertyPaneDescription: string;
  ListLabel: string;
  DefaultList: string;
  DashboardUrlLabel: string;
  TimeEntryUrlLabel: string;
  ListNotFound: string;
}

declare module 'ProjectTasksWebPartStrings' {
  const strings: IProjectTasksWebPartStrings;
  export = strings;
}
