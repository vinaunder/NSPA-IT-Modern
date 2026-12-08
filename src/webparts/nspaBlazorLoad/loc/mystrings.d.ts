declare interface INspaBlazorLoadWebPartStrings {
  PropertyPaneDescription: string;
  SourceGroupName: string;
  ListLabel: string;
  FormsGroupName: string;
  FormsNote: string;
  DisplayUrlLabel: string;
  EditUrlLabel: string;
  NewUrlLabel: string;
  UrlPlaceholder: string;
  Saving: string;
  Saved: string;
  NoPermission: string;
  SaveError: string;
}

declare module 'NspaBlazorLoadWebPartStrings' {
  const strings: INspaBlazorLoadWebPartStrings;
  export = strings;
}
