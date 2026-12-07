declare interface INspaCommonStrings {
  DataSourceGroupName: string;
  NoListSelected: string;
  ExpectedColumns: string;
  ListMissingFields: string;
  ListNotAccessible: string;
  MockDataNote: string;
  Loading: string;
  LoadError: string;
  Empty: string;
  NotConfigured: string;
  SetupEyebrow: string;
  SetupChecking: string;
  SetupListFound: string;
  SetupListMissing: string;
  SetupLocation: string;
  SetupColumns: string;
  SetupCreating: string;
  SetupNoPermission: string;
  SetupUseList: string;
  SetupCreateList: string;
  SetupUseMock: string;
  SetupCreateError: string;
  SetupHint: string;
  Close: string;
  Cancel: string;
  Save: string;
  Saving: string;
  SaveError: string;
  Required: string;
  MockSaveNote: string;
  OpenInSharePoint: string;
  EditInSharePoint: string;
}

declare module 'NspaCommonStrings' {
  const strings: INspaCommonStrings;
  export = strings;
}
