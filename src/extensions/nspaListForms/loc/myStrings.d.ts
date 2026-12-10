declare interface INspaListFormsCommandSetStrings {
  NewCommand: string;
  EditCommand: string;
  DisplayCommand: string;
}

declare module 'NspaListFormsCommandSetStrings' {
  const strings: INspaListFormsCommandSetStrings;
  export = strings;
}
