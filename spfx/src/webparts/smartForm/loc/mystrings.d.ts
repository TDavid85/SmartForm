declare interface ISmartFormWebPartStrings {
  Description: string;
  GroupGeneral: string;
  GroupAdvanced: string;
  ViewLabel: string;
  ViewForm: string;
  ViewDesigner: string;
  ListLabel: string;
  FromUrl: string;
  Loading: string;
  ModeLabel: string;
  ModeAuto: string;
  ModeNew: string;
  ModeEdit: string;
  ModeDisplay: string;
  ItemLabel: string;
  ItemHint: string;
  HeightLabel: string;
  StorageLabel: string;
  StorageAshx: string;
  StorageLibrary: string;
  AssetsLabel: string;
  AssetsHint: string;
  SelectListHint: string;
  NoListConfigured: string;
  LoadError: string;
}

declare module 'SmartFormWebPartStrings' {
  const strings: ISmartFormWebPartStrings;
  export = strings;
}
