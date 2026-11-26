declare interface IListBrowserWebPartStrings {
  PropertyPaneDescription: string;
  ListTitleFieldLabel: string;
  DisplayColumnsFieldLabel: string;
}

declare module "ListBrowserWebPartStrings" {
  const strings: IListBrowserWebPartStrings;
  export = strings;
}
