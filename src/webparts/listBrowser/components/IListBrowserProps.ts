import { SPHttpClient } from "@microsoft/sp-http";

export interface IListBrowserProps {
  listTitle: string;
  displayColumns: string;
  httpClient: SPHttpClient;
  webUrl: string;
}
