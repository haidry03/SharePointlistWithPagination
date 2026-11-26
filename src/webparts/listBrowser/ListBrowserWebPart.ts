import * as React from "react";
import { createRoot, type Root } from "react-dom/client";
import { Version } from "@microsoft/sp-core-library";
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import * as strings from "ListBrowserWebPartStrings";
import ListBrowser from "./components/ListBrowser";
import type { IListBrowserProps } from "./components/IListBrowserProps";

export interface IListBrowserWebPartProps {
  listTitle: string;
  displayColumns: string;
}

export default class ListBrowserWebPart extends BaseClientSideWebPart<IListBrowserWebPartProps> {
  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IListBrowserProps> = React.createElement(ListBrowser, {
      listTitle: this.properties.listTitle || "",
      displayColumns: this.properties.displayColumns || "Title,ID,Modified",
      httpClient: this.context.spHttpClient,
      webUrl: this.context.pageContext.web.absoluteUrl
    });

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: "List settings",
              groupFields: [
                PropertyPaneTextField("listTitle", {
                  label: strings.ListTitleFieldLabel
                }),
                PropertyPaneTextField("displayColumns", {
                  label: strings.DisplayColumnsFieldLabel,
                  description: "For example: Title,ID,Modified"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
