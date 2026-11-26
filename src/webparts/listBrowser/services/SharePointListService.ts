import { SPHttpClient, type SPHttpClientResponse } from "@microsoft/sp-http";

export const PAGE_SIZE: number = 20;

export interface IListField {
  title: string;
  internalName: string;
  fieldName: string;
  typeAsString: string;
  choices: string[];
  isSearchable: boolean;
  isFilterable: boolean;
  isDisplayable: boolean;
}

export interface IListItem {
  [fieldName: string]: unknown;
}

export interface IListPage {
  items: IListItem[];
  nextLink?: string;
}

export interface IListQuery {
  searchField?: IListField;
  searchText: string;
  filterField?: IListField;
  filterValue: string;
}

interface IRawField {
  Title?: string;
  InternalName?: string;
  TypeAsString?: string;
  Hidden?: boolean;
  ReadOnlyField?: boolean;
  Choices?: unknown;
}

interface IRawFieldCollection {
  value?: IRawField[];
}

interface IRawListPage {
  value?: IListItem[];
  "@odata.nextLink"?: string;
  "odata.nextLink"?: string;
}

const TEXT_TYPES: string[] = ["Text"];
const FILTERABLE_TYPES: string[] = ["Text", "Choice", "Boolean", "Number", "Currency", "Integer"];
const DISPLAYABLE_TYPES: string[] = [
  "Text",
  "Note",
  "Choice",
  "Boolean",
  "Number",
  "Currency",
  "Integer",
  "DateTime"
];
const INTERNAL_NAME_PATTERN: RegExp = /^[A-Za-z_][A-Za-z0-9_]*$/;

export default class SharePointListService {
  public constructor(
    private readonly _httpClient: SPHttpClient,
    private readonly _webUrl: string
  ) {}

  public async getFields(listTitle: string): Promise<IListField[]> {
    const url: string = `${this._getListEndpoint(listTitle)}/Fields?$select=Title,InternalName,TypeAsString,Hidden,ReadOnlyField,Choices&$filter=Hidden%20eq%20false`;
    const response: SPHttpClientResponse = await this._httpClient.get(
      url,
      SPHttpClient.configurations.v1,
      { headers: { Accept: "application/json;odata=nometadata" } }
    );
    await this._throwIfFailed(response);

    const payload: IRawFieldCollection = await response.json();
    return (payload.value || [])
      .filter((field: IRawField) => Boolean(field.InternalName && field.TypeAsString))
      .map((field: IRawField) => {
        const typeAsString: string = field.TypeAsString as string;
        const internalName: string = field.InternalName as string;
        const choices: string[] = this._readChoices(field.Choices);
        const canFilter: boolean =
          !field.ReadOnlyField &&
          FILTERABLE_TYPES.indexOf(typeAsString) !== -1 &&
          INTERNAL_NAME_PATTERN.test(internalName);

        return {
          title: field.Title || internalName,
          internalName,
          fieldName: internalName.toLowerCase() === "id" ? "Id" : internalName,
          typeAsString,
          choices,
          isSearchable: TEXT_TYPES.indexOf(typeAsString) !== -1,
          isFilterable: canFilter,
          isDisplayable: DISPLAYABLE_TYPES.indexOf(typeAsString) !== -1
        };
      });
  }

  public async getPage(
    listTitle: string,
    displayFields: IListField[],
    query: IListQuery,
    pageUrl?: string
  ): Promise<IListPage> {
    const url: string =
      pageUrl || this._buildFirstPageUrl(listTitle, displayFields, query);
    const response: SPHttpClientResponse = await this._httpClient.get(
      url,
      SPHttpClient.configurations.v1,
      { headers: { Accept: "application/json;odata=nometadata" } }
    );
    await this._throwIfFailed(response);

    const payload: IRawListPage = await response.json();
    return {
      items: payload.value || [],
      nextLink: payload["@odata.nextLink"] || payload["odata.nextLink"]
    };
  }

  private _buildFirstPageUrl(
    listTitle: string,
    displayFields: IListField[],
    query: IListQuery
  ): string {
    const selectedFields: string[] = ["Id"];
    displayFields.forEach((field: IListField) => {
      if (selectedFields.indexOf(field.fieldName) === -1) {
        selectedFields.push(field.fieldName);
      }
    });

    const parameters: URLSearchParams = new URLSearchParams();
    parameters.set("$select", selectedFields.join(","));
    parameters.set("$top", PAGE_SIZE.toString());
    parameters.set("$orderby", "Id asc");

    const filters: string[] = [];
    const searchText: string = query.searchText.trim();
    if (searchText && query.searchField?.isSearchable) {
      filters.push(
        `substringof('${this._escapeODataString(searchText)}',${query.searchField.internalName})`
      );
    }

    const filterValue: string = query.filterValue.trim();
    if (filterValue && query.filterField?.isFilterable) {
      filters.push(
        `${query.filterField.internalName} eq ${this._formatFilterValue(
          query.filterField,
          filterValue
        )}`
      );
    }

    if (filters.length > 0) {
      parameters.set("$filter", filters.join(" and "));
    }

    return `${this._getListEndpoint(listTitle)}/items?${parameters.toString()}`;
  }

  private _formatFilterValue(field: IListField, value: string): string {
    if (field.typeAsString === "Boolean") {
      if (value !== "true" && value !== "false") {
        throw new Error("Choose Yes or No for a Yes/No filter.");
      }
      return value;
    }

    if (
      field.typeAsString === "Number" ||
      field.typeAsString === "Currency" ||
      field.typeAsString === "Integer"
    ) {
      if (!/^-?\d+(\.\d+)?$/.test(value)) {
        throw new Error("Enter a valid number for the selected filter.");
      }
      return value;
    }

    return `'${this._escapeODataString(value)}'`;
  }

  private _getListEndpoint(listTitle: string): string {
    const encodedTitle: string = encodeURIComponent(listTitle).replace(/%27/gi, "''");
    return `${this._webUrl}/_api/web/lists/GetByTitle('${encodedTitle}')`;
  }

  private _escapeODataString(value: string): string {
    return value.replace(/'/g, "''");
  }

  private _readChoices(value: unknown): string[] {
    if (Array.isArray(value)) {
      return value.filter((choice: unknown): choice is string => typeof choice === "string");
    }

    if (value && typeof value === "object" && "results" in value) {
      const results: unknown = (value as { results?: unknown }).results;
      if (Array.isArray(results)) {
        return results.filter((choice: unknown): choice is string => typeof choice === "string");
      }
    }

    return [];
  }

  private async _throwIfFailed(response: SPHttpClientResponse): Promise<void> {
    if (!response.ok) {
      const body: string = await response.text();
      throw new Error(
        `SharePoint request failed (${response.status} ${response.statusText}): ${body}`
      );
    }
  }
}
