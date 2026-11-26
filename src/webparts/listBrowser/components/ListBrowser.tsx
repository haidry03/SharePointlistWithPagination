import * as React from "react";
import {
  DefaultButton,
  DetailsListLayoutMode,
  Dropdown,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  SelectionMode,
  ShimmeredDetailsList,
  TextField,
  type IDropdownOption,
  type IColumn
} from "@fluentui/react";
import SharePointListService, {
  type IListField,
  type IListItem,
  type IListQuery,
  PAGE_SIZE
} from "../services/SharePointListService";
import styles from "./ListBrowser.module.scss";
import type { IListBrowserProps } from "./IListBrowserProps";

const FILTER_NONE_KEY: string = "";

function formatCell(value: unknown): string {
  if (value === null || value === undefined) {
    return "";
  }

  if (typeof value === "boolean") {
    return value ? "Yes" : "No";
  }

  if (typeof value === "object") {
    return JSON.stringify(value);
  }

  return String(value);
}

function findField(fields: IListField[], internalName: string): IListField | undefined {
  return fields.find(
    (field: IListField) => field.internalName.toLowerCase() === internalName.toLowerCase()
  );
}

function getDisplayFields(fields: IListField[], configuredColumns: string): IListField[] {
  const requestedNames: string[] = configuredColumns
    .split(",")
    .map((name: string) => name.trim())
    .filter((name: string) => name.length > 0);
  const names: string[] = requestedNames.length > 0 ? requestedNames : ["Title", "ID", "Modified"];
  const resolved: IListField[] = [];

  names.forEach((name: string) => {
    const field: IListField | undefined = findField(fields, name);
    if (
      field?.isDisplayable &&
      !resolved.some((item: IListField) => item.fieldName === field.fieldName)
    ) {
      resolved.push(field);
    }
  });

  if (resolved.length === 0) {
    const titleField: IListField | undefined = findField(fields, "Title");
    if (titleField?.isDisplayable) {
      resolved.push(titleField);
    }
  }

  return resolved;
}

const ListBrowser: React.FunctionComponent<IListBrowserProps> = (props: IListBrowserProps) => {
  const service: SharePointListService = React.useMemo(
    () => new SharePointListService(props.httpClient, props.webUrl),
    [props.httpClient, props.webUrl]
  );
  const [fields, setFields] = React.useState<IListField[]>([]);
  const [fieldsForList, setFieldsForList] = React.useState<string>("");
  const [fieldsLoading, setFieldsLoading] = React.useState<boolean>(false);
  const [items, setItems] = React.useState<IListItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>("");
  const [searchFieldName, setSearchFieldName] = React.useState<string>("");
  const [searchText, setSearchText] = React.useState<string>("");
  const [filterFieldName, setFilterFieldName] = React.useState<string>(FILTER_NONE_KEY);
  const [filterValue, setFilterValue] = React.useState<string>("");
  const [appliedSearchFieldName, setAppliedSearchFieldName] = React.useState<string>("");
  const [appliedSearchText, setAppliedSearchText] = React.useState<string>("");
  const [appliedFilterFieldName, setAppliedFilterFieldName] = React.useState<string>("");
  const [appliedFilterValue, setAppliedFilterValue] = React.useState<string>("");
  const [pageUrls, setPageUrls] = React.useState<Array<string | undefined>>([undefined]);
  const [pageIndex, setPageIndex] = React.useState<number>(0);
  const [nextLink, setNextLink] = React.useState<string | undefined>(undefined);
  const requestId = React.useRef<number>(0);

  React.useEffect(() => {
    let active: boolean = true;
    setFields([]);
    setFieldsForList("");
    setFieldsLoading(Boolean(props.listTitle.trim()));
    setError("");
    setItems([]);
    setSearchFieldName("");
    setSearchText("");
    setFilterFieldName(FILTER_NONE_KEY);
    setFilterValue("");
    setAppliedSearchFieldName("");
    setAppliedSearchText("");
    setAppliedFilterFieldName("");
    setAppliedFilterValue("");
    setPageUrls([undefined]);
    setPageIndex(0);

    if (!props.listTitle.trim()) {
      setFieldsLoading(false);
      return () => {
        active = false;
      };
    }

    service
      .getFields(props.listTitle.trim())
      .then((loadedFields: IListField[]) => {
        if (active) {
          setFields(loadedFields);
          setFieldsForList(props.listTitle);
          const defaultSearchField: IListField | undefined = loadedFields.find(
            (field: IListField) => field.isSearchable
          );
          setSearchFieldName(defaultSearchField?.internalName || "");
        }
      })
      .catch((requestError: Error) => {
        if (active) {
          setError(requestError.message);
        }
      })
      .finally(() => {
        if (active) {
          setFieldsLoading(false);
        }
      });

    return () => {
      active = false;
    };
  }, [props.listTitle, service]);

  const displayFields: IListField[] = React.useMemo(
    () => getDisplayFields(fields, props.displayColumns),
    [fields, props.displayColumns]
  );
  const searchField: IListField | undefined = findField(fields, appliedSearchFieldName);
  const filterField: IListField | undefined = findField(fields, appliedFilterFieldName);
  const currentFilterField: IListField | undefined = findField(fields, filterFieldName);

  React.useEffect(() => {
    if (
      fieldsForList !== props.listTitle ||
      !props.listTitle.trim() ||
      fieldsLoading
    ) {
      return;
    }

    let active: boolean = true;
    const currentRequestId: number = ++requestId.current;
    const query: IListQuery = {
      searchField,
      searchText: appliedSearchText,
      filterField,
      filterValue: appliedFilterValue
    };

    setLoading(true);
    setError("");
    service
      .getPage(props.listTitle.trim(), displayFields, query, pageUrls[pageIndex])
      .then((page) => {
        if (active && currentRequestId === requestId.current) {
          setItems(page.items);
          setNextLink(page.nextLink);
        }
      })
      .catch((requestError: Error) => {
        if (active && currentRequestId === requestId.current) {
          setError(requestError.message);
          setItems([]);
          setNextLink(undefined);
        }
      })
      .finally(() => {
        if (active && currentRequestId === requestId.current) {
          setLoading(false);
        }
      });

    return () => {
      active = false;
    };
  }, [
    appliedFilterFieldName,
    appliedFilterValue,
    appliedSearchFieldName,
    appliedSearchText,
    displayFields,
    fieldsForList,
    fieldsLoading,
    filterField,
    pageIndex,
    pageUrls,
    props.listTitle,
    searchField,
    service
  ]);

  const columns: IColumn[] = React.useMemo(
    () =>
      displayFields.map((field: IListField) => ({
        key: field.fieldName,
        name: field.title,
        fieldName: field.fieldName,
        minWidth: 100,
        maxWidth: 280,
        isResizable: true,
        onRender: (item?: IListItem) => formatCell(item?.[field.fieldName])
      })),
    [displayFields]
  );

  const searchOptions: IDropdownOption[] = fields
    .filter((field: IListField) => field.isSearchable)
    .map((field: IListField) => ({ key: field.internalName, text: field.title }));
  const filterOptions: IDropdownOption[] = [
    { key: FILTER_NONE_KEY, text: "No filter" },
    ...fields
      .filter((field: IListField) => field.isFilterable)
      .map((field: IListField) => ({ key: field.internalName, text: field.title }))
  ];
  const filterValueOptions: IDropdownOption[] = currentFilterField
    ? currentFilterField.typeAsString === "Boolean"
      ? [
          { key: "", text: "Choose a value" },
          { key: "true", text: "Yes" },
          { key: "false", text: "No" }
        ]
      : currentFilterField.typeAsString === "Choice" && currentFilterField.choices.length > 0
        ? [
            { key: "", text: "Choose a value" },
            ...currentFilterField.choices.map((choice: string) => ({ key: choice, text: choice }))
          ]
        : []
    : [];
  const usesFilterValueDropdown: boolean = filterValueOptions.length > 0;

  const applyQuery = (event: React.FormEvent<HTMLFormElement>): void => {
    event.preventDefault();
    setAppliedSearchFieldName(searchFieldName);
    setAppliedSearchText(searchText);
    setAppliedFilterFieldName(filterFieldName);
    setAppliedFilterValue(filterValue);
    setPageUrls([undefined]);
    setPageIndex(0);
  };

  const clearQuery = (): void => {
    setSearchText("");
    setFilterFieldName(FILTER_NONE_KEY);
    setFilterValue("");
    setAppliedSearchText("");
    setAppliedFilterFieldName("");
    setAppliedFilterValue("");
    setPageUrls([undefined]);
    setPageIndex(0);
  };

  const goToNextPage = (): void => {
    if (nextLink) {
      setPageUrls((current: Array<string | undefined>) => [
        ...current.slice(0, pageIndex + 1),
        nextLink
      ]);
      setPageIndex((current: number) => current + 1);
    }
  };

  const goToPreviousPage = (): void => {
    if (pageIndex > 0) {
      setPageIndex((current: number) => current - 1);
    }
  };

  if (!props.listTitle.trim()) {
    return (
      <MessageBar>
        Set a SharePoint list title in the web part properties to get started.
      </MessageBar>
    );
  }

  if (fieldsLoading && fieldsForList !== props.listTitle) {
    return (
      <div className={styles.listBrowser}>
        <ShimmeredDetailsList
          items={[]}
          columns={[]}
          enableShimmer={true}
          shimmerLines={PAGE_SIZE}
          layoutMode={DetailsListLayoutMode.justified}
        />
      </div>
    );
  }

  return (
    <div className={styles.listBrowser}>
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline={true}>
          {error}
        </MessageBar>
      )}
      {!error && fieldsForList === props.listTitle && fields.length === 0 && (
        <MessageBar messageBarType={MessageBarType.warning}>
          No usable columns were returned for this list.
        </MessageBar>
      )}
      <form className={styles.toolbar} onSubmit={applyQuery}>
        <Dropdown
          className={styles.control}
          label="Search column"
          options={searchOptions}
          selectedKey={searchFieldName}
          onChange={(_event, option) => {
            if (option) {
              setSearchFieldName(String(option.key));
            }
          }}
          disabled={searchOptions.length === 0}
        />
        <TextField
          className={styles.control}
          label="Search"
          value={searchText}
          onChange={(_event, value) => setSearchText(value || "")}
          placeholder="Enter search text"
        />
        <Dropdown
          className={styles.control}
          label="Filter column"
          options={filterOptions}
          selectedKey={filterFieldName}
          onChange={(_event, option) => {
            if (option) {
              setFilterFieldName(String(option.key));
              setFilterValue("");
            }
          }}
        />
        {usesFilterValueDropdown ? (
          <Dropdown
            className={styles.control}
            label="Filter value"
            options={filterValueOptions}
            selectedKey={filterValue}
            onChange={(_event, option) => setFilterValue(option ? String(option.key) : "")}
          />
        ) : (
          <TextField
            className={styles.control}
            label="Filter value"
            value={filterValue}
            onChange={(_event, value) => setFilterValue(value || "")}
            disabled={!currentFilterField}
            placeholder={currentFilterField ? "Exact match" : "Choose a filter column"}
          />
        )}
        <div className={styles.actions}>
          <PrimaryButton type="submit" text="Apply" disabled={fieldsLoading || loading} />
          <DefaultButton type="button" text="Clear" onClick={clearQuery} disabled={loading} />
        </div>
      </form>

      <ShimmeredDetailsList
        items={items}
        columns={columns}
        enableShimmer={loading || fieldsLoading}
        shimmerLines={PAGE_SIZE}
        layoutMode={DetailsListLayoutMode.justified}
        selectionMode={SelectionMode.none}
        ariaLabelForShimmer="Loading list items"
        ariaLabelForGrid="SharePoint list items"
      />

      <div className={styles.pagination}>
        <DefaultButton
          text="Previous"
          onClick={goToPreviousPage}
          disabled={loading || pageIndex === 0}
        />
        <span className={styles.pageLabel}>Page {pageIndex + 1}</span>
        <DefaultButton
          text="Next"
          onClick={goToNextPage}
          disabled={loading || !nextLink}
        />
      </div>
    </div>
  );
};

export default ListBrowser;
