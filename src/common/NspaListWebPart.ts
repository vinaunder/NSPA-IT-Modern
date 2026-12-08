import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, IPropertyPaneField } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import * as strings from 'NspaCommonStrings';

import { SpRestService, IListInfo } from './SpRestService';
import { ListRepository, IQueryOptions, createMapContext, isListSelected } from './ListRepository';
import { ListProvisioner, expectedListUrl } from './ListProvisioner';
import { listSourceFields, describeColumns } from './listSourceField';
import { IListSchema } from '../models/ListSchema';
import { DataLoader, IDataLoaderProps } from '../components/DataLoader/DataLoader';
import { ListSetup, IListSetupProps } from '../components/ListSetup/ListSetup';
import setupStyles from '../components/ListSetup/ListSetup.module.scss';

export type DataSourceMode = 'list' | 'mock';

/**
 * Every list-backed web part stores:
 *  - listId: the connected list ('' = none);
 *  - dataSource: 'mock' once an editor chose sample data. Neither set = not configured yet.
 */
export interface IListWebPartProps {
  listId: string;
  dataSource?: DataSourceMode;
}

/**
 * Base for web parts that read one SharePoint list through a model (src/models).
 *
 * Not configured yet (just added to the page):
 *  - edit mode → ListSetup: checks whether the model's list exists in this site and
 *    offers "Use this list" / "Create list" / "Use mock data";
 *  - display mode → a short "not set up yet" note (never mock data by accident).
 * Configured → renderContent(), with the repository reading the list or the mock.
 */
export abstract class NspaListWebPart<P extends IListWebPartProps, T> extends BaseClientSideWebPart<P> {
  protected rest: SpRestService;
  protected repository: ListRepository<T>;
  /** Stable while the source is unchanged, so components only reload when it changes. */
  protected loadItems: () => Promise<T[]>;

  /** The model of the list this web part reads. */
  protected abstract get schema(): IListSchema<T>;

  /** Renders the web part once it has a data source. */
  protected abstract renderContent(): void;

  /** Query used by loadItems (filter/top/order). */
  protected queryOptions(): IQueryOptions { return undefined; }

  /** Other properties that change the query (besides listId). */
  protected get queryProperties(): string[] { return []; }

  protected get isConfigured(): boolean {
    return isListSelected(this.properties.listId) || this.properties.dataSource === 'mock';
  }

  protected onInit(): Promise<void> {
    this.rest = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this.refreshRepository();
    return Promise.resolve();
  }

  public render(): void {
    if (this.isConfigured) {
      this.renderContent();
    } else if (this.displayMode === DisplayMode.Edit) {
      this._renderSetup();
    } else {
      ReactDom.render(React.createElement('p', { className: setupStyles.hint }, strings.NotConfigured), this.domElement);
    }
  }

  protected refreshRepository(): void {
    const repository: ListRepository<T> = new ListRepository<T>(
      this.rest, this.schema, this.properties.listId, createMapContext(this.context.pageContext.web.absoluteUrl));
    const options: IQueryOptions = this.queryOptions();
    this.repository = repository;
    this.loadItems = () => repository.getItems(options);
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'listId') {
      // A list picked in the property pane wins over mock data; clearing it shows the setup again
      this.properties.dataSource = isListSelected(newValue) ? 'list' : undefined;
    }
    if (propertyPath === 'listId' || this.queryProperties.indexOf(propertyPath) >= 0) {
      this.refreshRepository();
    }
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  protected onAfterPropertyPaneChangesApplied(): void {
    // Non-reactive property panes apply all changes at once
    this.refreshRepository();
    super.onAfterPropertyPaneChangesApplied();
    this.render();
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.render();
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  /** List picker + expected columns, for getPropertyPaneConfiguration(). */
  protected listSourceFields(label: string, anyList?: boolean): IPropertyPaneField<any>[] {
    return listSourceFields({
      anyList,
      targetProperty: 'listId',
      label,
      schema: this.schema,
      rest: this.rest,
      context: this.context,
      properties: this.properties,
      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
      key: `${this.schema.key}ListPicker`
    });
  }

  /** Renders `render(items)` once the items are loaded. */
  protected renderWithItems(render: (items: T[]) => React.ReactElement<any>): void {
    const element: React.ReactElement<IDataLoaderProps> = React.createElement(DataLoader, {
      load: this.loadItems,
      isMock: this.repository.isMock,
      render
    });
    ReactDom.render(element, this.domElement);
  }

  /** Switches to the given list (after "Use this list" or "Create list"). */
  protected connectList(list: IListInfo): void {
    this.properties.listId = list.Id;
    this.properties.dataSource = 'list';
    this._sourceChanged();
  }

  protected useMock(): void {
    this.properties.listId = '';
    this.properties.dataSource = 'mock';
    this._sourceChanged();
  }

  private _sourceChanged(): void {
    this.refreshRepository();
    ReactDom.unmountComponentAtNode(this.domElement);
    this.render();
    if (this.context.propertyPane.isPropertyPaneOpen()) { this.context.propertyPane.refresh(); }
  }

  private _renderSetup(): void {
    const webServerRelativeUrl: string = this.context.pageContext.web.serverRelativeUrl;
    const listUrl: string = expectedListUrl(webServerRelativeUrl, this.schema);
    const provisioner: ListProvisioner = new ListProvisioner(this.rest);
    const element: React.ReactElement<IListSetupProps> = React.createElement(ListSetup, {
      webPartTitle: this._webPartTitle(),
      listTitle: this.schema.title,
      listUrl,
      columns: describeColumns(this.schema),
      // Site Pages (119) comes with the site: connect it, never create it
      canCreate: this._canManageLists() && this.schema.baseTemplate !== 119,
      findList: () => this.rest.getListByUrl(listUrl),
      createList: (onProgress: (step: string) => void) => provisioner.provision(this.schema, onProgress),
      onConnect: (list: IListInfo) => this.connectList(list),
      onUseMock: () => this.useMock()
    });
    ReactDom.render(element, this.domElement);
  }

  /**
   * Whether to offer "New …" in the web part. Mock mode: always (nothing is saved). The web-level
   * permission is a hint only: list permissions may differ, and the server has the last word.
   */
  protected canAddItems(): boolean {
    if (this.repository.isMock) { return true; }
    try {
      return this.context.pageContext.web.permissions.hasPermission(SPPermission.addListItems);
    } catch (e) {
      return true;
    }
  }

  private _canManageLists(): boolean {
    try {
      return this.context.pageContext.web.permissions.hasPermission(SPPermission.manageLists);
    } catch (e) {
      return false; // local workbench: no permission information
    }
  }

  private _webPartTitle(): string {
    const entries: any[] = (this.context.manifest as any).preconfiguredEntries || [];
    return entries.length && entries[0].title ? entries[0].title.default : this.schema.title;
  }
}
