import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, IPropertyPaneField, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneLabel,
  PropertyPaneButton, PropertyPaneButtonType
} from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import * as strings from 'NspaWelcomeTourWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaWelcomeTour, { INspaWelcomeTourProps } from './components/NspaWelcomeTour';
import { TourService } from './TourService';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { IListInfo } from '../../common/SpRestService';
import { format } from '../../common/format';
import { IListSchema } from '../../models/ListSchema';
import { ITourStep, TOUR_STEPS_LIST } from '../../models/tour/TourStep';
import { shouldOpenTour } from '../../models/tour/tourState';

export interface INspaWelcomeTourWebPartProps extends IListWebPartProps {
  title: string;
  /** Change it to show the tour again to every user. */
  tourVersion: string;
  showLaunchButton: boolean;
}

/**
 * Home page welcome tour. Steps: NSPA Tour Steps list (or sample steps). It opens by itself once per
 * user and tour version, in view mode only; "seen" is kept in the NSPA Tour Completions list of the
 * same site (one item per user, item-level permissions) and cached in the browser (TourService).
 * Users never see a loading state or a "not configured" message: the web part renders nothing until
 * the steps are loaded, and nothing at all when it is not configured.
 */
export default class NspaWelcomeTourWebPart extends NspaListWebPart<INspaWelcomeTourWebPartProps, ITourStep> {
  private _tour: TourService;
  private _request: number = 0;
  /** Property pane status of the completions list. */
  private _completionsStatus: string;
  private _completionsMissing: boolean = false;
  private _creating: boolean = false;

  protected get schema(): IListSchema<ITourStep> { return TOUR_STEPS_LIST; }

  protected onInit(): Promise<void> {
    return super.onInit().then(() => this._newTourService());
  }

  public render(): void {
    if (!this.isConfigured && this.displayMode !== DisplayMode.Edit) {
      ReactDom.unmountComponentAtNode(this.domElement); // home page visitors see nothing
      return;
    }
    super.render();
  }

  protected renderContent(): void {
    const request: number = ++this._request;
    const isEditMode: boolean = this.displayMode === DisplayMode.Edit;
    this.loadItems()
      .then((steps: ITourStep[]) => {
        if (request !== this._request) { return; }
        const tour: TourService = this._tour;
        const p: INspaWelcomeTourWebPartProps = this.properties;
        const props: INspaWelcomeTourProps = {
          steps: steps || [],
          title: p.title,
          isEditMode,
          showLaunchButton: p.showLaunchButton !== false,
          version: p.tourVersion,
          shouldOpen: () => {
            const seenInBrowser: boolean = tour.seenInBrowser();
            const base: { stepCount: number; isEditMode: boolean; seenInBrowser: boolean } =
              { stepCount: (steps || []).length, isEditMode, seenInBrowser };
            if (!shouldOpenTour({ ...base, seenOnServer: false })) { return Promise.resolve(false); }
            return tour.findList().then((list: IListInfo) => list
              // Recorded in the list: open only when the list says "not seen" (unknown = do not open)
              ? tour.seenOnServer().then((seen: boolean) => shouldOpenTour({ ...base, seenOnServer: seen }))
              // No list: the browser cache alone decides
              : true);
          },
          onSeen: () => { tour.markSeen(); }
        };
        ReactDom.render(React.createElement(NspaWelcomeTour, props), this.domElement);
      })
      .catch(() => {
        if (request !== this._request) { return; }
        if (isEditMode) {
          ReactDom.render(React.createElement('p', undefined, common.LoadError), this.domElement);
        } else {
          ReactDom.unmountComponentAtNode(this.domElement);
        }
      });
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'tourVersion') { this._newTourService(); }
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  protected onPropertyPaneConfigurationStart(): void {
    this._refreshCompletionsStatus();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const completions: IPropertyPaneField<any>[] = [
      PropertyPaneLabel('completionsStatus', { text: this._completionsStatus || strings.CompletionsChecking })
    ];
    if (this._completionsMissing && this._userCanManageLists()) {
      completions.push(PropertyPaneButton('createCompletions', {
        text: this._creating ? strings.CompletionsCreating : strings.CompletionsCreate,
        buttonType: PropertyPaneButtonType.Normal,
        disabled: this._creating,
        onClick: () => { this._createCompletionsList(); return ''; }
      }));
    }
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: common.DataSourceGroupName,
          groupFields: [
            ...this.listSourceFields(strings.ListLabel),
            PropertyPaneLabel('stepsNote', { text: strings.StepsNote })
          ]
        }, {
          groupName: strings.TourGroupName,
          groupFields: [
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('tourVersion', { label: strings.VersionLabel, description: strings.VersionNote }),
            PropertyPaneToggle('showLaunchButton', { label: strings.LaunchToggle })
          ]
        }, {
          groupName: strings.CompletionsGroupName,
          groupFields: completions
        }]
      }]
    };
  }

  private _newTourService(): void {
    const page: any = this.context.pageContext;
    this._tour = new TourService(this.rest, page.web.serverRelativeUrl, String(page.web.id || ''),
      page.user && page.user.loginName || '', this.properties.tourVersion);
  }

  private _refreshCompletionsStatus(): void {
    this._tour.findList().then((list: IListInfo) => {
      this._completionsMissing = !list;
      this._completionsStatus = format(list ? strings.CompletionsFound : strings.CompletionsMissing, this._tour.listUrl);
      this.context.propertyPane.refresh();
    });
  }

  private _createCompletionsList(): void {
    this._creating = true;
    this.context.propertyPane.refresh();
    this._tour.createList()
      .then((failed: string[]) => {
        const todo: string[] = failed.map((step: string) =>
          step === 'itemLevelPermissions' ? strings.CompletionsItemLevel : strings.CompletionsVisitors);
        this._completionsMissing = false;
        this._completionsStatus = todo.length ? format(strings.CompletionsPartial, todo.join('; ')) : strings.CompletionsCreated;
      })
      .catch((e: Error) => {
        this._completionsStatus = format(strings.CompletionsError, e.message);
      })
      .then(() => {
        this._creating = false;
        this.context.propertyPane.refresh();
      });
  }

  private _userCanManageLists(): boolean {
    try {
      return this.context.pageContext.web.permissions.hasPermission(SPPermission.manageLists);
    } catch (e) {
      return false; // local workbench
    }
  }
}
