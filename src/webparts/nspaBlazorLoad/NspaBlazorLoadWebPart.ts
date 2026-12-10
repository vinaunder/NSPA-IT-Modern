import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, IPropertyPaneField, PropertyPaneTextField, PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';
import * as strings from 'NspaBlazorLoadWebPartStrings';

import { SpRestService, IContentTypeInfo, IContentTypeForms } from '../../common/SpRestService';
import { isListSelected } from '../../common/ListRepository';
import NspaBlazorLoad, { INspaBlazorLoadProps } from './components/NspaBlazorLoad';

export interface INspaBlazorLoadWebPartProps {
  /** Connected list or library ('' = none). */
  listId: string;
  displayUrl: string;
  editUrl: string;
  newUrl: string;
}

/** Folder content types (0x0120…) have no item forms. */
const FOLDER_CONTENT_TYPE: string = '0x0120';

/**
 * NspaListFormsCommandSet (src/extensions/nspaListForms). The modern list experience ignores the
 * content type form URLs, so on "Apply" this Command Set is registered on the selected list only,
 * with the URLs filled in as its properties: it adds New / Edit / Open buttons that go to them.
 */
const FORMS_COMMANDSET_ID: string = '450d1ce9-b4a5-4cde-bf5b-fd7964dc642d';
const FORMS_COMMANDSET_LOCATION: string = 'ClientSideExtension.ListViewCommandSet.CommandBar';

/**
 * Base of the Blazor loader. For now it only connects a list or library to Blazor forms:
 * on "Apply" in the property pane, displayUrl / editUrl / newUrl are written to every content
 * type of the list (DisplayFormUrl / EditFormUrl / NewFormUrl), so New, Edit and Display open
 * them in the classic experience, and NspaListFormsCommandSet is registered on the list for the
 * modern experience. The page shows the NspaBlazorLoad placeholder; the Blazor components will be loaded there.
 */
export default class NspaBlazorLoadWebPart extends BaseClientSideWebPart<INspaBlazorLoadWebPartProps> {
  private _rest: SpRestService;
  /** Result of the last form update, shown in the property pane. */
  private _status: string = '';

  protected onInit(): Promise<void> {
    this._rest = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    return Promise.resolve();
  }

  public render(): void {
    const element: React.ReactElement<INspaBlazorLoadProps> = React.createElement(NspaBlazorLoad, {
      listId: this.properties.listId
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /** Changes are applied with the pane's "Apply" button: one list update instead of one per keystroke. */
  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  protected onAfterPropertyPaneChangesApplied(): void {
    super.onAfterPropertyPaneChangesApplied();
    this._updateListForms();
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const formFields: IPropertyPaneField<any>[] = [
      PropertyPaneTextField('newUrl', { label: strings.NewUrlLabel, placeholder: strings.UrlPlaceholder }),
      PropertyPaneTextField('editUrl', { label: strings.EditUrlLabel, placeholder: strings.UrlPlaceholder }),
      PropertyPaneTextField('displayUrl', { label: strings.DisplayUrlLabel, placeholder: strings.UrlPlaceholder }),
      PropertyPaneLabel('formsNote', { text: strings.FormsNote })
    ];
    if (this._status) {
      formFields.push(PropertyPaneLabel('formsStatus', { text: this._status }));
    }
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: strings.SourceGroupName,
          groupFields: [
            // No baseTemplate: lists and document libraries
            PropertyFieldListPicker('listId', {
              label: strings.ListLabel,
              selectedList: this.properties.listId,
              includeHidden: false,
              orderBy: PropertyFieldListPickerOrderBy.Title,
              onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
              properties: this.properties,
              context: this.context,
              key: 'blazorLoadListPicker'
            })
          ]
        }, {
          groupName: strings.FormsGroupName,
          groupFields: formFields
        }]
      }]
    };
  }

  /** Writes the informed URLs to every (non-folder) content type of the selected list. */
  private _updateListForms(): void {
    const listId: string = this.properties.listId;
    const forms: IContentTypeForms = this._forms();
    if (!isListSelected(listId) || !Object.keys(forms).length) { return; }
    if (!this._canManageLists()) {
      this._setStatus(strings.NoPermission);
      return;
    }
    this._setStatus(strings.Saving);
    this._rest.getListContentTypes(listId)
      .then((contentTypes: IContentTypeInfo[]) => {
        const targets: IContentTypeInfo[] = contentTypes.filter((ct: IContentTypeInfo) =>
          ct.Id && ct.Id.indexOf(FOLDER_CONTENT_TYPE) !== 0 && !this._hasForms(ct, forms));
        // One at a time: parallel MERGEs on the same list can conflict on the server
        return targets.reduce((chain: Promise<void>, ct: IContentTypeInfo) =>
          chain.then(() => this._rest.updateContentTypeForms(listId, ct.Id, forms)), Promise.resolve())
          // Modern experience: register the Command Set on this list (no-op when it is already there)
          .then(() => this._rest.ensureListExtension(listId, FORMS_COMMANDSET_ID, FORMS_COMMANDSET_LOCATION, 'NSPA List Forms', {
            newUrl: forms.NewFormUrl || '',
            editUrl: forms.EditFormUrl || '',
            displayUrl: forms.DisplayFormUrl || ''
          }))
          .then(() => contentTypes.filter((ct: IContentTypeInfo) => ct.Id && ct.Id.indexOf(FOLDER_CONTENT_TYPE) !== 0).length);
      })
      .then((count: number) => this._setStatus(strings.Saved.replace('{0}', String(count))))
      .catch((e: Error) => {
        console.error('[NspaBlazorLoad]', e);
        this._setStatus(`${strings.SaveError} ${e.message}`);
      });
  }

  /** Only the URLs the editor filled in; an empty field leaves that form unchanged. */
  private _forms(): IContentTypeForms {
    const forms: IContentTypeForms = {};
    const p: INspaBlazorLoadWebPartProps = this.properties;
    if (p.newUrl && p.newUrl.trim()) { forms.NewFormUrl = p.newUrl.trim(); }
    if (p.editUrl && p.editUrl.trim()) { forms.EditFormUrl = p.editUrl.trim(); }
    if (p.displayUrl && p.displayUrl.trim()) { forms.DisplayFormUrl = p.displayUrl.trim(); }
    return forms;
  }

  /** Content type already has these URLs: nothing to write. */
  private _hasForms(ct: IContentTypeInfo, forms: IContentTypeForms): boolean {
    return Object.keys(forms).every((key: string) => (ct as any)[key] === (forms as any)[key]);
  }

  private _setStatus(status: string): void {
    this._status = status;
    if (this.context.propertyPane.isPropertyPaneOpen()) { this.context.propertyPane.refresh(); }
  }

  private _canManageLists(): boolean {
    try {
      return this.context.pageContext.web.permissions.hasPermission(SPPermission.manageLists);
    } catch (e) {
      return false; // local workbench: no permission information
    }
  }
}
