import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneSlider,
  PropertyPaneToggle,
  PropertyPaneLabel
} from '@microsoft/sp-webpart-base';
import { PropertyFieldSwatchColorPicker, PropertyFieldSwatchColorPickerStyle } from '@pnp/spfx-property-controls/lib/PropertyFieldSwatchColorPicker';
import { PropertyFieldToggleWithCallout } from '@pnp/spfx-property-controls/lib/PropertyFieldToggleWithCallout';
import { CalloutTriggers } from '@pnp/spfx-property-controls/lib/PropertyFieldHeader';

import * as strings from 'NspaOpportunitiesWebPartStrings';
import NspaOpportunities from './components/NspaOpportunities';
import { INspaOpportunitiesProps, OpportunitiesLayout } from './components/INspaOpportunitiesProps';
import {
  OpportunityService, DefaultView, DEFAULT_OPPORTUNITY_COLUMNS, LEGACY_COLUMNS, opportunitySampleColumns
} from './components/OpportunityService';
import { NspaListWebPart, IListWebPartProps } from '../../common/NspaListWebPart';
import { GridService } from '../../common/grid/GridService';
import { ColumnPicker } from '../../common/grid/ColumnPicker';
import { IListSchema } from '../../models/ListSchema';
import { IOpportunity, OPPORTUNITIES_LIST } from '../../models/opportunities/Opportunity';

export interface INspaOpportunitiesWebPartProps extends IListWebPartProps {
  layout: OpportunitiesLayout;
  eyebrow: string;
  title: string;
  linkText: string;
  linkUrl: string;
  /** Internal names of the tracker columns, in display order (empty = Figma defaults). */
  viewFields: string[];
  /** Earlier setting (logical keys: type, owner…), migrated to viewFields on load. */
  visibleColumns?: string[];
  defaultView: DefaultView;
  pageSize: number;
  accentColor: string;
  brandFont: 'inter' | 'segoe';
  showFilterBar: boolean;
  showFiltersPane: boolean;
  showAudienceLabels: boolean;
  disclaimer: string;
}

/** Brand swatches offered in the property pane (Figma 9:1406). */
const ACCENT_COLORS: Array<{ color: string; label: string }> = [
  { color: '#004990', label: 'Primary' },
  { color: '#102B49', label: 'Secondary' },
  { color: '#118ACB', label: 'Accent' },
  { color: '#52667B', label: 'Muted' },
  { color: '#176348', label: 'Success' }
];

export default class NspaOpportunitiesWebPart extends NspaListWebPart<INspaOpportunitiesWebPartProps, IOpportunity> {
  private _service: OpportunityService;
  private _columns: GridService;
  private _picker: ColumnPicker;
  private _listUrl: string;

  protected get schema(): IListSchema<IOpportunity> { return OPPORTUNITIES_LIST; }

  protected onInit(): Promise<void> {
    const p: INspaOpportunitiesWebPartProps = this.properties;
    // Pages saved with the earlier "Visible columns" keep their columns (Title always came first)
    if ((!p.viewFields || !p.viewFields.length) && p.visibleColumns && p.visibleColumns.length) {
      p.viewFields = ['Title'].concat(p.visibleColumns.map((k: string) => LEGACY_COLUMNS[k]).filter((n: string) => !!n));
    }
    p.visibleColumns = undefined;
    this._picker = new ColumnPicker({
      properties: p,
      defaultViewFields: DEFAULT_OPPORTUNITY_COLUMNS,
      refreshPane: () => this.context.propertyPane.refresh()
    });
    return super.onInit();
  }

  protected renderContent(): void {
    const p: INspaOpportunitiesWebPartProps = this.properties;
    const element: React.ReactElement<INspaOpportunitiesProps> = React.createElement(NspaOpportunities, {
      service: this._service,
      columns: this._columns,
      layout: p.layout || 'tracker',
      eyebrow: p.eyebrow,
      title: p.title,
      linkText: p.linkText,
      linkUrl: p.linkUrl,
      listUrl: this._listUrl,
      viewFields: p.viewFields || [],
      defaultView: p.defaultView || 'active',
      pageSize: p.pageSize || 25,
      accentColor: p.accentColor,
      brandFont: p.brandFont || 'inter',
      showFilterBar: p.showFilterBar !== false,
      showFiltersPane: !!p.showFiltersPane,
      showAudienceLabels: !!p.showAudienceLabels,
      disclaimer: p.disclaimer
    });
    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.1');
  }

  /** Figma shows an explicit "Apply settings" button: changes apply on save, not per keystroke. */
  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  /** Paging and filters run in OpportunityService, on top of the base repository (list or mock). */
  protected refreshRepository(): void {
    super.refreshRepository();
    if (!this._columns || this._columns.listId !== this.properties.listId) {
      this._columns = new GridService(this.rest, this.properties.listId, false, opportunitySampleColumns(strings.ColTitle));
    }
    const service: OpportunityService = new OpportunityService(this.repository);
    this._service = service;
    this._listUrl = undefined;
    service.getListUrl()
      .then((url: string) => {
        if (url && this._service === service) { this._listUrl = url; if (this.isConfigured) { this.render(); } }
      })
      .catch(() => { /* the component shows the load error */ });
  }

  protected onPropertyPaneConfigurationStart(): void {
    this._picker.load(this._columns);
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'listId' && oldValue !== newValue) {
      // Columns of the previous list mean nothing in the new one
      this.properties.viewFields = [];
      this._picker.load(this._columns);
    }
    this._picker.onFieldChanged(propertyPath);
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.SourceGroupName,
              groupFields: [
                ...this.listSourceFields(strings.SourceListLabel),
                ...this._picker.fields(),
                PropertyPaneDropdown('defaultView', {
                  label: strings.DefaultViewLabel,
                  options: [
                    { key: 'active', text: strings.ViewActive },
                    { key: 'next30', text: strings.ViewNext30 },
                    { key: 'all', text: strings.ViewAll }
                  ]
                }),
                PropertyPaneLabel('viewHelp', { text: strings.DefaultViewHelp }),
                PropertyPaneSlider('pageSize', { label: strings.PageSizeLabel, min: 5, max: 50, step: 5 })
              ]
            },
            {
              groupName: strings.LayoutGroupName,
              groupFields: [
                PropertyPaneDropdown('layout', {
                  label: strings.LayoutLabel,
                  options: [
                    { key: 'tracker', text: strings.LayoutTracker },
                    { key: 'cards', text: strings.LayoutCards }
                  ]
                }),
                PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
                PropertyPaneTextField('title', { label: strings.TitleLabel }),
                PropertyPaneTextField('linkText', { label: strings.LinkTextLabel }),
                PropertyPaneTextField('linkUrl', { label: strings.LinkUrlLabel }),
                PropertyPaneTextField('disclaimer', { label: strings.DisclaimerLabel, multiline: true })
              ]
            },
            {
              groupName: strings.AppearanceGroupName,
              groupFields: [
                PropertyFieldSwatchColorPicker('accentColor', {
                  label: strings.AccentColorLabel,
                  selectedColor: this.properties.accentColor,
                  colors: ACCENT_COLORS,
                  style: PropertyFieldSwatchColorPickerStyle.Inline,
                  properties: this.properties,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  key: 'accentColor'
                }),
                PropertyPaneDropdown('brandFont', {
                  label: strings.BrandFontLabel,
                  options: [
                    { key: 'inter', text: strings.FontInter },
                    { key: 'segoe', text: strings.FontSegoe }
                  ]
                }),
                PropertyFieldToggleWithCallout('showFilterBar', {
                  key: 'showFilterBar',
                  label: strings.ShowFilterBarLabel,
                  onText: strings.On,
                  offText: strings.Off,
                  checked: this.properties.showFilterBar
                }),
                PropertyPaneToggle('showFiltersPane', {
                  label: strings.ShowFiltersPaneLabel,
                  onText: strings.On,
                  offText: strings.Off
                }),
                PropertyFieldToggleWithCallout('showAudienceLabels', {
                  key: 'showAudienceLabels',
                  label: strings.AudienceLabelsLabel,
                  onText: strings.On,
                  offText: strings.Off,
                  checked: this.properties.showAudienceLabels,
                  calloutTrigger: CalloutTriggers.Hover,
                  calloutWidth: 260,
                  calloutContent: React.createElement('div', {},
                    React.createElement('strong', {}, strings.AudienceCalloutTitle),
                    React.createElement('p', {}, strings.AudienceCalloutText))
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
