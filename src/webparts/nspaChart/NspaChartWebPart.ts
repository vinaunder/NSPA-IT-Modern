import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, IPropertyPaneField, IPropertyPaneDropdownOption,
  PropertyPaneChoiceGroup, PropertyPaneDropdown, PropertyPaneLabel, PropertyPaneSlider, PropertyPaneTextField, PropertyPaneToggle
} from '@microsoft/sp-webpart-base';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';
import * as strings from 'NspaChartWebPartStrings';
import * as common from 'NspaCommonStrings';

import NspaChart, { INspaChartProps } from './components/NspaChart';
import styles from './components/NspaChart.module.scss';
import { ChartDataService, ChartAggregation, ChartSort, DateGrouping, IChartQuery, isCategoryColumn, isValueColumn } from './ChartDataService';
import { SpRestService, IColumnInfo } from '../../common/SpRestService';
import { isListSelected } from '../../common/ListRepository';
import { DataLoader, IDataLoaderProps } from '../../components/DataLoader/DataLoader';
import { ChartKind, IChartPoint, isChartKind, parsePoints } from '../../models/chart/ChartSeries';

export type ChartDataSource = 'manual' | 'list';

export interface INspaChartWebPartProps {
  chartType: ChartKind;
  dataSource: ChartDataSource;
  /** Manual data: comma separated categories and numbers. */
  labels: string;
  values: string;
  /** List data: any list of the site, grouped by one column. */
  listId: string;
  categoryField: string;
  valueField: string;
  aggregation: ChartAggregation;
  dateGrouping: DateGrouping;
  sort: ChartSort;
  maxCategories: number;
  /** Display. */
  eyebrow: string;
  title: string;
  chartTitle: string;
  headline: string;
  unit: string;
  height: number;
  showAxes: boolean;
  showCaption: boolean;
}

/**
 * NSPA Chart — the Figma ChartControl (9:1175) as a stand-alone web part. The editor picks the
 * chart type (bars, horizontal bars, line, donut, pie) and where the values come from:
 *  - typed in the property pane (categories + numbers), or
 *  - any list of the site, grouped by a column (Choice, text, person, lookup, yes/no, date…)
 *    and measured as the item count or the sum / average of a number column.
 * PnP ChartControl (Chart.js 2.7) + a data table as the accessible alternative (ChartCard).
 */
export default class NspaChartWebPart extends BaseClientSideWebPart<INspaChartWebPartProps> {
  private _data: ChartDataService;
  /** Stable while the data settings are unchanged, so DataLoader only reloads when they change. */
  private _load: () => Promise<IChartPoint[]>;
  private _loadKey: string;
  /** Columns of the selected list, for the property pane. */
  private _columns: IColumnInfo[];
  private _columnsListId: string;
  private _columnsError: boolean;

  protected onInit(): Promise<void> {
    const rest: SpRestService = new SpRestService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._data = new ChartDataService(rest, { blank: strings.Blank, other: strings.Other, yes: strings.Yes, no: strings.No });
    return Promise.resolve();
  }

  public render(): void {
    const p: INspaChartWebPartProps = this.properties;
    if (!this._isReady()) {
      const text: string = this.displayMode === DisplayMode.Edit ? strings.SetupHint : common.NotConfigured;
      ReactDom.render(React.createElement('p', { className: styles.hint }, text), this.domElement);
      return;
    }
    const element: React.ReactElement<IDataLoaderProps> = React.createElement(DataLoader, {
      load: this._loader(),
      isMock: false,
      render: (points: IChartPoint[]) => React.createElement(NspaChart, {
        eyebrow: p.eyebrow,
        title: p.title,
        chartTitle: p.chartTitle,
        headline: p.headline,
        kind: isChartKind(p.chartType) ? p.chartType : 'bars',
        points,
        unit: p.unit || '',
        height: p.height || 240,
        showAxes: p.showAxes !== false,
        showCaption: p.showCaption !== false,
        instanceId: `nspa-chart-${this.instanceId}`
      } as INspaChartProps)
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.render();
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /** List mode needs a list and a column to group by (and a number column unless counting). */
  private _isReady(): boolean {
    const p: INspaChartWebPartProps = this.properties;
    if (p.dataSource !== 'list') { return true; }
    return isListSelected(p.listId) && !!p.categoryField && (p.aggregation === 'count' || !p.aggregation || !!p.valueField);
  }

  private _query(): IChartQuery {
    const p: INspaChartWebPartProps = this.properties;
    return {
      listId: p.listId,
      categoryField: p.categoryField,
      valueField: p.valueField,
      aggregation: p.aggregation || 'count',
      dateGrouping: p.dateGrouping || 'month',
      sort: p.sort || 'none',
      maxCategories: p.maxCategories || 0
    };
  }

  /** A new function only when the data settings change. */
  private _loader(): () => Promise<IChartPoint[]> {
    const p: INspaChartWebPartProps = this.properties;
    const manual: boolean = p.dataSource !== 'list';
    const query: IChartQuery = this._query();
    const key: string = manual ? JSON.stringify(['manual', p.labels, p.values]) : JSON.stringify(query);
    if (key !== this._loadKey) {
      this._loadKey = key;
      this._load = manual
        ? () => Promise.resolve(parsePoints(p.labels, p.values))
        : () => this._data.load(query);
    }
    return this._load;
  }

  // ---------------------------------------------------------------------------
  // Property pane
  // ---------------------------------------------------------------------------

  protected onPropertyPaneConfigurationStart(): void {
    this._loadColumns();
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'listId' && oldValue !== newValue) {
      // Columns of the previous list mean nothing in the new one
      this.properties.categoryField = '';
      this.properties.valueField = '';
      this._loadColumns();
    }
    if (propertyPath === 'dataSource') {
      this._loadColumns();
    }
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  /** Reads the columns of the selected list once, then refreshes the pane. */
  private _loadColumns(): void {
    const listId: string = this.properties.listId;
    if (this.properties.dataSource !== 'list' || !isListSelected(listId) || this._columnsListId === listId) { return; }
    this._columnsListId = listId;
    this._columns = undefined;
    this._columnsError = false;
    this._data.getColumns(listId)
      .then((columns: IColumnInfo[]) => {
        if (this._columnsListId !== listId) { return; }
        this._columns = columns;
        this.context.propertyPane.refresh();
      })
      .catch(() => {
        if (this._columnsListId !== listId) { return; }
        this._columnsError = true;
        this._columnsListId = undefined; // retry next time the pane opens
        this.context.propertyPane.refresh();
      });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const p: INspaChartWebPartProps = this.properties;
    const round: boolean = p.chartType === 'donut' || p.chartType === 'pie';
    return {
      pages: [{
        header: { description: strings.PropertyPaneDescription },
        groups: [{
          groupName: strings.ChartGroupName,
          groupFields: [
            PropertyPaneChoiceGroup('chartType', {
              label: strings.ChartTypeLabel,
              options: [
                { key: 'bars', text: strings.TypeBars, iconProps: { officeFabricIconFontName: 'BarChartVertical' } },
                { key: 'hbars', text: strings.TypeHorizontalBars, iconProps: { officeFabricIconFontName: 'BarChartHorizontal' } },
                { key: 'line', text: strings.TypeLine, iconProps: { officeFabricIconFontName: 'LineChart' } },
                { key: 'donut', text: strings.TypeDonut, iconProps: { officeFabricIconFontName: 'DonutChart' } },
                { key: 'pie', text: strings.TypePie, iconProps: { officeFabricIconFontName: 'PieSingle' } }
              ]
            })
          ]
        }, {
          groupName: strings.DataGroupName,
          groupFields: this._dataFields()
        }, {
          groupName: strings.DisplayGroupName,
          groupFields: [
            PropertyPaneTextField('eyebrow', { label: strings.EyebrowLabel }),
            PropertyPaneTextField('title', { label: strings.TitleLabel }),
            PropertyPaneTextField('chartTitle', { label: strings.ChartTitleLabel }),
            PropertyPaneTextField('headline', { label: strings.HeadlineLabel, description: strings.HeadlineDescription }),
            PropertyPaneTextField('unit', { label: strings.UnitLabel }),
            PropertyPaneSlider('height', { label: strings.HeightLabel, min: 96, max: 480, step: 8 }),
            PropertyPaneToggle('showAxes', { label: strings.ShowAxesLabel, disabled: round }),
            PropertyPaneToggle('showCaption', { label: strings.ShowCaptionLabel })
          ]
        }]
      }]
    };
  }

  private _dataFields(): IPropertyPaneField<any>[] {
    const p: INspaChartWebPartProps = this.properties;
    const fields: IPropertyPaneField<any>[] = [
      PropertyPaneChoiceGroup('dataSource', {
        label: strings.DataSourceLabel,
        options: [
          { key: 'manual', text: strings.SourceManual },
          { key: 'list', text: strings.SourceList }
        ]
      })
    ];

    if (p.dataSource !== 'list') {
      fields.push(
        PropertyPaneTextField('labels', { label: strings.LabelsLabel, description: strings.LabelsDescription }),
        PropertyPaneTextField('values', { label: strings.ValuesLabel, description: strings.ValuesDescription })
      );
      return fields;
    }

    fields.push(PropertyFieldListPicker('listId', {
      label: strings.ListLabel,
      selectedList: p.listId,
      includeHidden: false,
      orderBy: PropertyFieldListPickerOrderBy.Title,
      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
      properties: p,
      context: this.context,
      key: 'nspaChartListPicker'
    }));
    if (!isListSelected(p.listId)) { return fields; }

    if (this._columnsError) {
      fields.push(PropertyPaneLabel('chartColumnsError', { text: strings.ColumnsError }));
      return fields;
    }
    if (!this._columns || this._columnsListId !== p.listId) {
      fields.push(PropertyPaneLabel('chartColumnsLoading', { text: strings.ColumnsLoading }));
      return fields;
    }

    const toOption: (c: IColumnInfo) => IPropertyPaneDropdownOption = (c: IColumnInfo) => ({ key: c.InternalName, text: c.Title });
    const category: IColumnInfo = this._columns.filter((c: IColumnInfo) => c.InternalName === p.categoryField)[0];
    const counting: boolean = (p.aggregation || 'count') === 'count';
    fields.push(
      PropertyPaneDropdown('categoryField', {
        label: strings.CategoryFieldLabel,
        options: ([{ key: '', text: strings.CategoryFieldEmpty }] as IPropertyPaneDropdownOption[]).concat(this._columns.filter(isCategoryColumn).map(toOption))
      })
    );
    if (category && category.TypeAsString === 'DateTime') {
      fields.push(PropertyPaneDropdown('dateGrouping', {
        label: strings.DateGroupingLabel,
        options: [
          { key: 'day', text: strings.DateDay },
          { key: 'month', text: strings.DateMonth },
          { key: 'year', text: strings.DateYear }
        ]
      }));
    }
    fields.push(
      PropertyPaneDropdown('aggregation', {
        label: strings.AggregationLabel,
        options: [
          { key: 'count', text: strings.AggregationCount },
          { key: 'sum', text: strings.AggregationSum },
          { key: 'average', text: strings.AggregationAverage }
        ]
      })
    );
    if (!counting) {
      fields.push(PropertyPaneDropdown('valueField', {
        label: strings.ValueFieldLabel,
        options: ([{ key: '', text: strings.CategoryFieldEmpty }] as IPropertyPaneDropdownOption[]).concat(this._columns.filter(isValueColumn).map(toOption))
      }));
    }
    fields.push(
      PropertyPaneDropdown('sort', {
        label: strings.SortLabel,
        options: [
          { key: 'none', text: strings.SortNone },
          { key: 'valueDesc', text: strings.SortValueDesc },
          { key: 'valueAsc', text: strings.SortValueAsc },
          { key: 'label', text: strings.SortLabelAZ }
        ]
      }),
      PropertyPaneSlider('maxCategories', { label: strings.MaxCategoriesLabel, min: 2, max: 30, step: 1 }),
      PropertyPaneLabel('chartLargeListHint', { text: strings.LargeListHint })
    );
    return fields;
  }
}
