import {
  buildChartWorkbookXlsxBytes,
  buildWorksheetXlsxBytes,
  columnIndexToExcelLetter,
  type ChartWorksheetSeriesData,
  type WorksheetCellValue,
} from '@re-ppt-master/adapter-ooxml';
import {
  escapeXmlAttr,
  escapeXmlText,
  fontPxToHundredthsPt,
  normalizeHex6,
  pxToEmu,
  type AuxiliaryPackagePart,
  type CompiledNativeObjectResult,
  type NativeIdAllocator,
  type SlideRelationshipSpec,
} from '../types.js';

const utf8Encoder = new TextEncoder();

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const NS_CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
export const NS_CS = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
export const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export const REL_TYPE_CHART =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
export const REL_TYPE_CHARTEX =
  'http://schemas.microsoft.com/office/2014/relationships/chartEx';
export const REL_TYPE_CHART_STYLE =
  'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
export const REL_TYPE_CHART_COLOR_STYLE =
  'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
export const REL_TYPE_PACKAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';

export const CT_CHART =
  'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const CT_CHARTEX = 'application/vnd.ms-office.chartex+xml';
export const CT_CHART_STYLE = 'application/vnd.ms-office.chartstyle+xml';
export const CT_CHART_COLOR_STYLE = 'application/vnd.ms-office.chartcolorstyle+xml';
export const CT_XLSX =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const DEFAULT_CHART_PALETTE: readonly string[] = [
  '4472C4',
  'ED7D31',
  'A5A5A5',
  'FFC000',
  '5B9BD5',
  '70AD47',
  '264478',
  '9E480E',
];

const PRIMARY_CAT_AX_ID = '2068027336';
const PRIMARY_VAL_AX_ID = '2113994440';
const SECONDARY_CAT_AX_ID = '2080229232';
const SECONDARY_VAL_AX_ID = '2098941040';
const XY_X_AX_ID = '2080229232';
const XY_Y_AX_ID = '2098941040';

/**
 * All 22 native PowerPoint chart families/variants (plus standard aliases)
 * supported by the pure TypeScript OOXML DrawingML + ChartEx compiler.
 */
export const SUPPORTED_NATIVE_CHART_TYPES = [
  // Classic Category / Value (<c:chartSpace>)
  'column',
  'column_clustered',
  'column_stacked',
  'column_percent_stacked',
  'bar',
  'bar_clustered',
  'bar_stacked',
  'bar_percent_stacked',
  'line',
  'line_markers',
  'area',
  'area_stacked',
  'pie',
  'doughnut',
  'of_pie',
  'pie_of_pie',
  'bar_of_pie',
  'radar',
  'combo',
  'dual_axis',
  // Classic XY (<c:chartSpace>)
  'scatter',
  'bubble',
  // Office 2016+ ChartEx (<cx:chartSpace> + styleN.xml + colorsN.xml)
  'waterfall',
  'funnel',
  'treemap',
  'sunburst',
  'histogram',
  'pareto',
  'box_whisker',
] as const;

export type SupportedNativeChartType = (typeof SUPPORTED_NATIVE_CHART_TYPES)[number];

export type NativeChartFlavor =
  | 'classic_category'
  | 'classic_xy'
  | 'classic_combo'
  | 'chartex';

export type CanonicalChartBaseType =
  | 'column'
  | 'bar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'of_pie'
  | 'radar'
  | 'combo'
  | 'scatter'
  | 'bubble'
  | 'waterfall'
  | 'funnel'
  | 'treemap'
  | 'sunburst'
  | 'histogram'
  | 'pareto'
  | 'box_whisker';

export interface ResolvedChartDescriptor {
  readonly baseType: CanonicalChartBaseType;
  readonly flavor: NativeChartFlavor;
  readonly grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard';
  readonly lineStyle?: 'line' | 'lineMarker';
  readonly ofPieType?: 'pie' | 'bar';
  readonly radarStyle?: 'standard' | 'marker' | 'filled';
  readonly scatterStyle?: 'line' | 'lineMarker' | 'marker' | 'smooth' | 'smoothMarker';
}

interface ChartStyleConfig {
  readonly colors: readonly string[];
  readonly fontFamily: string;
  readonly textColor: string;
  readonly axisColor: string;
  readonly gridColor: string;
  readonly chartFill?: string;
  readonly plotFill?: string;
  readonly showLegend: boolean;
  readonly legendPosition: 'b' | 'l' | 'r' | 't';
  readonly title?: string;
  readonly subtitle?: string;
  readonly lang: string;
  readonly titleFontHpt: number;
  readonly axisFontHpt: number;
  readonly legendFontHpt: number;
  readonly axisTitles: {
    readonly category?: string;
    readonly value?: string;
    readonly secondaryValue?: string;
    readonly x?: string;
    readonly y?: string;
  };
}

interface DataLabelsConfig {
  readonly showValue: boolean;
  readonly showCategory: boolean;
  readonly showSeries: boolean;
  readonly showPercent: boolean;
  readonly showBubbleSize: boolean;
  readonly showLeaderLines: boolean;
  readonly position?: string;
  readonly color?: string;
  readonly fontSizeHpt?: number;
  readonly bold?: boolean;
  readonly numberFormat?: string;
}

interface NormalizedCategorySeries {
  readonly name: string;
  readonly values: readonly number[];
  readonly colorHex?: string;
  readonly pointColors?: readonly string[];
  readonly lineWidthPt?: number;
  readonly fillOpacity?: number;
}

interface NormalizedComboPlot {
  readonly type: 'column' | 'line' | 'area';
  readonly axis: 'primary' | 'secondary';
  readonly grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard';
  readonly lineStyle: 'line' | 'lineMarker';
  readonly series: readonly NormalizedCategorySeries[];
  readonly startIndex: number;
  readonly dataLabels?: DataLabelsConfig;
}

interface NormalizedXySeries {
  readonly name: string;
  readonly x: readonly number[];
  readonly y: readonly number[];
  readonly sizes?: readonly number[];
  readonly colorHex?: string;
}

interface NormalizedBoxWhiskerSeries {
  readonly name: string;
  readonly categories: readonly string[];
  readonly values: readonly number[];
}

type NormalizedChartExData =
  | {
      readonly type: 'waterfall';
      readonly seriesName: string;
      readonly categories: readonly string[];
      readonly values: readonly number[];
      readonly subtotals: readonly number[];
    }
  | {
      readonly type: 'funnel';
      readonly seriesName: string;
      readonly categories: readonly string[];
      readonly values: readonly number[];
    }
  | {
      readonly type: 'pareto';
      readonly seriesName: string;
      readonly categories: readonly string[];
      readonly values: readonly number[];
    }
  | {
      readonly type: 'treemap';
      readonly seriesName: string;
      readonly levels: readonly (readonly string[])[];
      readonly values: readonly number[];
      readonly parentLabels: 'overlapping' | 'banner' | 'none';
    }
  | {
      readonly type: 'sunburst';
      readonly seriesName: string;
      readonly levels: readonly (readonly string[])[];
      readonly values: readonly number[];
      readonly parentLabels: 'overlapping' | 'banner' | 'none';
    }
  | {
      readonly type: 'histogram';
      readonly seriesName: string;
      readonly values: readonly number[];
      readonly binCount?: number;
      readonly binSize?: number;
    }
  | {
      readonly type: 'box_whisker';
      readonly series: readonly NormalizedBoxWhiskerSeries[];
      readonly sharedCategories?: readonly string[];
    };

function compactKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, '');
}

function isRecord(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

function asFiniteNumber(value: unknown, fieldName: string): number {
  if (typeof value === 'boolean' || value === null || value === undefined || value === '') {
    throw new Error(`Native chart ${fieldName} must be a finite number`);
  }
  const n = typeof value === 'number' ? value : Number(value);
  if (!Number.isFinite(n)) {
    throw new Error(`Native chart ${fieldName} must be finite, got "${String(value)}"`);
  }
  return n;
}

function asOptionalBool(value: unknown): boolean | undefined {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  if (typeof value === 'string') {
    const low = value.trim().toLowerCase();
    if (low === 'true' || low === '1' || low === 'yes') return true;
    if (low === 'false' || low === '0' || low === 'no') return false;
  }
  return undefined;
}

function asNonEmptyString(value: unknown): string | undefined {
  if (typeof value === 'string') {
    const t = value.trim();
    return t.length > 0 ? t : undefined;
  }
  if (isRecord(value) && typeof value.text === 'string') {
    const t = value.text.trim();
    return t.length > 0 ? t : undefined;
  }
  return undefined;
}

function normalizeGrouping(
  raw: unknown,
  defaultVal: 'clustered' | 'stacked' | 'percentStacked' | 'standard',
): 'clustered' | 'stacked' | 'percentStacked' | 'standard' {
  if (raw === undefined || raw === null) return defaultVal;
  const k = compactKey(raw);
  if (k === 'clustered') return 'clustered';
  if (k === 'stacked') return 'stacked';
  if (k === 'percentstacked' || k === 'stacked100' || k === '100' || k === 'percent') {
    return 'percentStacked';
  }
  if (k === 'standard') return 'standard';
  return defaultVal;
}

/**
 * Resolves any supported chart type/variant string (plus payload modifiers like
 * `grouping`, `line_style`, `of_pie_type`, `radar_style`) into a canonical descriptor.
 */
export function normalizeNativeChartType(
  rawType: unknown,
  payload?: Record<string, unknown>,
): ResolvedChartDescriptor {
  const key = compactKey(rawType || payload?.chart_type || payload?.chartType || 'column');

  const rawGrouping = payload?.grouping ?? payload?.chart_grouping;
  const stackedFlag = asOptionalBool(payload?.stacked);
  const rawLineStyle = payload?.line_style ?? payload?.lineStyle;
  const markersFlag = asOptionalBool(payload?.markers);
  const rawOfPieType = payload?.of_pie_type ?? payload?.ofPieType ?? payload?.secondary_type;
  const rawRadarStyle = payload?.radar_style ?? payload?.radarStyle;
  const rawScatterStyle = payload?.scatter_style ?? payload?.scatterStyle;

  const resolveBarColGrouping = (
    fallback: 'clustered' | 'stacked' | 'percentStacked',
  ): 'clustered' | 'stacked' | 'percentStacked' => {
    if (rawGrouping !== undefined) {
      const g = normalizeGrouping(rawGrouping, fallback);
      return g === 'standard' ? fallback : g;
    }
    if (stackedFlag === true) return 'stacked';
    return fallback;
  };

  const resolveLineAreaGrouping = (
    fallback: 'standard' | 'stacked' | 'percentStacked',
  ): 'standard' | 'stacked' | 'percentStacked' => {
    if (rawGrouping !== undefined) {
      const g = normalizeGrouping(rawGrouping, fallback);
      return g === 'clustered' ? 'standard' : g;
    }
    if (stackedFlag === true) return 'stacked';
    return fallback;
  };

  const resolveLineStyle = (fallback: 'line' | 'lineMarker'): 'line' | 'lineMarker' => {
    if (rawLineStyle !== undefined) {
      const lk = compactKey(rawLineStyle);
      if (lk === 'linemarker' || lk === 'markers' || lk === 'marker') return 'lineMarker';
      if (lk === 'line' || lk === 'none') return 'line';
    }
    if (markersFlag !== undefined) {
      return markersFlag ? 'lineMarker' : 'line';
    }
    return fallback;
  };

  const resolveRadarStyle = (fallback: 'standard' | 'marker' | 'filled'): 'standard' | 'marker' | 'filled' => {
    if (rawRadarStyle !== undefined) {
      const rk = compactKey(rawRadarStyle);
      if (rk === 'filled') return 'filled';
      if (rk === 'standard' || rk === 'line') return 'standard';
      if (rk === 'marker' || rk === 'linemarker' || rk === 'markers') return 'marker';
    }
    return fallback;
  };

  const resolveScatterStyle = (
    fallback: 'line' | 'lineMarker' | 'marker' | 'smooth' | 'smoothMarker',
  ): 'line' | 'lineMarker' | 'marker' | 'smooth' | 'smoothMarker' => {
    if (rawScatterStyle !== undefined) {
      const sk = compactKey(rawScatterStyle);
      if (sk === 'line') return 'line';
      if (sk === 'linemarker') return 'lineMarker';
      if (sk === 'smooth') return 'smooth';
      if (sk === 'smoothmarker') return 'smoothMarker';
      if (sk === 'marker' || sk === 'markers') return 'marker';
    }
    return fallback;
  };

  switch (key) {
    case 'col':
    case 'column':
    case 'columnclustered':
      return {
        baseType: 'column',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('clustered'),
      };
    case 'columnstacked':
      return {
        baseType: 'column',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('stacked'),
      };
    case 'columnpercentstacked':
    case 'columnstacked100':
    case 'column100':
      return {
        baseType: 'column',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('percentStacked'),
      };
    case 'bar':
    case 'barclustered':
      return {
        baseType: 'bar',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('clustered'),
      };
    case 'barstacked':
      return {
        baseType: 'bar',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('stacked'),
      };
    case 'barpercentstacked':
    case 'barstacked100':
    case 'bar100':
      return {
        baseType: 'bar',
        flavor: 'classic_category',
        grouping: resolveBarColGrouping('percentStacked'),
      };
    case 'line':
      return {
        baseType: 'line',
        flavor: 'classic_category',
        grouping: resolveLineAreaGrouping('standard'),
        lineStyle: resolveLineStyle('line'),
      };
    case 'linemarkers':
    case 'linemarker':
      return {
        baseType: 'line',
        flavor: 'classic_category',
        grouping: resolveLineAreaGrouping('standard'),
        lineStyle: resolveLineStyle('lineMarker'),
      };
    case 'linestacked':
      return {
        baseType: 'line',
        flavor: 'classic_category',
        grouping: 'stacked',
        lineStyle: resolveLineStyle('line'),
      };
    case 'linemarkersstacked':
    case 'linestackedmarkers':
      return {
        baseType: 'line',
        flavor: 'classic_category',
        grouping: 'stacked',
        lineStyle: 'lineMarker',
      };
    case 'linepercentstacked':
    case 'linestacked100':
      return {
        baseType: 'line',
        flavor: 'classic_category',
        grouping: 'percentStacked',
        lineStyle: resolveLineStyle('line'),
      };
    case 'area':
      return {
        baseType: 'area',
        flavor: 'classic_category',
        grouping: resolveLineAreaGrouping('standard'),
      };
    case 'areastacked':
      return {
        baseType: 'area',
        flavor: 'classic_category',
        grouping: resolveLineAreaGrouping('stacked'),
      };
    case 'areapercentstacked':
    case 'areastacked100':
    case 'area100':
      return {
        baseType: 'area',
        flavor: 'classic_category',
        grouping: 'percentStacked',
      };
    case 'pie':
    case 'pieexploded':
      return { baseType: 'pie', flavor: 'classic_category' };
    case 'doughnut':
    case 'donut':
    case 'doughnutexploded':
    case 'donutexploded':
      return { baseType: 'doughnut', flavor: 'classic_category' };
    case 'ofpie':
    case 'pieofpie':
      return {
        baseType: 'of_pie',
        flavor: 'classic_category',
        ofPieType: compactKey(rawOfPieType) === 'bar' ? 'bar' : 'pie',
      };
    case 'barofpie':
      return {
        baseType: 'of_pie',
        flavor: 'classic_category',
        ofPieType: 'bar',
      };
    case 'radar':
      return {
        baseType: 'radar',
        flavor: 'classic_category',
        radarStyle: resolveRadarStyle('marker'),
      };
    case 'radarfilled':
      return {
        baseType: 'radar',
        flavor: 'classic_category',
        radarStyle: 'filled',
      };
    case 'radarmarkers':
      return {
        baseType: 'radar',
        flavor: 'classic_category',
        radarStyle: 'marker',
      };
    case 'combo':
    case 'combochart':
    case 'dualaxis':
    case 'dualaxischart':
      return { baseType: 'combo', flavor: 'classic_combo' };
    case 'scatter':
    case 'xy':
    case 'xyscatter':
      return {
        baseType: 'scatter',
        flavor: 'classic_xy',
        scatterStyle: resolveScatterStyle('marker'),
      };
    case 'bubble':
    case 'bubblechart':
      return { baseType: 'bubble', flavor: 'classic_xy' };
    case 'waterfall':
    case 'waterfallchart':
      return { baseType: 'waterfall', flavor: 'chartex' };
    case 'funnel':
    case 'funnelchart':
      return { baseType: 'funnel', flavor: 'chartex' };
    case 'treemap':
    case 'treemapchart':
      return { baseType: 'treemap', flavor: 'chartex' };
    case 'sunburst':
    case 'sunburstchart':
      return { baseType: 'sunburst', flavor: 'chartex' };
    case 'histogram':
    case 'histogramchart':
      return { baseType: 'histogram', flavor: 'chartex' };
    case 'pareto':
    case 'paretochart':
      return { baseType: 'pareto', flavor: 'chartex' };
    case 'boxwhisker':
    case 'boxandwhisker':
    case 'boxplot':
      return { baseType: 'box_whisker', flavor: 'chartex' };
    default:
      throw new Error(
        `Unsupported native chart type "${String(rawType)}". Supported types: ${SUPPORTED_NATIVE_CHART_TYPES.join(', ')}`,
      );
  }
}

function extractChartStyle(payload: Record<string, unknown>): ChartStyleConfig {
  const styleObj = isRecord(payload.style) ? payload.style : {};
  const rawColors = Array.isArray(styleObj.colors)
    ? styleObj.colors
    : Array.isArray(payload.colors)
      ? payload.colors
      : [];
  const colors =
    rawColors.length > 0
      ? rawColors.map((c, idx) =>
          normalizeHex6(
            typeof c === 'string' ? c : undefined,
            DEFAULT_CHART_PALETTE[idx % DEFAULT_CHART_PALETTE.length] ?? '4472C4',
          ),
        )
      : [...DEFAULT_CHART_PALETTE];

  const fontFamily =
    asNonEmptyString(styleObj.font_family) ??
    asNonEmptyString(styleObj.fontFamily) ??
    asNonEmptyString(styleObj.font_face) ??
    asNonEmptyString(styleObj.fontFace) ??
    asNonEmptyString(payload.font_family) ??
    asNonEmptyString(payload.fontFamily) ??
    'Arial';

  const textColor = normalizeHex6(
    asNonEmptyString(styleObj.text_color) ??
      asNonEmptyString(styleObj.textColor) ??
      asNonEmptyString(styleObj.font_color) ??
      asNonEmptyString(payload.text_color),
    '334155',
  );

  const axisColor = normalizeHex6(
    asNonEmptyString(styleObj.axis_color) ??
      asNonEmptyString(styleObj.axisColor) ??
      asNonEmptyString(payload.axis_color),
    'CBD5E1',
  );

  const gridColor = normalizeHex6(
    asNonEmptyString(styleObj.grid_color) ??
      asNonEmptyString(styleObj.gridColor) ??
      asNonEmptyString(payload.grid_color),
    'E2E8F0',
  );

  const rawChartFill =
    asNonEmptyString(styleObj.chart_fill) ??
    asNonEmptyString(styleObj.chartFill) ??
    asNonEmptyString(styleObj.background) ??
    asNonEmptyString(styleObj.background_color) ??
    asNonEmptyString(payload.background);
  const chartFill =
    rawChartFill && rawChartFill.toLowerCase() !== 'none' && rawChartFill.toLowerCase() !== 'transparent'
      ? normalizeHex6(rawChartFill, 'FFFFFF')
      : undefined;

  const rawPlotFill =
    asNonEmptyString(styleObj.plot_area_fill) ??
    asNonEmptyString(styleObj.plotAreaFill) ??
    asNonEmptyString(styleObj.plot_background);
  const plotFill =
    rawPlotFill && rawPlotFill.toLowerCase() !== 'none' && rawPlotFill.toLowerCase() !== 'transparent'
      ? normalizeHex6(rawPlotFill, 'FFFFFF')
      : undefined;

  const showLegend =
    asOptionalBool(payload.show_legend) ??
    asOptionalBool(payload.showLegend) ??
    asOptionalBool(styleObj.show_legend) ??
    asOptionalBool(styleObj.showLegend) ??
    false;

  const rawLegendPos = compactKey(
    payload.legend_position ??
      payload.legendPosition ??
      styleObj.legend_position ??
      styleObj.legendPosition ??
      'bottom',
  );
  const legendPosMap: Record<string, 'b' | 'l' | 'r' | 't'> = {
    b: 'b',
    bottom: 'b',
    l: 'l',
    left: 'l',
    r: 'r',
    right: 'r',
    t: 't',
    top: 't',
  };
  const legendPosition = legendPosMap[rawLegendPos] ?? 'b';

  const title = asNonEmptyString(payload.title);
  const subtitle = asNonEmptyString(payload.subtitle);
  const lang = asNonEmptyString(payload.lang) ?? 'en-US';

  const rawTitleSize = styleObj.title_font_size ?? styleObj.titleFontSize ?? payload.title_font_size;
  const rawAxisSize = styleObj.axis_font_size ?? styleObj.axisFontSize ?? payload.axis_font_size;
  const rawLegendSize =
    styleObj.legend_font_size ?? styleObj.legendFontSize ?? payload.legend_font_size;

  const titleFontHpt =
    typeof rawTitleSize === 'number' && rawTitleSize > 0
      ? fontPxToHundredthsPt(rawTitleSize)
      : 1400;
  const axisFontHpt =
    typeof rawAxisSize === 'number' && rawAxisSize > 0
      ? fontPxToHundredthsPt(rawAxisSize)
      : 1000;
  const legendFontHpt =
    typeof rawLegendSize === 'number' && rawLegendSize > 0
      ? fontPxToHundredthsPt(rawLegendSize)
      : 1000;

  const rawAxisTitles = isRecord(payload.axis_titles)
    ? payload.axis_titles
    : isRecord(styleObj.axis_titles)
      ? styleObj.axis_titles
      : {};

  const axisTitles = {
    category:
      asNonEmptyString(rawAxisTitles.category) ??
      asNonEmptyString(payload.category_axis_title) ??
      asNonEmptyString(styleObj.category_axis_title),
    value:
      asNonEmptyString(rawAxisTitles.value) ??
      asNonEmptyString(payload.value_axis_title) ??
      asNonEmptyString(styleObj.value_axis_title),
    secondaryValue:
      asNonEmptyString(rawAxisTitles.secondary_value) ??
      asNonEmptyString(payload.secondary_value_axis_title) ??
      asNonEmptyString(styleObj.secondary_value_axis_title),
    x:
      asNonEmptyString(rawAxisTitles.x) ??
      asNonEmptyString(payload.x_axis_title) ??
      asNonEmptyString(styleObj.x_axis_title),
    y:
      asNonEmptyString(rawAxisTitles.y) ??
      asNonEmptyString(payload.y_axis_title) ??
      asNonEmptyString(styleObj.y_axis_title),
  };

  return {
    colors,
    fontFamily,
    textColor,
    axisColor,
    gridColor,
    ...(chartFill !== undefined ? { chartFill } : {}),
    ...(plotFill !== undefined ? { plotFill } : {}),
    showLegend,
    legendPosition,
    ...(title !== undefined ? { title } : {}),
    ...(subtitle !== undefined ? { subtitle } : {}),
    lang,
    titleFontHpt,
    axisFontHpt,
    legendFontHpt,
    axisTitles,
  };
}

function parseDataLabelsConfig(
  raw: unknown,
  baseType: CanonicalChartBaseType,
  grouping?: string,
): DataLabelsConfig | undefined {
  if (raw === undefined || raw === null || raw === false) return undefined;
  const isStackedBar =
    (baseType === 'column' || baseType === 'bar') &&
    (grouping === 'stacked' || grouping === 'percentStacked');

  const defaultPosition =
    baseType === 'column' || baseType === 'bar'
      ? isStackedBar
        ? 'ctr'
        : 'outEnd'
      : baseType === 'line'
        ? 't'
        : undefined;

  if (raw === true) {
    return {
      showValue: true,
      showCategory: false,
      showSeries: false,
      showPercent: baseType === 'pie' || baseType === 'doughnut' || baseType === 'of_pie',
      showBubbleSize: false,
      showLeaderLines: baseType === 'pie' || baseType === 'doughnut' || baseType === 'of_pie',
      ...(defaultPosition ? { position: defaultPosition } : {}),
    };
  }
  if (!isRecord(raw)) return undefined;

  const showValue =
    asOptionalBool(raw.show_value ?? raw.showValue ?? raw.value) ?? true;
  const showCategory =
    asOptionalBool(raw.show_category ?? raw.showCategory ?? raw.category) ?? false;
  const showSeries =
    asOptionalBool(raw.show_series ?? raw.showSeries ?? raw.series) ?? false;
  const showPercent =
    asOptionalBool(raw.show_percent ?? raw.showPercent ?? raw.percent) ?? false;
  const showBubbleSize =
    asOptionalBool(raw.show_bubble_size ?? raw.showBubbleSize) ?? false;
  const showLeaderLines =
    asOptionalBool(raw.show_leader_lines ?? raw.showLeaderLines) ?? false;

  const posMap: Record<string, string> = {
    above: 't',
    t: 't',
    top: 't',
    below: 'b',
    b: 'b',
    bottom: 'b',
    center: 'ctr',
    ctr: 'ctr',
    inbase: 'inBase',
    insidebase: 'inBase',
    inend: 'inEnd',
    insideend: 'inEnd',
    outend: 'outEnd',
    outsideend: 'outEnd',
    l: 'l',
    left: 'l',
    r: 'r',
    right: 'r',
    bestfit: 'bestFit',
  };
  let position = raw.position !== undefined ? posMap[compactKey(raw.position)] : defaultPosition;
  if (baseType === 'area' || baseType === 'radar' || baseType === 'scatter' || baseType === 'bubble') {
    position = undefined;
  } else if (isStackedBar && position === 'outEnd') {
    position = 'ctr';
  }

  const color =
    asNonEmptyString(raw.color) !== undefined
      ? normalizeHex6(asNonEmptyString(raw.color), '334155')
      : undefined;
  const rawFontSize = raw.font_size ?? raw.fontSize;
  const fontSizeHpt =
    typeof rawFontSize === 'number' && rawFontSize > 0
      ? fontPxToHundredthsPt(rawFontSize)
      : undefined;
  const bold = asOptionalBool(raw.bold);
  const numberFormat = asNonEmptyString(raw.number_format ?? raw.numberFormat ?? raw.format);

  return {
    showValue,
    showCategory,
    showSeries,
    showPercent,
    showBubbleSize,
    showLeaderLines,
    ...(position !== undefined ? { position } : {}),
    ...(color !== undefined ? { color } : {}),
    ...(fontSizeHpt !== undefined ? { fontSizeHpt } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(numberFormat !== undefined ? { numberFormat } : {}),
  };
}

function paletteColorAt(colors: readonly string[], idx: number): string {
  return (
    colors[idx % colors.length] ??
    DEFAULT_CHART_PALETTE[idx % DEFAULT_CHART_PALETTE.length] ??
    '4472C4'
  );
}

// --- Classic XML Fragments ---

function buildFontFaceXml(fontFamily: string): string {
  const esc = escapeXmlAttr(fontFamily);
  return `<a:latin typeface="${esc}"/><a:ea typeface="${esc}"/><a:cs typeface="${esc}"/>`;
}

function buildTxPrXml(
  fontSizeHpt: number,
  colorHex: string,
  fontFamily: string,
  lang: string,
  bold = false,
): string {
  const bAttr = bold ? ' b="1"' : '';
  return (
    '<c:txPr><a:bodyPr/><a:lstStyle/>' +
    `<a:p><a:pPr><a:defRPr lang="${escapeXmlAttr(lang)}" sz="${fontSizeHpt}"${bAttr}>` +
    `<a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill>` +
    `${buildFontFaceXml(fontFamily)}` +
    '</a:defRPr></a:pPr><a:endParaRPr lang="' +
    `${escapeXmlAttr(lang)}"/></a:p></c:txPr>`
  );
}

function buildChartTitleXml(style: ChartStyleConfig): string {
  if (!style.title && !style.subtitle) {
    return '<c:autoTitleDeleted val="1"/>';
  }
  const paragraphs: string[] = [];
  if (style.title) {
    paragraphs.push(
      '<a:p><a:pPr/><a:r>' +
        `<a:rPr lang="${escapeXmlAttr(style.lang)}" sz="${style.titleFontHpt}" b="1">` +
        `<a:solidFill><a:srgbClr val="${style.textColor}"/></a:solidFill>` +
        `${buildFontFaceXml(style.fontFamily)}` +
        `</a:rPr><a:t>${escapeXmlText(style.title)}</a:t></a:r></a:p>`,
    );
  }
  if (style.subtitle) {
    paragraphs.push(
      '<a:p><a:pPr/><a:r>' +
        `<a:rPr lang="${escapeXmlAttr(style.lang)}" sz="${Math.max(900, style.titleFontHpt - 300)}">` +
        `<a:solidFill><a:srgbClr val="${style.textColor}"/></a:solidFill>` +
        `${buildFontFaceXml(style.fontFamily)}` +
        `</a:rPr><a:t>${escapeXmlText(style.subtitle)}</a:t></a:r></a:p>`,
    );
  }
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>' +
    paragraphs.join('') +
    '</c:rich></c:tx><c:layout/><c:overlay val="0"/></c:title>' +
    '<c:autoTitleDeleted val="0"/>'
  );
}

function buildAxisTitleXml(text: string | undefined, style: ChartStyleConfig): string {
  if (!text) return '';
  return (
    '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>' +
    `<a:p><a:pPr/><a:r><a:rPr lang="${escapeXmlAttr(style.lang)}" sz="${style.axisFontHpt}">` +
    `<a:solidFill><a:srgbClr val="${style.textColor}"/></a:solidFill>` +
    `${buildFontFaceXml(style.fontFamily)}` +
    `</a:rPr><a:t>${escapeXmlText(text)}</a:t></a:r></a:p>` +
    '</c:rich></c:tx><c:layout/><c:overlay val="0"/></c:title>'
  );
}

function buildLegendXml(style: ChartStyleConfig): string {
  if (!style.showLegend) return '';
  return (
    `<c:legend><c:legendPos val="${style.legendPosition}"/><c:layout/><c:overlay val="0"/>` +
    `${buildTxPrXml(style.legendFontHpt, style.textColor, style.fontFamily, style.lang)}` +
    '</c:legend>'
  );
}

function buildAreaSpPrXml(fillHex: string | undefined, nsPrefix: 'c' | 'cx' | 'cs'): string {
  if (fillHex) {
    return (
      `<${nsPrefix}:spPr>` +
      `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>` +
      `<a:ln><a:noFill/></a:ln>` +
      `</${nsPrefix}:spPr>`
    );
  }
  return `<${nsPrefix}:spPr><a:noFill/><a:ln><a:noFill/></a:ln></${nsPrefix}:spPr>`;
}

function buildStringCacheXml(values: readonly string[]): string {
  const pts = values
    .map((v, idx) => `<c:pt idx="${idx}"><c:v>${escapeXmlText(v)}</c:v></c:pt>`)
    .join('');
  return `<c:strCache><c:ptCount val="${values.length}"/>${pts}</c:strCache>`;
}

function buildNumCacheXml(values: readonly number[], formatCode = 'General'): string {
  const pts = values
    .map((v, idx) => `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>`)
    .join('');
  return (
    `<c:numCache><c:formatCode>${escapeXmlText(formatCode)}</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>${pts}</c:numCache>`
  );
}

function buildSeriesSpPrXml(
  colorHex: string,
  options?: { line?: boolean; lineWidthPt?: number; fillOpacity?: number },
): string {
  const alphaXml =
    options?.fillOpacity !== undefined && Number.isFinite(options.fillOpacity)
      ? `<a:alpha val="${Math.max(0, Math.min(100_000, Math.round(options.fillOpacity * 100_000)))}"/>`
      : '';
  const lineWidthAttr =
    options?.lineWidthPt !== undefined && options.lineWidthPt > 0
      ? ` w="${Math.round(options.lineWidthPt * 12_700)}"`
      : '';
  const lnXml =
    options?.line === false
      ? '<a:ln><a:noFill/></a:ln>'
      : `<a:ln${lineWidthAttr}><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:ln>`;
  const fillClrXml = alphaXml
    ? `<a:srgbClr val="${colorHex}">${alphaXml}</a:srgbClr>`
    : `<a:srgbClr val="${colorHex}"/>`;
  return (
    '<c:spPr>' +
    `<a:solidFill>${fillClrXml}</a:solidFill>` +
    `${lnXml}</c:spPr>`
  );
}

function buildDataPointColorsXml(
  count: number,
  colors: readonly string[],
  disableNegativeInvert = false,
): string {
  const invertXml = disableNegativeInvert ? '<c:invertIfNegative val="0"/>' : '';
  const parts: string[] = [];
  for (let i = 0; i < count; i += 1) {
    const c = paletteColorAt(colors, i);
    parts.push(
      `<c:dPt><c:idx val="${i}"/>${invertXml}` +
        `<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill>` +
        `<a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`,
    );
  }
  return parts.join('');
}

function buildMarkerXml(symbol: 'none' | 'circle', colorHex?: string, sizePt = 6): string {
  if (symbol === 'none') {
    return '<c:marker><c:symbol val="none"/></c:marker>';
  }
  const spPr = colorHex
    ? `<c:spPr><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:ln></c:spPr>`
    : '';
  return `<c:marker><c:symbol val="${symbol}"/><c:size val="${sizePt}"/>${spPr}</c:marker>`;
}

function buildDataLabelsXml(
  cfg: DataLabelsConfig | undefined,
  style: ChartStyleConfig,
): string {
  if (!cfg) return '';
  const numFmtXml = cfg.numberFormat
    ? `<c:numFmt formatCode="${escapeXmlAttr(cfg.numberFormat)}" sourceLinked="0"/>`
    : '';
  const txPrXml = buildTxPrXml(
    cfg.fontSizeHpt ?? style.axisFontHpt,
    cfg.color ?? style.textColor,
    style.fontFamily,
    style.lang,
    cfg.bold ?? false,
  );
  const posXml = cfg.position ? `<c:dLblPos val="${cfg.position}"/>` : '';
  return (
    '<c:dLbls>' +
    `${numFmtXml}${txPrXml}${posXml}` +
    `<c:showLegendKey val="0"/>` +
    `<c:showVal val="${cfg.showValue ? '1' : '0'}"/>` +
    `<c:showCatName val="${cfg.showCategory ? '1' : '0'}"/>` +
    `<c:showSerName val="${cfg.showSeries ? '1' : '0'}"/>` +
    `<c:showPercent val="${cfg.showPercent ? '1' : '0'}"/>` +
    `<c:showBubbleSize val="${cfg.showBubbleSize ? '1' : '0'}"/>` +
    `<c:showLeaderLines val="${cfg.showLeaderLines ? '1' : '0'}"/>` +
    '</c:dLbls>'
  );
}

function buildCategorySeriesXml(
  categories: readonly string[],
  series: readonly NormalizedCategorySeries[],
  chartType: 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'of_pie' | 'radar',
  style: ChartStyleConfig,
  options: {
    readonly lineStyle?: 'line' | 'lineMarker';
    readonly radarStyle?: 'standard' | 'marker' | 'filled';
    readonly exploded?: boolean;
    readonly startIndex?: number;
  } = {},
): string {
  const startIdx = options.startIndex ?? 0;
  const catEndRow = Math.max(2, categories.length + 1);
  const catXml =
    '<c:cat><c:strRef>' +
    `<c:f>Sheet1!$A$2:$A$${catEndRow}</c:f>` +
    `${buildStringCacheXml(categories)}` +
    '</c:strRef></c:cat>';

  const parts: string[] = [];
  for (let offset = 0; offset < series.length; offset += 1) {
    const item = series[offset]!;
    const globalIdx = startIdx + offset;
    const colLetter = columnIndexToExcelLetter(globalIdx + 1);
    const valEndRow = Math.max(2, item.values.length + 1);
    const seriesColor = item.colorHex ?? paletteColorAt(style.colors, globalIdx);

    const txXml =
      '<c:tx><c:strRef>' +
      `<c:f>Sheet1!$${colLetter}$1</c:f>` +
      `${buildStringCacheXml([item.name])}` +
      '</c:strRef></c:tx>';

    const valXml =
      '<c:val><c:numRef>' +
      `<c:f>Sheet1!$${colLetter}$2:$${colLetter}$${valEndRow}</c:f>` +
      `${buildNumCacheXml(item.values)}` +
      '</c:numRef></c:val>';

    let spPrXml = '';
    let invertXml = '';
    let markerXml = '';
    let explosionXml = '';
    let dPtXml = '';
    let smoothXml = '';

    if (chartType === 'column' || chartType === 'bar') {
      spPrXml = buildSeriesSpPrXml(seriesColor, { line: false });
      invertXml = '<c:invertIfNegative val="0"/>';
      if (item.pointColors && item.pointColors.length > 0) {
        dPtXml = buildDataPointColorsXml(item.values.length, item.pointColors, true);
      }
    } else if (chartType === 'line') {
      spPrXml = buildSeriesSpPrXml(seriesColor, {
        line: true,
        lineWidthPt: item.lineWidthPt ?? 2.25,
      });
      markerXml =
        options.lineStyle === 'lineMarker'
          ? buildMarkerXml('circle', seriesColor, 6)
          : buildMarkerXml('none');
      smoothXml = '<c:smooth val="0"/>';
    } else if (chartType === 'area') {
      spPrXml = buildSeriesSpPrXml(seriesColor, {
        line: item.lineWidthPt !== undefined,
        lineWidthPt: item.lineWidthPt,
        fillOpacity: item.fillOpacity,
      });
    } else if (chartType === 'pie' || chartType === 'doughnut' || chartType === 'of_pie') {
      const pointCount = chartType === 'of_pie' ? categories.length + 1 : categories.length;
      const sliceColors =
        item.pointColors && item.pointColors.length > 0 ? item.pointColors : style.colors;
      dPtXml = buildDataPointColorsXml(pointCount, sliceColors);
      if (options.exploded) {
        explosionXml = '<c:explosion val="15"/>';
      }
    } else if (chartType === 'radar') {
      const isFilled = options.radarStyle === 'filled';
      spPrXml = buildSeriesSpPrXml(seriesColor, {
        line: !isFilled,
        lineWidthPt: isFilled ? undefined : 2,
        fillOpacity: isFilled ? 0.55 : undefined,
      });
      if (options.radarStyle === 'marker') {
        markerXml = buildMarkerXml('circle', seriesColor, 5);
      } else if (options.radarStyle === 'standard') {
        markerXml = buildMarkerXml('none');
      }
    }

    parts.push(
      '<c:ser>' +
        `<c:idx val="${globalIdx}"/><c:order val="${globalIdx}"/>` +
        `${txXml}${spPrXml}${invertXml}${explosionXml}${markerXml}${dPtXml}${catXml}${valXml}${smoothXml}` +
        '</c:ser>',
    );
  }
  return parts.join('');
}

function buildXySeriesXml(
  series: readonly NormalizedXySeries[],
  chartType: 'scatter' | 'bubble',
  scatterStyle: 'line' | 'lineMarker' | 'marker' | 'smooth' | 'smoothMarker',
  style: ChartStyleConfig,
): string {
  const stride = chartType === 'bubble' ? 3 : 2;
  const parts: string[] = [];

  for (let idx = 0; idx < series.length; idx += 1) {
    const item = series[idx]!;
    const xCol = columnIndexToExcelLetter(idx * stride);
    const yCol = columnIndexToExcelLetter(idx * stride + 1);
    const endRow = Math.max(2, item.x.length + 1);
    const colorHex = item.colorHex ?? paletteColorAt(style.colors, idx);

    const txXml =
      '<c:tx><c:strRef>' +
      `<c:f>Sheet1!$${yCol}$1</c:f>` +
      `${buildStringCacheXml([item.name])}` +
      '</c:strRef></c:tx>';

    const xValXml =
      '<c:xVal><c:numRef>' +
      `<c:f>Sheet1!$${xCol}$2:$${xCol}$${endRow}</c:f>` +
      `${buildNumCacheXml(item.x)}` +
      '</c:numRef></c:xVal>';

    const yValXml =
      '<c:yVal><c:numRef>' +
      `<c:f>Sheet1!$${yCol}$2:$${yCol}$${endRow}</c:f>` +
      `${buildNumCacheXml(item.y)}` +
      '</c:numRef></c:yVal>';

    if (chartType === 'scatter') {
      const hasLine =
        scatterStyle === 'line' ||
        scatterStyle === 'lineMarker' ||
        scatterStyle === 'smooth' ||
        scatterStyle === 'smoothMarker';
      const hasMarker =
        scatterStyle === 'marker' ||
        scatterStyle === 'lineMarker' ||
        scatterStyle === 'smoothMarker';
      const isSmooth = scatterStyle === 'smooth' || scatterStyle === 'smoothMarker';
      const spPrXml = buildSeriesSpPrXml(colorHex, { line: hasLine, lineWidthPt: hasLine ? 2 : undefined });
      const markerXml = hasMarker
        ? buildMarkerXml('circle', colorHex, 6)
        : buildMarkerXml('none');
      parts.push(
        '<c:ser>' +
          `<c:idx val="${idx}"/><c:order val="${idx}"/>` +
          `${txXml}${spPrXml}${markerXml}${xValXml}${yValXml}` +
          `<c:smooth val="${isSmooth ? '1' : '0'}"/>` +
          '</c:ser>',
      );
    } else {
      const sizeCol = columnIndexToExcelLetter(idx * stride + 2);
      const sizes = item.sizes ?? item.x.map(() => 10);
      const spPrXml = buildSeriesSpPrXml(colorHex, { line: true, fillOpacity: 0.7 });
      const sizeXml =
        '<c:bubbleSize><c:numRef>' +
        `<c:f>Sheet1!$${sizeCol}$2:$${sizeCol}$${endRow}</c:f>` +
        `${buildNumCacheXml(sizes)}` +
        '</c:numRef></c:bubbleSize><c:bubble3D val="0"/>';
      parts.push(
        '<c:ser>' +
          `<c:idx val="${idx}"/><c:order val="${idx}"/>` +
          `${txXml}${spPrXml}<c:invertIfNegative val="0"/>${xValXml}${yValXml}${sizeXml}` +
          '</c:ser>',
      );
    }
  }
  return parts.join('');
}

function buildCategoryValueAxesXml(
  catAxId: string,
  valAxId: string,
  style: ChartStyleConfig,
  options: {
    readonly isHorizontalBar?: boolean;
    readonly isPercentStacked?: boolean;
    readonly secondary?: boolean;
  } = {},
): string {
  const isBar = options.isHorizontalBar ?? false;
  const secondary = options.secondary ?? false;
  const catPos = secondary ? 't' : isBar ? 'l' : 'b';
  const valPos = secondary ? 'r' : isBar ? 'b' : 'l';
  const catDelete = secondary ? '1' : '0';
  const catOrientation = isBar && !secondary ? 'maxMin' : 'minMax';
  const valCrosses = secondary || isBar ? 'max' : 'autoZero';
  const axisLineSpPr = `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${style.axisColor}"/></a:solidFill></a:ln></c:spPr>`;
  const gridSpPr = `<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${style.gridColor}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>`;
  const axisTxPr = buildTxPrXml(style.axisFontHpt, style.textColor, style.fontFamily, style.lang);
  const valNumFmt = options.isPercentStacked
    ? '<c:numFmt formatCode="0%" sourceLinked="0"/>'
    : '';
  const catTitleXml = secondary ? '' : buildAxisTitleXml(style.axisTitles.category ?? style.axisTitles.x, style);
  const valTitleXml = buildAxisTitleXml(
    secondary ? style.axisTitles.secondaryValue : style.axisTitles.value ?? style.axisTitles.y,
    style,
  );

  return (
    '<c:catAx>' +
    `<c:axId val="${catAxId}"/>` +
    `<c:scaling><c:orientation val="${catOrientation}"/></c:scaling>` +
    `<c:delete val="${catDelete}"/><c:axPos val="${catPos}"/>` +
    `${catTitleXml}` +
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    `${axisLineSpPr}${axisTxPr}` +
    `<c:crossAx val="${valAxId}"/><c:crosses val="autoZero"/>` +
    '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>' +
    '</c:catAx>' +
    '<c:valAx>' +
    `<c:axId val="${valAxId}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    `<c:delete val="0"/><c:axPos val="${valPos}"/>` +
    `${secondary ? '' : gridSpPr}${valTitleXml}${valNumFmt}` +
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    `${axisLineSpPr}${axisTxPr}` +
    `<c:crossAx val="${catAxId}"/><c:crosses val="${valCrosses}"/>` +
    '<c:crossBetween val="between"/>' +
    '</c:valAx>'
  );
}

function buildXyValueAxesXml(xAxId: string, yAxId: string, style: ChartStyleConfig): string {
  const axisLineSpPr = `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${style.axisColor}"/></a:solidFill></a:ln></c:spPr>`;
  const gridSpPr = `<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${style.gridColor}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>`;
  const axisTxPr = buildTxPrXml(style.axisFontHpt, style.textColor, style.fontFamily, style.lang);
  const xTitleXml = buildAxisTitleXml(style.axisTitles.x ?? style.axisTitles.category, style);
  const yTitleXml = buildAxisTitleXml(style.axisTitles.y ?? style.axisTitles.value, style);

  return (
    '<c:valAx>' +
    `<c:axId val="${xAxId}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    '<c:delete val="0"/><c:axPos val="b"/>' +
    `${xTitleXml}` +
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    `${axisLineSpPr}${axisTxPr}` +
    `<c:crossAx val="${yAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>` +
    '</c:valAx>' +
    '<c:valAx>' +
    `<c:axId val="${yAxId}"/>` +
    '<c:scaling><c:orientation val="minMax"/></c:scaling>' +
    '<c:delete val="0"/><c:axPos val="l"/>' +
    `${gridSpPr}${yTitleXml}` +
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
    `${axisLineSpPr}${axisTxPr}` +
    `<c:crossAx val="${xAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>` +
    '</c:valAx>'
  );
}

function buildClassicChartSpaceXml(
  plotAreaInnerXml: string,
  style: ChartStyleConfig,
): string {
  const titleXml = buildChartTitleXml(style);
  const legendXml = buildLegendXml(style);
  const plotSpPr = buildAreaSpPrXml(style.plotFill, 'c');
  const chartSpPr = buildAreaSpPrXml(style.chartFill, 'c');
  const baseTxPr = buildTxPrXml(style.axisFontHpt, style.textColor, style.fontFamily, style.lang);

  return [
    XML_DECLARATION,
    `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`,
    '<c:date1904 val="0"/>',
    `<c:lang val="${escapeXmlAttr(style.lang)}"/>`,
    '<c:roundedCorners val="0"/>',
    '<c:chart>',
    titleXml,
    `<c:plotArea><c:layout/>${plotAreaInnerXml}${plotSpPr}</c:plotArea>`,
    legendXml,
    '<c:plotVisOnly val="1"/>',
    '<c:dispBlanksAs val="gap"/>',
    '</c:chart>',
    chartSpPr,
    baseTxPr,
    '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>',
    '</c:chartSpace>',
  ]
    .filter((line) => line.length > 0)
    .join('\n');
}

// --- Data Normalizers ---

function extractRawSeriesList(payload: Record<string, unknown>, context: string): Record<string, unknown>[] {
  const raw = payload.series;
  if (!Array.isArray(raw) || raw.length === 0) {
    throw new Error(`Native chart "${context}" requires a non-empty series array`);
  }
  return raw.map((item, idx) => {
    if (!isRecord(item)) {
      throw new Error(`Native chart "${context}" series[${idx}] must be an object`);
    }
    return item;
  });
}

function normalizeCategorySeriesList(
  rawSeries: readonly Record<string, unknown>[],
  categoryCount: number,
  context: string,
): NormalizedCategorySeries[] {
  return rawSeries.map((item, idx) => {
    const rawVals = Array.isArray(item.values) ? item.values : [];
    const targetLen = Math.max(categoryCount, rawVals.length);
    if (targetLen === 0) {
      throw new Error(`Native chart "${context}" series[${idx}] requires non-empty values`);
    }
    const values: number[] = [];
    for (let i = 0; i < targetLen; i += 1) {
      const v = rawVals[i];
      values.push(v === undefined || v === null ? 0 : asFiniteNumber(v, `${context}.series[${idx}].values[${i}]`));
    }
    const rawColor = asNonEmptyString(item.color ?? item.colorHex);
    const colorHex = rawColor ? normalizeHex6(rawColor, '4472C4') : undefined;
    const rawPointColors = item.point_colors ?? item.pointColors;
    const pointColors = Array.isArray(rawPointColors)
      ? rawPointColors.map((c, pIdx) =>
          normalizeHex6(
            typeof c === 'string' ? c : undefined,
            DEFAULT_CHART_PALETTE[pIdx % DEFAULT_CHART_PALETTE.length] ?? '4472C4',
          ),
        )
      : undefined;
    const rawLineWidth = item.line_width ?? item.lineWidth;
    const lineWidthPt =
      typeof rawLineWidth === 'number' && rawLineWidth > 0 ? rawLineWidth : undefined;
    const rawOpacity = item.fill_opacity ?? item.fillOpacity;
    const fillOpacity =
      typeof rawOpacity === 'number' && Number.isFinite(rawOpacity) ? rawOpacity : undefined;

    return {
      name: asNonEmptyString(item.name) ?? `Series ${idx + 1}`,
      values,
      ...(colorHex !== undefined ? { colorHex } : {}),
      ...(pointColors !== undefined ? { pointColors } : {}),
      ...(lineWidthPt !== undefined ? { lineWidthPt } : {}),
      ...(fillOpacity !== undefined ? { fillOpacity } : {}),
    };
  });
}

function normalizeCategories(payload: Record<string, unknown>, fallbackCount: number): string[] {
  const rawCats = payload.categories ?? payload.labels;
  if (Array.isArray(rawCats) && rawCats.length > 0) {
    return rawCats.map((c, idx) => {
      const s = String(c ?? '').trim();
      return s.length > 0 ? s : `Category ${idx + 1}`;
    });
  }
  const count = Math.max(1, fallbackCount);
  return Array.from({ length: count }, (_, idx) => `Category ${idx + 1}`);
}

function normalizeComboChartData(payload: Record<string, unknown>): {
  readonly categories: readonly string[];
  readonly plots: readonly NormalizedComboPlot[];
  readonly allSeries: readonly NormalizedCategorySeries[];
} {
  const rawPlots = payload.plots ?? payload.chart_plots;
  const plots: NormalizedComboPlot[] = [];
  const allSeries: NormalizedCategorySeries[] = [];

  if (Array.isArray(rawPlots) && rawPlots.length > 0) {
    const inferredLen = rawPlots.reduce<number>((max, p) => {
      if (!isRecord(p) || !Array.isArray(p.series)) return max;
      for (const s of p.series) {
        if (isRecord(s) && Array.isArray(s.values)) {
          max = Math.max(max, s.values.length);
        }
      }
      return max;
    }, 0);
    const categories = normalizeCategories(payload, inferredLen);

    for (let pIdx = 0; pIdx < rawPlots.length; pIdx += 1) {
      const p = rawPlots[pIdx];
      if (!isRecord(p)) {
        throw new Error(`Native combo chart plots[${pIdx}] must be an object`);
      }
      const pTypeKey = compactKey(p.type ?? p.chart_type ?? (pIdx === 0 ? 'column' : 'line'));
      const plotType: 'column' | 'line' | 'area' =
        pTypeKey === 'area' ? 'area' : pTypeKey === 'line' || pTypeKey === 'linemarkers' ? 'line' : 'column';
      const isSecondary =
        compactKey(p.axis ?? p.value_axis) === 'secondary' ||
        asOptionalBool(p.secondary_axis) === true;
      const axis: 'primary' | 'secondary' = isSecondary ? 'secondary' : 'primary';
      const grouping = normalizeGrouping(
        p.grouping ?? p.chart_grouping,
        plotType === 'column' ? 'clustered' : 'standard',
      );
      const rawLineStyle = p.line_style ?? p.lineStyle;
      const lineStyle: 'line' | 'lineMarker' =
        pTypeKey === 'linemarkers' ||
        compactKey(rawLineStyle) === 'linemarker' ||
        asOptionalBool(p.markers) === true
          ? 'lineMarker'
          : 'line';

      const rawPlotSeries = Array.isArray(p.series) ? p.series.filter(isRecord) : [];
      if (rawPlotSeries.length === 0) {
        throw new Error(`Native combo chart plots[${pIdx}] requires non-empty series`);
      }
      const normSeries = normalizeCategorySeriesList(rawPlotSeries, categories.length, `combo.plots[${pIdx}]`);
      const startIndex = allSeries.length;
      allSeries.push(...normSeries);
      const dataLabels = parseDataLabelsConfig(p.data_labels ?? p.dataLabels, plotType, grouping);
      plots.push({
        type: plotType,
        axis,
        grouping,
        lineStyle,
        series: normSeries,
        startIndex,
        ...(dataLabels ? { dataLabels } : {}),
      });
    }
    if (!plots.some((p) => p.axis === 'primary') && plots[0]) {
      plots[0] = { ...plots[0], axis: 'primary' };
    }
    return { categories, plots, allSeries };
  }

  // Flat series fallback: supports per-series `type`/`axis` OR automatic column (primary) + last-series line (secondary)
  const rawSeries = extractRawSeriesList(payload, 'combo');
  const maxLen = rawSeries.reduce(
    (m, s) => Math.max(m, Array.isArray(s.values) ? s.values.length : 0),
    0,
  );
  const categories = normalizeCategories(payload, maxLen);
  const normalizedAll = normalizeCategorySeriesList(rawSeries, categories.length, 'combo');
  const hasExplicitPlotHints = rawSeries.some(
    (s) =>
      s.type !== undefined ||
      s.chart_type !== undefined ||
      s.axis !== undefined ||
      s.secondary_axis !== undefined,
  );

  if (hasExplicitPlotHints) {
    for (let i = 0; i < rawSeries.length; i += 1) {
      const rawItem = rawSeries[i]!;
      const normItem = normalizedAll[i]!;
      const tKey = compactKey(rawItem.type ?? rawItem.chart_type ?? 'column');
      const plotType: 'column' | 'line' | 'area' =
        tKey === 'area' ? 'area' : tKey === 'line' || tKey === 'linemarkers' ? 'line' : 'column';
      const axis: 'primary' | 'secondary' =
        compactKey(rawItem.axis ?? rawItem.value_axis) === 'secondary' ||
        asOptionalBool(rawItem.secondary_axis) === true
          ? 'secondary'
          : 'primary';
      const lineStyle: 'line' | 'lineMarker' =
        tKey === 'linemarkers' ||
        compactKey(rawItem.line_style ?? rawItem.lineStyle) === 'linemarker' ||
        asOptionalBool(rawItem.markers) === true
          ? 'lineMarker'
          : 'line';
      const grouping = normalizeGrouping(
        rawItem.grouping,
        plotType === 'column' ? 'clustered' : 'standard',
      );
      plots.push({
        type: plotType,
        axis,
        grouping,
        lineStyle,
        series: [normItem],
        startIndex: i,
      });
    }
    allSeries.push(...normalizedAll);
    return { categories, plots, allSeries };
  }

  if (normalizedAll.length === 1) {
    plots.push({
      type: 'column',
      axis: 'primary',
      grouping: 'clustered',
      lineStyle: 'line',
      series: normalizedAll,
      startIndex: 0,
    });
    allSeries.push(...normalizedAll);
    return { categories, plots, allSeries };
  }

  const primarySeries = normalizedAll.slice(0, -1);
  const secondarySeries = normalizedAll.slice(-1);
  plots.push({
    type: 'column',
    axis: 'primary',
    grouping: 'clustered',
    lineStyle: 'line',
    series: primarySeries,
    startIndex: 0,
  });
  plots.push({
    type: 'line',
    axis: 'secondary',
    grouping: 'standard',
    lineStyle: 'lineMarker',
    series: secondarySeries,
    startIndex: primarySeries.length,
  });
  allSeries.push(...normalizedAll);
  return { categories, plots, allSeries };
}

function normalizeXySeriesList(
  payload: Record<string, unknown>,
  chartType: 'scatter' | 'bubble',
): NormalizedXySeries[] {
  const rawSeries = extractRawSeriesList(payload, chartType);
  const rawCats = Array.isArray(payload.categories) ? payload.categories : [];
  const numericCats = rawCats.map((c) => Number(c));
  const hasNumericCats = numericCats.length > 0 && numericCats.every((n) => Number.isFinite(n));

  return rawSeries.map((item, idx) => {
    let xVals: number[] = [];
    let yVals: number[] = [];
    let sizes: number[] | undefined;

    if (Array.isArray(item.points) && item.points.length > 0) {
      const sizeArr: number[] = [];
      for (let pIdx = 0; pIdx < item.points.length; pIdx += 1) {
        const pt = item.points[pIdx];
        if (Array.isArray(pt)) {
          xVals.push(asFiniteNumber(pt[0], `${chartType}.series[${idx}].points[${pIdx}][0]`));
          yVals.push(asFiniteNumber(pt[1], `${chartType}.series[${idx}].points[${pIdx}][1]`));
          if (chartType === 'bubble') {
            const s = pt[2] !== undefined ? asFiniteNumber(pt[2], `${chartType}.series[${idx}].points[${pIdx}][2]`) : 10;
            sizeArr.push(Math.max(0, s));
          }
        } else if (isRecord(pt)) {
          xVals.push(asFiniteNumber(pt.x, `${chartType}.series[${idx}].points[${pIdx}].x`));
          yVals.push(asFiniteNumber(pt.y, `${chartType}.series[${idx}].points[${pIdx}].y`));
          if (chartType === 'bubble') {
            const rawSz = pt.size ?? pt.bubble_size ?? 10;
            sizeArr.push(Math.max(0, asFiniteNumber(rawSz, `${chartType}.series[${idx}].points[${pIdx}].size`)));
          }
        } else {
          throw new Error(`Native ${chartType} chart point must be an object or array`);
        }
      }
      if (chartType === 'bubble') {
        sizes = sizeArr;
      }
    } else {
      const rawY = item.y ?? item.ys ?? item.values;
      if (!Array.isArray(rawY) || rawY.length === 0) {
        throw new Error(`Native ${chartType} chart series[${idx}] requires non-empty y/values`);
      }
      yVals = rawY.map((v, i) => asFiniteNumber(v, `${chartType}.series[${idx}].y[${i}]`));
      const rawX = item.x ?? item.xs;
      if (Array.isArray(rawX) && rawX.length > 0) {
        xVals = yVals.map((_, i) =>
          rawX[i] !== undefined
            ? asFiniteNumber(rawX[i], `${chartType}.series[${idx}].x[${i}]`)
            : i + 1,
        );
      } else {
        xVals = yVals.map((_, i) =>
          hasNumericCats && numericCats[i] !== undefined ? numericCats[i]! : i + 1,
        );
      }
      if (chartType === 'bubble') {
        const rawSizes = item.sizes ?? item.size ?? item.bubble_size;
        if (Array.isArray(rawSizes) && rawSizes.length > 0) {
          sizes = yVals.map((_, i) => {
            const v =
              rawSizes[i] !== undefined
                ? asFiniteNumber(rawSizes[i], `bubble.series[${idx}].sizes[${i}]`)
                : 10;
            return Math.max(0, v);
          });
        } else {
          sizes = yVals.map(() => 10);
        }
      }
    }

    const rawColor = asNonEmptyString(item.color ?? item.colorHex);
    const colorHex = rawColor ? normalizeHex6(rawColor, '4472C4') : undefined;

    return {
      name: asNonEmptyString(item.name) ?? `Series ${idx + 1}`,
      x: xVals,
      y: yVals,
      ...(sizes !== undefined ? { sizes } : {}),
      ...(colorHex !== undefined ? { colorHex } : {}),
    };
  });
}

function extractSingleSeriesValues(
  payload: Record<string, unknown>,
  chartType: string,
): { readonly seriesName: string; readonly values: readonly number[] } {
  const defaultName =
    asNonEmptyString(payload.title) ??
    asNonEmptyString(payload.name) ??
    chartType.replace(/_/g, ' ');

  if (Array.isArray(payload.values) && payload.values.length > 0) {
    return {
      seriesName: defaultName,
      values: payload.values.map((v, i) => asFiniteNumber(v, `${chartType}.values[${i}]`)),
    };
  }
  if (Array.isArray(payload.series) && payload.series.length > 0) {
    const first = payload.series[0];
    if (!isRecord(first) || !Array.isArray(first.values) || first.values.length === 0) {
      throw new Error(`Native ${chartType} chart series[0] requires non-empty values`);
    }
    return {
      seriesName: asNonEmptyString(first.name) ?? defaultName,
      values: first.values.map((v, i) => asFiniteNumber(v, `${chartType}.series[0].values[${i}]`)),
    };
  }
  throw new Error(`Native ${chartType} chart requires non-empty values or series[0].values`);
}

function normalizeChartExData(
  payload: Record<string, unknown>,
  chartType: 'waterfall' | 'funnel' | 'treemap' | 'sunburst' | 'histogram' | 'pareto' | 'box_whisker',
): NormalizedChartExData {
  if (chartType === 'histogram') {
    const { seriesName, values } = extractSingleSeriesValues(payload, chartType);
    const rawBinCount = payload.bin_count ?? payload.binCount;
    const rawBinSize = payload.bin_size ?? payload.binSize;
    const binCount =
      typeof rawBinCount === 'number' && Number.isInteger(rawBinCount) && rawBinCount > 0
        ? rawBinCount
        : undefined;
    const binSize =
      typeof rawBinSize === 'number' && Number.isFinite(rawBinSize) && rawBinSize > 0
        ? rawBinSize
        : undefined;
    return {
      type: 'histogram',
      seriesName,
      values,
      ...(binCount !== undefined ? { binCount } : {}),
      ...(binSize !== undefined ? { binSize } : {}),
    };
  }

  if (chartType === 'waterfall' || chartType === 'funnel' || chartType === 'pareto') {
    const { seriesName, values } = extractSingleSeriesValues(payload, chartType);
    const categories = normalizeCategories(payload, values.length).slice(0, values.length);
    while (categories.length < values.length) {
      categories.push(`Category ${categories.length + 1}`);
    }
    if (chartType === 'waterfall') {
      const rawSubtotals = payload.subtotals ?? payload.subtotal_indices;
      const subtotals: number[] = [];
      if (Array.isArray(rawSubtotals)) {
        for (const entry of rawSubtotals) {
          const n = asFiniteNumber(entry, 'waterfall.subtotals');
          if (Number.isInteger(n) && n >= 0 && n < values.length && !subtotals.includes(n)) {
            subtotals.push(n);
          }
        }
      }
      return { type: 'waterfall', seriesName, categories, values, subtotals };
    }
    return { type: chartType, seriesName, categories, values };
  }

  if (chartType === 'treemap' || chartType === 'sunburst') {
    const { seriesName, values } = extractSingleSeriesValues(payload, chartType);
    let levels: string[][];
    if (Array.isArray(payload.levels) && payload.levels.length > 0) {
      levels = payload.levels.map((lvl, lIdx) => {
        if (!Array.isArray(lvl)) {
          throw new Error(`Native ${chartType} chart levels[${lIdx}] must be an array`);
        }
        return values.map((_, i) => String(lvl[i] ?? ''));
      });
    } else {
      const rawCats = Array.isArray(payload.categories) ? payload.categories : [];
      if (rawCats.length > 0 && rawCats.every((item) => Array.isArray(item))) {
        const rows = rawCats.map((row) => (row as unknown[]).map((c) => String(c ?? '')));
        const maxDepth = Math.max(1, ...rows.map((r) => r.length));
        levels = Array.from({ length: maxDepth }, (_, depth) =>
          values.map((_, i) => rows[i]?.[depth] ?? ''),
        );
      } else {
        const flat = normalizeCategories(payload, values.length).slice(0, values.length);
        while (flat.length < values.length) {
          flat.push(`Category ${flat.length + 1}`);
        }
        levels = [flat];
      }
    }
    const rawParent = compactKey(payload.parent_label_layout ?? payload.parent_labels ?? 'overlapping');
    const parentLabels: 'overlapping' | 'banner' | 'none' =
      rawParent === 'banner' ? 'banner' : rawParent === 'none' ? 'none' : 'overlapping';
    return { type: chartType, seriesName, levels, values, parentLabels };
  }

  // box_whisker
  const rawSeries = extractRawSeriesList(payload, 'box_whisker');
  const topCategories = Array.isArray(payload.categories)
    ? payload.categories.map((c) => String(c ?? ''))
    : undefined;

  let allShareSameCategories = true;
  const series: NormalizedBoxWhiskerSeries[] = rawSeries.map((item, idx) => {
    const name = asNonEmptyString(item.name) ?? `Series ${idx + 1}`;
    const rawVals = Array.isArray(item.values) ? item.values : [];
    if (rawVals.length === 0) {
      throw new Error(`Native box_whisker chart series[${idx}] requires non-empty values`);
    }
    const values = rawVals.map((v, i) => asFiniteNumber(v, `box_whisker.series[${idx}].values[${i}]`));
    let cats: string[];
    if (Array.isArray(item.categories) && item.categories.length > 0) {
      cats = values.map((_, i) => String(item.categories && (item.categories as unknown[])[i] !== undefined ? (item.categories as unknown[])[i] : name));
      if (idx > 0) {
        allShareSameCategories = false;
      }
    } else if (topCategories && topCategories.length >= values.length) {
      cats = values.map((_, i) => topCategories[i] ?? name);
    } else {
      cats = values.map(() => name);
      if (rawSeries.length > 1) {
        allShareSameCategories = false;
      }
    }
    return { name, categories: cats, values };
  });

  const firstCats = series[0]?.categories;
  const sameLenAndLabels =
    allShareSameCategories &&
    firstCats !== undefined &&
    series.every(
      (s) =>
        s.categories.length === firstCats.length &&
        s.categories.every((c, i) => c === firstCats[i]),
    );

  return {
    type: 'box_whisker',
    series,
    ...(sameLenAndLabels && firstCats ? { sharedCategories: firstCats } : {}),
  };
}

// --- ChartEx XML Builders ---

function buildCxPointsXml(values: readonly (string | number)[]): string {
  return values
    .map((v, idx) => `<cx:pt idx="${idx}">${escapeXmlText(String(v))}</cx:pt>`)
    .join('');
}

function buildCxStrDimXml(
  levels: readonly (readonly string[])[],
  startColIdx0: number,
  rowCount: number,
): string {
  const startLetter = columnIndexToExcelLetter(startColIdx0);
  const endLetter = columnIndexToExcelLetter(startColIdx0 + levels.length - 1);
  const endRow = Math.max(2, rowCount + 1);
  // Office ChartEx expects <cx:lvl> ordered leaf-to-root (reversed levels)
  const lvlsXml = [...levels]
    .reverse()
    .map((lvl) => `<cx:lvl ptCount="${lvl.length}">${buildCxPointsXml(lvl)}</cx:lvl>`)
    .join('');
  return (
    '<cx:strDim type="cat">' +
    `<cx:f>Sheet1!$${startLetter}$2:$${endLetter}$${endRow}</cx:f>` +
    `${lvlsXml}</cx:strDim>`
  );
}

function buildCxNumDimXml(
  values: readonly number[],
  dimType: 'val' | 'size',
  colIdx0: number,
): string {
  const colLetter = columnIndexToExcelLetter(colIdx0);
  const endRow = Math.max(2, values.length + 1);
  return (
    `<cx:numDim type="${dimType}">` +
    `<cx:f>Sheet1!$${colLetter}$2:$${colLetter}$${endRow}</cx:f>` +
    `<cx:lvl ptCount="${values.length}" formatCode="General">${buildCxPointsXml(values)}</cx:lvl>` +
    '</cx:numDim>'
  );
}

function formatChartExGuid(seed: number): string {
  const tail = Math.max(1, seed).toString(16).padStart(12, '0').slice(-12).toUpperCase();
  return `{00000000-0000-4000-8000-${tail}}`;
}

function buildChartExXmlBundle(
  data: NormalizedChartExData,
  style: ChartStyleConfig,
  chartExIdx: number,
): {
  readonly chartExXml: string;
  readonly styleXml: string;
  readonly colorsXml: string;
  readonly workbookBytes: Uint8Array;
} {
  let chartDataInnerXml = '';
  let seriesXml = '';
  let axesXml = '';
  let workbookBytes: Uint8Array;
  const guidBase = chartExIdx * 100;

  if (data.type === 'waterfall') {
    workbookBytes = buildChartWorkbookXlsxBytes({
      categories: data.categories,
      series: [{ name: data.seriesName, values: data.values }],
    });
    chartDataInnerXml =
      '<cx:data id="0">' +
      `${buildCxStrDimXml([data.categories], 0, data.values.length)}` +
      `${buildCxNumDimXml(data.values, 'val', 1)}` +
      '</cx:data>';
    const subtotalsXml =
      data.subtotals.length > 0
        ? `<cx:subtotals>${data.subtotals.map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals>`
        : '';
    seriesXml =
      `<cx:series layoutId="waterfall" uniqueId="${formatChartExGuid(guidBase + 1)}">` +
      `<cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>${escapeXmlText(data.seriesName)}</cx:v></cx:txData></cx:tx>` +
      '<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>' +
      `<cx:dataId val="0"/><cx:layoutPr>${subtotalsXml}</cx:layoutPr>` +
      '</cx:series>';
    axesXml =
      '<cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis>' +
      '<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>';
  } else if (data.type === 'funnel') {
    workbookBytes = buildChartWorkbookXlsxBytes({
      categories: data.categories,
      series: [{ name: data.seriesName, values: data.values }],
    });
    chartDataInnerXml =
      '<cx:data id="0">' +
      `${buildCxStrDimXml([data.categories], 0, data.values.length)}` +
      `${buildCxNumDimXml(data.values, 'val', 1)}` +
      '</cx:data>';
    seriesXml =
      `<cx:series layoutId="funnel" uniqueId="${formatChartExGuid(guidBase + 1)}">` +
      `<cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>${escapeXmlText(data.seriesName)}</cx:v></cx:txData></cx:tx>` +
      '<cx:dataLabels><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>' +
      '<cx:dataId val="0"/></cx:series>';
    axesXml = '<cx:axis id="1"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>';
  } else if (data.type === 'pareto') {
    workbookBytes = buildChartWorkbookXlsxBytes({
      categories: data.categories,
      series: [{ name: data.seriesName, values: data.values }],
    });
    chartDataInnerXml =
      '<cx:data id="0">' +
      `${buildCxStrDimXml([data.categories], 0, data.values.length)}` +
      `${buildCxNumDimXml(data.values, 'val', 1)}` +
      '</cx:data>';
    seriesXml =
      `<cx:series layoutId="clusteredColumn" uniqueId="${formatChartExGuid(guidBase + 1)}">` +
      `<cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>${escapeXmlText(data.seriesName)}</cx:v></cx:txData></cx:tx>` +
      '<cx:dataId val="0"/><cx:layoutPr><cx:aggregation/></cx:layoutPr>' +
      '<cx:axisId val="1"/></cx:series>' +
      `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${formatChartExGuid(guidBase + 2)}">` +
      '<cx:axisId val="2"/></cx:series>';
    axesXml =
      '<cx:axis id="0"><cx:catScaling gapWidth="0"/><cx:tickLabels/></cx:axis>' +
      '<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>' +
      '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>';
  } else if (data.type === 'treemap' || data.type === 'sunburst') {
    const valColIdx0 = data.levels.length;
    const valColLetter = columnIndexToExcelLetter(valColIdx0);
    if (data.levels.length === 1) {
      workbookBytes = buildChartWorkbookXlsxBytes({
        categories: data.levels[0]!,
        series: [{ name: data.seriesName, values: data.values }],
      });
    } else {
      const rows: WorksheetCellValue[][] = [
        [...data.levels.map((_, idx) => `Level ${idx + 1}`), data.seriesName],
      ];
      for (let i = 0; i < data.values.length; i += 1) {
        rows.push([...data.levels.map((lvl) => lvl[i] ?? ''), data.values[i] ?? 0]);
      }
      workbookBytes = buildWorksheetXlsxBytes(rows, 'Sheet1');
    }
    chartDataInnerXml =
      '<cx:data id="0">' +
      `${buildCxStrDimXml(data.levels, 0, data.values.length)}` +
      `${buildCxNumDimXml(data.values, 'size', valColIdx0)}` +
      '</cx:data>';
    const labelPos = data.type === 'sunburst' ? 'ctr' : 'inEnd';
    const layoutPr =
      data.type === 'treemap'
        ? `<cx:layoutPr><cx:parentLabelLayout val="${data.parentLabels}"/></cx:layoutPr>`
        : '';
    seriesXml =
      `<cx:series layoutId="${data.type}" uniqueId="${formatChartExGuid(guidBase + 1)}">` +
      `<cx:tx><cx:txData><cx:f>Sheet1!$${valColLetter}$1</cx:f><cx:v>${escapeXmlText(data.seriesName)}</cx:v></cx:txData></cx:tx>` +
      `<cx:dataLabels pos="${labelPos}"><cx:visibility seriesName="0" categoryName="1" value="1"/></cx:dataLabels>` +
      `<cx:dataId val="0"/>${layoutPr}</cx:series>`;
    axesXml = '';
  } else if (data.type === 'histogram') {
    workbookBytes = buildChartWorkbookXlsxBytes({
      categories: data.values.map((_, idx) => String(idx + 1)),
      series: [{ name: data.seriesName, values: data.values }],
    });
    chartDataInnerXml =
      `<cx:data id="0">${buildCxNumDimXml(data.values, 'val', 1)}</cx:data>`;
    const binInner =
      data.binCount !== undefined
        ? `<cx:binCount val="${data.binCount}"/>`
        : data.binSize !== undefined
          ? `<cx:binSize val="${data.binSize}"/>`
          : '';
    seriesXml =
      `<cx:series layoutId="clusteredColumn" uniqueId="${formatChartExGuid(guidBase + 1)}">` +
      `<cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>${escapeXmlText(data.seriesName)}</cx:v></cx:txData></cx:tx>` +
      `<cx:dataId val="0"/><cx:layoutPr><cx:binning intervalClosed="r">${binInner}</cx:binning></cx:layoutPr>` +
      '</cx:series>';
    axesXml =
      '<cx:axis id="0"><cx:catScaling gapWidth="0"/><cx:tickLabels/></cx:axis>' +
      '<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>';
  } else {
    // box_whisker
    if (data.sharedCategories) {
      workbookBytes = buildChartWorkbookXlsxBytes({
        categories: data.sharedCategories,
        series: data.series.map((s) => ({ name: s.name, values: s.values })),
      });
      const dataParts: string[] = [];
      const serParts: string[] = [];
      for (let idx = 0; idx < data.series.length; idx += 1) {
        const s = data.series[idx]!;
        const valColIdx0 = idx + 1;
        const valColLetter = columnIndexToExcelLetter(valColIdx0);
        dataParts.push(
          `<cx:data id="${idx}">` +
            `${buildCxStrDimXml([s.categories], 0, s.values.length)}` +
            `${buildCxNumDimXml(s.values, 'val', valColIdx0)}` +
            '</cx:data>',
        );
        serParts.push(
          `<cx:series layoutId="boxWhisker" uniqueId="${formatChartExGuid(guidBase + idx + 1)}">` +
            `<cx:tx><cx:txData><cx:f>Sheet1!$${valColLetter}$1</cx:f><cx:v>${escapeXmlText(s.name)}</cx:v></cx:txData></cx:tx>` +
            `<cx:dataId val="${idx}"/><cx:layoutPr>` +
            '<cx:visibility meanMarker="1" outliers="1"/>' +
            '<cx:statistics quartileMethod="exclusive"/>' +
            '</cx:layoutPr></cx:series>',
        );
      }
      chartDataInnerXml = dataParts.join('');
      seriesXml = serParts.join('');
    } else {
      const header: WorksheetCellValue[] = [];
      for (const s of data.series) {
        header.push(`${s.name} Category`, s.name);
      }
      const maxRows = Math.max(...data.series.map((s) => s.values.length));
      const rows: WorksheetCellValue[][] = [header];
      for (let r = 0; r < maxRows; r += 1) {
        const row: WorksheetCellValue[] = [];
        for (const s of data.series) {
          if (r < s.values.length) {
            row.push(s.categories[r] ?? s.name, s.values[r] ?? 0);
          } else {
            row.push('', '');
          }
        }
        rows.push(row);
      }
      workbookBytes = buildWorksheetXlsxBytes(rows, 'Sheet1');
      const dataParts: string[] = [];
      const serParts: string[] = [];
      for (let idx = 0; idx < data.series.length; idx += 1) {
        const s = data.series[idx]!;
        const catColIdx0 = idx * 2;
        const valColIdx0 = idx * 2 + 1;
        const valColLetter = columnIndexToExcelLetter(valColIdx0);
        dataParts.push(
          `<cx:data id="${idx}">` +
            `${buildCxStrDimXml([s.categories], catColIdx0, s.values.length)}` +
            `${buildCxNumDimXml(s.values, 'val', valColIdx0)}` +
            '</cx:data>',
        );
        serParts.push(
          `<cx:series layoutId="boxWhisker" uniqueId="${formatChartExGuid(guidBase + idx + 1)}">` +
            `<cx:tx><cx:txData><cx:f>Sheet1!$${valColLetter}$1</cx:f><cx:v>${escapeXmlText(s.name)}</cx:v></cx:txData></cx:tx>` +
            `<cx:dataId val="${idx}"/><cx:layoutPr>` +
            '<cx:visibility meanMarker="1" outliers="1"/>' +
            '<cx:statistics quartileMethod="exclusive"/>' +
            '</cx:layoutPr></cx:series>',
        );
      }
      chartDataInnerXml = dataParts.join('');
      seriesXml = serParts.join('');
    }
    axesXml =
      '<cx:axis id="0"><cx:catScaling gapWidth="1"/><cx:tickLabels/></cx:axis>' +
      '<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>';
  }

  const titleXml = style.title
    ? `<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>${escapeXmlText(style.title)}</cx:v></cx:txData></cx:tx></cx:title>`
    : '';
  const legendXml = style.showLegend
    ? `<cx:legend pos="${style.legendPosition}" align="ctr" overlay="0"/>`
    : '';

  const chartExXml = [
    XML_DECLARATION,
    `<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:cx="${NS_CX}">`,
    `<cx:chartData><cx:externalData r:id="rId1" cx:autoUpdate="0"/>${chartDataInnerXml}</cx:chartData>`,
    `<cx:chart>${titleXml}`,
    `<cx:plotArea><cx:plotAreaRegion>${seriesXml}</cx:plotAreaRegion>${axesXml}</cx:plotArea>`,
    legendXml,
    '</cx:chart>',
    buildAreaSpPrXml(style.chartFill, 'cx'),
    '</cx:chartSpace>',
  ]
    .filter((line) => line.length > 0)
    .join('\n');

  const labelColorXml =
    data.type === 'waterfall'
      ? `<a:srgbClr val="${style.textColor}"/>`
      : '<a:schemeClr val="lt1"/>';

  const styleXml = [
    XML_DECLARATION,
    `<cs:chartStyle xmlns:cs="${NS_CS}" xmlns:a="${NS_A}" id="410">`,
    '<cs:axisTitle><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:axisTitle>',
    '<cs:categoryAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:spPr><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr><cs:defRPr sz="1197"/></cs:categoryAxis>',
    `<cs:chartArea mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef>${buildAreaSpPrXml(style.chartFill, 'cs')}<cs:defRPr sz="1330"/></cs:chartArea>`,
    `<cs:dataLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor">${labelColorXml}</cs:fontRef><cs:defRPr sz="1197"/></cs:dataLabel>`,
    '<cs:dataLabelCallout><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="dk1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ln><a:solidFill><a:schemeClr val="dk1"><a:lumMod val="25000"/><a:lumOff val="75000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr><cs:defRPr sz="1197"/><cs:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="clip" horzOverflow="clip" vert="horz" wrap="square" lIns="36576" tIns="18288" rIns="36576" bIns="18288" anchor="ctr" anchorCtr="1"><a:spAutoFit/></cs:bodyPr></cs:dataLabelCallout>',
    '<cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></cs:spPr></cs:dataPoint>',
    '<cs:dataPoint3D><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr></cs:dataPoint3D>',
    '<cs:dataPointLine><cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></cs:spPr></cs:dataPointLine>',
    '<cs:dataPointMarker><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="9525"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></cs:spPr></cs:dataPointMarker>',
    '<cs:dataPointMarkerLayout symbol="circle" size="5"/>',
    '<cs:dataPointWireframe><cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></cs:spPr></cs:dataPointWireframe>',
    '<cs:dataTable><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:dataTable>',
    '<cs:downBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="dk1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="dk1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill></cs:spPr></cs:downBar>',
    '<cs:dropLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:dropLine>',
    '<cs:errorBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:errorBar>',
    '<cs:floor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:floor>',
    '<cs:gridlineMajor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr></cs:gridlineMajor>',
    '<cs:gridlineMinor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:gridlineMinor>',
    '<cs:hiLoLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:hiLoLine>',
    '<cs:leaderLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:leaderLine>',
    '<cs:legend><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:legend>',
    '<cs:plotArea mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea>',
    '<cs:plotArea3D mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:plotArea3D>',
    '<cs:seriesAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:seriesAxis>',
    '<cs:seriesLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="9525" cap="flat"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill><a:round/></a:ln></cs:spPr></cs:seriesLine>',
    '<cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1862"/></cs:title>',
    '<cs:trendline><cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:trendline>',
    '<cs:trendlineLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:trendlineLabel>',
    '<cs:upBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="dk1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></cs:spPr></cs:upBar>',
    '<cs:valueAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef><cs:defRPr sz="1197"/></cs:valueAxis>',
    '<cs:wall><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef></cs:wall>',
    '</cs:chartStyle>',
  ].join('\n');

  const colorEntries = style.colors.map((hex) => `<a:srgbClr val="${hex}"/>`).join('');
  const colorsXml = [
    XML_DECLARATION,
    `<cs:colorStyle xmlns:cs="${NS_CS}" xmlns:a="${NS_A}" meth="cycle" id="10">`,
    colorEntries,
    '</cs:colorStyle>',
  ].join('\n');

  return { chartExXml, styleXml, colorsXml, workbookBytes };
}

// --- Slide Shape XML Builders ---

function buildClassicGraphicFrameXml(
  shapeId: number,
  name: string,
  relId: string,
  offX: number,
  offY: number,
  extCx: number,
  extCy: number,
): string {
  const safeName = escapeXmlAttr(name);
  return (
    '<p:graphicFrame>' +
    '<p:nvGraphicFramePr>' +
    `<p:cNvPr id="${shapeId}" name="${safeName}"/>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>' +
    '<p:nvPr/>' +
    '</p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>` +
    '<a:graphic>' +
    `<a:graphicData uri="${NS_C}">` +
    `<c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${escapeXmlAttr(relId)}"/>` +
    '</a:graphicData>' +
    '</a:graphic>' +
    '</p:graphicFrame>'
  );
}

function buildChartExAlternateContentXml(
  choiceShapeId: number,
  fallbackShapeId: number,
  name: string,
  chartTypeLabel: string,
  title: string | undefined,
  relId: string,
  offX: number,
  offY: number,
  extCx: number,
  extCy: number,
  style: ChartStyleConfig,
): string {
  const safeName = escapeXmlAttr(name);
  const safeFallbackName = escapeXmlAttr(`${name} Fallback`);
  const fallbackText = title
    ? `${title} (${chartTypeLabel})`
    : `Chart: ${chartTypeLabel}`;
  const accentHex = paletteColorAt(style.colors, 0);

  const choiceFrame =
    '<p:graphicFrame>' +
    '<p:nvGraphicFramePr>' +
    `<p:cNvPr id="${choiceShapeId}" name="${safeName}"/>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>' +
    '<p:nvPr/>' +
    '</p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>` +
    '<a:graphic>' +
    `<a:graphicData uri="${NS_CX}">` +
    `<cx:chart xmlns:cx="${NS_CX}" xmlns:r="${NS_R}" r:id="${escapeXmlAttr(relId)}"/>` +
    '</a:graphicData>' +
    '</a:graphic>' +
    '</p:graphicFrame>';

  const fallbackShape =
    '<p:sp>' +
    '<p:nvSpPr>' +
    `<p:cNvPr id="${fallbackShapeId}" name="${safeFallbackName}"/>` +
    '<p:cNvSpPr/>' +
    '<p:nvPr/>' +
    '</p:nvSpPr>' +
    '<p:spPr>' +
    `<a:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    '<a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill>' +
    `<a:ln w="9525"><a:solidFill><a:srgbClr val="${accentHex}"/></a:solidFill></a:ln>` +
    '</p:spPr>' +
    '<p:txBody>' +
    '<a:bodyPr anchor="ctr" wrap="square"/>' +
    '<a:lstStyle/>' +
    '<a:p><a:pPr algn="ctr"/><a:r>' +
    `<a:rPr lang="${escapeXmlAttr(style.lang)}" sz="1200">` +
    `<a:solidFill><a:srgbClr val="${style.textColor}"/></a:solidFill>` +
    `${buildFontFaceXml(style.fontFamily)}` +
    `</a:rPr><a:t>${escapeXmlText(fallbackText)}</a:t></a:r></a:p>` +
    '</p:txBody>' +
    '</p:sp>';

  return (
    `<mc:AlternateContent xmlns:mc="${NS_MC}">` +
    `<mc:Choice xmlns:cx1="${NS_CX1}" Requires="cx1">${choiceFrame}</mc:Choice>` +
    `<mc:Fallback>${fallbackShape}</mc:Fallback>` +
    '</mc:AlternateContent>'
  );
}

// --- Public Entrypoint ---

/**
 * Compiles a native PowerPoint chart JSON payload (as emitted by `renderNativeChartGroupSvg`
 * or upstream `ppt-master` templates) into ECMA-376 DrawingML Classic `<c:chartSpace>` or
 * Office 2016+ ChartEx `<cx:chartSpace>` XML + embedded pure-TS `.xlsx` workbook + slide
 * `<p:graphicFrame>` / `<mc:AlternateContent>` XML.
 */
export function compileNativeChartToDrawingMl(
  payload: Record<string, unknown>,
  boundsPx: { x: number; y: number; width: number; height: number },
  allocator: NativeIdAllocator,
): CompiledNativeObjectResult {
  if (
    !Number.isFinite(boundsPx.x) ||
    !Number.isFinite(boundsPx.y) ||
    !Number.isFinite(boundsPx.width) ||
    !Number.isFinite(boundsPx.height) ||
    boundsPx.width <= 0 ||
    boundsPx.height <= 0
  ) {
    throw new RangeError(
      `compileNativeChartToDrawingMl requires positive finite boundsPx, got ${JSON.stringify(boundsPx)}`,
    );
  }

  const descriptor = normalizeNativeChartType(payload.type ?? payload.chart_type, payload);
  const style = extractChartStyle(payload);

  const offX = pxToEmu(boundsPx.x);
  const offY = pxToEmu(boundsPx.y);
  const extCx = Math.max(1, pxToEmu(boundsPx.width));
  const extCy = Math.max(1, pxToEmu(boundsPx.height));
  const chartName = asNonEmptyString(payload.name) ?? `Chart_${descriptor.baseType}`;

  const workbookIdx = allocator.nextWorkbookIndex();
  const workbookFileName = `Microsoft_Excel_Worksheet${workbookIdx}.xlsx`;
  const workbookPartUri = `ppt/embeddings/${workbookFileName}`;
  const workbookRelTarget = `../embeddings/${workbookFileName}`;

  if (descriptor.flavor === 'chartex') {
    const chartExType = descriptor.baseType as
      | 'waterfall'
      | 'funnel'
      | 'treemap'
      | 'sunburst'
      | 'histogram'
      | 'pareto'
      | 'box_whisker';
    const chartExIdx = allocator.nextChartExIndex();
    const chartExData = normalizeChartExData(payload, chartExType);
    const { chartExXml, styleXml, colorsXml, workbookBytes } = buildChartExXmlBundle(
      chartExData,
      style,
      chartExIdx,
    );

    const chartExPartUri = `ppt/charts/chartEx${chartExIdx}.xml`;
    const styleFileName = `style${chartExIdx}.xml`;
    const colorsFileName = `colors${chartExIdx}.xml`;
    const stylePartUri = `ppt/charts/${styleFileName}`;
    const colorsPartUri = `ppt/charts/${colorsFileName}`;

    const choiceShapeId = allocator.nextShapeId();
    const fallbackShapeId = allocator.nextShapeId();
    const slideRelId = allocator.nextRelId();

    const shapeXml = buildChartExAlternateContentXml(
      choiceShapeId,
      fallbackShapeId,
      chartName,
      chartExType,
      style.title,
      slideRelId,
      offX,
      offY,
      extCx,
      extCy,
      style,
    );

    const slideRels: SlideRelationshipSpec[] = [
      {
        rId: slideRelId,
        typeUri: REL_TYPE_CHARTEX,
        targetPartOrExternalUri: chartExPartUri,
      },
    ];

    const packageParts: AuxiliaryPackagePart[] = [
      {
        partUri: chartExPartUri,
        contentType: CT_CHARTEX,
        bytes: utf8Encoder.encode(chartExXml),
        rels: [
          { rId: 'rId1', typeUri: REL_TYPE_PACKAGE, target: workbookRelTarget },
          { rId: 'rId2', typeUri: REL_TYPE_CHART_STYLE, target: styleFileName },
          { rId: 'rId3', typeUri: REL_TYPE_CHART_COLOR_STYLE, target: colorsFileName },
        ],
      },
      {
        partUri: stylePartUri,
        contentType: CT_CHART_STYLE,
        bytes: utf8Encoder.encode(styleXml),
      },
      {
        partUri: colorsPartUri,
        contentType: CT_CHART_COLOR_STYLE,
        bytes: utf8Encoder.encode(colorsXml),
      },
      {
        partUri: workbookPartUri,
        contentTypeExtDefault: { ext: 'xlsx', contentType: CT_XLSX },
        bytes: workbookBytes,
      },
    ];

    return {
      shapeXmlFragments: [shapeXml],
      slideRels,
      packageParts,
      extraSlideNamespaces: {
        mc: NS_MC,
        cx1: NS_CX1,
      },
    };
  }

  // Classic <c:chartSpace>
  let plotAreaInnerXml = '';
  let workbookBytes: Uint8Array;

  if (descriptor.flavor === 'classic_xy') {
    const xyType = descriptor.baseType as 'scatter' | 'bubble';
    const scatterStyle = descriptor.scatterStyle ?? 'marker';
    const xySeries = normalizeXySeriesList(payload, xyType);
    const workbookSeries: ChartWorksheetSeriesData[] = xySeries.map((s) => ({
      name: s.name,
      xValues: s.x,
      values: s.y,
      ...(s.sizes ? { sizes: s.sizes } : {}),
    }));
    workbookBytes = buildChartWorkbookXlsxBytes({
      series: workbookSeries,
      xyMode: true,
    });

    const serXml = buildXySeriesXml(xySeries, xyType, scatterStyle, style);
    const dLblsXml = buildDataLabelsXml(
      parseDataLabelsConfig(payload.data_labels ?? payload.dataLabels, xyType),
      style,
    );
    const axesXml = buildXyValueAxesXml(XY_X_AX_ID, XY_Y_AX_ID, style);

    if (xyType === 'scatter') {
      plotAreaInnerXml =
        `<c:scatterChart><c:scatterStyle val="${scatterStyle}"/><c:varyColors val="0"/>` +
        `${serXml}${dLblsXml}` +
        `<c:axId val="${XY_X_AX_ID}"/><c:axId val="${XY_Y_AX_ID}"/>` +
        `</c:scatterChart>${axesXml}`;
    } else {
      plotAreaInnerXml =
        '<c:bubbleChart><c:varyColors val="0"/>' +
        `${serXml}${dLblsXml}` +
        '<c:bubbleScale val="100"/><c:showNegBubbles val="0"/>' +
        `<c:axId val="${XY_X_AX_ID}"/><c:axId val="${XY_Y_AX_ID}"/>` +
        `</c:bubbleChart>${axesXml}`;
    }
  } else if (descriptor.flavor === 'classic_combo') {
    const { categories, plots, allSeries } = normalizeComboChartData(payload);
    workbookBytes = buildChartWorkbookXlsxBytes({
      categories,
      series: allSeries.map((s) => ({ name: s.name, values: s.values })),
    });

    const plotParts: string[] = [];
    const layerOrder = (t: NormalizedComboPlot['type']): number =>
      t === 'area' ? 0 : t === 'column' ? 1 : 2;
    const sortedPlots = [...plots].sort((a, b) => layerOrder(a.type) - layerOrder(b.type));

    for (const plot of sortedPlots) {
      const catAxId = plot.axis === 'secondary' ? SECONDARY_CAT_AX_ID : PRIMARY_CAT_AX_ID;
      const valAxId = plot.axis === 'secondary' ? SECONDARY_VAL_AX_ID : PRIMARY_VAL_AX_ID;
      const serXml = buildCategorySeriesXml(categories, plot.series, plot.type, style, {
        lineStyle: plot.lineStyle,
        startIndex: plot.startIndex,
      });
      const dLblsXml = buildDataLabelsXml(
        plot.dataLabels ??
          parseDataLabelsConfig(payload.data_labels ?? payload.dataLabels, plot.type, plot.grouping),
        style,
      );

      if (plot.type === 'column') {
        const overlapXml =
          plot.grouping === 'stacked' || plot.grouping === 'percentStacked'
            ? '<c:overlap val="100"/>'
            : '';
        plotParts.push(
          `<c:barChart><c:barDir val="col"/><c:grouping val="${plot.grouping}"/><c:varyColors val="0"/>` +
            `${serXml}${dLblsXml}<c:gapWidth val="150"/>${overlapXml}` +
            `<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>`,
        );
      } else if (plot.type === 'line') {
        plotParts.push(
          `<c:lineChart><c:grouping val="${plot.grouping}"/><c:varyColors val="0"/>` +
            `${serXml}${dLblsXml}<c:marker val="1"/><c:smooth val="0"/>` +
            `<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>`,
        );
      } else {
        plotParts.push(
          `<c:areaChart><c:grouping val="${plot.grouping}"/><c:varyColors val="0"/>` +
            `${serXml}${dLblsXml}` +
            `<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:areaChart>`,
        );
      }
    }

    const hasSecondary = plots.some((p) => p.axis === 'secondary');
    const primaryIsPct = plots.some(
      (p) => p.axis === 'primary' && p.grouping === 'percentStacked',
    );
    const secondaryIsPct = plots.some(
      (p) => p.axis === 'secondary' && p.grouping === 'percentStacked',
    );

    let axesXml = buildCategoryValueAxesXml(PRIMARY_CAT_AX_ID, PRIMARY_VAL_AX_ID, style, {
      isPercentStacked: primaryIsPct,
      secondary: false,
    });
    if (hasSecondary) {
      axesXml += buildCategoryValueAxesXml(SECONDARY_CAT_AX_ID, SECONDARY_VAL_AX_ID, style, {
        isPercentStacked: secondaryIsPct,
        secondary: true,
      });
    }
    plotAreaInnerXml = `${plotParts.join('')}${axesXml}`;
  } else {
    // classic_category
    const catType = descriptor.baseType as
      | 'column'
      | 'bar'
      | 'line'
      | 'area'
      | 'pie'
      | 'doughnut'
      | 'of_pie'
      | 'radar';
    const rawSeries = extractRawSeriesList(payload, catType);
    const maxLen = rawSeries.reduce(
      (m, s) => Math.max(m, Array.isArray(s.values) ? s.values.length : 0),
      0,
    );
    const categories = normalizeCategories(payload, maxLen);
    const series = normalizeCategorySeriesList(rawSeries, categories.length, catType);
    const effectiveSeries =
      catType === 'pie' || catType === 'doughnut' || catType === 'of_pie'
        ? series.slice(0, 1)
        : series;

    workbookBytes = buildChartWorkbookXlsxBytes({
      categories,
      series: effectiveSeries.map((s) => ({ name: s.name, values: s.values })),
    });

    const grouping =
      descriptor.grouping ??
      (catType === 'column' || catType === 'bar' ? 'clustered' : 'standard');
    const dLblsXml = buildDataLabelsXml(
      parseDataLabelsConfig(payload.data_labels ?? payload.dataLabels, catType, grouping),
      style,
    );
    const serXml = buildCategorySeriesXml(categories, effectiveSeries, catType, style, {
      lineStyle: descriptor.lineStyle ?? 'line',
      radarStyle: descriptor.radarStyle ?? 'marker',
      exploded: asOptionalBool(payload.exploded) === true,
    });

    if (catType === 'column' || catType === 'bar') {
      const barDir = catType === 'bar' ? 'bar' : 'col';
      const rawGap = payload.gap_width ?? payload.gapWidth;
      const gapWidth =
        typeof rawGap === 'number' && Number.isFinite(rawGap) && rawGap >= 0 && rawGap <= 500
          ? Math.round(rawGap)
          : 150;
      const isStacked = grouping === 'stacked' || grouping === 'percentStacked';
      const rawOverlap = payload.overlap;
      const overlapXml = isStacked
        ? '<c:overlap val="100"/>'
        : typeof rawOverlap === 'number' && Number.isFinite(rawOverlap)
          ? `<c:overlap val="${Math.max(-100, Math.min(100, Math.round(rawOverlap)))}"/>`
          : '';
      const varyColors = effectiveSeries.some((s) => s.pointColors && s.pointColors.length > 0)
        ? '1'
        : '0';
      const axesXml = buildCategoryValueAxesXml(PRIMARY_CAT_AX_ID, PRIMARY_VAL_AX_ID, style, {
        isHorizontalBar: catType === 'bar',
        isPercentStacked: grouping === 'percentStacked',
      });
      plotAreaInnerXml =
        `<c:barChart><c:barDir val="${barDir}"/><c:grouping val="${grouping}"/>` +
        `<c:varyColors val="${varyColors}"/>${serXml}${dLblsXml}` +
        `<c:gapWidth val="${gapWidth}"/>${overlapXml}` +
        `<c:axId val="${PRIMARY_CAT_AX_ID}"/><c:axId val="${PRIMARY_VAL_AX_ID}"/>` +
        `</c:barChart>${axesXml}`;
    } else if (catType === 'line') {
      const axesXml = buildCategoryValueAxesXml(PRIMARY_CAT_AX_ID, PRIMARY_VAL_AX_ID, style, {
        isPercentStacked: grouping === 'percentStacked',
      });
      plotAreaInnerXml =
        `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${serXml}${dLblsXml}<c:marker val="1"/><c:smooth val="0"/>` +
        `<c:axId val="${PRIMARY_CAT_AX_ID}"/><c:axId val="${PRIMARY_VAL_AX_ID}"/>` +
        `</c:lineChart>${axesXml}`;
    } else if (catType === 'area') {
      const axesXml = buildCategoryValueAxesXml(PRIMARY_CAT_AX_ID, PRIMARY_VAL_AX_ID, style, {
        isPercentStacked: grouping === 'percentStacked',
      });
      plotAreaInnerXml =
        `<c:areaChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${serXml}${dLblsXml}` +
        `<c:axId val="${PRIMARY_CAT_AX_ID}"/><c:axId val="${PRIMARY_VAL_AX_ID}"/>` +
        `</c:areaChart>${axesXml}`;
    } else if (catType === 'pie') {
      plotAreaInnerXml =
        `<c:pieChart><c:varyColors val="1"/>${serXml}${dLblsXml}<c:firstSliceAng val="0"/></c:pieChart>`;
    } else if (catType === 'doughnut') {
      const rawHole = payload.hole_size ?? payload.holeSize;
      const holeSize =
        typeof rawHole === 'number' && Number.isFinite(rawHole)
          ? Math.max(10, Math.min(90, Math.round(rawHole)))
          : 75;
      plotAreaInnerXml =
        `<c:doughnutChart><c:varyColors val="1"/>${serXml}${dLblsXml}` +
        `<c:firstSliceAng val="0"/><c:holeSize val="${holeSize}"/></c:doughnutChart>`;
    } else if (catType === 'of_pie') {
      const ofPieType = descriptor.ofPieType ?? 'pie';
      plotAreaInnerXml =
        `<c:ofPieChart><c:ofPieType val="${ofPieType}"/><c:varyColors val="1"/>` +
        `${serXml}${dLblsXml}<c:gapWidth val="100"/><c:secondPieSize val="75"/><c:serLines/></c:ofPieChart>`;
    } else {
      // radar
      const radarStyle = descriptor.radarStyle ?? 'marker';
      const axesXml = buildCategoryValueAxesXml(PRIMARY_CAT_AX_ID, PRIMARY_VAL_AX_ID, style);
      plotAreaInnerXml =
        `<c:radarChart><c:radarStyle val="${radarStyle}"/><c:varyColors val="0"/>` +
        `${serXml}${dLblsXml}` +
        `<c:axId val="${PRIMARY_CAT_AX_ID}"/><c:axId val="${PRIMARY_VAL_AX_ID}"/>` +
        `</c:radarChart>${axesXml}`;
    }
  }

  const chartIdx = allocator.nextChartIndex();
  const chartPartUri = `ppt/charts/chart${chartIdx}.xml`;
  const chartXml = buildClassicChartSpaceXml(plotAreaInnerXml, style);

  const shapeId = allocator.nextShapeId();
  const slideRelId = allocator.nextRelId();
  const shapeXml = buildClassicGraphicFrameXml(
    shapeId,
    chartName,
    slideRelId,
    offX,
    offY,
    extCx,
    extCy,
  );

  const slideRels: SlideRelationshipSpec[] = [
    {
      rId: slideRelId,
      typeUri: REL_TYPE_CHART,
      targetPartOrExternalUri: chartPartUri,
    },
  ];

  const packageParts: AuxiliaryPackagePart[] = [
    {
      partUri: chartPartUri,
      contentType: CT_CHART,
      bytes: utf8Encoder.encode(chartXml),
      rels: [{ rId: 'rId1', typeUri: REL_TYPE_PACKAGE, target: workbookRelTarget }],
    },
    {
      partUri: workbookPartUri,
      contentTypeExtDefault: { ext: 'xlsx', contentType: CT_XLSX },
      bytes: workbookBytes,
    },
  ];

  return {
    shapeXmlFragments: [shapeXml],
    slideRels,
    packageParts,
  };
}
