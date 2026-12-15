import type { FallbackRouteDocEntry } from './types.js';

/**
 * Long-tail escape-hatch operations (`fallback_op` / `re-ppt fallback`) for capabilities
 * outside synchronous `SlidesApp` script boundaries or `UNSUPPORTED(TYPE)` OOXML nodes.
 */
export const FALLBACK_CATALOG_ENTRIES: readonly FallbackRouteDocEntry[] = [
  {
    kind: 'fallback',
    operation: 'update_page_transition',
    aliases: ['update_slide_transition'],
    summary:
      '设置幻灯片页面转场切换效果（含 morph 平滑切换与持续时长；alias: update_slide_transition）',
    runHint: 're-ppt fallback update_page_transition --file deck.pptx --schema',
    keywords: [
      '设置幻灯片页面转场平滑切换',
      '幻灯片转场',
      '页面转场',
      '平滑切换',
      '转场动画',
      '页面切换效果',
      'morph',
      'morph transition',
      'slide transition',
      'update_page_transition',
      'update_slide_transition',
    ],
  },
  {
    kind: 'fallback',
    operation: 'update_chart_data',
    aliases: ['update_native_chart_data'],
    summary:
      '热更新存量 UNSUPPORTED(CHART) 原生图表序列数值与内嵌 Excel .xlsx 工作簿数据',
    runHint: 're-ppt fallback update_chart_data --file deck.pptx --schema',
    keywords: [
      '更新存量图表数据',
      '修改原生图表数据',
      '更新图表数据',
      '存量图表序列热更新',
      '修改图表Excel数据',
      'UNSUPPORTED(CHART)',
      'update chart data',
      'chart series workbook',
      'update_chart_data',
      'update_native_chart_data',
    ],
  },
  {
    kind: 'fallback',
    operation: 'export_slide_previews',
    aliases: ['render_slide_previews', 'export_pdf_png'],
    summary: '将幻灯片导出为 PNG 页面预览图或 PDF 渲染产物以供视觉验收',
    runHint: 're-ppt fallback export_slide_previews --file deck.pptx --schema',
    keywords: [
      '导出图片预览',
      '导出幻灯片预览图',
      '渲染PNG图片',
      '导出PDF',
      '页面截图预览',
      'export slide previews',
      'render slide png pdf',
      'slide preview thumbnail',
      'export_slide_previews',
    ],
  },
  {
    kind: 'fallback',
    operation: 'extract_media',
    aliases: ['export_media', 'dump_media'],
    summary: '从存量 PPTX 包无损提取内嵌图片、音频、视频等原始媒体资源文件',
    runHint: 're-ppt fallback extract_media --file deck.pptx --schema',
    keywords: [
      '提取媒体资源',
      '提取图片素材',
      '导出内嵌图片音视频',
      '解包PPT媒体文件',
      'extract media',
      'dump embedded images audio video',
      'ppt/media',
      'extract_media',
    ],
  },
  {
    kind: 'fallback',
    operation: 'update_smartart_text',
    aliases: ['edit_smartart_text'],
    summary: '修改存量 UNSUPPORTED(SMARTART) 图示节点文本而不打散原生 SmartArt 结构',
    runHint: 're-ppt fallback update_smartart_text --file deck.pptx --schema',
    keywords: [
      '修改SmartArt文字',
      '更新SmartArt节点文本',
      'UNSUPPORTED(SMARTART)',
      'smartart diagram text',
      'update_smartart_text',
    ],
  },
];
