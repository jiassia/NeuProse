export const SLIDE_STYLE_PRESET_IDS = [
  'swiss-editorial-light',
  'modern-saas-clean',
  'dark-keynote-tech',
  'warm-humanist-paper',
  'bento-grid-analyst',
  'executive-serif-journal',
  'bold-contrast-magazine',
  'nordic-nature-calm',
  'academic-defense-navy',
  'eink-monochrome-ink',
  'handdrawn-tech-sketch',
  'consulting-mckinsey-slate',
  'editorial-warm-monocle',
  'brutalist-signal-dark',
] as const

export type SlideStylePresetId = (typeof SLIDE_STYLE_PRESET_IDS)[number]

export const SLIDE_PAGE_TYPES = [
  'cover',
  'toc',
  'section',
  'content',
  'data',
  'comparison',
  'timeline',
  'closing',
] as const

export type SlidePageType = (typeof SLIDE_PAGE_TYPES)[number]

export const SLIDE_LAYOUT_VARIANTS = {
  cover: [
    'cover_typography_hero',
    'cover_split_color',
    'cover_magazine',
    'cover_split_image',
    'cover_dark_minimal',
    'cover_full_image_overlay',
  ],
  toc: ['toc_numbered_columns', 'toc_editorial_index'],
  section: ['section_hero_divider', 'section_minimal_number'],
  content: [
    'left_text_right_image',
    'right_text_left_image',
    'three_column_cards',
    'hero_big_number',
    'editorial_split_bullets',
    'full_image_text_overlay',
  ],
  data: ['kpi_cards_row', 'chart_with_insight', 'two_by_two_grid', 'bento_metrics_grid'],
  comparison: ['two_column_comparison', 'matrix_feature_table'],
  timeline: ['timeline_horizontal', 'process_chevron_steps'],
  closing: ['closing_cta', 'closing_summary_takeaways', 'closing_thank_you'],
} as const

export type SlideLayoutVariant =
  (typeof SLIDE_LAYOUT_VARIANTS)[keyof typeof SLIDE_LAYOUT_VARIANTS][number]

export const ALL_SLIDE_LAYOUT_VARIANTS: readonly SlideLayoutVariant[] = Object.values(
  SLIDE_LAYOUT_VARIANTS,
).flat() as SlideLayoutVariant[]

export const ANTI_SLOP_DESIGN_RULES: readonly string[] = [
  'Never use generic white-with-purple-blue neon gradients, floating glossy 3D spheres, or laser particle bursts.',
  'Never place identical thick colored vertical accent bars on every card left edge or identical top header ribbons across content slides.',
  'Never use rainbow multi-colored cards; enforce 60-30-10 discipline with one focused primaryAccent.',
  'Maintain >= 25% open breathing whitespace and >= 36pt outer safety margins on 960x540pt slides.',
  'Never repeat the exact same layoutVariant on consecutive body slides.',
  'Use one message-led focal group carrying at least 40% of the composition\'s visual weight.',
  'Keep text concise and scannable; maintain >= 4.5:1 WCAG AA contrast for all body and card text.',
]

export interface PresentationDesignPalette {
  background: string
  text: string
  primaryAccent: string
  secondaryAccent?: string
  cardBackground?: string
  border?: string
}

export interface PresentationDesignSpec {
  stylePreset: SlideStylePresetId
  aestheticDirection: string
  palette: PresentationDesignPalette
  titleFontStyle: string
  bodyFontStyle: string
  visualRules?: string
}

export interface NativePresetTypography {
  fontFamily: string
  fallbackFonts: readonly string[]
  latinFont: string
  cjkFont: string
  titlePt: number
  subtitlePt: number
  bodyPt: number
  captionPt: number
  sourcePt: number
  marginPt: number
}

export interface StylePresetDefinition {
  id: SlideStylePresetId
  nameZh: string
  aestheticDirection: string
  palette: Required<PresentationDesignPalette>
  titleFontStyle: string
  bodyFontStyle: string
  promptStyleBlock: string
  nativeTypography: NativePresetTypography
  allowedLayoutVariants: readonly SlideLayoutVariant[]
  chartPalette: readonly string[]
  keywords: readonly string[]
}

const CORE_EDITORIAL_VARIANTS: readonly SlideLayoutVariant[] = [
  'cover_magazine',
  'cover_typography_hero',
  'cover_split_color',
  'toc_editorial_index',
  'toc_numbered_columns',
  'section_hero_divider',
  'section_minimal_number',
  'editorial_split_bullets',
  'left_text_right_image',
  'right_text_left_image',
  'three_column_cards',
  'hero_big_number',
  'chart_with_insight',
  'kpi_cards_row',
  'two_column_comparison',
  'matrix_feature_table',
  'timeline_horizontal',
  'closing_summary_takeaways',
  'closing_cta',
  'closing_thank_you',
]

const CORE_ANALYTICAL_VARIANTS: readonly SlideLayoutVariant[] = [
  'cover_typography_hero',
  'cover_split_color',
  'cover_magazine',
  'toc_numbered_columns',
  'toc_editorial_index',
  'section_hero_divider',
  'section_minimal_number',
  'three_column_cards',
  'hero_big_number',
  'editorial_split_bullets',
  'left_text_right_image',
  'right_text_left_image',
  'kpi_cards_row',
  'chart_with_insight',
  'two_by_two_grid',
  'bento_metrics_grid',
  'two_column_comparison',
  'matrix_feature_table',
  'timeline_horizontal',
  'process_chevron_steps',
  'closing_summary_takeaways',
  'closing_cta',
  'closing_thank_you',
]

const CORE_DARK_KEYNOTE_VARIANTS: readonly SlideLayoutVariant[] = [
  'cover_dark_minimal',
  'cover_typography_hero',
  'cover_split_color',
  'toc_numbered_columns',
  'section_minimal_number',
  'section_hero_divider',
  'hero_big_number',
  'three_column_cards',
  'left_text_right_image',
  'right_text_left_image',
  'editorial_split_bullets',
  'kpi_cards_row',
  'chart_with_insight',
  'bento_metrics_grid',
  'two_column_comparison',
  'timeline_horizontal',
  'process_chevron_steps',
  'closing_cta',
  'closing_summary_takeaways',
  'closing_thank_you',
]

export const STYLE_PRESETS: Readonly<Record<SlideStylePresetId, StylePresetDefinition>> = {
  'swiss-editorial-light': {
    id: 'swiss-editorial-light',
    nameZh: '瑞士极简刊物风（浅色）',
    aestheticDirection:
      'Swiss International Typographic Style and modern editorial layout with generous whitespace, hairline dividers, and strong hierarchy',
    palette: {
      background: '#F8F7F4',
      text: '#18181B',
      primaryAccent: '#0F4C81',
      secondaryAccent: '#475569',
      cardBackground: '#FFFFFF',
      border: '#E4E4E7',
    },
    titleFontStyle: 'Bold crisp geometric sans-serif headline with tight leading',
    bodyFontStyle: 'Clean modern sans-serif body text with clear size contrast',
    promptStyleBlock:
      'Swiss minimalist editorial aesthetic, crisp architectural grid alignment, warm off-white matte canvas (#F8F7F4), charcoal typography (#18181B), disciplined deep cobalt accent (#0F4C81), ultra-thin 1px dividers, flat crisp vector shapes, 30%+ open whitespace, zero heavy drop shadows or glowing gradients',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 30,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 40,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#0F4C81', '#475569', '#0284C7', '#94A3B8'],
    keywords: ['swiss', 'editorial', 'architecture', 'product', 'general', '报告', '架构', '方案'],
  },
  'modern-saas-clean': {
    id: 'modern-saas-clean',
    nameZh: '现代极简商务 SaaS 风',
    aestheticDirection:
      'Clean contemporary SaaS presentation design with crisp white canvas, structured grid modules, and high-contrast indigo accents',
    palette: {
      background: '#FFFFFF',
      text: '#0F172A',
      primaryAccent: '#2563EB',
      secondaryAccent: '#64748B',
      cardBackground: '#F8FAFC',
      border: '#E2E8F0',
    },
    titleFontStyle: 'Sharp contemporary sans-serif bold title',
    bodyFontStyle: 'Neutral highly legible modern sans-serif body',
    promptStyleBlock:
      'Modern minimalist corporate SaaS design, pure crisp white background (#FFFFFF), deep slate ink text (#0F172A), sharp royal blue accent (#2563EB), clean flat surface containers (#F8FAFC) with subtle 1px borders (#E2E8F0), abundant breathing room, zero neon glow',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 30,
      subtitlePt: 17,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 40,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#2563EB', '#64748B', '#0EA5E9', '#94A3B8'],
    keywords: ['saas', 'software', 'cloud', 'platform', '纯白', '白底', '软件', '平台'],
  },
  'dark-keynote-tech': {
    id: 'dark-keynote-tech',
    nameZh: '深色极简发布会风',
    aestheticDirection:
      'Restrained dark obsidian keynote style inspired by modern hardware and AI developer keynotes, crisp typography without tacky neon clutter',
    palette: {
      background: '#0B1120',
      text: '#F8FAFC',
      primaryAccent: '#38BDF8',
      secondaryAccent: '#94A3B8',
      cardBackground: '#111827',
      border: '#1E293B',
    },
    titleFontStyle: 'High-impact precision display sans-serif headline',
    bodyFontStyle: 'Crisp light-on-dark sans-serif body with generous line spacing',
    promptStyleBlock:
      'Executive dark-mode keynote design, deep matte midnight slate canvas (#0B1120), luminous crisp off-white text (#F8FAFC), restrained electric sky blue accent (#38BDF8), matte dark structural cards (#111827) with hairline borders (#1E293B), precision geometric visuals, strictly flat clean lighting without cheesy cyberpunk neon haze',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 32,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 42,
    },
    allowedLayoutVariants: CORE_DARK_KEYNOTE_VARIANTS,
    chartPalette: ['#38BDF8', '#94A3B8', '#0EA5E9', '#64748B'],
    keywords: ['keynote', 'launch', 'ai', 'hardware', 'chip', '发布会', '大模型', '算力', '深色', '暗黑'],
  },
  'warm-humanist-paper': {
    id: 'warm-humanist-paper',
    nameZh: '温暖人文纸张风',
    aestheticDirection:
      'Warm academic and humanist editorial layout with cream paper tones, calm terracotta highlights, and refined magazine typography',
    palette: {
      background: '#FBF9F5',
      text: '#292524',
      primaryAccent: '#C2410C',
      secondaryAccent: '#78716C',
      cardBackground: '#F5F0E8',
      border: '#E7E0D6',
    },
    titleFontStyle: 'Refined editorial serif or humanist headline with graceful rhythm',
    bodyFontStyle: 'Warm readable sans-serif or humanist body',
    promptStyleBlock:
      'Warm academic editorial magazine aesthetic, soft cream paper canvas (#FBF9F5), deep warm espresso ink (#292524), muted terracotta accent (#C2410C), subtle warm sand surface blocks (#F5F0E8), calm balanced typography, organic editorial grace, zero harsh neon or synthetic 3D gloss',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['SimSun', 'Noto Serif SC', 'Georgia', 'Carlito'],
      latinFont: 'Georgia',
      cjkFont: 'Microsoft YaHei',
      titlePt: 30,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 42,
    },
    allowedLayoutVariants: CORE_EDITORIAL_VARIANTS,
    chartPalette: ['#C2410C', '#78716C', '#D97706', '#A8A29E'],
    keywords: ['humanist', 'education', 'culture', 'philosophy', '人文', '教育', '读书', '历史', '文化'],
  },
  'bento-grid-analyst': {
    id: 'bento-grid-analyst',
    nameZh: 'Bento 栅格数据分析风',
    aestheticDirection:
      'Structured Bento-grid analytical presentation with modular white cards on cool stone canvas and crisp data visualization hierarchy',
    palette: {
      background: '#F1F5F9',
      text: '#0F172A',
      primaryAccent: '#0D9488',
      secondaryAccent: '#475569',
      cardBackground: '#FFFFFF',
      border: '#CBD5E1',
    },
    titleFontStyle: 'Tight executive bold sans-serif conclusion header',
    bodyFontStyle: 'Tabular clean sans-serif body and metric labels',
    promptStyleBlock:
      'Clean analytical Bento-grid layout, soft cool mist canvas (#F1F5F9), crisp flat white modular cards (#FFFFFF) with thin slate borders (#CBD5E1), disciplined teal primary accent (#0D9488), clear visual hierarchy highlighting key metrics and structured charts, no decorative rainbow bars',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 29,
      subtitlePt: 17,
      bodyPt: 14,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 36,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#0D9488', '#475569', '#0284C7', '#94A3B8'],
    keywords: ['kpi', 'metrics', 'analytics', 'dashboard', '财报', '运营', '增长', '指标', '数据', '复盘'],
  },
  'executive-serif-journal': {
    id: 'executive-serif-journal',
    nameZh: '高端咨询刊物风',
    aestheticDirection:
      'Authoritative executive consulting journal aesthetic combining ivory paper canvas, deep forest green ink, and muted bronze accents',
    palette: {
      background: '#FAF8F5',
      text: '#14362B',
      primaryAccent: '#B45309',
      secondaryAccent: '#52525B',
      cardBackground: '#FFFFFF',
      border: '#DFDCD5',
    },
    titleFontStyle: 'Classic authoritative editorial serif headline',
    bodyFontStyle: 'Clean corporate neutral sans-serif body',
    promptStyleBlock:
      'Executive management consulting journal aesthetic, ivory paper background (#FAF8F5), deep forest slate primary text (#14362B), subtle antique bronze accent (#B45309), ultra-clean tabular and geometric framing, high editorial restraint, zero clipart or glossy 3D shapes',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['SimSun', 'Noto Serif SC', 'Georgia', 'Carlito'],
      latinFont: 'Georgia',
      cjkFont: 'Microsoft YaHei',
      titlePt: 29,
      subtitlePt: 17,
      bodyPt: 14,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 40,
    },
    allowedLayoutVariants: CORE_EDITORIAL_VARIANTS,
    chartPalette: ['#14362B', '#B45309', '#52525B', '#A16207'],
    keywords: ['executive', 'investment', 'pitch', 'whitepaper', '投资', '融资', '路演', '商业计划', '高管'],
  },
  'bold-contrast-magazine': {
    id: 'bold-contrast-magazine',
    nameZh: '高对比杂志先锋风',
    aestheticDirection:
      'High-contrast contemporary magazine layout anchored by oversized monochrome typography and a single surgical vermilion accent',
    palette: {
      background: '#FFFFFF',
      text: '#111111',
      primaryAccent: '#DC2626',
      secondaryAccent: '#525252',
      cardBackground: '#F5F5F5',
      border: '#D4D4D4',
    },
    titleFontStyle: 'Oversized bold architectural sans-serif headline',
    bodyFontStyle: 'Crisp minimalist sans-serif body with generous margins',
    promptStyleBlock:
      'High-contrast modern design magazine aesthetic, crisp gallery white background (#FFFFFF), pure obsidian black typography (#111111), surgical vermilion accent (#DC2626) used sparingly for focal points only, dramatic typographic scale contrast, strict asymmetrical Swiss grid',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 34,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 42,
    },
    allowedLayoutVariants: CORE_EDITORIAL_VARIANTS,
    chartPalette: ['#111111', '#DC2626', '#525252', '#A3A3A3'],
    keywords: ['brand', 'magazine', 'design', 'manifesto', '品牌', '设计', '潮流', '刊物', '先锋'],
  },
  'nordic-nature-calm': {
    id: 'nordic-nature-calm',
    nameZh: '北欧清新自然极简风',
    aestheticDirection:
      'Calm Nordic minimal aesthetic with pale sage canvas, deep pine typography, and warm ochre highlights',
    palette: {
      background: '#F3F6F4',
      text: '#1B4332',
      primaryAccent: '#B08968',
      secondaryAccent: '#52796F',
      cardBackground: '#FFFFFF',
      border: '#D8E2DC',
    },
    titleFontStyle: 'Clean airy humanist sans-serif headline',
    bodyFontStyle: 'Soft legible sans-serif body with open tracking',
    promptStyleBlock:
      'Nordic calm minimal presentation design, pale sage mist background (#F3F6F4), deep pine green ink (#1B4332), warm natural ochre accent (#B08968), crisp white inset cards (#FFFFFF), serene uncluttered visual rhythm',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 30,
      subtitlePt: 17,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 42,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#1B4332', '#52796F', '#B08968', '#95D5B2'],
    keywords: ['nature', 'esg', 'sustainability', 'health', '环保', '低碳', '自然', '医疗', '健康', '生态'],
  },
  'academic-defense-navy': {
    id: 'academic-defense-navy',
    nameZh: '学术答辩深海军蓝风',
    aestheticDirection:
      'Rigorous university thesis defense and scientific seminar layout with crisp alabaster paper, deep navy structural anchors, and measured amber highlights',
    palette: {
      background: '#F7F9FC',
      text: '#0F172A',
      primaryAccent: '#1E3A8A',
      secondaryAccent: '#475569',
      cardBackground: '#FFFFFF',
      border: '#CBD5E1',
    },
    titleFontStyle: 'Disciplined scholarly serif or crisp academic sans-serif headline',
    bodyFontStyle: 'Neutral high-legibility academic body text with exact numeric alignment',
    promptStyleBlock:
      'Academic thesis defense and scientific conference slide aesthetic, crisp off-white alabaster canvas (#F7F9FC), deep navy ink (#0F172A), authoritative royal navy accent (#1E3A8A), clean white data cards (#FFFFFF) with subtle slate rules (#CBD5E1), structured figure captions and citation footers, zero decorative bloat',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['SimSun', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 28,
      subtitlePt: 16,
      bodyPt: 14,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 38,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#1E3A8A', '#475569', '#0284C7', '#B45309'],
    keywords: ['thesis', 'defense', 'academic', 'experiment', 'paper', '答辩', '论文', '开题', '实验', '科研', '课题'],
  },
  'eink-monochrome-ink': {
    id: 'eink-monochrome-ink',
    nameZh: '电子墨水黑白杂志风',
    aestheticDirection:
      'E-ink digital paper monochrome aesthetic combining warm stone matte canvas, rich carbon ink typography, and pure typographic hierarchy without color noise',
    palette: {
      background: '#F4F2ED',
      text: '#141413',
      primaryAccent: '#57534E',
      secondaryAccent: '#78716C',
      cardBackground: '#FAF9F6',
      border: '#D6D3CD',
    },
    titleFontStyle: 'Editorial monochrome serif or crisp high-contrast ink headline',
    bodyFontStyle: 'Calm e-paper monochrome body text with generous line height',
    promptStyleBlock:
      'E-ink monochrome editorial aesthetic, warm stone matte paper (#F4F2ED), rich charcoal carbon ink (#141413), subtle warm graphite accent (#57534E), crisp 1px monochrome dividers (#D6D3CD), zero chromatic clutter, ultra-high typographic clarity',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['SimSun', 'Noto Serif SC', 'Georgia', 'Carlito'],
      latinFont: 'Georgia',
      cjkFont: 'Microsoft YaHei',
      titlePt: 31,
      subtitlePt: 17,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 44,
    },
    allowedLayoutVariants: CORE_EDITORIAL_VARIANTS,
    chartPalette: ['#141413', '#57534E', '#78716C', '#A8A29E'],
    keywords: ['monochrome', 'eink', 'minimal', 'reading', '墨水屏', '黑白', '极简', '读书笔记', '思辨'],
  },
  'handdrawn-tech-sketch': {
    id: 'handdrawn-tech-sketch',
    nameZh: '手绘技术图解白板风',
    aestheticDirection:
      'Clean technical whiteboard and architectural sketch aesthetic on warm cream paper with ink-pen diagrams, sky blueprint highlights, and marker amber callouts',
    palette: {
      background: '#FFFDF7',
      text: '#1F2937',
      primaryAccent: '#0284C7',
      secondaryAccent: '#D97706',
      cardBackground: '#F8FAFC',
      border: '#CBD5E1',
    },
    titleFontStyle: 'Clear engineer whiteboard sans-serif headline',
    bodyFontStyle: 'Crisp legible technical annotation sans-serif body',
    promptStyleBlock:
      'Clean technical architecture sketch and whiteboard aesthetic, warm cream paper background (#FFFDF7), crisp charcoal pen linework (#1F2937), blueprint sky blue focal highlights (#0284C7), warm amber marker accents (#D97706), clear node-and-arrow system diagrams, zero messy scribbles or dark clutter',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 29,
      subtitlePt: 17,
      bodyPt: 14,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 38,
    },
    allowedLayoutVariants: [
      'cover_split_color',
      'cover_typography_hero',
      'toc_numbered_columns',
      'section_minimal_number',
      'left_text_right_image',
      'right_text_left_image',
      'three_column_cards',
      'two_by_two_grid',
      'two_column_comparison',
      'timeline_horizontal',
      'process_chevron_steps',
      'chart_with_insight',
      'closing_summary_takeaways',
      'closing_cta',
    ],
    chartPalette: ['#0284C7', '#D97706', '#1F2937', '#64748B'],
    keywords: ['sketch', 'whiteboard', 'diagram', 'explainer', 'tutorial', '手绘', '图解', '白板', '教程', '原理', '流程'],
  },
  'consulting-mckinsey-slate': {
    id: 'consulting-mckinsey-slate',
    nameZh: '麦肯锡战略咨询蓝灰风',
    aestheticDirection:
      'Action-title driven management consulting deck with razor-sharp cool white canvas, deep slate typography, classic consulting azure highlights, and strict MECE tabular clarity',
    palette: {
      background: '#F8FAFC',
      text: '#0F172A',
      primaryAccent: '#0369A1',
      secondaryAccent: '#0F766E',
      cardBackground: '#FFFFFF',
      border: '#CBD5E1',
    },
    titleFontStyle: 'Action-conclusion bold corporate sans-serif headline',
    bodyFontStyle: 'Structured consulting tabular sans-serif body',
    promptStyleBlock:
      'Management consulting strategy deck aesthetic, cool crisp white-slate canvas (#F8FAFC), deep obsidian navy typography (#0F172A), disciplined consulting azure accent (#0369A1) and subtle teal contrast (#0F766E), clean MECE grids, crisp comparison tables and waterfall/bar charts, zero decorative fluff',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 28,
      subtitlePt: 16,
      bodyPt: 14,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 36,
    },
    allowedLayoutVariants: CORE_ANALYTICAL_VARIANTS,
    chartPalette: ['#0369A1', '#0F766E', '#475569', '#94A3B8'],
    keywords: ['consulting', 'strategy', 'mckinsey', 'mece', '咨询', '战略', '麦肯锡', '竞争', '商业分析'],
  },
  'editorial-warm-monocle': {
    id: 'editorial-warm-monocle',
    nameZh: 'Monocle 温暖杂志刊物风',
    aestheticDirection:
      'Contemporary print-magazine aesthetic inspired by Monocle and Kinfolk: warm newsprint ivory, rich espresso typography, burnt sienna headline cues, and unhurried column spacing',
    palette: {
      background: '#F6F1E7',
      text: '#1C1917',
      primaryAccent: '#9A3412',
      secondaryAccent: '#3F6212',
      cardBackground: '#FFFDF9',
      border: '#E2D9C8',
    },
    titleFontStyle: 'Refined editorial serif headline with classic magazine proportions',
    bodyFontStyle: 'Crisp warm humanist body with generous editorial column spacing',
    promptStyleBlock:
      'Contemporary Monocle-style print magazine presentation, warm newsprint cream canvas (#F6F1E7), deep espresso ink (#1C1917), burnt sienna accent (#9A3412), muted olive secondary (#3F6212), crisp warm vellum inset cards (#FFFDF9), restrained hairline rules, abundant editorial margins',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['SimSun', 'Noto Serif SC', 'Georgia', 'Carlito'],
      latinFont: 'Georgia',
      cjkFont: 'Microsoft YaHei',
      titlePt: 31,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 44,
    },
    allowedLayoutVariants: CORE_EDITORIAL_VARIANTS,
    chartPalette: ['#9A3412', '#3F6212', '#1C1917', '#78716C'],
    keywords: ['monocle', 'editorial', 'lifestyle', 'story', '杂志', '刊物', '城市', '人文商业', '专刊'],
  },
  'brutalist-signal-dark': {
    id: 'brutalist-signal-dark',
    nameZh: '暗黑粗野主义高反差信号风',
    aestheticDirection:
      'Modern neo-brutalist dark presentation anchored by matte carbon black canvas, razor-sharp pure white typography, structural zinc borders, and high-visibility signal yellow highlights',
    palette: {
      background: '#09090B',
      text: '#FAFAFA',
      primaryAccent: '#FACC15',
      secondaryAccent: '#A1A1AA',
      cardBackground: '#18181B',
      border: '#27272A',
    },
    titleFontStyle: 'Monumental geometric display sans-serif headline with stark contrast',
    bodyFontStyle: 'Crisp high-contrast light-on-black technical sans-serif body',
    promptStyleBlock:
      'Neo-brutalist dark signal aesthetic, matte carbon black background (#09090B), sharp pure white text (#FAFAFA), surgical high-visibility signal yellow accent (#FACC15), crisp dark zinc structural cards (#18181B) with sharp 1px borders (#27272A), stark typographic scale, zero purple-blue gradients or soft blur haze',
    nativeTypography: {
      fontFamily: 'Microsoft YaHei',
      fallbackFonts: ['DengXian', 'Noto Sans SC', 'Carlito', 'Arial'],
      latinFont: 'Carlito',
      cjkFont: 'Microsoft YaHei',
      titlePt: 34,
      subtitlePt: 18,
      bodyPt: 15,
      captionPt: 12,
      sourcePt: 11,
      marginPt: 40,
    },
    allowedLayoutVariants: CORE_DARK_KEYNOTE_VARIANTS,
    chartPalette: ['#FACC15', '#FAFAFA', '#A1A1AA', '#52525B'],
    keywords: ['brutalist', 'signal', 'bold', 'security', 'hackathon', '粗野', '高反差', '信号', '黑客松', '安全'],
  },
}

const LAYOUT_INSTRUCTIONS: Readonly<Record<string, string>> = {
  cover_typography_hero:
    'Cover layout: bold oversized conclusion headline occupying strong asymmetrical visual focus in upper-left or center-left, subtle thin accent rule or geometric focal block, concise subtitle below, abundant open negative space.',
  cover_split_color:
    'Cover layout: clean 60/40 asymmetrical two-tone split composition; large crisp headline and subtitle on the primary area, bold geometric visual accent block on the contrasting zone.',
  cover_magazine:
    'Cover layout: editorial magazine cover composition with thin top masthead kicker label, dramatic bold main title, refined editorial divider line, and clean balanced visual composition.',
  cover_split_image:
    'Cover layout: left 55% clean typography area with strong headline and short subtitle; right 45% framed crisp editorial illustration or photographic focal visual neatly aligned to margins.',
  cover_dark_minimal:
    'Cover layout: ultra-minimal centered or left-aligned monumental title over calm solid/subtle canvas with one focused geometric light accent line.',
  cover_full_image_overlay:
    'Cover layout: edge-to-edge cohesive thematic visual backdrop with clean smooth dark/light scrim ensuring ultra-crisp legible headline typography.',
  toc_numbered_columns:
    'Agenda / TOC layout: crisp horizontal header, followed by clean oversized sequential index numbers (01, 02, 03...) paired with short section titles in balanced two-column or vertical rows.',
  toc_editorial_index:
    'Agenda / TOC layout: magazine-style asymmetric index with left section title anchor and right hairline-separated clean numbered agenda items.',
  section_hero_divider:
    'Section divider layout: oversized section index numeral paired with strong short section title and clean directional accent line, minimal whitespace-dominant composition.',
  section_minimal_number:
    'Section divider layout: bold minimalist statement centered on clean canvas with subtle section tag above.',
  left_text_right_image:
    'Two-column 45/55 layout: crisp action-oriented headline across top; left column holds concise structured key points with bold lead-ins; right column displays one crisp framed visual diagram or thematic illustration aligned to top and bottom baselines.',
  right_text_left_image:
    'Two-column 55/45 layout: crisp conclusion headline across top; left column showcases primary framed visual diagram or clean graphic; right column presents structured concise takeaways.',
  three_column_cards:
    'Three-column grid layout: top conclusion headline; three evenly spaced flat modular columns below, each with a subtle index number/icon at top, crisp short subheading, and 2-3 short lines of copy. Do NOT add thin vertical accent bars on card edges and do NOT use rainbow colors.',
  hero_big_number:
    'Hero metric layout: top conclusion headline; dramatic oversized anchor metric (big number + clear unit) dominating the left 45% focal zone, paired with crisp supporting insight blocks on the right 55%.',
  editorial_split_bullets:
    'Editorial asymmetric layout: left 35% column holds conclusion headline and brief framing insight; right 65% column presents 3-4 cleanly stacked hairline-separated takeaways.',
  full_image_text_overlay:
    'Editorial visual showcase: full-bleed clean visual graphic with spacious translucent or solid inset caption block holding high-contrast headline and 1-2 brief takeaways.',
  kpi_cards_row:
    'KPI dashboard row: top conclusion title; upper band featuring 3-4 uniform flat metric tiles with large crisp numbers and clear units, plus a concise summary strip below.',
  chart_with_insight:
    'Data insight split layout: top conclusion headline; left 62% features a clean, uncluttered minimalist vector chart with readable axis labels; right 38% highlights key analytical takeaway callouts.',
  two_by_two_grid:
    '2x2 quadrant matrix layout: top conclusion title; crisp four-quadrant symmetric grid with subtle dividing hairlines, concise quadrant titles, and balanced short bullet points.',
  bento_metrics_grid:
    'Bento grid layout: top conclusion header; asymmetrical modular Bento boxes (1 large hero metric/chart tile + 2-3 smaller supporting tiles) with consistent rounded corners and uniform hairline borders.',
  two_column_comparison:
    'Two-column comparison layout: top conclusion headline; two equal side-by-side comparison panels with contrasting header emphasis (muted baseline vs highlighted recommended option) and parallel aligned rows.',
  matrix_feature_table:
    'Structured comparison table layout: top conclusion title; clean minimalist comparison table with crisp header fill, generous cell padding, hairline row dividers, and clear visual checkmarks/indicators.',
  timeline_horizontal:
    'Horizontal timeline layout: top conclusion headline; clean horizontal milestone track across the middle canvas with 3-5 evenly spaced circular nodes, crisp date/phase labels above, and brief descriptions below.',
  process_chevron_steps:
    'Process flow layout: top conclusion headline; clean left-to-right 3-5 step directional workflow blocks connected by crisp minimalist arrows, clear stage numbering, and concise labels.',
  closing_cta:
    'Closing slide layout: bold memorable closing statement or next-step action headline, subtle geometric anchor, and clean structured takeaway or contact footer.',
  closing_summary_takeaways:
    'Closing summary layout: crisp headline summarizing core conclusion, paired with 3 clean numbered final action items in a structured grid.',
  closing_thank_you:
    'Closing slide layout: refined minimalist closing title paired with core takeaway recap and clean minimal visual balance.',
}

const HEX_COLOR_RE = /^#[0-9A-Fa-f]{6}$/

function relativeLuminance(hex: string): number {
  const clean = hex.slice(1)
  const channels = [0, 2, 4].map((offset) => {
    const c = Number.parseInt(clean.slice(offset, offset + 2), 16) / 255
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
  })
  return 0.2126 * channels[0]! + 0.7152 * channels[1]! + 0.0722 * channels[2]!
}

export function contrastRatio(foregroundHex: string, backgroundHex: string): number {
  if (!HEX_COLOR_RE.test(foregroundHex) || !HEX_COLOR_RE.test(backgroundHex)) return 0
  const l1 = relativeLuminance(foregroundHex)
  const l2 = relativeLuminance(backgroundHex)
  const lighter = Math.max(l1, l2)
  const darker = Math.min(l1, l2)
  return (lighter + 0.05) / (darker + 0.05)
}

export interface PaletteContrastReport {
  readonly passed: boolean
  readonly minRequired: number
  readonly textOnBackground: number
  readonly textOnCard?: number
  readonly accentOnBackground: number
  readonly issues: readonly string[]
}

export function validatePaletteContrast(
  palette: PresentationDesignPalette,
  minRatio = 4.5,
): PaletteContrastReport {
  const issues: string[] = []
  const textOnBackground = contrastRatio(palette.text, palette.background)
  if (textOnBackground < minRatio) {
    issues.push(
      `Text (${palette.text}) on background (${palette.background}) contrast ${textOnBackground.toFixed(2)}:1 is below ${minRatio}:1.`,
    )
  }
  let textOnCard: number | undefined
  if (palette.cardBackground) {
    textOnCard = contrastRatio(palette.text, palette.cardBackground)
    if (textOnCard < minRatio) {
      issues.push(
        `Text (${palette.text}) on cardBackground (${palette.cardBackground}) contrast ${textOnCard.toFixed(2)}:1 is below ${minRatio}:1.`,
      )
    }
  }
  const accentOnBackground = contrastRatio(palette.primaryAccent, palette.background)
  return {
    passed: issues.length === 0,
    minRequired: minRatio,
    textOnBackground,
    ...(textOnCard !== undefined ? { textOnCard } : {}),
    accentOnBackground,
    issues,
  }
}

export function validateStylePresetContrast(
  presetId: SlideStylePresetId,
  minRatio = 4.5,
): PaletteContrastReport {
  return validatePaletteContrast(STYLE_PRESETS[presetId].palette, minRatio)
}

export interface NativeSceneTokenBundle {
  readonly presetId: SlideStylePresetId
  readonly tokens: {
    fontFamily: string
    fallbackFonts: string[]
    background: string
    foreground: string
    accent: string
    titlePt: number
    bodyPt: number
    sourcePt: number
    marginPt: number
  }
  readonly palette: Required<PresentationDesignPalette>
  readonly typography: NativePresetTypography
  readonly marginsPt: {
    top: number
    right: number
    bottom: number
    left: number
  }
  readonly chartPalette: readonly string[]
  readonly tableStyle: {
    headerFill: string
    headerColor: string
    fill: string
    color: string
    borderColor: string
    borderWidthPt: number
  }
  readonly allowedLayoutVariants: readonly SlideLayoutVariant[]
}

export function resolveNativeSceneTokens(presetId: SlideStylePresetId): NativeSceneTokenBundle {
  const preset = STYLE_PRESETS[presetId]
  const typo = preset.nativeTypography
  const isDark = relativeLuminance(preset.palette.background) < 0.2
  const headerColor =
    contrastRatio('#FFFFFF', preset.palette.primaryAccent) >= 4.5
      ? '#FFFFFF'
      : contrastRatio('#0F172A', preset.palette.primaryAccent) >= 4.5
        ? '#0F172A'
        : preset.palette.text
  const headerFill =
    contrastRatio(headerColor, preset.palette.primaryAccent) >= 4.5
      ? preset.palette.primaryAccent
      : isDark
        ? preset.palette.cardBackground
        : preset.palette.text
  const resolvedHeaderText =
    headerFill === preset.palette.text ? preset.palette.background : headerColor

  return {
    presetId,
    tokens: {
      fontFamily: typo.fontFamily,
      fallbackFonts: [...typo.fallbackFonts],
      background: preset.palette.background,
      foreground: preset.palette.text,
      accent: preset.palette.primaryAccent,
      titlePt: typo.titlePt,
      bodyPt: typo.bodyPt,
      sourcePt: typo.sourcePt,
      marginPt: typo.marginPt,
    },
    palette: { ...preset.palette },
    typography: { ...typo, fallbackFonts: [...typo.fallbackFonts] },
    marginsPt: {
      top: Math.max(28, Math.round(typo.marginPt * 0.75)),
      right: typo.marginPt,
      bottom: Math.max(28, Math.round(typo.marginPt * 0.75)),
      left: typo.marginPt,
    },
    chartPalette: [...preset.chartPalette],
    tableStyle: {
      headerFill,
      headerColor: resolvedHeaderText,
      fill: preset.palette.cardBackground,
      color: preset.palette.text,
      borderColor: preset.palette.border,
      borderWidthPt: 1,
    },
    allowedLayoutVariants: [...preset.allowedLayoutVariants],
  }
}

export interface StyleDirectionOption {
  readonly presetId: SlideStylePresetId
  readonly nameZh: string
  readonly recommended: boolean
  readonly reason: string
  readonly aestheticDirection: string
  readonly palette: Required<PresentationDesignPalette>
  readonly allowedLayoutVariants: readonly SlideLayoutVariant[]
  readonly antiSlopRules: readonly string[]
}

function matchPresetByTopic(combined: string): SlideStylePresetId {
  const explicitWhite = /(?:纯白背景|白色背景|白底|white\s+background)/i.test(combined)
  const explicitDark = /(?:深色背景|黑底|暗黑风|科技黑|dark\s+(?:mode|theme|background))/i.test(
    combined,
  )

  if (explicitWhite) return 'modern-saas-clean'
  if (/(?:粗野|brutalist|信号黄|黑客松|hackathon)/i.test(combined)) return 'brutalist-signal-dark'
  if (
    explicitDark ||
    /(?:发布会|keynote|大模型|芯片|算力|硬件|赛博|开发者大会|技术架构|AI\s*(?:架构|引擎))/i.test(
      combined,
    )
  ) {
    return 'dark-keynote-tech'
  }
  if (/(?:答辩|开题|博士|硕士|毕业论文|thesis|defense)/i.test(combined)) {
    return 'academic-defense-navy'
  }
  if (/(?:墨水屏|e-?ink|黑白极简|monochrome)/i.test(combined)) {
    return 'eink-monochrome-ink'
  }
  if (/(?:手绘|白板|图解|sketch|whiteboard|教程|原理解析)/i.test(combined)) {
    return 'handdrawn-tech-sketch'
  }
  if (/(?:麦肯锡|mckinsey|mece|管理咨询)/i.test(combined)) {
    return 'consulting-mckinsey-slate'
  }
  if (/(?:monocle|专刊|生活方式|杂志专题)/i.test(combined)) {
    return 'editorial-warm-monocle'
  }
  if (/(?:人文|学术|教育|读书|哲学|研究|论文|综述|历史|文化|故事)/i.test(combined)) {
    return 'warm-humanist-paper'
  }
  if (/(?:财报|KPI|运营|增长|指标|季度|复盘|数据分析|dashboard)/i.test(combined)) {
    return 'bento-grid-analyst'
  }
  if (/(?:咨询|战略|投资|融资|路演|商业计划|高管|白皮书|报告)/i.test(combined)) {
    return 'executive-serif-journal'
  }
  if (/(?:自然|环保|健康|医疗|ESG|绿色|生态|旅游)/i.test(combined)) {
    return 'nordic-nature-calm'
  }
  if (/(?:品牌|先锋|设计综述|视觉杂志)/i.test(combined)) {
    return 'bold-contrast-magazine'
  }
  return 'swiss-editorial-light'
}

export function resolveDefaultDesignSpec(prompt: string, title = ''): PresentationDesignSpec {
  const combined = `${prompt}\n${title}`
  const presetId = matchPresetByTopic(combined)
  const preset = STYLE_PRESETS[presetId]
  return {
    stylePreset: preset.id,
    aestheticDirection: preset.aestheticDirection,
    palette: { ...preset.palette },
    titleFontStyle: preset.titleFontStyle,
    bodyFontStyle: preset.bodyFontStyle,
  }
}

export function recommendStyleDirections(
  topic: string,
  count = 3,
): readonly StyleDirectionOption[] {
  const targetCount = Math.max(1, Math.min(SLIDE_STYLE_PRESET_IDS.length, Math.trunc(count)))
  const primaryId = matchPresetByTopic(topic)
  const scored = SLIDE_STYLE_PRESET_IDS.map((id) => {
    const preset = STYLE_PRESETS[id]
    let score = id === primaryId ? 100 : 0
    for (const kw of preset.keywords) {
      if (topic.toLowerCase().includes(kw.toLowerCase())) score += 10
    }
    return { id, score }
  }).sort((a, b) => b.score - a.score)

  const chosen: SlideStylePresetId[] = [scored[0]!.id]
  const primaryDark = relativeLuminance(STYLE_PRESETS[chosen[0]!].palette.background) < 0.2

  for (const candidate of scored.slice(1)) {
    if (chosen.length >= targetCount) break
    const isDark = relativeLuminance(STYLE_PRESETS[candidate.id].palette.background) < 0.2
    if (chosen.length === 1 && isDark === primaryDark) continue
    chosen.push(candidate.id)
  }
  for (const candidate of scored.slice(1)) {
    if (chosen.length >= targetCount) break
    if (!chosen.includes(candidate.id)) chosen.push(candidate.id)
  }

  return chosen.map((id, index) => {
    const preset = STYLE_PRESETS[id]
    return {
      presetId: id,
      nameZh: preset.nameZh,
      recommended: index === 0,
      reason:
        index === 0
          ? `Best domain and readability match for the topic (${preset.nameZh}).`
          : `Contrasting visual alternative (${preset.nameZh}) maintaining >= 4.5:1 contrast.`,
      aestheticDirection: preset.aestheticDirection,
      palette: { ...preset.palette },
      allowedLayoutVariants: [...preset.allowedLayoutVariants],
      antiSlopRules: [...ANTI_SLOP_DESIGN_RULES],
    }
  })
}

export interface PlanSlideDesignInput {
  id: string
  title: string
  purpose: string
  pageType?: string
  layoutVariant?: string
  visualIntent?: string
}

export interface DesignValidationResult {
  designSpec: PresentationDesignSpec
  warnings: string[]
  errors: string[]
}

const KNOWN_LAYOUTS = new Set<string>(ALL_SLIDE_LAYOUT_VARIANTS)

export function validateAndResolvePresentationDesign(
  rawDesignSpec: unknown,
  slides: readonly PlanSlideDesignInput[],
  prompt: string,
  title: string,
): DesignValidationResult {
  const warnings: string[] = []
  const errors: string[] = []
  const fallback = resolveDefaultDesignSpec(prompt, title)

  let spec: PresentationDesignSpec
  if (!rawDesignSpec || typeof rawDesignSpec !== 'object' || Array.isArray(rawDesignSpec)) {
    spec = fallback
    warnings.push(
      `Plan omitted explicit designSpec; host applied preset "${fallback.stylePreset}" (${STYLE_PRESETS[fallback.stylePreset].nameZh}).`,
    )
  } else {
    const raw = rawDesignSpec as Record<string, unknown>
    const presetId =
      typeof raw.stylePreset === 'string' &&
      (SLIDE_STYLE_PRESET_IDS as readonly string[]).includes(raw.stylePreset)
        ? (raw.stylePreset as SlideStylePresetId)
        : fallback.stylePreset
    const basePreset = STYLE_PRESETS[presetId]
    const rawPalette =
      raw.palette && typeof raw.palette === 'object' && !Array.isArray(raw.palette)
        ? (raw.palette as Record<string, unknown>)
        : {}

    const pickColor = (candidate: unknown, defaultHex: string | undefined, field: string) => {
      if (candidate === undefined) return defaultHex
      if (typeof candidate !== 'string' || !HEX_COLOR_RE.test(candidate.trim())) {
        errors.push(`designSpec.palette.${field} must be a 6-digit #RRGGBB hex color`)
        return defaultHex
      }
      return candidate.trim().toUpperCase()
    }

    const palette: PresentationDesignPalette = {
      background: pickColor(rawPalette.background, basePreset.palette.background, 'background')!,
      text: pickColor(rawPalette.text, basePreset.palette.text, 'text')!,
      primaryAccent: pickColor(
        rawPalette.primaryAccent,
        basePreset.palette.primaryAccent,
        'primaryAccent',
      )!,
      ...(rawPalette.secondaryAccent !== undefined || basePreset.palette.secondaryAccent
        ? {
            secondaryAccent: pickColor(
              rawPalette.secondaryAccent,
              basePreset.palette.secondaryAccent,
              'secondaryAccent',
            ),
          }
        : {}),
      ...(rawPalette.cardBackground !== undefined || basePreset.palette.cardBackground
        ? {
            cardBackground: pickColor(
              rawPalette.cardBackground,
              basePreset.palette.cardBackground,
              'cardBackground',
            ),
          }
        : {}),
      ...(rawPalette.border !== undefined || basePreset.palette.border
        ? {
            border: pickColor(rawPalette.border, basePreset.palette.border, 'border'),
          }
        : {}),
    }

    const contrast = validatePaletteContrast(palette, 4.5)
    if (!contrast.passed && contrast.textOnBackground > 0) {
      errors.push(
        `Low contrast (${contrast.textOnBackground.toFixed(2)}:1) between palette.text (${palette.text}) and palette.background (${palette.background}); require at least 4.5:1`,
      )
      for (const issue of contrast.issues.slice(1)) errors.push(issue)
    }

    spec = {
      stylePreset: presetId,
      aestheticDirection:
        typeof raw.aestheticDirection === 'string' && raw.aestheticDirection.trim()
          ? raw.aestheticDirection.trim()
          : basePreset.aestheticDirection,
      palette,
      titleFontStyle:
        typeof raw.titleFontStyle === 'string' && raw.titleFontStyle.trim()
          ? raw.titleFontStyle.trim()
          : basePreset.titleFontStyle,
      bodyFontStyle:
        typeof raw.bodyFontStyle === 'string' && raw.bodyFontStyle.trim()
          ? raw.bodyFontStyle.trim()
          : basePreset.bodyFontStyle,
      ...(typeof raw.visualRules === 'string' && raw.visualRules.trim()
        ? { visualRules: raw.visualRules.trim() }
        : {}),
    }
  }

  const allowedForPreset = new Set<string>(STYLE_PRESETS[spec.stylePreset].allowedLayoutVariants)
  let previousBody: { id: string; layoutVariant: string } | undefined
  slides.forEach((slide, index) => {
    const adjacentBody = previousBody
    previousBody = undefined
    if (slide.pageType && !(SLIDE_PAGE_TYPES as readonly string[]).includes(slide.pageType)) {
      errors.push(`slides[${index}].pageType "${slide.pageType}" is invalid`)
    }
    if (slide.layoutVariant) {
      if (!KNOWN_LAYOUTS.has(slide.layoutVariant)) {
        errors.push(`slides[${index}].layoutVariant "${slide.layoutVariant}" is unknown`)
      } else {
        if (!allowedForPreset.has(slide.layoutVariant)) {
          warnings.push(
            `slides[${index}].layoutVariant "${slide.layoutVariant}" is outside the recommended subset for preset "${spec.stylePreset}".`,
          )
        }
        const isBody = slide.pageType !== 'cover' && slide.pageType !== 'closing' &&
          slide.pageType !== 'toc' && slide.pageType !== 'section' &&
          !/^(cover_|closing_|toc_|section_)/.test(slide.layoutVariant)
        if (isBody) {
          if (adjacentBody?.layoutVariant === slide.layoutVariant) {
            const inferred = inferSlideLayoutVariant({ ...slide, layoutVariant: undefined }, index,
              slides.length, slide.layoutVariant, spec.stylePreset)
            const alternative = [inferred, ...allowedForPreset].find((variant) =>
              variant !== slide.layoutVariant && allowedForPreset.has(variant) &&
              !/^(cover_|closing_|toc_|section_)/.test(variant))
            warnings.push(
              `Adjacent slides (${adjacentBody.id} and ${slide.id}) share layoutVariant "${slide.layoutVariant}". ` +
              `Choose a different layoutVariant for ${slide.id}${alternative ? ` (e.g. "${alternative}")` : ''} without changing its grounded content.`,
            )
          }
          previousBody = { id: slide.id, layoutVariant: slide.layoutVariant }
        }
      }
    }
  })

  return { designSpec: spec, warnings, errors }
}

export function inferSlideLayoutVariant(
  slide: PlanSlideDesignInput,
  index: number,
  totalSlides: number,
  previousVariant?: string,
  presetId?: SlideStylePresetId,
): string {
  if (slide.layoutVariant && KNOWN_LAYOUTS.has(slide.layoutVariant)) return slide.layoutVariant
  const pt = slide.pageType
  if (pt === 'cover' || (index === 0 && !pt)) {
    return presetId && STYLE_PRESETS[presetId].allowedLayoutVariants.includes('cover_dark_minimal')
      ? 'cover_dark_minimal'
      : 'cover_magazine'
  }
  if (pt === 'closing' || (index === totalSlides - 1 && totalSlides >= 3 && !pt))
    return 'closing_summary_takeaways'
  if (pt === 'toc') return 'toc_numbered_columns'
  if (pt === 'section') return 'section_hero_divider'
  if (pt === 'data')
    return previousVariant === 'chart_with_insight' ? 'kpi_cards_row' : 'chart_with_insight'
  if (pt === 'comparison') return 'two_column_comparison'
  if (pt === 'timeline') return 'timeline_horizontal'

  const cycle = [
    'three_column_cards',
    'left_text_right_image',
    'hero_big_number',
    'editorial_split_bullets',
    'two_column_comparison',
  ]
  const pick = cycle[index % cycle.length]!
  return pick === previousVariant ? cycle[(index + 1) % cycle.length]! : pick
}

export interface CompileMockupPromptInput {
  modelPrompt: string
  slide: PlanSlideDesignInput
  slideIndex: number
  totalSlides: number
  designSpec: PresentationDesignSpec
  aspectRatio: string
  hasStyleReference: boolean
  userPrompt?: string
}

export function compileSlideMockupPrompt(input: CompileMockupPromptInput): string {
  const preset = STYLE_PRESETS[input.designSpec.stylePreset]
  const layoutVariant = inferSlideLayoutVariant(
    input.slide,
    input.slideIndex,
    input.totalSlides,
    undefined,
    input.designSpec.stylePreset,
  )
  const layoutHint = LAYOUT_INSTRUCTIONS[layoutVariant] ?? ''
  const { palette } = input.designSpec

  const parts: string[] = [
    `[MEDIUM & FRAMING] Flat 2D ${input.aspectRatio} widescreen presentation slide design viewed strictly straight-on edge-to-edge filling 100% of the frame. Do NOT render a laptop screen, monitor bezel, angled 3D perspective mockup, wall projection, desk background, shadows outside the slide, or frame-within-frame.`,
    `[AESTHETIC SYSTEM - ${preset.nameZh}] ${input.designSpec.aestheticDirection}. ${preset.promptStyleBlock}.`,
    `[STRICT COLOR PALETTE] Canvas background ${palette.background}; primary typography ${palette.text}; primary focal accent ${palette.primaryAccent}${palette.secondaryAccent ? `; secondary neutral ${palette.secondaryAccent}` : ''}${palette.cardBackground ? `; container card surface ${palette.cardBackground}` : ''}${palette.border ? `; hairline border ${palette.border}` : ''}. Strictly enforce 60-30-10: 60% dominant calm surface, 30% supporting color/surface, 10% single controlled focal accent. Reserve at least 25% of the canvas as deliberate open whitespace; do not confuse calm background with open space.`,
    `[TYPOGRAPHY & READABILITY] Headline style: ${input.designSpec.titleFontStyle}. Body style: ${input.designSpec.bodyFontStyle}. Render large, crisp, razor-sharp typography with high contrast against its local background. Use the source language. For a Simplified Chinese deck, reproduce short, clean Simplified Chinese phrases exactly; no garbled glyphs, fictitious labels, or tiny cluttered copy. Use a takeaway headline, concise labels and real numbers only.`,
    `[PAGE ROLE (${input.slideIndex + 1}/${input.totalSlides}) & LAYOUT (${layoutVariant})] Title intent: "${input.slide.title}". ${layoutHint}`,
    `[EDITORIAL COMPOSITION] Use a clean consulting-style alignment grid, crisp editable-looking geometry and one clear anchor (key metric, chart, diagram or title group) carrying at least 40% of the visual weight. Give it unmistakable hierarchy, not a wall of equal cards.`,
    `[ANTI-SLOP DESIGN RULES] Avoid cheap glowing neon gradients, glossy plastic purple-blue AI templates, floating glossy 3D spheres, cluttered clipart, repeating decorative thin vertical accent bars on every card edge, or identical top header bars across content slides. Establish hierarchy strictly through typographic scale, alignment grid, and clean open breathing space.`,
  ]

  if (input.designSpec.visualRules) {
    parts.push(`[DECK VISUAL RULES] ${input.designSpec.visualRules}`)
  }

  if (input.slide.visualIntent) {
    parts.push(`[PAGE VISUAL INTENT] ${input.slide.visualIntent}`)
  }

  if (input.hasStyleReference) {
    parts.push(
      `[STYLE CONSISTENCY ANCHOR] Strictly match the exact visual language, background tone, color palette, typography character, margin grid, and aesthetic restraint established in the provided reference slide image(s), while composing ONLY the new layout structure (${layoutVariant}) and content specified for this slide.`,
    )
  }

  parts.push(`[SLIDE CONTENT & VISUAL DIRECTION] ${input.modelPrompt.trim()}`)

  return parts.join('\n\n')
}
