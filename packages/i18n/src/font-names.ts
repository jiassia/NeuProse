export const SIMPLIFIED_CJK_FAMILIES: readonly string[] = [
  '等线',
  '等线 Light',
  '宋体',
  '黑体',
  '微软雅黑',
  '楷体',
  '仿宋',
  'PingFang SC',
  'Songti SC',
  'Kaiti SC',
  '仿宋_GB2312',
  '楷体_GB2312',
  '方正小标宋简体',
  'Noto Sans SC',
  'Noto Serif SC',
]

export const JAPANESE_FAMILIES: readonly string[] = [
  'Yu Gothic',
  'Yu Mincho',
  'Meiryo',
  'Hiragino Sans',
  'Hiragino Mincho',
  'MS Gothic',
  'MS Mincho',
  'Noto Sans JP',
  'Noto Serif JP',
]

export const KOREAN_FAMILIES: readonly string[] = [
  'Malgun Gothic',
  'Apple SD Gothic Neo',
  'Batang',
  'Gulim',
  'Dotum',
  'Noto Sans KR',
  'Noto Serif KR',
]

export const TRADITIONAL_CJK_FAMILIES: readonly string[] = [
  'Microsoft JhengHei',
  'PMingLiU',
  'PingFang TC',
  'Noto Sans TC',
  'Noto Serif TC',
]

export const CJK_FAMILY_ALIASES: Readonly<Record<string, readonly string[]>> = {

  宋体: ['SimSun'],
  黑体: ['SimHei'],
  微软雅黑: ['Microsoft YaHei'],
  楷体: ['KaiTi'],
  仿宋: ['FangSong'],
  仿宋_GB2312: ['FangSong_GB2312'],
  楷体_GB2312: ['KaiTi_GB2312'],
  等线: ['DengXian'],
  '等线 Light': ['DengXian Light'],

  微软正黑体: ['Microsoft JhengHei', '微軟正黑體'],
  新細明體: ['PMingLiU'],
  標楷體: ['DFKai-SB'],

  メイリオ: ['Meiryo'],
  游ゴシック: ['Yu Gothic'],
  游明朝: ['Yu Mincho'],
  'ＭＳ ゴシック': ['MS Gothic'],
  'ＭＳ 明朝': ['MS Mincho'],
  'Hiragino Mincho ProN': ['Hiragino Mincho', 'ヒラギノ明朝 ProN'],

  '맑은 고딕': ['Malgun Gothic'],
  바탕: ['Batang'],
  돋움: ['Dotum'],
  굴림: ['Gulim'],
}
