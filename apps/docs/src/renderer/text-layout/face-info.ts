const CJK_FAMILY_RE =
  /宋|黑|楷|仿|明|雅黑|等线|simsun|nsimsun|simhei|simkai|simfang|kaiti|fangsong|songti|heiti|stsong|st(zhongsong|kai|fangsong|xihei|hupo|liti|caiyun)|xingkai|lisu|youyuan|yahei|dengxian|pingfang|mingliu|jhenghei|biaukai|dfkai|kaiu|mincho|ms (ui )?p?gothic|yu gothic|yugoth|yu mincho|ゴシック|meiryo|メイリオ|hiragino|ヒラギノ|osaka|kozuka|biz ud|游|教科書体|行書体|創英|arial unicode|apple (sd )?gothic|applemyungjo|wenquanyi|source han|noto (sans|serif)( mono)? (cjk|sc|cn|jp|tc|tw|hk|kr)\b|^misans(?: (?:thin|extralight|light|normal|regular|medium|demibold|semibold|bold|heavy|black))?$|^lxgw wenkai(?: |$)|^ar pl u(?:kai|ming)(?: |$)|^droid sans fallback(?: |$)/i

export const KO_FACE_RE =
  /malgun|맑은|batang|바탕|myeongjo|myungjo|명조|gungsuh|궁서|gulim|굴림|dotum|돋움|nanum|나눔|neuprose (sans|serif) kr|(noto|source han) (sans|serif)[^,]*\bk(r|orean)?\b/i

export const JA_FACE_RE =
  /[぀-ヿ]|mincho|meiryo|hiragino|osaka|yugoth|yu (gothic|mincho)|ms (ui )?p?(gothic|mincho)|明朝|biz ud|kozuka|小塚|^hg[ps]?(教科書|行書|正楷書|創英)/i

export const CJK_LETTERED_RE = /[⺀-鿿가-힣豈-﫿＀-￯]/
export const HANGUL_LETTERED_RE = /[가-힣ᄀ-ᇿ㄰-㆏]/

const nfkc = (name: string) => name.normalize('NFKC')

export function isEastAsianFaceName(name: string): boolean {
  const n = nfkc(name)
  return CJK_FAMILY_RE.test(n) || KO_FACE_RE.test(n) || CJK_LETTERED_RE.test(n)
}

export function isKoreanFaceName(name: string): boolean {
  return KO_FACE_RE.test(nfkc(name))
}

export function isHangulLetteredName(name: string): boolean {
  return HANGUL_LETTERED_RE.test(nfkc(name))
}

export function isJapaneseFaceName(name: string): boolean {
  return JA_FACE_RE.test(nfkc(name))
}

export function faceScript(name: string): 'ko' | 'ja' | 'zh' | null {
  if (isKoreanFaceName(name) || isHangulLetteredName(name)) return 'ko'
  if (isJapaneseFaceName(name)) return 'ja'
  return isEastAsianFaceName(name) ? 'zh' : null
}
