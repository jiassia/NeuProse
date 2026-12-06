import type zh from './zh'

const labels = {
  section: "बाहरी ज्ञान",
  enable: "Zhihu चालू करें",
  keyLink: "ऐक्सेस सीक्रेट पाएँ",
  docsLink: "आधिकारिक दस्तावेज़",
  testHint: "कोटा की जाँच मुफ़्त है। खोज और अन्य अनुरोधों पर शुल्क लग सकता है।",
  draftTest: "दर्ज सीक्रेट जाँचें",
  savedTest: "सेव किए गए क्रेडेंशियल की जाँच करें",
  sessionStorage: "सिर्फ़ इस सेशन के लिए। रीस्टार्ट के बाद फिर से दर्ज करें।",
  systemStorage: "सिस्टम से एन्क्रिप्ट किया गया",
  refreshQuota: "कोटा रीफ़्रेश करें",
  quota: "आज का मुफ़्त कोटा",
  unknown: "अज्ञात",
  off: "बंद",
  pending: "सत्यापित नहीं",
  connected: "कनेक्टेड",
  unavailable: "उपलब्ध नहीं",
  restricted: "अनुमति नहीं",
  exhausted: "कोटा पूरा हुआ",
  unsupported: "इस संस्करण में नहीं",
  clockHint: "ऐक्सेस सीक्रेट और सिस्टम की घड़ी जाँचें।",
  search: "Zhihu खोज",
  answers: "जवाबों के अंश",
  questions: "विषय के अनुसार प्रश्न",
  webSearch: "वेब खोज",
  hotList: "Zhihu की लोकप्रिय सूची",
  creator: "मेरी सामग्री और टिप्पणियाँ",
  zhida: "Zhihu Zhida",
  connection: "कनेक्शन स्थिति",
} satisfies Record<keyof typeof zh, string>

export default labels
