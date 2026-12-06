import type zh from './zh'

const labels = {
  crashed: "इस टैब का संपादक अचानक बंद हो गया",
  loadFailed: "यह टैब लोड नहीं हो सका",
  stalled: "यह टैब सामान्य से अधिक समय ले रहा है",
  hint: "दोबारा लोड करने से आमतौर पर ठीक हो जाता है।",
  stalledHint: "आप प्रतीक्षा कर सकते हैं या दोबारा लोड कर सकते हैं।",
  reload: "दोबारा लोड करें",
  close: "टैब बंद करें",
} satisfies Record<keyof typeof zh, string>

export default labels
