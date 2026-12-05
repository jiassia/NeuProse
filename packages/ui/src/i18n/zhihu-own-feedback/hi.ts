import type zh from './zh'

const labels = {
  heading: "आपकी प्रकाशित रचनाओं पर प्रतिक्रिया",
  description: "टिप्पणियाँ ऐक्सेस सीक्रेट के मालिक खाते की चुनी हुई रचना से आती हैं। इन्हें इस ड्राफ़्ट के संदर्भ में जोड़ सकते हैं।",
  list: "मेरी प्रकाशित रचनाएँ पढ़ें",
  comments: "टिप्पणियाँ पढ़ें",
  clear: "ऐक्सेस रद्द करें",
  partial: "प्लैटफ़ॉर्म ने उपयोग योग्य अगला पेज नहीं दिया।",
  emptyWorks: "कोई उपयुक्त प्रकाशित रचना नहीं मिली।",
  emptyComments: "इस पेज पर कोई टिप्पणी नहीं मिली।",
} satisfies Record<keyof typeof zh, string>

export default labels
